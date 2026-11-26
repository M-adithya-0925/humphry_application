from __future__ import annotations

import base64
import binascii
import hashlib
import hmac
import json
import os
import re
import secrets
import time
from datetime import date
from io import StringIO
from pathlib import Path
from typing import Any, Annotated, Literal
from urllib.parse import parse_qs

from fastapi import FastAPI, HTTPException, Request
from fastapi.responses import HTMLResponse, RedirectResponse
from fastapi.templating import Jinja2Templates
from dotenv import load_dotenv
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError
from openpyxl import load_workbook
from openpyxl.styles import Border, Side
from pydantic import BaseModel, ConfigDict, Field, ValidationError, create_model
from pymongo import MongoClient


BASE_DIR = Path(__file__).resolve().parent


def load_app_environment() -> None:
    env_path = BASE_DIR / ".env"
    if not env_path.exists():
        return

    lines = env_path.read_text(encoding="utf-8").splitlines()
    dotenv_lines = []
    index = 0
    while index < len(lines):
        line = lines[index]
        match = re.match(r"^\s*GOOGLE_SERVICE_ACCOUNT_JSON\s*=\s*(.*)$", line)
        if match and match.group(1).lstrip().startswith("{"):
            json_lines = [match.group(1).strip()]
            next_index = index + 1
            while True:
                try:
                    service_account_info = json.loads("\n".join(json_lines))
                    break
                except json.JSONDecodeError as exc:
                    if next_index >= len(lines):
                        raise RuntimeError(
                            "GOOGLE_SERVICE_ACCOUNT_JSON in .env must contain a complete JSON object."
                        ) from exc
                    json_lines.append(lines[next_index])
                    next_index += 1

            if not isinstance(service_account_info, dict):
                raise RuntimeError("GOOGLE_SERVICE_ACCOUNT_JSON in .env must be a JSON object.")
            if "GOOGLE_SERVICE_ACCOUNT_JSON" not in os.environ:
                os.environ["GOOGLE_SERVICE_ACCOUNT_JSON"] = json.dumps(
                    service_account_info,
                    separators=(",", ":"),
                )
            index = next_index
            continue

        dotenv_lines.append(line)
        index += 1

    load_dotenv(stream=StringIO("\n".join(dotenv_lines)))


load_app_environment()
WORKBOOK_PATH = BASE_DIR / "Humphry CDMO and CMO Project_Management 22 05 2026.xlsx"
TEMPLATES_DIR = BASE_DIR / "templates"
USERS_PATH = BASE_DIR / "users.json"
SUBMISSIONS_PATH = BASE_DIR / "submissions.json"
SECRET_PATH = BASE_DIR / ".session_secret"
SESSION_COOKIE = "humphry_pm_session"
SESSION_MAX_AGE = 60 * 60 * 8
PBKDF2_ITERATIONS = 310_000
MONGODB_URI = os.getenv("MONGODB_URI", "").strip()
MONGODB_DB = os.getenv("MONGODB_DB", "humphry_pm")
MONGODB_ENABLED = bool(MONGODB_URI)
GOOGLE_SHEETS_ID = os.getenv("GOOGLE_SHEETS_ID", "").strip()
GOOGLE_SERVICE_ACCOUNT_JSON = os.getenv("GOOGLE_SERVICE_ACCOUNT_JSON", "").strip()
if bool(GOOGLE_SHEETS_ID) != bool(GOOGLE_SERVICE_ACCOUNT_JSON):
    raise RuntimeError(
        "Set both GOOGLE_SHEETS_ID and GOOGLE_SERVICE_ACCOUNT_JSON, or leave both unset."
    )
GOOGLE_USERS_SHEET = "Users"
USER_COLUMNS = ["email", "name", "password_hash", "role", "created_at"]

MONGO_CLIENT: MongoClient | None = None
USERS_COLLECTION = None
SUBMISSIONS_COLLECTION = None

if MONGODB_ENABLED:
    MONGO_CLIENT = MongoClient(MONGODB_URI, serverSelectionTimeoutMS=5000)
    try:
        MONGO_CLIENT.admin.command("ping")
    except Exception as exc:
        raise RuntimeError("Unable to connect to MongoDB using MONGODB_URI") from exc
    db = MONGO_CLIENT[MONGODB_DB]
    USERS_COLLECTION = db["users"]
    SUBMISSIONS_COLLECTION = db["submissions"]


def load_secret_key() -> str:
    env_secret = os.getenv("HUMPHRY_SECRET_KEY")
    if env_secret:
        return env_secret
    if SECRET_PATH.exists():
        return SECRET_PATH.read_text(encoding="utf-8").strip()
    secret = secrets.token_urlsafe(48)
    SECRET_PATH.write_text(secret, encoding="utf-8")
    return secret


SECRET_KEY = load_secret_key()

app = FastAPI(title="Humphry Project Management Data Entry")
templates = Jinja2Templates(directory=str(TEMPLATES_DIR))


FieldType = Literal["text", "number", "integer", "date"]


SHEETS: dict[str, dict[str, Any]] = {
    "master-register": {
        "title": "Master Register",
        "sheet": "Master Register",
        "fields": [
            {"key": "company_name", "label": "Comapny name", "type": "text"},
            {"key": "project_number", "label": "Project Number", "type": "text"},
            {"key": "brand", "label": "Brand", "type": "text"},
            {"key": "strength", "label": "Strength", "type": "text"},
            {"key": "pack_size", "label": "pack size", "type": "text"},
            {"key": "api", "label": "Active Pharmaceutical Ingredient (API)", "type": "text"},
            {"key": "annual_volume_units", "label": "Annual Volume (Units)", "type": "integer", "min": 0},
            {"key": "contract_value_usd", "label": "Contract Value (USD)", "type": "number", "min": 0},
            {"key": "purchase_order_no_date", "label": "Purchase Order No. & Date", "type": "text"},
            {"key": "purchase_order_quantity", "label": "Purchase order Quantity", "type": "integer", "min": 0},
            {"key": "approved_shelf_life_months", "label": "Approved Shelf-life (Months)", "type": "integer", "min": 0},
            {"key": "current_manufacturing_status", "label": "Current Manufacturing Status", "type": "text"},
            {"key": "next_key_milestone_target_date", "label": "Next Key Milestone & Target Date", "type": "text"},
            {"key": "internal_owner_external_partner", "label": "Internal Owner / External Partner", "type": "text"},
        ],
    },
    "regulatory-tracker": {
        "title": "Regulatory Tracker",
        "sheet": "Regulatory Tracker",
        "fields": [
            {"key": "company_name", "label": "Comapny name", "type": "text"},
            {"key": "project_number", "label": "Project Number", "type": "text"},
            {"key": "product_strength_pack", "label": "Product / Strength / Pack", "type": "text"},
            {"key": "sahpra_status", "label": "SAHPRA Status", "type": "text"},
            {"key": "variation_type", "label": "Variation Type", "type": "text"},
            {"key": "dossier_module_affected", "label": "Dossier Module Affected", "type": "text"},
            {"key": "documents_sent", "label": "Documents Sent (Date + Recipient)", "type": "text"},
            {"key": "authority_queries_commitments", "label": "Authority Queries / Commitments", "type": "text"},
            {"key": "responsible_person", "label": "Responsible Person", "type": "text"},
            {"key": "due_date", "label": "Due Date", "type": "date"},
            {"key": "final_approval_date", "label": "Final Approval Date", "type": "date"},
        ],
    },
    "stability-matrix": {
        "title": "Stability Matrix",
        "sheet": "Stability Matrix",
        "fields": [
            {"key": "company_name", "label": "Comapny name", "type": "text"},
            {"key": "project_number", "label": "Project Number", "type": "text"},
            {"key": "product_batch_pack", "label": "Product / Batch No. / Pack", "type": "text"},
            {"key": "protocol_revision", "label": "Protocol ID & Revision", "type": "text"},
            {"key": "storage_condition", "label": "Storage Condition", "type": "text"},
            {"key": "pull_time_points", "label": "Pull-Time Points", "type": "text"},
            {"key": "results_summary_trending", "label": "Results Summary & Trending", "type": "text"},
            {"key": "shelf_life_statement", "label": "Shelf-life Statement", "type": "text"},
            {"key": "next_pull_date", "label": "Next Pull Date", "type": "date"},
            {"key": "analyst", "label": "Analyst", "type": "text"},
        ],
    },
    "pv-batch-log": {
        "title": "PV Batch Log",
        "sheet": "PV Batch Log",
        "fields": [
            {"key": "company_name", "label": "Comapny name", "type": "text"},
            {"key": "project_number", "label": "Project Number", "type": "text"},
            {"key": "product_strength_pack", "label": "Product / Strength / Pack", "type": "text"},
            {"key": "pv_batches_required", "label": "Number of PV Batches Required", "type": "integer", "min": 0},
            {"key": "batch_no_size", "label": "Batch No. & Size", "type": "text"},
            {"key": "manufacturing_date_site", "label": "Manufacturing Date & Site", "type": "text"},
            {"key": "deviations_capa_reference", "label": "Deviations / CAPA Reference", "type": "text"},
            {"key": "batch_release_date", "label": "Batch Release Date", "type": "date"},
            {"key": "qa_qp_signoff", "label": "QA/QP Sign-off", "type": "text"},
            {"key": "stability_linked", "label": "Stability Linked", "type": "text"},
        ],
    },
    "prod-dispatch": {
        "title": "Prod & Dispatch",
        "sheet": "Prod & Dispatch",
        "fields": [
            {"key": "company_name", "label": "Comapny name", "type": "text"},
            {"key": "project_number", "label": "Project Number", "type": "text"},
            {"key": "product_po_quantity", "label": "Product / PO No. / Quantity", "type": "text"},
            {"key": "planned_manufacturing_week", "label": "Planned Manufacturing Week", "type": "text"},
            {"key": "packaging_week", "label": "Packaging Week", "type": "text"},
            {"key": "qc_qa_release_week", "label": "QC/QA Release Week", "type": "text"},
            {"key": "planned_container_loading", "label": "Planned Container Loading", "type": "date"},
            {"key": "eta_durban_port", "label": "ETA Durban Port", "type": "date"},
            {"key": "customer_required_delivery_date", "label": "Customer Required Delivery Date", "type": "date"},
            {"key": "variance_days", "label": "Variance (Days)", "type": "integer"},
            {"key": "mitigation_plan", "label": "Mitigation Plan", "type": "text"},
        ],
    },
    "doc-control": {
        "title": "Doc Control",
        "sheet": "Doc Control",
        "fields": [
            {"key": "company_name", "label": "Comapny name", "type": "text"},
            {"key": "project_number", "label": "Project Number", "type": "text"},
            {"key": "document_version_module", "label": "Document / Version / Module", "type": "text"},
            {"key": "sent_to_received_from", "label": "Sent To / Received From", "type": "text"},
            {"key": "date_sent", "label": "Date Sent", "type": "date"},
            {"key": "date_acknowledged", "label": "Date Acknowledged", "type": "date"},
            {"key": "outstanding_actions", "label": "Outstanding Actions", "type": "text"},
            {"key": "next_follow_up_date", "label": "Next Follow-up Date", "type": "date"},
            {"key": "owner_stakeholders", "label": "Owner & Stakeholders", "type": "text"},
        ],
    },
}


def annotation_for(field: dict[str, Any]) -> tuple[Any, Any]:
    field_type: FieldType = field["type"]
    kwargs: dict[str, Any] = {"min_length": 1} if field_type == "text" else {}
    if "min" in field:
        kwargs["ge"] = field["min"]

    if field_type == "integer":
        return int, Field(..., **kwargs)
    if field_type == "number":
        return float, Field(..., **kwargs)
    if field_type == "date":
        return date, Field(...)
    return Annotated[str, Field(..., **kwargs)], ...


def build_model(slug: str) -> type[BaseModel]:
    model_fields = {
        field["key"]: annotation_for(field)
        for field in SHEETS[slug]["fields"]
    }
    return create_model(
        f"{slug.title().replace('-', '')}Form",
        __config__=ConfigDict(str_strip_whitespace=True, extra="forbid"),
        **model_fields,
    )


MODELS = {slug: build_model(slug) for slug in SHEETS}


def load_json(path: Path, default: Any) -> Any:
    if not path.exists():
        return default
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError:
        return default


def save_json(path: Path, data: Any) -> None:
    path.write_text(json.dumps(data, indent=2, sort_keys=True), encoding="utf-8")


def google_sheets_error_message(exc: Exception) -> str:
    if isinstance(exc, HttpError):
        response_text = exc.content.decode("utf-8", errors="replace").lower()
        if "sheets.googleapis.com" in response_text and (
            "not been used" in response_text or "disabled" in response_text
        ):
            return "The Google Sheets API is disabled for the service account's Google Cloud project. Enable the Google Sheets API, wait a few minutes, then retry."
        if exc.resp.status == 403:
            return "Google denied access to the spreadsheet. Share it with the service account email as an Editor and verify the Sheets API is enabled."
        if exc.resp.status == 404:
            return "The configured Google spreadsheet was not found. Verify GOOGLE_SHEETS_ID and confirm the spreadsheet is shared with the service account."
        if exc.resp.status == 400:
            return "Google rejected the spreadsheet request. Verify the Users tab exists or can be created, and that its header row is valid."
    return "Could not access Google Sheets. Verify the spreadsheet ID, service account JSON, sharing permissions, and Users tab header."


def google_sheets_service():
    if not GOOGLE_SHEETS_ID or not GOOGLE_SERVICE_ACCOUNT_JSON:
        raise HTTPException(status_code=503, detail="Google Sheets credentials are not configured.")
    try:
        service_account_info = json.loads(GOOGLE_SERVICE_ACCOUNT_JSON)
        credentials = Credentials.from_service_account_info(
            service_account_info,
            scopes=["https://www.googleapis.com/auth/spreadsheets"],
        )
        return build("sheets", "v4", credentials=credentials, cache_discovery=False)
    except json.JSONDecodeError as exc:
        raise HTTPException(
            status_code=503,
            detail="GOOGLE_SERVICE_ACCOUNT_JSON must contain valid service-account JSON.",
        ) from exc
    except Exception as exc:
        raise HTTPException(
            status_code=503,
            detail="Unable to initialize Google Sheets access. Check that the service-account JSON includes a valid client_email and private_key.",
        ) from exc


def ensure_users_sheet(sheets_service: Any) -> None:
    spreadsheet = sheets_service.spreadsheets().get(
        spreadsheetId=GOOGLE_SHEETS_ID,
        fields="sheets.properties.title",
    ).execute()
    sheet_titles = [item["properties"]["title"] for item in spreadsheet.get("sheets", [])]
    if GOOGLE_USERS_SHEET not in sheet_titles:
        sheets_service.spreadsheets().batchUpdate(
            spreadsheetId=GOOGLE_SHEETS_ID,
            body={"requests": [{"addSheet": {"properties": {"title": GOOGLE_USERS_SHEET}}}]},
        ).execute()

    header_range = f"'{GOOGLE_USERS_SHEET}'!A1:E1"
    header = sheets_service.spreadsheets().values().get(
        spreadsheetId=GOOGLE_SHEETS_ID,
        range=header_range,
    ).execute().get("values", [])
    if not header:
        sheets_service.spreadsheets().values().update(
            spreadsheetId=GOOGLE_SHEETS_ID,
            range=header_range,
            valueInputOption="RAW",
            body={"values": [USER_COLUMNS]},
        ).execute()
    elif header[0] != USER_COLUMNS:
        raise HTTPException(
            status_code=500,
            detail=f"The {GOOGLE_USERS_SHEET} tab must have these columns in order: {', '.join(USER_COLUMNS)}.",
        )


def read_google_users(sheets_service: Any) -> dict[str, Any]:
    ensure_users_sheet(sheets_service)
    rows = sheets_service.spreadsheets().values().get(
        spreadsheetId=GOOGLE_SHEETS_ID,
        range=f"'{GOOGLE_USERS_SHEET}'!A2:E",
    ).execute().get("values", [])
    users = {}
    for row in rows:
        cells = row + [""] * (len(USER_COLUMNS) - len(row))
        user = dict(zip(USER_COLUMNS, cells))
        email = normalize_email(user["email"])
        if email:
            user["email"] = email
            users[email] = user
    return users


def write_google_users(sheets_service: Any, users: dict[str, Any]) -> None:
    ensure_users_sheet(sheets_service)
    rows = [
        [str(user.get(column, "")) for column in USER_COLUMNS]
        for user in users.values()
    ]
    if rows:
        sheets_service.spreadsheets().values().update(
            spreadsheetId=GOOGLE_SHEETS_ID,
            range=f"'{GOOGLE_USERS_SHEET}'!A2:E",
            valueInputOption="RAW",
            body={"values": rows},
        ).execute()


def load_users() -> dict[str, Any]:
    if GOOGLE_SHEETS_ID:
        try:
            sheets_service = google_sheets_service()
            users = read_google_users(sheets_service)
            if users:
                return users
            if MONGODB_ENABLED and USERS_COLLECTION is not None:
                legacy_users = {
                    doc["email"]: doc
                    for doc in USERS_COLLECTION.find({}, {"_id": 0})
                }
            else:
                legacy_users = load_json(USERS_PATH, {})
            if legacy_users:
                write_google_users(sheets_service, legacy_users)
                return legacy_users
            return {}
        except HTTPException:
            raise
        except Exception as exc:
            raise HTTPException(
                status_code=503,
                detail=google_sheets_error_message(exc),
            ) from exc
    if MONGODB_ENABLED and USERS_COLLECTION is not None:
        users = {}
        for doc in USERS_COLLECTION.find({}, {"_id": 0}):
            users[doc["email"]] = doc
        return users
    return load_json(USERS_PATH, {})


def persist_users(users: dict[str, Any]) -> None:
    if GOOGLE_SHEETS_ID:
        try:
            write_google_users(google_sheets_service(), users)
        except HTTPException:
            raise
        except Exception as exc:
            raise HTTPException(
                status_code=503,
                detail=google_sheets_error_message(exc),
            ) from exc
        return
    if MONGODB_ENABLED and USERS_COLLECTION is not None:
        for email, user in users.items():
            USERS_COLLECTION.update_one({"email": email}, {"$set": user}, upsert=True)
        return
    save_json(USERS_PATH, users)


def load_submissions() -> list[dict[str, Any]]:
    if MONGODB_ENABLED and SUBMISSIONS_COLLECTION is not None:
        return [doc for doc in SUBMISSIONS_COLLECTION.find({}, {"_id": 0})]
    return load_json(SUBMISSIONS_PATH, [])


def save_submission(submission: dict[str, Any]) -> None:
    if MONGODB_ENABLED and SUBMISSIONS_COLLECTION is not None:
        SUBMISSIONS_COLLECTION.insert_one(submission)
        return
    submissions = load_json(SUBMISSIONS_PATH, [])
    submissions.append(submission)
    save_json(SUBMISSIONS_PATH, submissions)


def normalize_email(email: str) -> str:
    return email.strip().lower()


def hash_password(password: str) -> str:
    salt = secrets.token_bytes(16)
    digest = hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        salt,
        PBKDF2_ITERATIONS,
    )
    return "pbkdf2_sha256${}${}${}".format(
        PBKDF2_ITERATIONS,
        base64.urlsafe_b64encode(salt).decode("ascii"),
        base64.urlsafe_b64encode(digest).decode("ascii"),
    )


def verify_password(password: str, stored_hash: str) -> bool:
    try:
        algorithm, iterations, salt, expected = stored_hash.split("$", 3)
        if algorithm != "pbkdf2_sha256":
            return False
        digest = hashlib.pbkdf2_hmac(
            "sha256",
            password.encode("utf-8"),
            base64.urlsafe_b64decode(salt.encode("ascii")),
            int(iterations),
        )
        return hmac.compare_digest(
            base64.urlsafe_b64encode(digest).decode("ascii"),
            expected,
        )
    except (ValueError, TypeError):
        return False


def password_error(password: str) -> str | None:
    if len(password) < 10:
        return "Use at least 10 characters."
    if password.isalpha() or password.isdigit():
        return "Mix letters, numbers, or symbols."
    return None


def sign_session(payload: dict[str, Any]) -> str:
    body = base64.urlsafe_b64encode(json.dumps(payload, separators=(",", ":")).encode("utf-8")).decode("ascii")
    signature = hmac.new(SECRET_KEY.encode("utf-8"), body.encode("ascii"), hashlib.sha256).hexdigest()
    return f"{body}.{signature}"


def read_session(token: str | None) -> dict[str, Any] | None:
    if not token or "." not in token:
        return None
    body, signature = token.rsplit(".", 1)
    expected = hmac.new(SECRET_KEY.encode("utf-8"), body.encode("ascii"), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(signature, expected):
        return None
    try:
        payload = json.loads(base64.urlsafe_b64decode(body.encode("ascii")))
    except (binascii.Error, ValueError, json.JSONDecodeError, TypeError):
        return None
    if int(payload.get("expires_at", 0)) < int(time.time()):
        return None
    return payload


def current_user(request: Request) -> dict[str, Any] | None:
    payload = read_session(request.cookies.get(SESSION_COOKIE))
    if not payload:
        return None
    users = load_users()
    user = users.get(payload.get("email"))
    if not user:
        return None
    return {"email": payload["email"], "name": user["name"], "role": user["role"]}


def login_redirect(next_url: str = "/") -> RedirectResponse:
    return RedirectResponse(url=f"/login?next={next_url}", status_code=303)


def require_user(request: Request) -> dict[str, Any] | RedirectResponse:
    user = current_user(request)
    if not user:
        return login_redirect(str(request.url.path))
    return user


def require_admin(request: Request) -> dict[str, Any] | RedirectResponse:
    user = require_user(request)
    if isinstance(user, RedirectResponse):
        return user
    if user["role"] != "admin":
        return RedirectResponse(url="/summary", status_code=303)
    return user


def create_login_response(email: str, redirect_to: str = "/") -> RedirectResponse:
    if not redirect_to.startswith("/") or redirect_to.startswith("//"):
        redirect_to = "/"
    response = RedirectResponse(url=redirect_to or "/", status_code=303)
    payload = {"email": email, "expires_at": int(time.time()) + SESSION_MAX_AGE}
    response.set_cookie(
        SESSION_COOKIE,
        sign_session(payload),
        max_age=SESSION_MAX_AGE,
        httponly=True,
        samesite="lax",
    )
    return response


def log_submission(user: dict[str, Any], slug: str, data: dict[str, Any]) -> None:
    submission = {
        "id": secrets.token_hex(8),
        "submitted_at": time.strftime("%Y-%m-%d %H:%M:%S"),
        "user_email": user["email"],
        "user_name": user["name"],
        "sheet_slug": slug,
        "sheet_title": SHEETS[slug]["title"],
        "data": {key: str(value) for key, value in data.items()},
    }
    save_submission(submission)


def filtered_submissions(
    submissions: list[dict[str, Any]],
    sheet: str = "",
    user_email: str = "",
    query: str = "",
) -> list[dict[str, Any]]:
    query = query.strip().lower()
    user_email = user_email.strip().lower()
    rows = submissions
    if sheet:
        rows = [row for row in rows if row["sheet_slug"] == sheet]
    if user_email:
        rows = [row for row in rows if user_email in row["user_email"].lower()]
    if query:
        rows = [
            row
            for row in rows
            if query in " ".join([row["sheet_title"], row["user_email"], *row["data"].values()]).lower()
        ]
    return list(reversed(rows))


def format_errors(exc: ValidationError) -> dict[str, str]:
    errors: dict[str, str] = {}
    for err in exc.errors():
        field_name = str(err["loc"][0])
        errors[field_name] = str(err["msg"])
    return errors


def render_form(
    request: Request,
    slug: str,
    user: dict[str, Any],
    values: dict[str, Any] | None = None,
    errors: dict[str, str] | None = None,
    success: str | None = None,
) -> HTMLResponse:
    if slug not in SHEETS:
        raise HTTPException(status_code=404, detail="Unknown form")
    return templates.TemplateResponse(
        request,
        "form.html",
        {
            "sheets": SHEETS,
            "slug": slug,
            "config": SHEETS[slug],
            "values": values or {},
            "errors": errors or {},
            "success": success,
            "current_user": user,
        },
    )


@app.get("/", response_class=HTMLResponse)
def index(request: Request) -> HTMLResponse:
    user = require_user(request)
    if isinstance(user, RedirectResponse):
        return user
    return templates.TemplateResponse(
        request,
        "index.html",
        {"sheets": SHEETS, "workbook_name": WORKBOOK_PATH.name, "current_user": user},
    )


@app.get("/signup", response_class=HTMLResponse)
def signup_page(request: Request) -> HTMLResponse:
    return templates.TemplateResponse(
        request,
        "auth.html",
        {"mode": "signup", "title": "Create Account", "values": {}, "errors": {}, "current_user": None},
    )


@app.post("/signup", response_class=HTMLResponse)
async def signup(request: Request) -> HTMLResponse:
    raw_body = (await request.body()).decode("utf-8")
    form = parse_qs(raw_body, keep_blank_values=True)
    name = form.get("name", [""])[0].strip()
    email = normalize_email(form.get("email", [""])[0])
    password = form.get("password", [""])[0]
    errors: dict[str, str] = {}

    if not name:
        errors["name"] = "Enter your name."
    if "@" not in email or "." not in email:
        errors["email"] = "Enter a valid email."
    password_message = password_error(password)
    if password_message:
        errors["password"] = password_message

    try:
        users = load_users()
    except HTTPException as exc:
        return templates.TemplateResponse(
            request,
            "auth.html",
            {
                "mode": "signup",
                "title": "Create Account",
                "values": {"name": name, "email": email},
                "errors": {"general": exc.detail},
                "current_user": None,
            },
            status_code=exc.status_code,
        )
    if email in users:
        errors["email"] = "This email already has an account."
    if errors:
        return templates.TemplateResponse(
            request,
            "auth.html",
            {
                "mode": "signup",
                "title": "Create Account",
                "values": {"name": name, "email": email},
                "errors": errors,
                "current_user": None,
            },
        )

    users[email] = {
        "email": email,
        "name": name,
        "password_hash": hash_password(password),
        "role": "admin" if not users else "user",
        "created_at": time.strftime("%Y-%m-%d %H:%M:%S"),
    }
    try:
        persist_users(users)
    except HTTPException as exc:
        return templates.TemplateResponse(
            request,
            "auth.html",
            {
                "mode": "signup",
                "title": "Create Account",
                "values": {"name": name, "email": email},
                "errors": {"general": exc.detail},
                "current_user": None,
            },
            status_code=exc.status_code,
        )
    return create_login_response(email, "/")


@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request, next: str = "/") -> HTMLResponse:
    return templates.TemplateResponse(
        request,
        "auth.html",
        {
            "mode": "login",
            "title": "Sign In",
            "values": {"next": next},
            "errors": {},
            "current_user": None,
        },
    )


@app.post("/login", response_class=HTMLResponse)
async def login(request: Request) -> HTMLResponse:
    raw_body = (await request.body()).decode("utf-8")
    form = parse_qs(raw_body, keep_blank_values=True)
    email = normalize_email(form.get("email", [""])[0])
    password = form.get("password", [""])[0]
    next_url = form.get("next", ["/"])[0] or "/"
    users = load_users()
    user = users.get(email)

    if not user or not verify_password(password, user.get("password_hash", "")):
        return templates.TemplateResponse(
            request,
            "auth.html",
            {
                "mode": "login",
                "title": "Sign In",
                "values": {"email": email, "next": next_url},
                "errors": {"general": "Invalid email or password."},
                "current_user": None,
            },
        )
    return create_login_response(email, next_url)


@app.post("/logout")
def logout() -> RedirectResponse:
    response = RedirectResponse(url="/login", status_code=303)
    response.delete_cookie(SESSION_COOKIE)
    return response


@app.get("/forms/{slug}", response_class=HTMLResponse)
def get_form(request: Request, slug: str, saved: bool = False) -> HTMLResponse:
    user = require_user(request)
    if isinstance(user, RedirectResponse):
        return user
    message = "Data saved successfully." if saved else None
    return render_form(request, slug, user=user, success=message)


@app.post("/forms/{slug}", response_class=HTMLResponse)
async def submit_form(request: Request, slug: str) -> HTMLResponse:
    user = require_user(request)
    if isinstance(user, RedirectResponse):
        return user
    if slug not in SHEETS:
        raise HTTPException(status_code=404, detail="Unknown form")

    raw_body = (await request.body()).decode("utf-8")
    raw_form = parse_qs(raw_body, keep_blank_values=True)
    data = {field["key"]: raw_form.get(field["key"], [""])[0] for field in SHEETS[slug]["fields"]}

    try:
        validated = MODELS[slug](**data)
    except ValidationError as exc:
        return render_form(request, slug, user=user, values=data, errors=format_errors(exc))

    validated_data = validated.model_dump()
    append_to_workbook(slug, validated_data)
    log_submission(user, slug, validated_data)
    return RedirectResponse(url=f"/forms/{slug}?saved=true", status_code=303)


@app.get("/summary", response_class=HTMLResponse)
def summary(request: Request) -> HTMLResponse:
    user = require_user(request)
    if isinstance(user, RedirectResponse):
        return user
    submissions = load_submissions()
    user_submissions = [row for row in submissions if row["user_email"] == user["email"]]
    return templates.TemplateResponse(
        request,
        "summary.html",
        {
            "sheets": SHEETS,
            "slug": "summary",
            "current_user": user,
            "submissions": list(reversed(user_submissions)),
        },
    )


@app.get("/admin/report", response_class=HTMLResponse)
def admin_report(request: Request, sheet: str = "", user_email: str = "", q: str = "") -> HTMLResponse:
    user = require_admin(request)
    if isinstance(user, RedirectResponse):
        return user
    submissions = load_submissions()
    rows = filtered_submissions(submissions, sheet=sheet, user_email=user_email, query=q)
    return templates.TemplateResponse(
        request,
        "report.html",
        {
            "sheets": SHEETS,
            "slug": "report",
            "current_user": user,
            "rows": rows,
            "filters": {"sheet": sheet, "user_email": user_email, "q": q},
        },
    )


def append_to_workbook(slug: str, data: dict[str, Any]) -> None:
    if GOOGLE_SHEETS_ID:
        append_to_google_sheet(slug, data)
        return

    if not WORKBOOK_PATH.exists():
        raise HTTPException(status_code=500, detail=f"Workbook not found: {WORKBOOK_PATH.name}")

    config = SHEETS[slug]
    try:
        workbook = load_workbook(WORKBOOK_PATH)
    except PermissionError as exc:
        raise HTTPException(
            status_code=423,
            detail="Close the Excel workbook before submitting data.",
        ) from exc

    if config["sheet"] not in workbook.sheetnames:
        raise HTTPException(status_code=500, detail=f"Sheet not found: {config['sheet']}")

    sheet = workbook[config["sheet"]]
    headers = [cell.value for cell in sheet[1]]
    expected = [field["label"] for field in config["fields"]]
    if [str(header).strip() for header in headers[: len(expected)]] != [label.strip() for label in expected]:
        raise HTTPException(
            status_code=500,
            detail=f"Workbook headers do not match the configured form for {config['title']}.",
        )

    row_number = sheet.max_row + 1
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    for col_number, field in enumerate(config["fields"], start=1):
        value = data[field["key"]]
        cell = sheet.cell(row=row_number, column=col_number, value=value)
        cell.border = thin_border
        if field["type"] == "date":
            cell.number_format = "yyyy-mm-dd"
        elif field["type"] in {"integer", "number"}:
            cell.number_format = "0" if field["type"] == "integer" else "0.00"

    try:
        workbook.save(WORKBOOK_PATH)
    except PermissionError as exc:
        raise HTTPException(
            status_code=423,
            detail="Close the Excel workbook before submitting data.",
        ) from exc


def append_to_google_sheet(slug: str, data: dict[str, Any]) -> None:
    if not GOOGLE_SERVICE_ACCOUNT_JSON:
        raise HTTPException(
            status_code=503,
            detail="Google Sheets is configured without service account credentials.",
        )

    try:
        sheets_service = google_sheets_service()
        ensure_google_data_sheets(sheets_service)
        config = SHEETS[slug]
        values = [[
            data[field["key"]].isoformat()
            if isinstance(data[field["key"]], date)
            else data[field["key"]]
            for field in config["fields"]
        ]]
        sheets_service.spreadsheets().values().append(
            spreadsheetId=GOOGLE_SHEETS_ID,
            range=f"'{config['sheet']}'!A:Z",
            valueInputOption="RAW",
            insertDataOption="INSERT_ROWS",
            body={"values": values},
        ).execute()
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(
            status_code=502,
            detail=google_sheets_error_message(exc),
        ) from exc


def ensure_google_data_sheets(sheets_service: Any) -> None:
    spreadsheet = sheets_service.spreadsheets().get(
        spreadsheetId=GOOGLE_SHEETS_ID,
        fields="sheets.properties.title",
    ).execute()
    existing_titles = {
        item["properties"]["title"]
        for item in spreadsheet.get("sheets", [])
    }
    missing_configs = [
        config for config in SHEETS.values()
        if config["sheet"] not in existing_titles
    ]
    if missing_configs:
        sheets_service.spreadsheets().batchUpdate(
            spreadsheetId=GOOGLE_SHEETS_ID,
            body={
                "requests": [
                    {"addSheet": {"properties": {"title": config["sheet"]}}}
                    for config in missing_configs
                ]
            },
        ).execute()

    for config in SHEETS.values():
        tab = config["sheet"]
        expected_headers = [field["label"] for field in config["fields"]]
        header_range = f"'{tab}'!A1:{chr(64 + len(expected_headers))}1"
        header = sheets_service.spreadsheets().values().get(
            spreadsheetId=GOOGLE_SHEETS_ID,
            range=header_range,
        ).execute().get("values", [])
        if not header:
            sheets_service.spreadsheets().values().update(
                spreadsheetId=GOOGLE_SHEETS_ID,
                range=header_range,
                valueInputOption="RAW",
                body={"values": [expected_headers]},
            ).execute()
        elif [str(value).strip() for value in header[0]] != expected_headers:
            raise HTTPException(
                status_code=500,
                detail=f"Google Sheets tab '{tab}' has a header row that does not match the {config['title']} form.",
            )
