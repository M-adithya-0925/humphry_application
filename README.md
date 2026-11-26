# Humphry Project Management Data Entry

FastAPI + Pydantic + Bootstrap app for validating form data and appending it to:

`Humphry CDMO and CMO Project_Management 22 05 2026.xlsx`

## Setup

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

## Run

```powershell
uvicorn app:app --reload
```

Open `http://127.0.0.1:8000`.

Close the Excel workbook before submitting from the UI, because Excel locks the file while it is open.

## Google Sheets on Render

The app writes each form submission to the matching Google Sheets tab when `GOOGLE_SHEETS_ID` is set. Without it, submissions continue to append to the local Excel workbook.

When Google Sheets is configured, the app also creates a `Users` tab in that same spreadsheet if it does not exist. It stores account email, name, password hash, role, and creation time there; raw passwords are never stored. If the `Users` tab has no user rows, existing accounts from MongoDB or `users.json` are copied there on first access. Share the spreadsheet only with people who should be able to access this account data.

1. Upload the existing `.xlsx` workbook to Google Drive and open it with Google Sheets to convert it. Keep the six tab names and their header rows unchanged.
2. Create a Google Cloud service account, enable the Google Sheets API for its project, and share the converted spreadsheet with the service account's email address as an Editor.
3. In Render, add `GOOGLE_SHEETS_ID` using the ID from the spreadsheet URL, and `GOOGLE_SERVICE_ACCOUNT_JSON` using the complete service account JSON key contents. Treat the key as a secret and do not commit it to the repository.
4. Redeploy. A valid Sheets configuration becomes the submission destination; if Sheets is configured but unavailable, the form reports an error instead of silently writing to Render's temporary filesystem.

For local development, copy `.env.example` to `.env`, then set both Google variables there. The app loads `.env` automatically. If the service-account JSON spans multiple lines, wrap the entire value in single quotes (`GOOGLE_SERVICE_ACCOUNT_JSON='...full JSON...'`); unquoted multiline JSON is not valid dotenv syntax. Never commit `.env`; `.gitignore` excludes it. If both Google variables are unset, local accounts use `users.json` and the workbook uses the local Excel file. When Sheets is enabled and its `Users` tab is empty, existing accounts from `users.json` are copied there. If signup says an email already exists, sign in with that account instead of creating it again.

MongoDB is optional. Leave `MONGODB_URI` unset or blank to disable it; the app will not try to connect to localhost. If you want MongoDB-backed submission report metadata, set `MONGODB_URI` to a reachable persistent MongoDB connection string. Google Sheets stores the workbook rows, and when configured it also stores account records in its `Users` tab.

## Authentication

The app now requires users to sign in before they can access the dashboard or filling forms.

- Open `/signup` to create the first account. The first account is assigned the `admin` role automatically.
- Later signups become normal `user` accounts.
- Admins can open `/admin/report` to filter and view all submitted entries.
- Normal users can open `/summary` to see only the forms they submitted.

Passwords are stored in `users.json` as salted PBKDF2-SHA256 hashes. Sessions are signed with a secret stored in `.session_secret`, or with `HUMPHRY_SECRET_KEY` when that environment variable is set.
"# humphry_application" 
