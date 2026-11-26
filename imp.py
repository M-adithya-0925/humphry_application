import pandas as pd
from pathlib import Path

# =========================
# Sheet Column Definitions
# =========================

master_cols = [
    "Sr No",
    "Brand / Strength / Pack Size",
    "Active Pharmaceutical Ingredient (API)",
    "Annual Volume (Units)",
    "Contract Value (USD)",
    "Purchase Order No. & Date",
    "Approved Shelf-life (Months)",
    "Current Manufacturing Status",
    "Next Key Milestone & Target Date",
    "Internal Owner / External Partner"
]

reg_cols = [
    "Product / Strength / Pack",
    "SAHPRA Status",
    "Variation Type",
    "Dossier Module Affected",
    "Documents Sent (Date + Recipient)",
    "Authority Queries / Commitments",
    "Responsible Person",
    "Due Date",
    "Final Approval Date"
]

stab_cols = [
    "Product / Batch No. / Pack",
    "Protocol ID & Revision",
    "Storage Condition",
    "Pull-Time Points",
    "Results Summary & Trending",
    "Shelf-life Statement",
    "Next Pull Date",
    "Analyst"
]

pv_cols = [
    "Product / Strength / Pack",
    "Number of PV Batches Required",
    "Batch No. & Size",
    "Manufacturing Date & Site",
    "Deviations / CAPA Reference",
    "Batch Release Date",
    "QA/QP Sign-off",
    "Stability Linked"
]

prod_cols = [
    "Product / PO No. / Quantity",
    "Planned Manufacturing Week",
    "Packaging Week",
    "QC/QA Release Week",
    "Planned Container Loading",
    "ETA Durban Port",
    "Customer Required Delivery Date",
    "Variance (Days)",
    "Mitigation Plan"
]

doc_cols = [
    "Document / Version / Module",
    "Sent To / Received From",
    "Date Sent",
    "Date Acknowledged",
    "Outstanding Actions",
    "Next Follow-up Date",
    "Owner & Stakeholders"
]

# =========================
# Create Empty DataFrames
# =========================

sheets = {
    "Master Register": pd.DataFrame(columns=master_cols),
    "Regulatory Tracker": pd.DataFrame(columns=reg_cols),
    "Stability Matrix": pd.DataFrame(columns=stab_cols),
    "PV Batch Log": pd.DataFrame(columns=pv_cols),
    "Prod & Dispatch": pd.DataFrame(columns=prod_cols),
    "Doc Control": pd.DataFrame(columns=doc_cols)
}

# =========================
# Create Excel Workbook
# =========================

output_file = Path("Austell_Project_Management.xlsx")

with pd.ExcelWriter(output_file, engine="xlsxwriter") as writer:

    workbook = writer.book

    # Header formatting
    header_format = workbook.add_format({
        'bold': True,
        'text_wrap': True,
        'valign': 'top',
        'fg_color': '#1F4E78',
        'font_color': 'white',
        'border': 1
    })

    # Cell formatting
    cell_format = workbook.add_format({
        'border': 1
    })

    # Create each sheet
    for sheet_name, df in sheets.items():

        df.to_excel(writer, sheet_name=sheet_name, index=False)

        worksheet = writer.sheets[sheet_name]

        # Apply header formatting
        for col_num, value in enumerate(df.columns.values):
            worksheet.write(0, col_num, value, header_format)

        # Set column width
        worksheet.set_column(0, len(df.columns) - 1, 28, cell_format)

        # Freeze first row
        worksheet.freeze_panes(1, 0)

        # Add filter
        worksheet.autofilter(0, 0, 0, len(df.columns) - 1)

# =========================
# Success Message
# =========================

print(f"Workbook successfully created:\n{output_file.resolve()}")