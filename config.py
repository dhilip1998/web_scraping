# ============================================================
#  SharePoint Excel Import — Configuration
# ============================================================
#  Fill in the values below before running sharepoint_import.py
# ============================================================

# ── SharePoint Site ──────────────────────────────────────────
SHAREPOINT_SITE_URL = "https://standardcharteredbank.sharepoint.com/sites/ess-support"
SHAREPOINT_LIST_NAME = "DLF Downtown3  User workstation issue tracker"

# ── Authentication ───────────────────────────────────────────
# Option 1: Username + Password (works if MFA/SSO is NOT enforced)
SHAREPOINT_USERNAME = "your_email@standardcharteredbank.com"
SHAREPOINT_PASSWORD = "your_password_here"

# Option 2: Azure AD App (Client ID + Secret)
#   Ask your IT team to register an app and grant "Sites.ReadWrite.All"
#   Uncomment and fill in:
# CLIENT_ID     = "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
# CLIENT_SECRET = "your_client_secret_here"
# TENANT_ID     = "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"

# Which authentication method to use: "password" or "client_credentials"
AUTH_METHOD = "password"

# ── Excel File ───────────────────────────────────────────────
EXCEL_FILE_PATH = "data.xlsx"        # Path to your Excel file
EXCEL_SHEET_NAME = "Sheet1"          # Sheet name (or index 0, 1, …)

# ── Column Mapping ───────────────────────────────────────────
# Left  = Excel column header (exactly as it appears in the spreadsheet)
# Right = SharePoint list internal column name
#
# TIP: SharePoint internal names often remove spaces and special chars.
#       e.g. "Bank ID" might become "Bank_x0020_ID" or "BankID".
#       To find the real internal name:
#         1. Go to List Settings → click the column
#         2. Look at the URL: ...&Field=<InternalName>
#
# Update the RIGHT side to match your list's actual internal names.

COLUMN_MAPPING = {
    "Date":               "Date",
    "Incident":           "Incident",
    "Bank ID":            "Bank_x0020_ID",
    "Username":           "Username",
    "Seat No":            "Seat_x0020_No",
    "Reported Hardware":  "Reported_x0020_Hardware",
    "Status":             "Status",
    "Resolution type":    "Resolution_x0020_type",
    "Service Tag":        "Service_x0020_Tag",
    "PPD":                "PPD",
}
