# SharePoint Excel Importer

Automates importing rows from an Excel file into a SharePoint list using the SharePoint REST API.

## Quick Start

### 1. Install Dependencies

```bash
pip install -r requirements.txt
```

### 2. Configure

Edit **`config.py`** and fill in:

| Setting | What to change |
|---|---|
| `SHAREPOINT_SITE_URL` | Already set to your ESS Support site |
| `SHAREPOINT_LIST_NAME` | Already set to your list name |
| `SHAREPOINT_USERNAME` | Your corporate email |
| `SHAREPOINT_PASSWORD` | Your password |
| `EXCEL_FILE_PATH` | Path to your Excel file |
| `COLUMN_MAPPING` | Map Excel headers → SharePoint internal column names |

### 3. Place Your Excel File

Copy your Excel file to this folder (or update `EXCEL_FILE_PATH` in `config.py`).

### 4. Preview (Dry Run)

```bash
python sharepoint_import.py --dry-run
```

This shows what **would** be imported without actually touching SharePoint.

### 5. Import

```bash
python sharepoint_import.py
```

The script will ask for confirmation before importing.

## Command-Line Options

| Flag | Description |
|---|---|
| `--dry-run` | Preview import without sending data |
| `--file PATH` | Use a different Excel file |
| `--sheet NAME` | Read a specific sheet |

## Finding SharePoint Internal Column Names

The internal names often differ from display names (e.g. `Bank ID` → `Bank_x0020_ID`).

To find the real internal name:
1. Go to your SharePoint list → **Settings** (⚙) → **List Settings**
2. Under **Columns**, click the column name
3. Look at the browser URL — the `Field=` parameter shows the internal name

## Troubleshooting

| Problem | Solution |
|---|---|
| `401 Unauthorized` | Check username/password. If MFA is on, use `client_credentials` auth. |
| `Column not found` | Update `COLUMN_MAPPING` with correct internal names (see above). |
| `List not found` | Verify `SHAREPOINT_LIST_NAME` matches exactly (case-sensitive). |
