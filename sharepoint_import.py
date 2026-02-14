#!/usr/bin/env python3
"""
SharePoint Excel Import Script
===============================
Reads rows from an Excel file and adds them as new items to a
SharePoint list using the SharePoint REST API.

Usage:
    python sharepoint_import.py                  # Import all rows
    python sharepoint_import.py --dry-run        # Preview without importing
    python sharepoint_import.py --file data.xlsx # Specify a different file
"""

import argparse
import sys
import os
import pandas as pd
from datetime import datetime

# ── Import config ────────────────────────────────────────────
try:
    from config import (
        SHAREPOINT_SITE_URL,
        SHAREPOINT_LIST_NAME,
        SHAREPOINT_USERNAME,
        SHAREPOINT_PASSWORD,
        AUTH_METHOD,
        EXCEL_FILE_PATH,
        EXCEL_SHEET_NAME,
        COLUMN_MAPPING,
    )
except ImportError:
    print("ERROR: config.py not found. Copy config.py and fill in your settings.")
    sys.exit(1)


# ═══════════════════════════════════════════════════════════════
#  Helpers
# ═══════════════════════════════════════════════════════════════

def read_excel(file_path: str, sheet_name: str) -> pd.DataFrame:
    """Read the Excel file and return a DataFrame."""
    if not os.path.exists(file_path):
        print(f"ERROR: Excel file not found: {file_path}")
        sys.exit(1)

    df = pd.read_excel(file_path, sheet_name=sheet_name, engine="openpyxl")
    print(f"✓ Loaded {len(df)} rows from '{file_path}' (sheet: '{sheet_name}')")
    print(f"  Columns found: {list(df.columns)}")
    return df


def validate_columns(df: pd.DataFrame) -> bool:
    """Check that all expected Excel columns exist in the DataFrame."""
    missing = [col for col in COLUMN_MAPPING.keys() if col not in df.columns]
    if missing:
        print(f"\nWARNING: These Excel columns from COLUMN_MAPPING are missing in the file:")
        for col in missing:
            print(f"  • {col}")
        print("\nAvailable columns in Excel:")
        for col in df.columns:
            print(f"  • {col}")
        print("\nPlease update COLUMN_MAPPING in config.py to match your Excel headers.")
        return False
    return True


def format_value(value):
    """Convert Python/pandas values to SharePoint-friendly types."""
    if pd.isna(value):
        return None
    if isinstance(value, pd.Timestamp):
        return value.isoformat()
    if isinstance(value, datetime):
        return value.isoformat()
    return str(value)


def connect_sharepoint():
    """Authenticate and return (ctx, target_list)."""
    from office365.sharepoint.client_context import ClientContext
    from office365.runtime.auth.user_credential import UserCredential
    from office365.runtime.auth.client_credential import ClientCredential

    print(f"\nConnecting to SharePoint: {SHAREPOINT_SITE_URL}")

    if AUTH_METHOD == "password":
        ctx = ClientContext(SHAREPOINT_SITE_URL).with_credentials(
            UserCredential(SHAREPOINT_USERNAME, SHAREPOINT_PASSWORD)
        )
    elif AUTH_METHOD == "client_credentials":
        from config import CLIENT_ID, CLIENT_SECRET
        ctx = ClientContext(SHAREPOINT_SITE_URL).with_credentials(
            ClientCredential(CLIENT_ID, CLIENT_SECRET)
        )
    else:
        print(f"ERROR: Unknown AUTH_METHOD '{AUTH_METHOD}'. Use 'password' or 'client_credentials'.")
        sys.exit(1)

    # Verify connection by loading the web
    web = ctx.web
    ctx.load(web)
    ctx.execute_query()
    print(f"✓ Connected to site: {web.properties['Title']}")

    # Get the target list
    sp_list = ctx.web.lists.get_by_title(SHAREPOINT_LIST_NAME)
    ctx.load(sp_list)
    ctx.execute_query()
    print(f"✓ Found list: {SHAREPOINT_LIST_NAME}")

    return ctx, sp_list


def dry_run(df: pd.DataFrame):
    """Preview what would be imported without actually doing it."""
    print("\n" + "=" * 60)
    print("  DRY RUN — No data will be sent to SharePoint")
    print("=" * 60)

    for idx, row in df.iterrows():
        print(f"\n── Row {idx + 1} ──")
        for excel_col, sp_col in COLUMN_MAPPING.items():
            value = format_value(row.get(excel_col))
            print(f"  {excel_col:25s} → {sp_col:30s} = {value}")

    print(f"\n{'=' * 60}")
    print(f"  Total rows to import: {len(df)}")
    print(f"  Target list: {SHAREPOINT_LIST_NAME}")
    print(f"  Site: {SHAREPOINT_SITE_URL}")
    print(f"{'=' * 60}")
    print("\nTo actually import, run without --dry-run flag.")


def import_rows(df: pd.DataFrame):
    """Import all rows from the DataFrame into the SharePoint list."""
    ctx, sp_list = connect_sharepoint()

    success_count = 0
    fail_count = 0

    print(f"\nImporting {len(df)} rows...\n")

    for idx, row in df.iterrows():
        row_num = idx + 1
        try:
            # Build the item properties
            properties = {}
            for excel_col, sp_col in COLUMN_MAPPING.items():
                value = format_value(row.get(excel_col))
                if value is not None:
                    properties[sp_col] = value

            # Create the list item
            item = sp_list.add_item(properties)
            ctx.execute_query()

            success_count += 1
            incident = row.get("Incident", "N/A")
            print(f"  ✓ Row {row_num:>4d} | Incident: {incident} — Added successfully")

        except Exception as e:
            fail_count += 1
            print(f"  ✗ Row {row_num:>4d} — FAILED: {e}")

    # Summary
    print(f"\n{'═' * 50}")
    print(f"  IMPORT COMPLETE")
    print(f"  ✓ Success: {success_count}")
    if fail_count:
        print(f"  ✗ Failed:  {fail_count}")
    print(f"  Total:    {success_count + fail_count}")
    print(f"{'═' * 50}")


# ═══════════════════════════════════════════════════════════════
#  Main
# ═══════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description="Import Excel rows into a SharePoint list."
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Preview the import without sending data to SharePoint.",
    )
    parser.add_argument(
        "--file",
        type=str,
        default=None,
        help="Path to the Excel file (overrides config.py setting).",
    )
    parser.add_argument(
        "--sheet",
        type=str,
        default=None,
        help="Sheet name to read (overrides config.py setting).",
    )
    args = parser.parse_args()

    file_path = args.file or EXCEL_FILE_PATH
    sheet_name = args.sheet or EXCEL_SHEET_NAME

    print("=" * 50)
    print("  SharePoint Excel Importer")
    print("=" * 50)

    # 1. Read Excel
    df = read_excel(file_path, sheet_name)

    # 2. Validate columns
    if not validate_columns(df):
        print("\nAborting. Fix the column mapping first.")
        sys.exit(1)

    # 3. Dry run or actual import
    if args.dry_run:
        dry_run(df)
    else:
        confirm = input(
            f"\nAbout to import {len(df)} rows into '{SHAREPOINT_LIST_NAME}'.\n"
            f"Continue? (yes/no): "
        )
        if confirm.strip().lower() in ("yes", "y"):
            import_rows(df)
        else:
            print("Import cancelled.")


if __name__ == "__main__":
    main()
