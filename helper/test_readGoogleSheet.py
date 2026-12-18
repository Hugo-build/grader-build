import os
from pathlib import Path

from dotenv import load_dotenv
from google.oauth2.service_account import Credentials
import gspread
import pandas as pd

SCOPES = ["https://www.googleapis.com/auth/spreadsheets.readonly"]


def main():
    helper_dir = Path(__file__).resolve().parent
    load_dotenv(helper_dir / ".env")
    sheet_url = os.getenv("GOOGLE_SHEET_URL", "").strip()
    if not sheet_url:
        raise SystemExit("Set GOOGLE_SHEET_URL in helper/.env or your environment.")

    print(">>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>>")
    print("\n\n")
    try:
        # Load credentials with scopes
        creds = Credentials.from_service_account_file(helper_dir / "credentials.json", scopes=SCOPES)
        gc = gspread.authorize(creds)

        sheet = gc.open_by_url(sheet_url)

        print("✅ Successfully connected to spreadsheet!")
        print("Tabs:", [ws.title for ws in sheet.worksheets()])

        # Print out each table/worksheet
        print("\n" + "="*60)
        print("WORKSHEET CONTENTS:")
        print("="*60)

        for worksheet in sheet.worksheets():
            print(f"\n📊 TABLE: {worksheet.title}")
            print("-" * 55)

            # Get all values from the worksheet
            values = worksheet.get_all_values()

            if not values:
                print("   (Empty worksheet)")
                continue

            # Convert to pandas DataFrame for better formatting
            if len(values) > 1:
                df = pd.DataFrame(values[1:], columns=values[0])  # First row as headers
                print(df.to_string(index=False))
            else:
                # If only one row, just print it
                print("   " + " | ".join(values[0]))

            print(f"\n   Rows: {len(values)}, Columns: {len(values[0]) if values else 0}")

    except FileNotFoundError:
        print("❌ Error: credentials.json file not found")
        print("Make sure the credentials file is in the same directory as this script")

    except gspread.exceptions.APIError as e:
        if "403" in str(e):
            print("❌ Permission Error: The service account doesn't have access to this spreadsheet")
            print("Solution: Share the spreadsheet with your service account email")
        else:
            print(f"❌ Google API Error: {e}")

    except Exception as e:
        print(f"❌ Unexpected error: {e}")

    print("\n\n")
    print("<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<<")


if __name__ == "__main__":
    main()
