
from pathlib import Path
from openpyxl import load_workbook



# PROJECT CONFIGURATION


# Resolve the project's root directory for portablity, maintainability and reuseability 
# file path management.
BASE_DIR = Path(__file__).resolve().parent

# Define the location of the Excel workbook.
EXCEL_FILE = BASE_DIR / "data" / "Student_Budget_Planner.xlsx"


# EXCEL WORKBOOK CONNECTION


def connect_excel():
    """
    Connect to the student budget workbook and display available worksheets.

    Returns:
        None
    """

    # Check whether the Excel workbook exists.
    if not EXCEL_FILE.exists():
        print("Error: Excel file not found.")
        print(f"Expected location: {EXCEL_FILE}")
        return

    try:
        # Load the Excel workbook.
        workbook = load_workbook(EXCEL_FILE)

        print("Excel workbook connected successfully.")
        print("\nAvailable Worksheets:")

        # Display all available worksheet names.
        for sheet_name in workbook.sheetnames:
            print(f"- {sheet_name}")

        # Close the workbook after completing the operation.
        workbook.close()

    except Exception as error:
        print("Excel connection failed.")
        print(f"Error details: {error}")



# APPLICATION ENTRY POINT


if __name__ == "__main__":
    connect_excel()
