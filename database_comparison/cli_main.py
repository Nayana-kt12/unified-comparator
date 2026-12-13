from dotenv import load_dotenv

load_dotenv()

from datetime import date

from comparison_service import ComparisonService
from excel_report import ExcelReport


def main():
    try:
        from_date = date.fromisoformat(input("Enter From Date (yyyy-MM-dd): ").strip())
        to_date = date.fromisoformat(input("Enter To Date (yyyy-MM-dd): ").strip())
        if to_date < from_date:
            raise ValueError("To Date cannot be earlier than From Date.")

        company_code = int(input("Enter Mantra Company Code: ").strip())
        plant_id = int(input("Enter Lumax Plant ID: ").strip())
        plant_code = input("Enter Plant Code (for report identification): ").strip()
        if not plant_code:
            raise ValueError("Plant Code cannot be blank.")

        service = ComparisonService()
        print("\nFetching Mantra records...")
        mantra_records = service.get_mantra_records(from_date, to_date, company_code)
        print(f"Mantra Records: {len(mantra_records)}")

        print("\nFetching Lumax records...")
        lumax_records = service.get_lumax_records(from_date, to_date, plant_id)
        print(f"Lumax Records: {len(lumax_records)}")

        ExcelReport().generate_excel(
            from_date, to_date, plant_code, mantra_records, lumax_records
        )
    except Exception as exc:
        print(f"Error: {exc}")
        raise


if __name__ == "__main__":
    main()
