import unittest
from io import BytesIO
from unittest.mock import patch

from openpyxl import load_workbook
import pandas as pd

from bedrock_mapper import suggest_column_mapping
from comparator import (
    build_column_mapping,
    compare_workbooks,
    filter_comparison_columns,
    generate_excel_report,
    values_equal,
    calculate_dynamic_threshold,
)
from excel_reader import read_sheet_columns, read_sheet_with_detected_header


class ColumnMappingTests(unittest.TestCase):
    def test_payroll_basic_da_hra_are_compared_per_day_and_monthly(self):
        first = pd.DataFrame({
            "S.No": [1],
            "Employee Code": ["E1"],
            "Worked": [20],
            "RATES | Basic": [577.88],
            "RATES | DA": [107.31],
            "RATES | HRA": [34.27],
            "Basic + DA Earn": [13703.80],
            "HRA Earn": [685.40],
        })
        second = pd.DataFrame({
            "SR NO": [1],
            "Employee Code": ["E1"],
            "DAYS": [20],
            "Basic": [600.00],
            "DA": [107.31],
            "HRA": [34.27],
            "Basic [duplicate 2]": [12000.00],
            "DA [duplicate 2]": [2146.20],
            "HRA [duplicate 2]": [685.40],
        })

        result = compare_workbooks(
            first,
            second,
            mapping={
                "S.No": "SR NO",
                "Employee Code": "Employee Code",
                "Worked": "DAYS",
                "RATES | Basic": "Basic",
                "RATES | DA": "DA",
                "RATES | HRA": "HRA",
                "HRA Earn": "HRA [duplicate 2]",
            },
        )

        side_by_side = result["side_by_side"]
        self.assertIn("BASIC_GH_PER_DAY", side_by_side.columns)
        self.assertIn("BASIC_CLIENT_PER_DAY", side_by_side.columns)
        self.assertIn("BASIC_GH_MONTHLY", side_by_side.columns)
        self.assertIn("BASIC_CLIENT_MONTHLY", side_by_side.columns)
        self.assertIn("DA_GH_MONTHLY", side_by_side.columns)
        self.assertIn("DA_CLIENT_MONTHLY", side_by_side.columns)
        self.assertIn("HRA_GH_PER_DAY", side_by_side.columns)
        self.assertIn("HRA_CLIENT_PER_DAY", side_by_side.columns)
        self.assertIn("HRA_GH_MONTHLY", side_by_side.columns)
        self.assertIn("HRA_CLIENT_MONTHLY", side_by_side.columns)
        self.assertAlmostEqual(
            side_by_side.loc[0, "BASIC_GH_MONTHLY"],
            577.88 * 20,
        )
        self.assertAlmostEqual(
            side_by_side.loc[0, "DA_GH_MONTHLY"],
            107.31 * 20,
        )
        self.assertAlmostEqual(
            side_by_side.loc[0, "DA_CLIENT_MONTHLY"],
            2146.20,
        )
        self.assertNotIn("Basic_GH", side_by_side.columns)
        self.assertNotIn("Basic [duplicate 2]_Client", side_by_side.columns)
        self.assertFalse(
            any("_DIFFERENCE_" in column for column in side_by_side.columns)
        )

        worksheet = load_workbook(
            BytesIO(generate_excel_report(result))
        )["comparision"]
        headers = [cell.value for cell in worksheet[1]]
        for column in (
            "BASIC_GH_PER_DAY",
            "BASIC_CLIENT_PER_DAY",
            "BASIC_GH_MONTHLY",
            "BASIC_CLIENT_MONTHLY",
        ):
            cell = worksheet.cell(row=2, column=headers.index(column) + 1)
            self.assertEqual(cell.fill.fgColor.rgb[-6:], "FFD700")

    def test_payroll_daily_column_does_not_map_to_monthly_duplicate(self):
        first = pd.DataFrame(columns=["Basic", "DA", "HRA"])
        second = pd.DataFrame(columns=[
            "BASIC",
            "BASIC [duplicate 2]",
            "DA",
            "DA [duplicate 2]",
            "HRA",
            "HRA [duplicate 2]",
        ])

        self.assertEqual(
            build_column_mapping(first, second),
            {
                "Basic": "BASIC",
                "DA": "DA",
                "HRA": "HRA",
            },
        )

    def test_grouped_payroll_duplicate_columns_are_hidden_in_report(self):
        first = pd.DataFrame({
            "Employee Code": ["E1"],
            "Worked": [20],
            "Basic": [100],
            "Basic + DA Earn": [2000],
        })
        daily_header = "Paysheet for the month of Nov-2026 | BASIC"
        monthly_header = (
            "Paysheet for the month of Nov-2026 | BASIC [duplicate 2]"
        )
        second = pd.DataFrame({
            "Employee Code": ["E1"],
            "DAYS": [20],
            daily_header: [100],
            monthly_header: [2000],
        })

        result = compare_workbooks(
            first,
            second,
            mapping={
                "Employee Code": "Employee Code",
                "Worked": "DAYS",
                "Basic": daily_header,
                "Basic + DA Earn": monthly_header,
            },
        )

        self.assertIn("BASIC_GH_PER_DAY", result["side_by_side"].columns)
        self.assertIn("BASIC_CLIENT_PER_DAY", result["side_by_side"].columns)
        self.assertIn("BASIC_GH_MONTHLY", result["side_by_side"].columns)
        self.assertIn("BASIC_CLIENT_MONTHLY", result["side_by_side"].columns)
        self.assertNotIn(f"{daily_header}_Client", result["side_by_side"].columns)
        self.assertNotIn(
            f"{monthly_header}_Client",
            result["side_by_side"].columns,
        )

    def test_department_matches_dept(self):
        first = pd.DataFrame(columns=["Department"])
        second = pd.DataFrame(columns=["DEPT"])

        self.assertEqual(
            build_column_mapping(first, second),
            {"Department": "DEPT"},
        )

    def test_basic_matches_bs(self):
        first = pd.DataFrame(columns=["Basic"])
        second = pd.DataFrame(columns=["BS"])

        self.assertEqual(build_column_mapping(first, second), {"Basic": "BS"})

    def test_grouped_basic_header_matches_its_base_field(self):
        first = pd.DataFrame(columns=["Basic"])
        second = pd.DataFrame(columns=["Master Wage | BASIC"])

        self.assertEqual(
            build_column_mapping(first, second),
            {"Basic": ["Master Wage | BASIC"]},
        )

    def test_grouped_conveyance_headers_match_abbreviated_source_header(self):
        first = pd.DataFrame(columns=["Conv Allw"])
        second = pd.DataFrame(columns=[
            "Master Wage | Conv Allow.",
            "Earning wage | Conv Allow",
        ])

        self.assertEqual(
            build_column_mapping(first, second),
            {
                "Conv Allw": [
                    "Master Wage | Conv Allow.",
                    "Earning wage | Conv Allow",
                ]
            },
        )

    def test_payroll_labels_map_to_the_expected_grouped_columns(self):
        first = pd.DataFrame(columns=[
            "PF",
            "ESIC",
            "Net Pay",
            "Employer PF",
            "Employer ESIC",
        ])
        second = pd.DataFrame(columns=[
            "Employee deduction | PF 12%",
            "Employee deduction | ESIC 0.75%",
            "Net Salary",
            "Employer Contribution | PF 13%",
            "Employer Contribution | ESIC 3.25%",
        ])

        self.assertEqual(
            build_column_mapping(first, second),
            {
                "PF": ["Employee deduction | PF 12%"],
                "ESIC": ["Employee deduction | ESIC 0.75%"],
                "Net Pay": "Net Salary",
                "Employer PF": ["Employer Contribution | PF 13%"],
                "Employer ESIC": ["Employer Contribution | ESIC 3.25%"],
            },
        )

    def test_employer_mlwf_maps_to_employer_contribution_not_employee_mlwf(self):
        first = pd.DataFrame(columns=["Employer MLWF"])
        second = pd.DataFrame(columns=[
            "Employer Contribution | MLWF",
            "Employee deduction | MLWF",
        ])

        self.assertEqual(
            build_column_mapping(first, second),
            {"Employer MLWF": ["Employer Contribution | MLWF"]},
        )

    def test_repeated_fields_map_to_all_matching_grouped_headers(self):
        first = pd.DataFrame(columns=["Basic", "Basic [duplicate 2]"])
        second = pd.DataFrame(columns=[
            "Master Wage | BASIC",
            "Earning wage | BASIC",
        ])

        self.assertEqual(
            build_column_mapping(first, second),
            {
                "Basic": [
                    "Master Wage | BASIC",
                    "Earning wage | BASIC",
                ],
                "Basic [duplicate 2]": [
                    "Master Wage | BASIC",
                    "Earning wage | BASIC",
                ],
            },
        )

    def test_one_to_many_grouped_mapping_keeps_report_headers_unique(self):
        first = pd.DataFrame({
            "Basic": [100],
            "Basic [duplicate 2]": [90],
        })
        second = pd.DataFrame({
            "Master Wage | BASIC": [100],
            "Earning wage | BASIC": [90],
        })

        result = compare_workbooks(first, second)

        self.assertTrue(result["side_by_side"].columns.is_unique)
        self.assertEqual(
            result["side_by_side"].columns.tolist(),
            [
                "Basic_GH",
                "Master Wage | BASIC (Basic)_Client",
                "Earning wage | BASIC (Basic)_Client",
                "Basic [duplicate 2]_GH",
                "Master Wage | BASIC (Basic [duplicate 2])_Client",
                "Earning wage | BASIC (Basic [duplicate 2])_Client",
            ],
        )


    def test_excel_timestamp_matches_iso_date_string(self):
        self.assertTrue(
            values_equal(
                pd.Timestamp("2024-01-15"),
                "2024-01-15",
            )
        )

    def test_company_brand_matches_full_name_with_legal_suffix(self):
        self.assertTrue(
            values_equal(
                "NMS FACILITIES SERVICES PVT LTD",
                "NMS",
            )
        )
        self.assertFalse(values_equal("NMS HOLDINGS", "NMS"))

    def test_store_and_skilled_all_variants_match(self):
        self.assertTrue(values_equal("STORE", "Stores"))
        self.assertTrue(values_equal("Stores", "STORES"))
        self.assertTrue(values_equal("SKILLED/ALL", "SKILLED"))
        self.assertTrue(values_equal("Skilled / All", "skilled"))
        self.assertFalse(values_equal("Managers", "Manager"))

    def test_decimal_values_use_dynamic_threshold(self):
        threshold_result = calculate_dynamic_threshold(
            577.67754,
            577.68400,
        )
        self.assertEqual(threshold_result["status"], "Mismatch")
        self.assertAlmostEqual(
            threshold_result["absolute_difference"],
            0.006460000000013691,
        )
        self.assertGreater(threshold_result["threshold"], 0)
        self.assertIn("precision allowance", threshold_result["derivation"])
        configurable_result = calculate_dynamic_threshold(
            577.67754,
            577.68400,
            relative_tolerance=0.01,
            precision_factor=0.5,
        )
        self.assertEqual(
            configurable_result["status"],
            "Matched Within Threshold",
        )

        first = pd.DataFrame({
            "Emp Code": ["A1"],
            "Amount": [1.0],
        })
        second = pd.DataFrame({
            "Emp Code": ["A1"],
            "Amount": [1.000000001],
        })

        result = compare_workbooks(
            first,
            second,
            mapping={
                "Emp Code": "Emp Code",
                "Amount": "Amount",
            },
        )

        difference = result["rows"].iloc[0]["Difference: Amount | Amount"]
        self.assertIsInstance(difference, float)
        self.assertEqual(
            result["rows"].iloc[0]["Comparison Status: Amount | Amount"],
            "Matched Within Threshold",
        )
        self.assertGreater(
            result["rows"].iloc[0]["Dynamically Calculated Threshold: Amount | Amount"],
            0,
        )

    def test_dynamic_threshold_mismatches_large_decimal_difference(self):
        first = pd.DataFrame({
            "Emp Code": ["A1"],
            "Amount": [1000.25678],
        })
        second = pd.DataFrame({
            "Emp Code": ["A1"],
            "Amount": [1000.25800],
        })

        result = compare_workbooks(
            first,
            second,
            mapping={
                "Emp Code": "Emp Code",
                "Amount": "Amount",
            },
        )

        row = result["rows"].iloc[0]
        self.assertEqual(
            row["Comparison Status: Amount | Amount"],
            "Mismatch",
        )
        self.assertGreater(
            row["Absolute Difference: Amount | Amount"],
            row["Dynamically Calculated Threshold: Amount | Amount"],
        )

    def test_source_two_decimal_precision_matches_client_fractional_value(self):
        first = pd.DataFrame({
            "Emp Code": ["A1"],
            "Basic": [577.88],
        })
        second = pd.DataFrame({
            "Emp Code": ["A1"],
            "BASIC": [577.8846153846154],
        })

        result = compare_workbooks(
            first,
            second,
            mapping={
                "Emp Code": "Emp Code",
                "Basic": "BASIC",
            },
        )

        row = result["rows"].iloc[0]
        self.assertEqual(
            row["Comparison Status: Basic | BASIC"],
            "Matched Within Threshold",
        )
        self.assertEqual(
            row["Dynamically Calculated Threshold: Basic | BASIC"],
            0.005,
        )

        report_bytes = generate_excel_report(result)
        workbook = load_workbook(BytesIO(report_bytes))
        side_sheet = workbook["comparision"]
        headers = [cell.value for cell in side_sheet[1]]
        for header in ("Basic_GH", "BASIC_Client"):
            column = headers.index(header) + 1
            self.assertIsNone(side_sheet.cell(row=2, column=column).fill.fill_type)

    def test_reported_basic_variants_are_white_when_within_threshold(self):
        first = pd.DataFrame({
            "Emp Code": ["A1", "A2", "A3"],
            "Basic": [577.88, 538.85, 632.69],
        })
        second = pd.DataFrame({
            "Emp Code": ["A1", "A2", "A3"],
            "BASIC": [
                577.8846153846154,
                538.8461538461538,
                632.6923076923077,
            ],
        })

        result = compare_workbooks(
            first,
            second,
            mapping={
                "Emp Code": "Emp Code",
                "Basic": "BASIC",
            },
        )

        report_bytes = generate_excel_report(result)
        workbook = load_workbook(BytesIO(report_bytes))
        side_sheet = workbook["comparision"]
        headers = [cell.value for cell in side_sheet[1]]

        for excel_row in range(2, 5):
            for header in ("Basic_GH", "BASIC_Client"):
                column = headers.index(header) + 1
                self.assertIsNone(
                    side_sheet.cell(row=excel_row, column=column).fill.fill_type
                )

    def test_threshold_match_is_not_yellow_in_excel_report(self):
        first = pd.DataFrame({
            "Emp Code": ["A1"],
            "Amount": [1000.25678],
        })
        second = pd.DataFrame({
            "Emp Code": ["A1"],
            "Amount": [1000.256781],
        })

        result = compare_workbooks(
            first,
            second,
            mapping={
                "Emp Code": "Emp Code",
                "Amount": "Amount",
            },
        )
        self.assertEqual(
            result["rows"].iloc[0]["Comparison Status: Amount | Amount"],
            "Matched Within Threshold",
        )

        report_bytes = generate_excel_report(result)
        workbook = load_workbook(BytesIO(report_bytes))

        row_sheet = workbook["Row Comparison"]
        status_column = next(
            index
            for index, cell in enumerate(row_sheet[1], start=1)
            if cell.value == "Comparison Status: Amount | Amount"
        )
        self.assertIsNone(
            row_sheet.cell(row=2, column=status_column).fill.fill_type
        )

        side_sheet = workbook["comparision"]
        headers = [cell.value for cell in side_sheet[1]]
        for header in ("Amount_GH", "Amount_Client"):
            column = headers.index(header) + 1
            self.assertIsNone(side_sheet.cell(row=2, column=column).fill.fill_type)

    def test_numeric_employee_id_does_not_use_dynamic_threshold(self):
        first = pd.DataFrame({
            "Emp Code": ["A1"],
            "Employee ID": [1001],
            "Name": ["Alex"],
        })
        second = pd.DataFrame({
            "Emp Code": ["A1"],
            "Employee ID": [1002],
            "Name": ["Alex"],
        })

        result = compare_workbooks(
            first,
            second,
            mapping={
                "Emp Code": "Emp Code",
                "Employee ID": "Employee ID",
                "Name": "Name",
            },
        )

        row = result["rows"].iloc[0]
        self.assertEqual(
            row["Comparison Status: Employee ID | Employee ID"],
            "Mismatch",
        )
        self.assertEqual(
            row["Dynamically Calculated Threshold: Employee ID | Employee ID"],
            "Not applicable",
        )

    def test_company_abbreviation_does_not_get_difference_highlighting(self):
        first = pd.DataFrame({
            "Emp Code": ["A1"],
            "Contractor": ["NMS FACILITIES SERVICES PVT LTD"],
        })
        second = pd.DataFrame({
            "BIO NO.": ["A1"],
            "CONTRACT": ["NMS"],
        })
        result = compare_workbooks(
            first,
            second,
            mapping={
                "Emp Code": "BIO NO.",
                "Contractor": "CONTRACT",
            },
        )

        self.assertEqual(
            result["rows"].iloc[0]["Difference: Contractor | CONTRACT"],
            "Matched",
        )
        worksheet = load_workbook(
            BytesIO(generate_excel_report(result))
        )["comparision"]
        self.assertIsNone(worksheet["C2"].fill.fill_type)
        self.assertIsNone(worksheet["D2"].fill.fill_type)


    def test_employee_code_matches_bio_number(self):
        first = pd.DataFrame(columns=["Employee Code"])
        second = pd.DataFrame(columns=["BIO NO."])

        self.assertEqual(
            build_column_mapping(first, second),
            {"Employee Code": "BIO NO."},
        )

    def test_employee_code_matches_rows_and_preserves_first_file_column_order(self):
        first = pd.DataFrame({
            "Emp Code": ["A1", "A2"],
            "Employee Name": ["Alex", "Blair"],
            "Department": ["Assembly", "Finishing"],
            "First Only": ["x", "y"],
        })
        second = pd.DataFrame({
            "BIO NO.": ["A2", "A1", "A3"],
            "Name": ["Blair", "Alex", "Casey"],
            "DEPT": ["Stores", "Assembly", "Paint"],
            "Second Only": [2, 1, 3],
        })

        result = compare_workbooks(first, second)

        self.assertEqual(int(result["summary"].iloc[0]["Matched rows"]), 2)
        self.assertEqual(
            result["summary"].iloc[0]["Row matching method"],
            "ID-based",
        )
        self.assertEqual(
            result["side_by_side"].columns.tolist(),
            [
                "Emp Code_GH",
                "BIO NO._Client",
                "Employee Name_GH",
                "Name_Client",
                "Department_GH",
                "DEPT_Client",
            ],
        )
        self.assertNotIn(
            "First Only_GH",
            result["side_by_side"].columns,
        )
        self.assertNotIn(
            "Second Only_Client",
            result["side_by_side"].columns,
        )
        first_codes = result["side_by_side"]["Emp Code_GH"].tolist()
        second_codes = result["side_by_side"]["BIO NO._Client"].tolist()
        self.assertEqual(first_codes[:2], ["A1", "A2"])
        self.assertTrue(pd.isna(first_codes[2]))
        self.assertEqual(second_codes, ["A1", "A2", "A3"])
        self.assertEqual(
            result["side_by_side"]["Name_Client"].tolist(),
            ["Alex", "Blair", "Casey"],
        )

    def test_employee_code_is_preferred_when_another_id_column_exists(self):
        first = pd.DataFrame({
            "Employee ID": ["ID-1"],
            "Emp Code": ["A1"],
            "Name": ["Alex"],
        })
        second = pd.DataFrame({
            "Employee ID": ["ID-1"],
            "BIO NO.": ["A2"],
            "Name": ["Alex"],
        })

        result = compare_workbooks(first, second)

        self.assertEqual(int(result["summary"].iloc[0]["Matched rows"]), 0)
        self.assertEqual(
            result["side_by_side_key_columns"],
            ["Emp Code_GH", "BIO NO._Client"],
        )

    def test_report_contains_comparison_sheets_and_mapping_details(self):
        first = pd.DataFrame({
            "Emp Code": ["A1"],
            "Name": ["Alex"],
            "First Only": ["x"],
        })
        second = pd.DataFrame({
            "BIO NO.": ["A1"],
            "Name": ["Alex"],
            "Second Only": ["y"],
        })
        result = compare_workbooks(first, second)
        report_bytes = generate_excel_report(result)

        with pd.ExcelFile(BytesIO(report_bytes)) as workbook:
            self.assertEqual(
                workbook.sheet_names,
                [
                    "Summary",
                    "Column Comparison",
                    "Row Comparison",
                    "Unmatched Rows",
                    "comparision",
                ],
            )
            column_report = pd.read_excel(
                workbook,
                sheet_name="Column Comparison",
            )
            self.assertIn("First Only", column_report["First workbook column"].tolist())
            self.assertIn("Second Only", column_report["Second workbook column"].tolist())
            self.assertIn("Matched", column_report["Column status"].tolist())
            self.assertIn("No match found", column_report["Column status"].tolist())
            summary_report = pd.read_excel(
                workbook,
                sheet_name="Summary",
            )
            self.assertEqual(
                summary_report.iloc[0]["First workbook columns"],
                3,
            )
            self.assertEqual(
                summary_report.iloc[0]["Second workbook columns"],
                3,
            )

    def test_report_removes_serial_number_columns(self):
        first = pd.DataFrame({
            "S. No.": [1, 2],
            "Emp Code": ["A1", "A2"],
            "Basic": [651.12, 788.19],
        })
        second = pd.DataFrame({
            "SR. No.": [1, 2],
            "BIO NO.": ["A1", "A2"],
            "BASIC": [651, 788],
        })
        result = compare_workbooks(
            first,
            second,
            mapping={
                "S. No.": "SR. No.",
                "Emp Code": "BIO NO.",
                "Basic": "BASIC",
            },
        )
        report_bytes = generate_excel_report(result)

        worksheet = load_workbook(BytesIO(report_bytes))["comparision"]
        headers = [cell.value for cell in worksheet[1]]
        self.assertNotIn("S. No._GH", headers)
        self.assertNotIn("SR. No._Client", headers)
        self.assertIn("Emp Code_GH", headers)
        self.assertIn("BIO NO._Client", headers)
        for excel_row in (2, 3):
            for header in ("Basic_GH", "BASIC_Client"):
                column = headers.index(header) + 1
                self.assertIsNone(
                    worksheet.cell(row=excel_row, column=column).fill.fill_type
                )

    def test_unmatched_rows_use_source_colors_without_source_tabs(self):
        first = pd.DataFrame({
            "Emp Code": ["A1", "A2"],
            "Employee Name": ["Alex", "Blair"],
            "Department": ["Assembly", "Finishing"],
            "Salary": [1200, 1500],
        })
        second = pd.DataFrame({
            "BIO NO.": ["A2", "A3"],
            "Name": ["Blair", "Casey"],
            "DEPT": ["Stores", "Paint"],
            "Salary": [1600, 1800],
        })
        result = compare_workbooks(first, second)
        report_bytes = generate_excel_report(result)

        workbook = load_workbook(BytesIO(report_bytes))
        worksheet = workbook["comparision"]
        self.assertEqual(
            workbook.sheetnames,
            [
                "Summary",
                "Column Comparison",
                "Row Comparison",
                "Unmatched Rows",
                "comparision",
            ],
        )
        for sheet_name in ("Summary", "comparision"):
            header_cell = workbook[sheet_name]["A1"]
            self.assertTrue(header_cell.font.bold)
            self.assertEqual(header_cell.alignment.horizontal, "center")
        self.assertNotIn(
            "Unmatched",
            [cell.value for cell in worksheet[1]],
        )
        self.assertEqual(worksheet["A2"].fill.fgColor.rgb[-6:], "C00060")
        self.assertEqual(worksheet["C2"].fill.fgColor.rgb[-6:], "F4CCCC")
        self.assertEqual(worksheet["E2"].fill.fgColor.rgb[-6:], "F4CCCC")
        self.assertEqual(worksheet["G2"].fill.fgColor.rgb[-6:], "FCE4D6")
        self.assertEqual(worksheet["B4"].fill.fgColor.rgb[-6:], "C00060")
        self.assertEqual(worksheet["D4"].fill.fgColor.rgb[-6:], "D9D2E9")
        self.assertEqual(worksheet["F4"].fill.fgColor.rgb[-6:], "D9D2E9")
        self.assertEqual(worksheet["H4"].fill.fgColor.rgb[-6:], "DDEBF7")
        self.assertEqual(worksheet["E3"].fill.fgColor.rgb[-6:], "FFD700")
        self.assertEqual(worksheet["F3"].fill.fgColor.rgb[-6:], "FFD700")
        self.assertEqual(worksheet["G3"].fill.fgColor.rgb[-6:], "FFD700")
        self.assertEqual(worksheet["H3"].fill.fgColor.rgb[-6:], "FFD700")

    def test_blank_mapped_value_does_not_get_difference_highlighting(self):
        first = pd.DataFrame({
            "Emp Code": ["A1"],
            "Department": ["House Keeping"],
        })
        second = pd.DataFrame({
            "BIO NO.": ["A1"],
            "DEPT": [" "],
        })
        report_bytes = generate_excel_report(
            compare_workbooks(first, second)
        )

        worksheet = load_workbook(BytesIO(report_bytes))["comparision"]
        self.assertIsNone(worksheet["C2"].fill.fill_type)
        self.assertIsNone(worksheet["D2"].fill.fill_type)

    def test_employee_name_matches_name_not_colliding_initialism(self):
        first = pd.DataFrame(columns=["Employee Name"])
        second = pd.DataFrame(columns=["ESIC NO", "Name"])

        self.assertEqual(
            build_column_mapping(first, second),
            {"Employee Name": "Name"},
        )

    def test_ambiguous_alias_is_not_guessed(self):
        first = pd.DataFrame(columns=["Basic"])
        second = pd.DataFrame(columns=["BS", "Basic Salary"])

        self.assertEqual(build_column_mapping(first, second), {"Basic": None})

    def test_repeated_grouped_headers_map_to_each_matching_column(self):
        first = pd.DataFrame({"Basic": [100]})
        second = pd.DataFrame({
            "BASIC": [100],
            "Basic": [90],
        })

        mapping = build_column_mapping(first, second)
        result = compare_workbooks(first, second, mapping=mapping, threshold=0.5)

        self.assertEqual(
            mapping["Basic"],
            ["BASIC", "Basic"],
        )
        self.assertEqual(
            result["columns"]["Second workbook column"].tolist(),
            ["BASIC", "Basic"],
        )
        self.assertEqual(
            result["rows"]["Difference: Basic | BASIC"].tolist(),
            ["Matched"],
        )
        self.assertEqual(
            result["rows"]["Difference: Basic | Basic"].tolist(),
            [-10.0],
        )

    def test_unique_names_allow_department_values_to_be_compared(self):
        first = pd.DataFrame({
            "Employee Name": ["Alex", "Blair"],
            "Department": ["Assembly", "Finishing"],
        })
        second = pd.DataFrame({
            "Name": ["Alex", "Blair"],
            "DEPT": ["Assembly", "Stores"],
        })

        result = compare_workbooks(first, second, threshold=1.0)

        self.assertEqual(int(result["summary"].iloc[0]["Matched rows"]), 2)
        self.assertEqual(
            result["rows"]["Difference: Department | DEPT"].tolist(),
            ["Matched", "No match found"],
        )

    def test_duplicate_names_are_not_used_as_row_keys(self):
        first = pd.DataFrame({
            "Employee Name": ["Alex", "Alex"],
            "Department": ["Assembly", "Finishing"],
        })
        second = pd.DataFrame({
            "Name": ["Alex"],
            "DEPT": ["Stores"],
        })

        result = compare_workbooks(first, second, threshold=1.0)

        self.assertEqual(int(result["summary"].iloc[0]["Matched rows"]), 0)

    def test_fields_with_special_names_remain_in_comparison_results(self):
        first = pd.DataFrame({
            "Employee Name": ["Alex"],
            "DOJ": ["2023-02-14"],
            "ESIC NO": ["3314851913"],
            "UAN NO": ["101601952623"],
        })
        second = pd.DataFrame({
            "Name": ["Alex"],
            "DOJ": ["2023-02-14"],
            "ESIC NO": ["3314851913"],
            "UAN NO": ["101601952623"],
        })

        result = compare_workbooks(first, second)

        self.assertEqual(
            list(filter_comparison_columns(first).columns),
            ["Employee Name", "DOJ", "ESIC NO", "UAN NO"],
        )
        self.assertEqual(
            list(filter_comparison_columns(second).columns),
            ["Name", "DOJ", "ESIC NO", "UAN NO"],
        )
        self.assertIn(
            "DOJ",
            result["columns"]["First workbook column"].tolist(),
        )
        self.assertIn(
            "ESIC NO",
            result["columns"]["First workbook column"].tolist(),
        )
        self.assertIn(
            "UAN NO",
            result["columns"]["First workbook column"].tolist(),
        )


class ExcelReaderTests(unittest.TestCase):
    def test_qualifies_pf_and_esic_headers_by_their_group(self):
        workbook_bytes = BytesIO()
        with pd.ExcelWriter(workbook_bytes, engine="openpyxl") as writer:
            pd.DataFrame([
                ["Report", None, None, None, None],
                ["Employer Contribution", None, "Employee deduction", None, None],
                ["PF 13%", "ESIC 3.25%", "PF 12%", "ESIC 0.75%", "Net Salary"],
                [100, 25, 50, 5, 1200],
            ]).to_excel(writer, sheet_name="Payroll", header=False, index=False)
            worksheet = writer.book["Payroll"]
            worksheet.merge_cells("A2:B2")
            worksheet.merge_cells("C2:D2")
        workbook_bytes.seek(0)

        with pd.ExcelFile(
            workbook_bytes,
            engine_kwargs={"read_only": False},
        ) as workbook:
            frame = read_sheet_with_detected_header(workbook, "Payroll")

        self.assertEqual(
            list(frame.columns),
            [
                "Employer Contribution | PF 13%",
                "Employer Contribution | ESIC 3.25%",
                "Employee deduction | PF 12%",
                "Employee deduction | ESIC 0.75%",
                "Net Salary",
            ],
        )

    def test_detects_text_headers_above_data_rows(self):
        workbook_bytes = BytesIO()
        with pd.ExcelWriter(workbook_bytes, engine="openpyxl") as writer:
            pd.DataFrame([
                ["Wage report", None, None, None],
                ["Master wage", None, "Earning wage", None],
                ["SR. No.", "BIO NO.", "Name", "DEPT"],
                [1, 1001, "Alex", "Assembly"],
            ]).to_excel(writer, sheet_name="Wages", header=False, index=False)
        workbook_bytes.seek(0)

        with pd.ExcelFile(workbook_bytes) as workbook:
            frame = read_sheet_with_detected_header(workbook, "Wages")

        self.assertEqual(list(frame.columns), ["SR. No.", "BIO NO.", "Name", "DEPT"])
        self.assertEqual(frame.iloc[0].tolist(), [1, 1001, "Alex", "Assembly"])
        self.assertEqual(frame.attrs["detected_header_row"], 3)

    def test_qualifies_repeated_headers_with_their_group_headers(self):
        workbook_bytes = BytesIO()
        with pd.ExcelWriter(workbook_bytes, engine="openpyxl") as writer:
            pd.DataFrame([
                ["Report", None, None, None, None, None, None],
                [None, "Master Wages", None, None, "Earning Wages", None, None],
                ["Name", "Basic", "HRA", "Conv Allow.", "Basic", "HRA", "Conv Allow"],
                ["Alex", 100, 20, 5, 90, 18, 4],
            ]).to_excel(writer, sheet_name="Wages", header=False, index=False)
            worksheet = writer.book["Wages"]
            worksheet.merge_cells("B2:D2")
            worksheet.merge_cells("E2:G2")
        workbook_bytes.seek(0)

        with pd.ExcelFile(
            workbook_bytes,
            engine_kwargs={"read_only": False},
        ) as workbook:
            frame = read_sheet_with_detected_header(workbook, "Wages")
            columns = read_sheet_columns(workbook, "Wages")

        self.assertEqual(
            list(frame.columns),
            [
                "Name",
                "Master Wages | Basic",
                "Master Wages | HRA",
                "Master Wages | Conv Allow.",
                "Earning Wages | Basic",
                "Earning Wages | HRA",
                "Earning Wages | Conv Allow",
            ],
        )
        self.assertFalse(frame.columns.duplicated().any())
        self.assertEqual(frame.iloc[0].tolist(), ["Alex", 100, 20, 5, 90, 18, 4])
        self.assertEqual(columns, list(frame.columns))

    def test_preserves_special_column_names_when_reading_sheets(self):
        workbook_bytes = BytesIO()
        with pd.ExcelWriter(workbook_bytes, engine="openpyxl") as writer:
            pd.DataFrame([{
                "Name": "Alex",
                "DOJ": "2023-02-14",
                "ESIC NO": "3314851913",
                "UAN NO": "101601952623",
            }]).to_excel(writer, sheet_name="Wages", index=False)
        workbook_bytes.seek(0)

        with pd.ExcelFile(workbook_bytes) as workbook:
            frame = read_sheet_with_detected_header(workbook, "Wages")
            columns = read_sheet_columns(workbook, "Wages")

        self.assertEqual(
            list(frame.columns),
            ["Name", "DOJ", "ESIC NO", "UAN NO"],
        )
        self.assertEqual(columns, ["Name", "DOJ", "ESIC NO", "UAN NO"])


class BedrockMapperTests(unittest.TestCase):
    @patch("bedrock_mapper.boto3.client")
    def test_converse_request_omits_deprecated_temperature(self, create_client):
        client = create_client.return_value
        client.converse.return_value = {
            "output": {
                "message": {
                    "content": [{"text": '{"Department":"DEPT"}'}]
                }
            }
        }

        result = suggest_column_mapping(
            ["Department"],
            ["DEPT"],
            "global.anthropic.claude-sonnet-5-5",
            "us-east-1",
        )

        self.assertEqual(result, {"Department": "DEPT"})
        self.assertEqual(
            client.converse.call_args.kwargs["inferenceConfig"],
            {"maxTokens": 3000},
        )

    

        result = suggest_column_mapping(
            ["Name"],
            "global.anthropic.claude-sonnet-5-5",
            "us-east-1",
        )

        self.assertEqual(result, {})

    @patch("bedrock_mapper.boto3.client")
    def test_truncated_response_has_clear_error(self, create_client):
        create_client.return_value.converse.return_value = {
            "stopReason": "max_tokens",
            "output": {"message": {"content": []}},
        }

        with self.assertRaisesRegex(ValueError, "response was truncated"):
            suggest_column_mapping(["Department"], ["DEPT"])


if __name__ == "__main__":
    unittest.main()
