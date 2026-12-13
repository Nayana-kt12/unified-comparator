
from datetime import date, datetime
from pathlib import Path
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ---------------------------------------------------------
# CONFIGURATION
# ---------------------------------------------------------

DATE_FORMAT = "%d/%m/%Y"
COLUMNS_PER_DATE = 7

OUTPUT_FOLDER = Path("reports")

MATCH_FILL = PatternFill(
    fill_type="solid",
    fgColor="90EE90"
)

# Java Apache POI IndexedColors.ROSE
MISMATCH_FILL = PatternFill(
    fill_type="solid",
    fgColor="FF00FF"
)


# ---------------------------------------------------------
# DATA CLASS
# ---------------------------------------------------------

class EmployeePunches:

    def __init__(self):
        self.lumax_in = []
        self.lumax_out = []

        self.mantra_in = []
        self.mantra_out = []

        self.def_records = []


# ---------------------------------------------------------
# JAVA-COMPATIBLE VALUE CONVERSION
# ---------------------------------------------------------

def value_to_string(value):
    """
    Convert database values to strings.

    Java DAO records are strings. Python database drivers
    may return datetime objects, so convert them consistently.
    """

    if value is None:
        return ""

    if isinstance(value, datetime):
        return value.isoformat(sep=" ")

    if isinstance(value, date):
        return value.isoformat()

    return str(value).strip()


def safe(value):
    if value is None:
        return ""

    return value_to_string(value).strip()


# ---------------------------------------------------------
# DATE EXTRACTION - MATCHES JAVA LOGIC
# ---------------------------------------------------------

def extract_date(value):

    if value is None:
        return None

    cleaned = value_to_string(value).strip()

    if not cleaned:
        return None

    try:

        if "T" in cleaned:
            date_part = cleaned.split("T", 1)[0]

        elif " " in cleaned:
            date_part = cleaned.split(" ", 1)[0]

        else:
            date_part = cleaned[:10]

        return date.fromisoformat(date_part)

    except (ValueError, TypeError):
        return None


# ---------------------------------------------------------
# TIME EXTRACTION - MATCHES JAVA LOGIC
# ---------------------------------------------------------

def get_time(value):

    if value is None:
        return ""

    cleaned = value_to_string(value).strip()

    if not cleaned:
        return ""

    if "T" in cleaned:
        cleaned = cleaned.rsplit("T", 1)[-1]

    elif " " in cleaned:
        cleaned = cleaned.rsplit(" ", 1)[-1]

    if cleaned.endswith("Z"):
        cleaned = cleaned[:-1]

    if "." in cleaned:
        cleaned = cleaned.split(".", 1)[0]

    return cleaned


# ---------------------------------------------------------
# RECORD ACCESS
# ---------------------------------------------------------

def get_record_value(record, index, key=None):
    """
    Supports both database records returned as lists/tuples
    and dictionaries.
    """

    if record is None:
        return None

    if isinstance(record, dict):

        if key is not None:
            return record.get(key)

        return None

    try:
        return record[index]
    except (IndexError, TypeError):
        return None


# ---------------------------------------------------------
# PUNCH HELPERS
# ---------------------------------------------------------

def join_punches(values):

    return ", ".join(
        str(value).strip()
        for value in values
        if value is not None and str(value).strip()
    )


def display_mantra(raw_time, def_records):

    if not raw_time:
        return ""

    values = raw_time.split(", ")
    def_counts = defaultdict(int)
    for def_time in def_records:
        def_counts[str(def_time).strip()] += 1

    for index in range(len(values) - 1, -1, -1):
        punch_time = values[index].strip()
        if def_counts[punch_time]:
            values[index] = "DEF - " + punch_time
            def_counts[punch_time] -= 1

    return ", ".join(values)


def split_def_punches(def_records):
    def_in = []
    def_out = []
    for index, punch_time in enumerate(def_records):
        if index % 2 == 0:
            def_in.append(punch_time)
        else:
            def_out.append(punch_time)
    return def_in, def_out


def apply_comparison_color(
    lumax_cell,
    mantra_cell,
    lumax_time,
    mantra_time
):

    if not lumax_time and not mantra_time:
        return

    if (
        lumax_time
        and mantra_time
        and lumax_time == mantra_time
    ):

        lumax_cell.fill = MATCH_FILL
        mantra_cell.fill = MATCH_FILL

    else:

        lumax_cell.fill = MISMATCH_FILL
        mantra_cell.fill = MISMATCH_FILL


# ---------------------------------------------------------
# MAIN EXCEL REPORT GENERATOR
# ---------------------------------------------------------

def generate_excel(
    from_date,
    to_date,
    plant_code,
    mantra_records,
    lumax_records,
    output_folder=OUTPUT_FOLDER
):
    """
    Generate attendance comparison report.

    Mantra record structure:
        [employee_id, punch_datetime, mode]

    Lumax record structure:
        [employee_code, check_in, check_out]

    Returns:
        Generated Excel file path.
    """

    # Convert date inputs if they are strings.

    if isinstance(from_date, str):
        from_date = date.fromisoformat(from_date)

    if isinstance(to_date, str):
        to_date = date.fromisoformat(to_date)

    if to_date < from_date:
        raise ValueError(
            "To Date cannot be earlier than From Date."
        )

    # -----------------------------------------------------
    # CREATE DATE-WISE DATA STRUCTURE
    # -----------------------------------------------------

    daily_data = {}

    current_date = from_date

    while current_date <= to_date:

        daily_data[current_date] = {}

        current_date = date.fromordinal(
            current_date.toordinal() + 1
        )

    # -----------------------------------------------------
    # PROCESS MANTRA RECORDS
    # -----------------------------------------------------

    for record in mantra_records:

        if record is None:
            continue

        emp_id = safe(
            get_record_value(record, 0, "employee_id")
        )

        timestamp = get_record_value(
            record, 1, "punch_datetime"
        )

        mode = safe(
            get_record_value(record, 2, "mode")
        )

        punch_date = extract_date(timestamp)
        punch_time = get_time(timestamp)

        if (
            not emp_id
            or punch_date is None
            or not punch_time
            or punch_date not in daily_data
        ):
            continue

        if emp_id not in daily_data[punch_date]:

            daily_data[punch_date][emp_id] = EmployeePunches()

        punches = daily_data[punch_date][emp_id]

        if mode.upper() == "IN":

            punches.mantra_in.append(punch_time)

        elif mode.upper() == "OUT":

            punches.mantra_out.append(punch_time)

        elif mode.upper() == "DEF":

            punches.def_records.append(punch_time)

    # -----------------------------------------------------
    # PROCESS LUMAX RECORDS
    # -----------------------------------------------------

    for record in lumax_records:

        if record is None:
            continue

        emp_id = safe(
            get_record_value(record, 0, "employee_code")
        )

        check_in = get_record_value(
            record, 1, "check_in"
        )

        check_out = get_record_value(
            record, 2, "check_out"
        )

        punch_date = extract_date(check_in)

        if (
            not emp_id
            or punch_date is None
            or punch_date not in daily_data
        ):
            continue

        if emp_id not in daily_data[punch_date]:

            daily_data[punch_date][emp_id] = EmployeePunches()

        punches = daily_data[punch_date][emp_id]

        lumax_in = get_time(check_in)
        lumax_out = get_time(check_out)

        if lumax_in:
            punches.lumax_in.append(lumax_in)

        if lumax_out:
            punches.lumax_out.append(lumax_out)

    # -----------------------------------------------------
    # APPLY DEF LOGIC
    # -----------------------------------------------------

    for employees in daily_data.values():

        for punches in employees.values():

            if punches.def_records:
                def_in, def_out = split_def_punches(
                    punches.def_records
                )
                punches.mantra_in.extend(def_in)
                punches.mantra_out.extend(def_out)

    # -----------------------------------------------------
    # GET COMMON EMPLOYEE LIST
    # -----------------------------------------------------

    all_employees = set()

    for employees in daily_data.values():

        all_employees.update(employees.keys())

    # Java TreeSet uses sorted employee IDs.

    all_employees = sorted(all_employees)

    # -----------------------------------------------------
    # CREATE OUTPUT FOLDER
    # -----------------------------------------------------

    output_folder = Path(output_folder)

    output_folder.mkdir(
        parents=True,
        exist_ok=True
    )

    # -----------------------------------------------------
    # CREATE WORKBOOK
    # -----------------------------------------------------

    workbook = Workbook()

    sheet = workbook.active

    sheet.title = "Attendance Report"

    # -----------------------------------------------------
    # STYLES
    # -----------------------------------------------------

    title_font = Font(
        bold=True,
        size=14
    )

    header_font = Font(
        bold=True
    )

    header_alignment = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=True
    )

    # -----------------------------------------------------
    # TITLE
    # -----------------------------------------------------

    title = (
        "ATTENDANCE REPORT - "
        + from_date.strftime(DATE_FORMAT)
        + " TO "
        + to_date.strftime(DATE_FORMAT)
        + " | PLANT CODE: "
        + str(plant_code)
    )

    title_cell = sheet.cell(
        row=1,
        column=1,
        value=title
    )

    title_cell.font = title_font

    # -----------------------------------------------------
    # HEADERS
    # -----------------------------------------------------

    headers = [
        "Emp ID",
        "Date",
        "LUMAX Punch In",
        "LUMAX Punch Out",
        "Mantra Punch In",
        "Mantra Punch Out"
    ]

    # -----------------------------------------------------
    # WRITE DATE BLOCKS
    # -----------------------------------------------------

    date_index = 0

    for current_date, employees in daily_data.items():

        start_col = date_index * COLUMNS_PER_DATE + 1

        # Header row is row 3, matching Java.

        for index, header in enumerate(headers):

            cell = sheet.cell(
                row=3,
                column=start_col + index,
                value=header
            )

            cell.font = header_font
            cell.alignment = header_alignment

        # Same employee ordering for every date.

        row_num = 4

        for emp_id in all_employees:

            punches = employees.get(emp_id)

            # Employee ID and date.

            sheet.cell(
                row=row_num,
                column=start_col,
                value=emp_id
            )

            sheet.cell(
                row=row_num,
                column=start_col + 1,
                value=current_date.strftime(DATE_FORMAT)
            )

            # Get punch values.

            lumax_in = (
                join_punches(punches.lumax_in)
                if punches else ""
            )

            lumax_out = (
                join_punches(punches.lumax_out)
                if punches else ""
            )

            mantra_in_raw = (
                join_punches(punches.mantra_in)
                if punches else ""
            )

            mantra_out_raw = (
                join_punches(punches.mantra_out)
                if punches else ""
            )

            def_records = (
                punches.def_records
                if punches else []
            )
            def_in, def_out = split_def_punches(def_records)

            mantra_in_display = display_mantra(
                mantra_in_raw,
                def_in
            )

            mantra_out_display = display_mantra(
                mantra_out_raw,
                def_out
            )

            # Create punch cells.

            lumax_in_cell = sheet.cell(
                row=row_num,
                column=start_col + 2,
                value=lumax_in
            )

            lumax_out_cell = sheet.cell(
                row=row_num,
                column=start_col + 3,
                value=lumax_out
            )

            mantra_in_cell = sheet.cell(
                row=row_num,
                column=start_col + 4,
                value=mantra_in_display
            )

            mantra_out_cell = sheet.cell(
                row=row_num,
                column=start_col + 5,
                value=mantra_out_display
            )

            # Compare complete punch lists.

            apply_comparison_color(
                lumax_in_cell,
                mantra_in_cell,
                lumax_in,
                mantra_in_raw
            )

            apply_comparison_color(
                lumax_out_cell,
                mantra_out_cell,
                lumax_out,
                mantra_out_raw
            )

            # One employee row + one blank separator row.

            row_num += 2

        date_index += 1

    # -----------------------------------------------------
    # COLUMN WIDTHS
    # -----------------------------------------------------

    total_columns = max(
        1,
        date_index * COLUMNS_PER_DATE
    )

    for column_index in range(1, total_columns + 1):

        # Blank separator column.

        if (column_index - 1) % COLUMNS_PER_DATE == 6:

            sheet.column_dimensions[
                get_column_letter(column_index)
            ].width = 3

        else:

            max_length = 0

            for row in sheet.iter_rows(
                min_col=column_index,
                max_col=column_index
            ):

                for cell in row:

                    if cell.value is not None:

                        max_length = max(
                            max_length,
                            len(str(cell.value))
                        )

            sheet.column_dimensions[
                get_column_letter(column_index)
            ].width = min(max_length + 3, 40)

    # -----------------------------------------------------
    # FREEZE PANES
    # -----------------------------------------------------

    sheet.freeze_panes = "A4"

    # -----------------------------------------------------
    # SAVE EXCEL FILE
    # -----------------------------------------------------

    run_time = datetime.now().strftime(
        "%Y%m%d_%H%M%S_%f"
    )[:-3]

    file_name = (
        f"Attendance_Report_{from_date}_to_{to_date}"
        f"_Plant_{plant_code}_{run_time}.xlsx"
    )

    output_file = output_folder / file_name

    workbook.save(output_file)

    workbook.close()

    # -----------------------------------------------------
    # REPORT SUMMARY
    # -----------------------------------------------------

    print("\nExcel Report Generated Successfully!")

    print(f"File Location: {output_file.resolve()}")

    print(f"Plant Code: {plant_code}")

    print(f"Date blocks generated: {date_index}")

    print(f"Employees included: {len(all_employees)}")

    return output_file


class ExcelReport:

    @staticmethod
    def generate_excel(
        from_date,
        to_date,
        plant_code,
        mantra_records,
        lumax_records,
        output_folder=OUTPUT_FOLDER
    ):
        return generate_excel(
            from_date,
            to_date,
            plant_code,
            mantra_records,
            lumax_records,
            output_folder
        )

