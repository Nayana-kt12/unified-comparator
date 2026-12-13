from collections import defaultdict
from datetime import date

from excel_report import (
    EmployeePunches,
    extract_date,
    get_record_value,
    get_time,
    join_punches,
    safe,
    split_def_punches,
)


def build_mismatch_table(
    from_date: date,
    to_date: date,
    mantra_records: list,
    lumax_records: list
) -> list[dict]:
    punches_by_employee_date = defaultdict(EmployeePunches)

    for record in mantra_records:
        if record is None:
            continue

        employee_id = safe(get_record_value(record, 0, "employee_id"))
        punch_timestamp = get_record_value(record, 1, "punch_datetime")
        mode = safe(get_record_value(record, 2, "mode")).upper()
        punch_date = extract_date(punch_timestamp)
        punch_time = get_time(punch_timestamp)

        if (
            not employee_id
            or punch_date is None
            or not from_date <= punch_date <= to_date
            or not punch_time
        ):
            continue

        punches = punches_by_employee_date[(punch_date, employee_id)]
        if mode == "IN":
            punches.mantra_in.append(punch_time)
        elif mode == "OUT":
            punches.mantra_out.append(punch_time)
        elif mode == "DEF":
            punches.def_records.append(punch_time)

    for record in lumax_records:
        if record is None:
            continue

        employee_id = safe(get_record_value(record, 0, "employee_code"))
        check_in = get_record_value(record, 1, "check_in")
        check_out = get_record_value(record, 2, "check_out")
        punch_date = extract_date(check_in)

        if (
            not employee_id
            or punch_date is None
            or not from_date <= punch_date <= to_date
        ):
            continue

        punches = punches_by_employee_date[(punch_date, employee_id)]
        lumax_in = get_time(check_in)
        lumax_out = get_time(check_out)
        if lumax_in:
            punches.lumax_in.append(lumax_in)
        if lumax_out:
            punches.lumax_out.append(lumax_out)

    mismatches = []
    for (punch_date, employee_id), punches in sorted(
        punches_by_employee_date.items()
    ):
        if punches.def_records:
            def_in, def_out = split_def_punches(punches.def_records)
            punches.mantra_in.extend(def_in)
            punches.mantra_out.extend(def_out)

        lumax_in = join_punches(punches.lumax_in)
        lumax_out = join_punches(punches.lumax_out)
        mantra_in = join_punches(punches.mantra_in)
        mantra_out = join_punches(punches.mantra_out)
        mismatch_fields = []
        mismatch_types = []

        for field, lumax_value, mantra_value in (
            ("IN", lumax_in, mantra_in),
            ("OUT", lumax_out, mantra_out)
        ):
            if lumax_value == mantra_value:
                continue

            mismatch_fields.append(field)
            if not lumax_value:
                mismatch_types.append(f"{field.lower()}_missing_from_lumax")
            elif not mantra_value:
                mismatch_types.append(f"{field.lower()}_missing_from_mantra")
            else:
                mismatch_types.append(f"{field.lower()}_punch_time_difference")

        if mismatch_fields:
            mismatches.append({
                "employee_id": employee_id,
                "attendance_date": punch_date.isoformat(),
                "mismatch_fields": mismatch_fields,
                "mismatch_types": mismatch_types,
                "lumax_in": lumax_in,
                "lumax_out": lumax_out,
                "mantra_in": mantra_in,
                "mantra_out": mantra_out,
                "has_def_records": bool(punches.def_records)
            })

    return mismatches
