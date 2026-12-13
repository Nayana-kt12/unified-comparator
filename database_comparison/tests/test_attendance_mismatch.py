import unittest
from datetime import date

from attendance_mismatch import build_mismatch_table
from excel_report import display_mantra, split_def_punches


class AttendanceMismatchTests(unittest.TestCase):
    def test_builds_mismatch_rows_and_applies_def_punch_logic(self):
        from_date = date(2026, 12, 3)
        to_date = date(2026, 12, 3)
        mantra_records = [
            ["EMP-1", "2026-12-03 08:05:00", "IN"],
            ["EMP-1", "2026-12-03 17:00:00", "OUT"],
            ["EMP-2", "2026-12-03 08:00:00", "IN"],
            ["EMP-2", "2026-12-03 17:00:00", "OUT"],
            ["EMP-2", "2026-12-03 08:10:00", "DEF"],
            ["EMP-2", "2026-12-03 17:10:00", "DEF"],
            ["OUTSIDE-RANGE", "2026-12-02 08:00:00", "IN"]
        ]
        lumax_records = [
            ["EMP-1", "2026-12-03 08:00:00", "2026-12-03 17:00:00"],
            ["EMP-2", "2026-12-03 08:10:00", "2026-12-03 17:10:00"],
            ["EMP-3", "2026-12-03 09:00:00", "2026-12-03 18:00:00"]
        ]

        mismatches = build_mismatch_table(
            from_date,
            to_date,
            mantra_records,
            lumax_records
        )

        self.assertEqual(len(mismatches), 3)
        self.assertEqual(mismatches[0], {
            "employee_id": "EMP-1",
            "attendance_date": "2026-12-03",
            "mismatch_fields": ["IN"],
            "mismatch_types": ["in_punch_time_difference"],
            "lumax_in": "08:00:00",
            "lumax_out": "17:00:00",
            "mantra_in": "08:05:00",
            "mantra_out": "17:00:00",
            "has_def_records": False
        })
        self.assertEqual(mismatches[1]["employee_id"], "EMP-2")
        self.assertEqual(
            mismatches[1]["mantra_in"],
            "08:00:00, 08:10:00"
        )
        self.assertEqual(
            mismatches[1]["mantra_out"],
            "17:00:00, 17:10:00"
        )
        self.assertEqual(mismatches[2]["employee_id"], "EMP-3")
        self.assertEqual(
            mismatches[2]["mismatch_types"],
            ["in_missing_from_mantra", "out_missing_from_mantra"]
        )

    def test_matching_punches_are_not_reported(self):
        mismatches = build_mismatch_table(
            date(2026, 12, 3),
            date(2026, 12, 3),
            [["EMP-1", "2026-12-03 08:00:00", "IN"]],
            [["EMP-1", "2026-12-03 08:00:00", ""]]
        )

        self.assertEqual(mismatches, [])

    def test_def_punches_are_included_with_normal_punches(self):
        mismatches = build_mismatch_table(
            date(2026, 12, 4),
            date(2026, 12, 4),
            [
                ["SE0026", "2026-12-04 09:16:06", "IN"],
                ["SE0026", "2026-12-04 09:38:59", "OUT"],
                ["SE0026", "2026-12-04 09:42:59", "DEF"]
            ],
            []
        )

        self.assertEqual(len(mismatches), 1)
        self.assertEqual(mismatches[0]["mantra_in"], "09:16:06, 09:42:59")
        self.assertEqual(mismatches[0]["mantra_out"], "09:38:59")

    def test_excel_report_marks_only_def_punches(self):
        def_in, def_out = split_def_punches(["09:42:59"])

        self.assertEqual(
            display_mantra("09:16:06, 09:42:59", def_in),
            "09:16:06, DEF - 09:42:59"
        )
        self.assertEqual(display_mantra("09:38:59", def_out), "09:38:59")


if __name__ == "__main__":
    unittest.main()
