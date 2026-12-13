
from datetime import date, datetime, time, timedelta
from db_connection import DBConnection


class MantraDataAccessObject:

    def get_attendance(
        self,
        from_date: date,
        to_date: date,
        company_code: int
    ):
        """
        Returns:
        [employee_id, punch_timestamp, mode]
        """

        query = """
            SELECT
                EmpID,
                In_out_time,
                mode
            FROM TblBkpDmpTerminalData
            WHERE In_out_time >= ?
              AND In_out_time < ?
              AND CompLocation = ?
            ORDER BY EmpID, In_out_time ASC
        """

        records = []

        try:
            with DBConnection.get_mantra_connection() as connection:

                cursor = connection.cursor()

                start_datetime = datetime.combine(
                    from_date, time.min
                )

                end_datetime = datetime.combine(
                    to_date + timedelta(days=1), time.min
                )

                cursor.execute(
                    query,
                    start_datetime,
                    end_datetime,
                    company_code
                )

                rows = cursor.fetchall()

                print(f"Mantra Records: {len(rows)}")

                for row in rows[:10]:
                    print(
                        "MANTRA EMPLOYEE ID:",
                        repr(row[0]),
                        "TYPE:",
                        type(row[0]).__name__
                    )

                for row in rows:

                    employee_id = (
                        str(row[0]).strip()
                        if row[0] is not None
                        else ""
                    )

                    punch_timestamp = (
                        row[1].isoformat(sep=" ")
                        if row[1] is not None
                        and hasattr(row[1], "isoformat")
                        else str(row[1] or "")
                    )

                    mode = row[2]

                    records.append([
                        employee_id,
                        punch_timestamp,
                        mode
                    ])

                cursor.close()

        except Exception as exc:
            print(f"Mantra Fetch Error: {exc}")
            raise

        return records
