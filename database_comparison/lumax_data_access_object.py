
from datetime import date
from db_connection import DBConnection


class LumaxDataAccessObject:

    def get_attendance(
        self,
        from_date: date,
        to_date: date,
        plant_id: int
    ):
        """
        Returns:
        [employee_code, check_in, check_out]
        """

        query = """
            SELECT
                he.employee_code,
                ha.check_in + INTERVAL '5 hours 30 minutes' AS check_in,
                ha.check_out + INTERVAL '5 hours 30 minutes' AS check_out
            FROM hr_attendance ha
            LEFT JOIN hr_employee he
                ON ha.employee_id = he.id
            WHERE ha.check_in >= (
                %s::date - INTERVAL '5 hours 30 minutes'
            )
              AND ha.check_in < (
                %s::date + INTERVAL '1 day'
                - INTERVAL '5 hours 30 minutes'
            )
              AND he.plant_id = %s
            ORDER BY
                he.employee_code ASC,
                ha.check_in ASC
        """

        records = []

        try:
            with DBConnection.get_lumax_connection() as connection:

                with connection.cursor() as cursor:

                    cursor.execute(
                        query,
                        (from_date, to_date, plant_id)
                    )

                    rows = cursor.fetchall()

                    print(f"Lumax Records: {len(rows)}")

                    for row in rows[:10]:
                        print(
                            "LUMAX EMPLOYEE ID:",
                            repr(row[0]),
                            "TYPE:",
                            type(row[0]).__name__
                        )

                    for row in rows:

                        employee_code = (
                            str(row[0]).strip()
                            if row[0] is not None
                            else ""
                        )

                        check_in = (
                            row[1].isoformat(sep=" ")
                            if row[1] is not None
                            else ""
                        )

                        check_out = (
                            row[2].isoformat(sep=" ")
                            if row[2] is not None
                            else ""
                        )

                        records.append([
                            employee_code,
                            check_in,
                            check_out
                        ])

        except Exception as exc:
            print(f"Lumax Fetch Error: {exc}")
            raise

        return records
