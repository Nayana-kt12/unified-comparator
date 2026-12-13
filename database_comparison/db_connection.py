import os
import pyodbc
import psycopg2


class DBConnection:
    """Creates connections to Mantra SQL Server and Lumax PostgreSQL.

    Configure credentials through environment variables. Do not hard-code passwords.
    """

    @staticmethod
    def get_mantra_connection():
        server = os.getenv("MANTRA_DB_HOST", "192.168.0.110")
        port = os.getenv("MANTRA_DB_PORT", "49695")
        database = os.getenv("MANTRA_DB_NAME", "Pravesh")
        username = os.getenv("MANTRA_DB_USER", "")
        password = os.getenv("MANTRA_DB_PASSWORD", "")
        driver = os.getenv("MANTRA_ODBC_DRIVER", "ODBC Driver 18 for SQL Server")

        connection_string = (
            f"DRIVER={{{driver}}};"
            f"SERVER={server},{port};"
            f"DATABASE={database};"
            f"UID={username};PWD={password};"
            "Encrypt=yes;TrustServerCertificate=yes;"
        )
        return pyodbc.connect(connection_string, timeout=20)

    @staticmethod
    def get_lumax_connection():
        return psycopg2.connect(
            host=os.getenv("LUMAX_DB_HOST", "13.127.252.32"),
            port=int(os.getenv("LUMAX_DB_PORT", "5432")),
            dbname=os.getenv("LUMAX_DB_NAME", "lumax"),
            user=os.getenv("LUMAX_DB_USER", ""),
            password=os.getenv("LUMAX_DB_PASSWORD", ""),
            connect_timeout=20,
        )

    @staticmethod
    def test_connections():
        for label, factory in (
            ("Mantra", DBConnection.get_mantra_connection),
            ("Lumax", DBConnection.get_lumax_connection),
        ):
            try:
                with factory() as connection:
                    print(f"{label} DB Connected Successfully!")
            except Exception as exc:
                print(f"{label} DB Connection Failed: {exc}")


if __name__ == "__main__":
    DBConnection.test_connections()
