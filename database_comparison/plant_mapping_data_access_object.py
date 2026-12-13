from db_connection import DBConnection


class PlantMappingDataAccessObject:
    def get_plant_codes(self) -> list[str]:
        query = """
            SELECT DISTINCT BTRIM(plant_code)
            FROM plant_plant
            WHERE active = TRUE
              AND plant_code IS NOT NULL
            ORDER BY BTRIM(plant_code)
        """

        with DBConnection.get_lumax_connection() as connection:
            with connection.cursor() as cursor:
                cursor.execute(query)
                return [str(row[0]).strip() for row in cursor.fetchall()]

    def get_mappings_for_plant(
        self,
        plant_code: str
    ) -> list[dict[str, int | None]]:
        query = """
            SELECT id, mons_code
            FROM plant_plant
            WHERE active = TRUE
              AND BTRIM(plant_code) = %s
            ORDER BY id
        """

        with DBConnection.get_lumax_connection() as connection:
            with connection.cursor() as cursor:
                cursor.execute(query, (plant_code,))
                return [
                    {
                        "lumax_plant_id": row[0],
                        "mantra_company_code": row[1]
                    }
                    for row in cursor.fetchall()
                ]
