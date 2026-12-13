from datetime import date
from mantra_data_access_object import MantraDataAccessObject
from lumax_data_access_object import LumaxDataAccessObject


class ComparisonService:
    def __init__(self):
        self.mantra_dao = MantraDataAccessObject()
        self.lumax_dao = LumaxDataAccessObject()

    def get_mantra_records(self, from_date: date, to_date: date, company_code: int):
        return self.mantra_dao.get_attendance(from_date, to_date, company_code)

    def get_lumax_records(self, from_date: date, to_date: date, plant_id: int):
        return self.lumax_dao.get_attendance(from_date, to_date, plant_id)
