from dataclasses import dataclass
from datetime import datetime
from typing import Optional


@dataclass
class Attendance:
    employee_id: str
    punch_in: Optional[datetime] = None
    punch_out: Optional[datetime] = None
