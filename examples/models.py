from datetime import date
from typing import Literal

from pydantic import BaseModel, Field


class Member(BaseModel):
    name: str = Field(title="Full name")
    phone: str = Field(pattern=r"^\d{10}$")
    plan: Literal["Monthly", "Quarterly", "Yearly"]
    fee: int = Field(gt=0)
    joined: date = Field(title="Join date")
    email: str | None = None
