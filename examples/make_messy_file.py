"""Writes members.xlsx: invented data with the mistakes real customers make."""

from datetime import date
from pathlib import Path

from openpyxl import Workbook

book = Workbook()
sheet = book.active
sheet.title = "Members"
for row in [
    ["Everest Gym member list"],
    [],
    ["Full Name", "Phone", "Plan", "Fee", "Join  date", "Locker"],
    ["Asha Rai", 9800000001, "Monthly", 2500, date(2026, 1, 5), 12],
    ["Bikash Lama ", 9800000002, "yearly", "24,000", date(2026, 2, 1), None],
    ["Chandra Thapa", "98000003", "Monthly", 2500, date(2026, 2, 14), 4],
    ["Dipa Gurung", 9800000004, "Quaterly", 7000, date(2026, 3, 1), None],
    [None, 9800000005, "Monthly", 2500, date(2026, 3, 3), None],
    ["Eklavya Shah", 9800000006, "Monthly", "paid", date(2026, 3, 9), 9],
    ["Firoj Khan", 9800000001, "Monthly", 2500, "03/04/2026", None],
    ["Gita Magar", 9800000008, "Yearly", 24000, "25/04/2026", None],
]:
    sheet.append(row)
for column, width in zip("ABCDEF", (24, 16, 14, 12, 16, 10), strict=True):
    sheet.column_dimensions[column].width = width
book.save(Path(__file__).with_name("members.xlsx"))
