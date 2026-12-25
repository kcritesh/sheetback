"""Check a spreadsheet against a Pydantic model and hand it back marked up."""

from .core import Problem, Report, SheetError, check

__all__ = ["Problem", "Report", "SheetError", "check"]
__version__ = "0.1.0"
