"""Lossless MySQL CSV to Excel (.xlsx) streaming conversion package."""

from .detector import DetectionResult, detect_csv_profile, repair_mojibake_text
from .parser import iter_csv_rows
from .xlsx_writer import ConversionOptions, ConversionStats, convert_csv_to_xlsx

__all__ = [
    "ConversionOptions",
    "ConversionStats",
    "DetectionResult",
    "convert_csv_to_xlsx",
    "detect_csv_profile",
    "iter_csv_rows",
    "repair_mojibake_text",
]
