"""colibri-converter — локальная конвертация DOCX <-> PDF и экспорт в Excel (.xlsx)."""

__version__ = "0.4.1"

from .engine import (
    ConversionError,
    ConversionResult,
    convert,
    docx_to_pdf,
    docx_to_xlsx,
    pdf_to_docx,
    pdf_to_xlsx,
)
from .validate import FidelityReport, audit, roundtrip_audit

__all__ = [
    "convert",
    "docx_to_pdf",
    "docx_to_xlsx",
    "pdf_to_docx",
    "pdf_to_xlsx",
    "ConversionError",
    "ConversionResult",
    "audit",
    "roundtrip_audit",
    "FidelityReport",
]
