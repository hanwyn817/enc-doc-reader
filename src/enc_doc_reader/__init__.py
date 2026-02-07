from __future__ import annotations

from .excel import ExcelBatchReader, read_excel_document
from .models import OfficeReadResult
from .processing import (
    print_result,
    process_directory,
    process_document,
    read_office_document,
)
from .word import WordBatchReader, read_word_document

__all__ = [
    "ExcelBatchReader",
    "WordBatchReader",
    "OfficeReadResult",
    "read_excel_document",
    "read_word_document",
    "read_office_document",
    "process_document",
    "process_directory",
    "print_result",
]
