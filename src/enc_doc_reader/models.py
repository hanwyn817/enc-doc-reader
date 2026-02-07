from __future__ import annotations

from dataclasses import dataclass
from typing import Optional, Union


@dataclass
class OfficeReadResult:
    ok: bool
    app: str
    path: str
    elapsed_ms: int = 0

    # content
    text: str = ""
    char_count: int = 0
    preview: str = ""

    # Excel meta
    excel_last_row: Optional[int] = None
    excel_last_col: Optional[int] = None
    excel_sheet: Optional[Union[int, str]] = None
    excel_sheet_name: Optional[str] = None
    excel_range_a1: Optional[str] = None

    # error
    error_type: str = ""
    error_message: str = ""
