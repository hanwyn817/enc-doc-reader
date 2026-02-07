from __future__ import annotations

import csv
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable, List, Union

from .constants import OFFICE_EXTENSIONS


def safe_str(value: Any) -> str:
    try:
        return "" if value is None else str(value)
    except Exception:
        return repr(value)


def normalize_newlines(text: str) -> str:
    return text.replace("\r\n", "\n").replace("\r", "\n")


def a1_col(n: int) -> str:
    if n <= 0:
        return "A"
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def a1_addr(row: int, col: int) -> str:
    return f"{a1_col(col)}{row}"


def values_to_delimited_text(values: Any, sep: str = "\t", row_sep: str = "\n") -> str:
    if values is None:
        return ""
    if not isinstance(values, tuple):
        return safe_str(values)

    lines: List[str] = []
    for row in values:
        if isinstance(row, tuple):
            lines.append(sep.join(safe_str(c) for c in row))
        else:
            lines.append(safe_str(row))
    return row_sep.join(lines)


def values_to_rows(values: Any) -> List[List[str]]:
    if values is None:
        return []
    if not isinstance(values, tuple):
        return [[safe_str(values)]]

    rows: List[List[str]] = []
    for row in values:
        if isinstance(row, tuple):
            rows.append([safe_str(c) for c in row])
        else:
            rows.append([safe_str(row)])
    return rows


def safe_filename(name: str) -> str:
    for ch in r"\/:*?\"<>|":
        name = name.replace(ch, "_")
    return name


def unique_stamp() -> str:
    return datetime.now().strftime("%Y%m%d_%H%M%S_%f")


def export_text(path: Union[str, Path], text: str) -> None:
    file_path = Path(path)
    file_path.parent.mkdir(parents=True, exist_ok=True)
    file_path.write_text(text, encoding="utf-8", errors="replace")


def export_html(path: Union[str, Path], html_text: str) -> None:
    file_path = Path(path)
    file_path.parent.mkdir(parents=True, exist_ok=True)
    file_path.write_text(html_text, encoding="utf-8", errors="replace")


def write_csv_utf8(path: Union[str, Path], rows: List[List[str]]) -> None:
    file_path = Path(path)
    file_path.parent.mkdir(parents=True, exist_ok=True)
    with file_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f, quoting=csv.QUOTE_MINIMAL)
        writer.writerows(rows)


def iter_office_files(root: Path) -> Iterable[Path]:
    for path in root.rglob("*"):
        if path.is_file() and path.suffix.lower() in OFFICE_EXTENSIONS:
            yield path
