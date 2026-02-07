from __future__ import annotations

import html as _html
import time
from pathlib import Path
from typing import Any, List, Optional, Tuple

from ._com import get_com_modules
from .constants import WD_ALERTS_NONE
from .models import OfficeReadResult
from .utils import normalize_newlines, safe_str


class WordSession:
    def __init__(self, visible: bool = False):
        self.visible = visible
        self.word = None
        self._pythoncom = None

    def __enter__(self):
        pythoncom, win32 = get_com_modules()
        self._pythoncom = pythoncom
        pythoncom.CoInitialize()

        self.word = win32.DispatchEx("Word.Application")
        self.word.Visible = bool(self.visible)
        self.word.DisplayAlerts = WD_ALERTS_NONE
        return self.word

    def __exit__(self, exc_type, exc, tb):
        try:
            if self.word is not None:
                self.word.Quit()
        except Exception:
            pass
        finally:
            self.word = None
        try:
            if self._pythoncom is not None:
                self._pythoncom.CoUninitialize()
        except Exception:
            pass
        finally:
            self._pythoncom = None


def _html_escape(s: str) -> str:
    return _html.escape(s, quote=False)


def _clean_word_text_for_html(text: str) -> str:
    if not text:
        return ""
    text = text.replace("\r", "\n")
    text = text.replace("\x07", "")
    text = text.replace("\x0b", "\n")
    return text.strip()


def _heading_level_from_style_name(style_name: str) -> Optional[int]:
    if not style_name:
        return None

    normalized = style_name.strip().lower()
    if "heading" in normalized:
        for n in range(1, 7):
            if f"heading {n}" in normalized or f"heading{n}" in normalized:
                return n

    if "标题" in style_name:
        for n in range(1, 7):
            if f"标题{n}" in style_name or f"标题 {n}" in style_name:
                return n

    return None


def _table_to_html(table) -> str:
    try:
        n_rows = int(table.Rows.Count)
        n_cols = int(table.Columns.Count)
    except Exception:
        return ""

    lines: List[str] = ['<table border="1" cellspacing="0" cellpadding="4">']
    for row_idx in range(1, n_rows + 1):
        lines.append("<tr>")
        for col_idx in range(1, n_cols + 1):
            try:
                cell_text = table.Cell(row_idx, col_idx).Range.Text
            except Exception:
                cell_text = ""
            cell_text = _clean_word_text_for_html(cell_text)
            lines.append(f"<td>{_html_escape(cell_text)}</td>")
        lines.append("</tr>")
    lines.append("</table>")
    return "\n".join(lines)


def doc_to_html(doc, title: str = "") -> str:
    tables_info: List[Tuple[int, int, Any]] = []
    try:
        for table in doc.Tables:
            try:
                start = int(table.Range.Start)
                end = int(table.Range.End)
                tables_info.append((start, end, table))
            except Exception:
                continue
        tables_info.sort(key=lambda item: item[0])
    except Exception:
        tables_info = []

    emitted_table_starts = set()

    body: List[str] = []
    body.append("<!doctype html>")
    body.append('<html lang="zh-CN">')
    body.append("<head>")
    body.append('<meta charset="utf-8">')
    body.append('<meta name="viewport" content="width=device-width, initial-scale=1">')
    body.append(f"<title>{_html_escape(title) if title else 'document'}</title>")
    body.append(
        "<style>"
        "body{font-family:Arial,Helvetica,sans-serif;line-height:1.55;margin:24px;}"
        "table{border-collapse:collapse;margin:12px 0;}"
        "td,th{border:1px solid #999;padding:4px 6px;vertical-align:top;}"
        "pre{white-space:pre-wrap;}"
        "</style>"
    )
    body.append("</head>")
    body.append("<body>")

    try:
        paragraphs = doc.Paragraphs
        for index in range(1, int(paragraphs.Count) + 1):
            paragraph = paragraphs(index)
            paragraph_range = paragraph.Range
            try:
                paragraph_start = int(paragraph_range.Start)
            except Exception:
                paragraph_start = -1

            in_table = False
            for table_start, table_end, table in tables_info:
                if table_start <= paragraph_start < table_end:
                    in_table = True
                    if table_start not in emitted_table_starts:
                        emitted_table_starts.add(table_start)
                        table_html = _table_to_html(table)
                        if table_html:
                            body.append(table_html)
                    break

            if in_table:
                continue

            try:
                raw = paragraph_range.Text
            except Exception:
                raw = ""
            text = _clean_word_text_for_html(raw)
            if not text:
                body.append("<br>")
                continue

            try:
                style_name = paragraph_range.Style.NameLocal
            except Exception:
                try:
                    style_name = str(paragraph_range.Style)
                except Exception:
                    style_name = ""

            heading_level = _heading_level_from_style_name(style_name)
            if heading_level is not None:
                body.append(f"<h{heading_level}>{_html_escape(text)}</h{heading_level}>")
            elif "\n" in text:
                body.append(f"<pre>{_html_escape(text)}</pre>")
            else:
                body.append(f"<p>{_html_escape(text)}</p>")
    except Exception as exc:
        body.append(f"<pre>Failed to parse document paragraphs: {_html_escape(safe_str(exc))}</pre>")

    body.append("</body>")
    body.append("</html>")
    return "\n".join(body)


def read_word_document(
    path: str,
    *,
    preview_chars: int = 800,
    visible: bool = False,
    password: Optional[str] = None,
) -> OfficeReadResult:
    t0 = time.time()
    doc = None
    try:
        with WordSession(visible=visible) as word:
            open_kwargs = dict(
                FileName=path,
                ReadOnly=True,
                AddToRecentFiles=False,
                ConfirmConversions=False,
            )
            if password:
                open_kwargs["PasswordDocument"] = password

            doc = word.Documents.Open(**open_kwargs)
            text = normalize_newlines(doc.Content.Text or "")

            elapsed_ms = int((time.time() - t0) * 1000)
            return OfficeReadResult(
                ok=True,
                app="word",
                path=path,
                elapsed_ms=elapsed_ms,
                text=text,
                char_count=len(text),
                preview=text[:preview_chars],
            )
    except Exception as exc:
        elapsed_ms = int((time.time() - t0) * 1000)
        return OfficeReadResult(
            ok=False,
            app="word",
            path=path,
            elapsed_ms=elapsed_ms,
            error_type=type(exc).__name__,
            error_message=safe_str(exc),
        )
    finally:
        try:
            if doc is not None:
                doc.Close(SaveChanges=False)
        except Exception:
            pass


class WordBatchReader:
    def __init__(self, *, visible: bool = False):
        self.visible = visible
        self.word = None
        self._pythoncom = None

    def open(self) -> "WordBatchReader":
        pythoncom, win32 = get_com_modules()
        self._pythoncom = pythoncom
        pythoncom.CoInitialize()

        self.word = win32.DispatchEx("Word.Application")
        self.word.Visible = bool(self.visible)
        self.word.DisplayAlerts = WD_ALERTS_NONE
        return self

    def close(self) -> None:
        try:
            if self.word is not None:
                self.word.Quit()
        except Exception:
            pass
        finally:
            self.word = None
        try:
            if self._pythoncom is not None:
                self._pythoncom.CoUninitialize()
        except Exception:
            pass
        finally:
            self._pythoncom = None

    def _require_open(self) -> None:
        if self.word is None:
            raise RuntimeError("WordBatchReader is not opened. Call .open() first.")

    def open_doc(self, path: str):
        self._require_open()
        return self.word.Documents.Open(
            FileName=path,
            ReadOnly=True,
            AddToRecentFiles=False,
            ConfirmConversions=False,
        )

    def read_text(self, path: str, *, preview_chars: int = 800) -> OfficeReadResult:
        self._require_open()
        t0 = time.time()
        doc = None
        try:
            doc = self.open_doc(path)
            text = normalize_newlines(doc.Content.Text or "")
            elapsed_ms = int((time.time() - t0) * 1000)
            return OfficeReadResult(
                ok=True,
                app="word",
                path=path,
                elapsed_ms=elapsed_ms,
                text=text,
                char_count=len(text),
                preview=text[:preview_chars],
            )
        except Exception as exc:
            elapsed_ms = int((time.time() - t0) * 1000)
            return OfficeReadResult(
                ok=False,
                app="word",
                path=path,
                elapsed_ms=elapsed_ms,
                error_type=type(exc).__name__,
                error_message=safe_str(exc),
            )
        finally:
            try:
                if doc is not None:
                    doc.Close(SaveChanges=False)
            except Exception:
                pass

    def build_html(self, path: str) -> Tuple[bool, str, str]:
        self._require_open()
        doc = None
        try:
            doc = self.open_doc(path)
            title = Path(path).name
            html_text = doc_to_html(doc, title=title)
            return True, html_text, ""
        except Exception as exc:
            return False, "", safe_str(exc)
        finally:
            try:
                if doc is not None:
                    doc.Close(SaveChanges=False)
            except Exception:
                pass
