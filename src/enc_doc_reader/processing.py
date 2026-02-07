from __future__ import annotations

import time
from pathlib import Path
from typing import List, Optional, Union

from .constants import EXCEL_EXTENSIONS, WORD_EXTENSIONS
from .excel import ExcelBatchReader, read_excel_document
from .models import OfficeReadResult
from .utils import (
    export_html,
    export_text,
    iter_office_files,
    safe_filename,
    unique_stamp,
    values_to_rows,
    write_csv_utf8,
)
from .word import WordBatchReader, read_word_document


def read_office_document(path: str, **kwargs) -> OfficeReadResult:
    suffix = Path(path).suffix.lower()
    if suffix in EXCEL_EXTENSIONS:
        return read_excel_document(path, **kwargs)
    if suffix in WORD_EXTENSIONS:
        return read_word_document(path, **kwargs)
    return OfficeReadResult(
        ok=False,
        app="unknown",
        path=path,
        error_type="UnsupportedFileType",
        error_message=f"Unsupported extension: {suffix}",
    )


def process_document(
    file_path: str,
    *,
    export: bool = False,
    output_dir: Optional[Union[str, Path]] = None,
    excel_sheets: Union[str, int, List[Union[str, int]], None] = "all",
    preview_chars: int = 300,
    export_excel_csv: bool = True,
    export_word_txt: bool = True,
    export_word_html: bool = True,
    visible_only_sheets: bool = True,
) -> OfficeReadResult:
    path_obj = Path(file_path)
    suffix = path_obj.suffix.lower()

    if suffix in EXCEL_EXTENSIONS:
        result = read_excel_document(
            file_path,
            sheet=1,
            auto_bounds=True,
            look_in="formulas",
            preview_chars=preview_chars,
        )
        if export and result.ok and output_dir is not None and export_excel_csv:
            out_dir = Path(output_dir)
            out_dir.mkdir(parents=True, exist_ok=True)

            excel = ExcelBatchReader(visible=False).open()
            try:
                if excel_sheets is None:
                    sheets_to_process: List[Union[str, int]] = [1]
                elif isinstance(excel_sheets, str) and excel_sheets.lower() == "all":
                    ok_s, sheet_names, err_s = excel.list_sheets(file_path, visible_only=visible_only_sheets)
                    if not ok_s:
                        print(f"[FAIL] list sheets failed: {path_obj.name} - {err_s}")
                        sheets_to_process = [1]
                    else:
                        sheets_to_process = sheet_names
                elif isinstance(excel_sheets, (int, str)):
                    sheets_to_process = [excel_sheets]
                else:
                    sheets_to_process = list(excel_sheets)

                for sheet in sheets_to_process:
                    ok, values, err, effective_a1, lr, lc, sheet_name = excel.read_cells_sheet(
                        file_path,
                        sheet=sheet,
                        auto_bounds=True,
                        look_in="formulas",
                    )
                    if ok and values is not None:
                        out_path = out_dir / safe_filename(
                            f"{path_obj.stem}__{sheet_name}__{unique_stamp()}_excel.csv"
                        )
                        write_csv_utf8(out_path, values_to_rows(values))
                        print(f"[OK] Exported CSV: {out_path} (range={effective_a1}, last={lr},{lc})")
                    else:
                        print(f"[FAIL] Export CSV failed: {path_obj.name} / {sheet} - {err}")
            finally:
                excel.close()
        return result

    if suffix in WORD_EXTENSIONS:
        result = read_word_document(file_path, preview_chars=preview_chars)

        if export and result.ok and output_dir is not None:
            out_dir = Path(output_dir)
            out_dir.mkdir(parents=True, exist_ok=True)

            if export_word_txt:
                out_txt = out_dir / safe_filename(f"{path_obj.stem}__{unique_stamp()}_word.txt")
                export_text(out_txt, result.text)
                print(f"[OK] Exported TXT: {out_txt}")

            if export_word_html:
                word = WordBatchReader(visible=False).open()
                try:
                    ok_h, html_text, err_h = word.build_html(file_path)
                    out_html = out_dir / safe_filename(f"{path_obj.stem}__{unique_stamp()}_word.html")
                    if ok_h:
                        export_html(out_html, html_text)
                        print(f"[OK] Exported HTML (python-generated): {out_html}")
                    else:
                        print(f"[FAIL] Build HTML failed: {path_obj.name} - {err_h}")
                finally:
                    word.close()
        return result

    return OfficeReadResult(
        ok=False,
        app="unknown",
        path=file_path,
        error_type="UnsupportedFileType",
        error_message=f"Unsupported extension: {suffix}",
    )


def process_directory(
    input_dir: Union[str, Path],
    output_dir: Union[str, Path],
    *,
    export_format: str = "both",  # 'excel' | 'word' | 'both'
    export_excel_csv: bool = True,
    export_word_txt: bool = True,
    export_word_html: bool = True,
    visible_only_sheets: bool = True,
) -> None:
    in_dir = Path(input_dir)
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    excel_reader = ExcelBatchReader(visible=False).open()
    word_reader = WordBatchReader(visible=False).open()

    try:
        for file_path in iter_office_files(in_dir):
            suffix = file_path.suffix.lower()
            rel_path = file_path.relative_to(in_dir)

            if suffix in EXCEL_EXTENSIONS:
                if export_format not in {"excel", "both"}:
                    continue

                ok_s, sheet_names, err_s = excel_reader.list_sheets(str(file_path), visible_only=visible_only_sheets)
                if not ok_s:
                    print(f"[FAIL] Excel list sheets failed: {file_path.name} - {err_s}")
                    continue

                for sheet_name in sheet_names:
                    t0 = time.time()
                    ok, values, err, effective_a1, lr, lc, real_name = excel_reader.read_cells_sheet(
                        str(file_path),
                        sheet=sheet_name,
                        auto_bounds=True,
                        look_in="formulas",
                    )
                    elapsed_ms = int((time.time() - t0) * 1000)

                    if not ok:
                        print(f"[FAIL] Excel sheet read failed: {file_path.name} / {sheet_name} - {err}")
                        continue

                    if export_excel_csv:
                        out_name = safe_filename(f"{file_path.stem}__{real_name}__{unique_stamp()}_excel.csv")
                        output_subdir = out_dir / rel_path.parent
                        output_subdir.mkdir(parents=True, exist_ok=True)
                        out_path = output_subdir / out_name
                        write_csv_utf8(out_path, values_to_rows(values))
                        print(
                            f"[OK] Excel -> CSV: {file_path.name} / {real_name} "
                            f"({elapsed_ms}ms, range={effective_a1}, last={lr},{lc}) -> {out_path}"
                        )

            elif suffix in WORD_EXTENSIONS:
                if export_format not in {"word", "both"}:
                    continue

                result = word_reader.read_text(str(file_path), preview_chars=200)
                if not result.ok:
                    print(f"[FAIL] Word read failed: {file_path.name} - {result.error_message}")
                    continue

                output_subdir = out_dir / rel_path.parent
                output_subdir.mkdir(parents=True, exist_ok=True)

                if export_word_txt:
                    out_txt = output_subdir / safe_filename(f"{file_path.stem}__{unique_stamp()}_word.txt")
                    export_text(out_txt, result.text)
                    print(f"[OK] Word -> TXT: {file_path.name} ({result.elapsed_ms}ms) -> {out_txt}")

                if export_word_html:
                    ok_h, html_text, err_h = word_reader.build_html(str(file_path))
                    out_html = output_subdir / safe_filename(f"{file_path.stem}__{unique_stamp()}_word.html")
                    if ok_h:
                        export_html(out_html, html_text)
                        print(f"[OK] Word -> HTML (python-generated): {file_path.name} -> {out_html}")
                    else:
                        print(f"[FAIL] Word build HTML failed: {file_path.name} - {err_h}")
    finally:
        try:
            word_reader.close()
        finally:
            excel_reader.close()


def print_result(result: OfficeReadResult, label: str) -> None:
    print("=" * 80)
    print(f"LABEL      : {label}")
    print(f"APP        : {result.app}")
    print(f"PATH       : {result.path}")
    print(f"OK         : {result.ok}")
    print(f"ELAPSED(ms): {result.elapsed_ms}")
    if result.ok:
        print(f"CHARS      : {result.char_count}")
        print("PREVIEW:")
        print(result.preview)
        if result.app == "excel":
            print(f"SHEET      : {result.excel_sheet} ({result.excel_sheet_name})")
            print(f"RANGE      : {result.excel_range_a1} (last={result.excel_last_row},{result.excel_last_col})")
    else:
        print(f"ERROR_TYPE : {result.error_type}")
        print(f"ERROR_MSG  : {result.error_message}")
