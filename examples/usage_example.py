from __future__ import annotations

from pathlib import Path
import sys

ROOT = Path(__file__).resolve().parent.parent
if str(ROOT / "src") not in sys.path:
    sys.path.insert(0, str(ROOT / "src"))

from enc_doc_reader import (
    print_result,
    process_directory,
    process_document,
    read_excel_document,
    read_word_document,
)

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "output"
BATCH_OUTPUT_DIR = BASE_DIR / "batch_output"

EXCEL_FILE = r"D:\RjDir\UserData\桌面\测试.xlsx"  # 替换为实际路径
WORD_FILE = r"D:\RjDir\UserData\桌面\测试.docx"  # 替换为实际路径
INPUT_DIR = Path(r"D:\CodeProject\chart-agent\数据源文件")  # 替换为实际路径


def _safe_head_lines(path: Path, encoding: str, n: int) -> str:
    lines = []
    with path.open("r", encoding=encoding, errors="replace") as f:
        for _ in range(n):
            line = f.readline()
            if not line:
                break
            lines.append(line)
    return "".join(lines)


def example_single_document_processing() -> None:
    print("=== 单个文档处理示例（Excel + Word） ===")
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    excel_result = read_excel_document(
        EXCEL_FILE,
        auto_bounds=True,
        look_in="formulas",
        preview_chars=300,
    )
    print_result(excel_result, "Excel Single Read (auto_bounds)")

    word_result = read_word_document(
        WORD_FILE,
        preview_chars=300,
    )
    print_result(word_result, "Word Single Read")

    res_excel_export = process_document(
        EXCEL_FILE,
        export=True,
        output_dir=OUTPUT_DIR,
        excel_sheets="all",
    )
    print(f"Excel export triggered ok (read result ok): {res_excel_export.ok}")

    res_word_export = process_document(
        WORD_FILE,
        export=True,
        output_dir=OUTPUT_DIR,
    )
    print(f"Word export triggered ok (read result ok): {res_word_export.ok}")

    csvs = sorted(OUTPUT_DIR.glob("*_excel.csv"))
    txts = sorted(OUTPUT_DIR.glob("*_word.txt"))

    print("\n--- Export validation ---")
    print(f"CSV count: {len(csvs)}")
    print(f"TXT count: {len(txts)}")

    if csvs:
        print("\n[CSV sample heads] (utf-8-sig)")
        for i, csv_path in enumerate(csvs[-3:], start=1):
            print(f"\n({i}) {csv_path.name}")
            head = _safe_head_lines(csv_path, encoding="utf-8-sig", n=5)
            print(head)
    else:
        print("[WARN] No CSV found in output dir.")

    if txts:
        latest_txt = txts[-1]
        print(f"\n[TXT head] {latest_txt.name} (utf-8)")
        head_txt = _safe_head_lines(latest_txt, encoding="utf-8", n=20)
        print(head_txt)
    else:
        print("[WARN] No TXT found in output dir.")


def example_batch_processing() -> None:
    print("\n=== 批量处理示例 ===")
    BATCH_OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    process_directory(
        input_dir=INPUT_DIR,
        output_dir=BATCH_OUTPUT_DIR,
        export_format="both",
    )

    n_csv = len(list(BATCH_OUTPUT_DIR.rglob("*.csv")))
    n_txt = len(list(BATCH_OUTPUT_DIR.rglob("*.txt")))
    n_html = len(list(BATCH_OUTPUT_DIR.rglob("*.html")))
    print(f"Batch outputs: csv={n_csv}, txt={n_txt}, html={n_html}")


def example_advanced_usage() -> None:
    print("\n=== 高级用法示例 ===")

    excel_result = read_excel_document(EXCEL_FILE, auto_bounds=True, look_in="formulas")
    if excel_result.ok:
        print(f"Excel content length: {len(excel_result.text)}")

    word_result = read_word_document(WORD_FILE)
    if word_result.ok:
        print(f"Word content length: {len(word_result.text)}")


def main() -> None:
    print("enc-doc-reader 使用示例")
    print("注意：请根据实际情况修改文件路径")

    # example_single_document_processing()
    example_batch_processing()
    # example_advanced_usage()


if __name__ == "__main__":
    main()
