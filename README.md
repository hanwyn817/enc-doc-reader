# enc-doc-reader

将 Excel/Word 文档读取与导出能力封装为可复用 Python 包，便于在其他项目中直接引用。

## 安装

```bash
pip install -e .
```

## 快速开始

```python
from enc_doc_reader import read_excel_document, process_directory

res = read_excel_document(r"D:\data\report.xlsx")
print(res.ok, res.excel_range_a1, res.preview)

process_directory(
    input_dir=r"D:\docs\input",
    output_dir=r"D:\docs\output",
    export_format="both",
    export_excel_csv=True,
    export_word_txt=True,
    export_word_html=True,
)
```

## 公开 API

- `read_excel_document`
- `read_word_document`
- `read_office_document`
- `process_document`
- `process_directory`
- `ExcelBatchReader`
- `WordBatchReader`
- `OfficeReadResult`
