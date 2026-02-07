from __future__ import annotations

# Excel constants
XL_BY_ROWS = 1
XL_BY_COLUMNS = 2
XL_PREVIOUS = 2
XL_FORMULAS = -4123
XL_VALUES = -4163
XL_CALC_MANUAL = -4135
XL_SHEET_VISIBLE = -1

# Word constants
WD_ALERTS_NONE = 0

EXCEL_EXTENSIONS = {".xls", ".xlsx", ".xlsm", ".xlsb"}
WORD_EXTENSIONS = {".doc", ".docx"}
OFFICE_EXTENSIONS = EXCEL_EXTENSIONS | WORD_EXTENSIONS
