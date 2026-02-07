from __future__ import annotations

import platform
from typing import Any, Tuple


def get_com_modules() -> Tuple[Any, Any]:
    if platform.system() != "Windows":
        raise RuntimeError("enc-doc-reader requires Windows + Microsoft Office for COM automation.")
    try:
        import pythoncom  # type: ignore
        import win32com.client as win32  # type: ignore
    except ModuleNotFoundError as exc:
        raise RuntimeError("pywin32 is required. Install with: pip install pywin32") from exc
    return pythoncom, win32
