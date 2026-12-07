"""共用輸入、輸出路徑驗證。"""
from __future__ import annotations

import os
from pathlib import Path
from tempfile import TemporaryFile
from typing import Callable, Iterable, Mapping

from core.exceptions import AnalysisError
from core.utils import is_blank


def warn_missing_headers(headers: Iterable[str], log: Callable[[str], None]) -> None:
    for header in headers:
        log(f"WARNING：缺少表頭「{header}」，相關欄位留白。")


def warn_blank_fields(
    row: Mapping[str, object], row_number: int, headers: Iterable[str], log: Callable[[str], None],
) -> int:
    count = 0
    for header in headers:
        if header in row and is_blank(row[header]):
            log(f"WARNING：第 {row_number} 列，{header}資料空白。")
            count += 1
    return count


def validate_excel_input(path: str | Path, template_name: str) -> Path:
    """確認輸入是存在且可讀取的 xlsx 一般檔案。"""
    candidate = Path(path).expanduser()
    if not candidate.is_file():
        raise AnalysisError(f"{template_name}檔案不存在或不是一般檔案。")
    if candidate.suffix.lower() != ".xlsx":
        raise AnalysisError(f"{template_name}必須是 .xlsx 檔案。")
    if not os.access(candidate, os.R_OK):
        raise AnalysisError(f"{template_name}檔案無法讀取。")
    return candidate.resolve()


def validate_output_directory(path: str | Path) -> Path:
    """確認輸出資料夾存在且可用實際暫存檔測試寫入權限。"""
    candidate = Path(path).expanduser()
    if not candidate.is_dir():
        raise AnalysisError("輸出資料夾不存在或不是資料夾。")

    try:
        with TemporaryFile(dir=candidate) as stream:
            stream.write(b"ok")
    except OSError as exc:
        raise AnalysisError(f"輸出資料夾無法寫入：{exc}") from exc
    return candidate.resolve()
