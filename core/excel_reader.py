from collections import Counter
from itertools import islice
from pathlib import Path
from typing import Any, Callable, Sequence

from core.exceptions import AnalysisError
from core.utils import is_blank, normalize_text


def find_unique_header_containing(
    headers: Sequence[str], keyword: str, log: Callable[[str], None] = lambda _: None,
    *, allow_missing: bool = False,
) -> str | None:
    """Return the sole header containing the normalized keyword."""
    normalized_keyword = normalize_text(keyword)
    matches = [
        (index, header)
        for index, header in enumerate(headers, 1)
        if normalized_keyword in normalize_text(header)
    ]
    if not matches:
        if allow_missing:
            return None
        raise AnalysisError(f"找不到包含「{keyword}」的表頭。")
    if len(matches) > 1:
        from openpyxl.utils import get_column_letter

        log(f"ERROR：偵測到多個包含「{keyword}」的表頭：")
        for index, header in matches:
            log(f"ERROR：{get_column_letter(index)}欄：{header}")
        raise AnalysisError(
            f"偵測到多個包含以下文字的表頭：\n\n「{keyword}」\n\n"
            "為避免使用錯誤欄位，請確認原始 Excel 表頭。"
        )
    return matches[0][1]


def read_active_sheet(
    path: str | Path, sheet_name: str | None = None, *,
    expected_headers: Sequence[str], containing_headers: Sequence[str] = (),
    log: Callable[[str], None] = lambda _: None,
) -> tuple[set[str], list[tuple[int, dict[str, Any]]]]:
    """Read the first recognizable header and keep data at its original row numbers."""
    from openpyxl import load_workbook

    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:
        raise AnalysisError(f"Excel 無法讀取：{exc}") from exc

    exact = {normalize_text(header): header for header in expected_headers}
    keywords = tuple(map(normalize_text, containing_headers))
    try:
        sheet = workbook[sheet_name] if sheet_name else workbook.active
        values = sheet.iter_rows(values_only=True)
        for row_number, candidate in enumerate(islice(values, 2), 1):
            headers = [normalize_text(value) for value in candidate]
            nonempty = [header for header in headers if header]
            recognized = {
                header for header in nonempty
                if header in exact or any(keyword in header for keyword in keywords)
            }
            # Sparse matches in a long row are weak evidence. A partial header
            # needs at least two distinct labels, or four when most cells are unrelated.
            if len(recognized) >= 2 and (len(recognized) * 2 >= len(nonempty) or len(recognized) >= 4):
                break
        else:
            raise AnalysisError("第一列及第二列皆無法可靠辨識為表頭。")

        duplicates = [header for header, count in Counter(nonempty).items() if count > 1]
        if duplicates:
            raise AnalysisError("表頭重複：" + "、".join(duplicates))

        columns = {index: exact[header] for index, header in enumerate(headers) if header in exact}
        for keyword in containing_headers:
            match = find_unique_header_containing(headers, keyword, log, allow_missing=True)
            if match is None:
                continue
            index = headers.index(match)
            if index in columns:
                raise AnalysisError(f"同一來源表頭符合多個欄位：「{columns[index]}」及「{keyword}」。")
            columns[index] = keyword

        log(f"INFO：已辨識第{'一' if row_number == 1 else '二'}列為表頭。")
        rows = []
        for index, source_row in enumerate(values, row_number + 1):
            if all(map(is_blank, source_row)):
                continue
            row = dict.fromkeys(columns.values())
            for column, value in enumerate(source_row):
                if column in columns and not is_blank(value):
                    row[columns[column]] = value
            rows.append((index, row))
        return set(columns.values()), rows
    except AnalysisError:
        raise
    except Exception as exc:
        raise AnalysisError(f"Excel 無法讀取：{exc}") from exc
    finally:
        workbook.close()
