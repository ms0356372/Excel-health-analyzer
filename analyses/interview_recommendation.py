"""以總表為主名冊，配對本次過負荷原稿並產生面談篩檢報表。"""
from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from openpyxl.cell.cell import ERROR_CODES

from analyses import framingham_v1, overload
from analyses.base_analysis import AnalysisSummary, BaseAnalysis, LogCallback, ProgressCallback, SummaryCallback
from analyses.interview_report import OUTPUT_HEADERS, style_interview
from analyses.interview_scoring import CARDIO_POINTS, WORKLOAD_POINTS, InterviewResult, evaluate_interview
from analyses.overload_scoring import QUESTIONS
from core.excel_reader import UNCACHED_FORMULA
from core.excel_writer import write_analysis_workbook
from core.exceptions import AnalysisError
from core.utils import normalize_text, row_ranges, unique_output_path
from core.validator import validate_excel_input, validate_output_directory, warn_blank_fields, warn_missing_headers

Row = dict[str, Any]
Index = dict[str, list[int]]


def _identity(value: object) -> str:
    if value is UNCACHED_FORMULA:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return normalize_text(value)


def _employee_key(row: Row) -> str:
    # The values-only reader returns Excel error cells as strings.
    key = _identity(row.get("工號"))
    return "" if key.upper() in ERROR_CODES else key


def _index(rows: dict[int, Row], source: str, log: LogCallback) -> Index:
    by_employee = defaultdict(list)
    missing = []
    for number, row in rows.items():
        key = _employee_key(row)
        if key:
            by_employee[key].append(number)
        else:
            missing.append(number)
    if missing:
        log(f"WARNING：{source}第 {row_ranges(missing)} 列缺工號或工號為 Excel 錯誤，無法配對。")
    for numbers in by_employee.values():
        if len(numbers) > 1:
            log(f"WARNING：{source}第 {row_ranges(numbers)} 列工號重複，請人工核對。")
    return dict(by_employee)


def _match(key: str, row: Row, master: Index, forms: Index, records: dict[int, Row]) -> tuple[str, int | None]:
    if not key:
        return "缺工號", None
    candidates = forms.get(key, [])
    if len(master[key]) != 1 or len(candidates) > 1:
        return "重複", None
    if not candidates:
        return "未配對", None
    number = candidates[0]
    for name in ("姓名", "身分證號"):
        left, right = _identity(row.get(name)), _identity(records[number].get(name))
        if left and right and left != right:
            return "衝突", number
    return "成功配對", number


@dataclass
class InterviewSummary(AnalysisSummary):
    missing_key_sources: tuple[str, ...] = ()
    matches: Counter[str] = field(default_factory=Counter)
    recommendations: Counter[str] = field(default_factory=Counter)
    overtime: Counter[str] = field(default_factory=Counter)
    form_count: int = 0
    only_forms: int = 0
    missing_answers: int = 0
    na_count: int = 0
    provisional_count: int = 0
    na_unmatched: int = 0

    def record(self, status: str, result: InterviewResult) -> None:
        self.matches[status] += 1
        if result.cardio == "NA":
            self.na_count += 1
            self.provisional_count += result.provisional_zero
            self.na_unmatched += status != "成功配對"
        if result.recommendation is None:
            self.incomplete += 1
        else:
            self.recommendations[result.recommendation] += 1

    @property
    def na_warning(self) -> str:
        if not self.na_count:
            return ""
        message = (
            f"心血管風險為 NA 共 {self.na_count} 筆，其中 {self.provisional_count} 筆在面談計算中暫以 0 分計入。"
            "NA 代表缺少評估資料，實際風險可能較高，請核對資料。"
        )
        blocked = self.na_count - self.provisional_count
        if blocked:
            message += (f"其餘 {blocked} 筆未計算（配對失敗 {self.na_unmatched} 筆、"
                        f"工作負荷無效 {blocked - self.na_unmatched} 筆）。")
        return message

    @property
    def details(self) -> tuple[str, ...]:
        m, r, h = self.matches, self.recommendations, self.overtime
        lines = (
            f"面談主名冊 {self.total} 筆，工號成功配對 {m['成功配對']} 筆，缺工號 {m['缺工號']} 筆，"
            f"重複 {m['重複']} 筆，衝突 {m['衝突']} 筆，未配對 {m['未配對']} 筆",
            f"過負荷原稿未配對 {self.form_count - m['成功配對']} 筆（其中原稿獨有 {self.only_forms} 筆），"
            f"已配對問卷缺答或不完整 {self.missing_answers} 筆",
            f"原稿工時 {h['原稿工時']} 筆，缺欄補 0 共 {h['缺欄補 0']} 筆，"
            f"空白補 0 共 {h['空白補 0']} 筆，工時異常 {h['工時異常']} 筆",
            f"不需面談 {r['不需面談']} 筆，建議面談 {r['建議面談']} 筆，"
            f"需要面談 {r['需要面談']} 筆，無法計算 {self.incomplete} 筆",
        )
        if self.missing_key_sources:
            sources = "、".join(self.missing_key_sources)
            lines = (f"{sources}缺少整欄「工號」，全部人員無法配對，面談結果留白。", *lines)
        return lines + ((self.na_warning,) if self.na_count else ())


def _source_log(source: str, log: LogCallback) -> LogCallback:
    def emit(message: str) -> None:
        level, _, reason = message.partition("：")
        log(f"{level}：{source}，{reason}")
    return emit


def _prepare_forms(
    records: dict[int, Row], paired: set[int], columns: overload.SourceColumns,
    summary: InterviewSummary, log: LogCallback,
) -> dict[int, overload.WorkloadResult]:
    results = {}
    issues = defaultdict(list)
    for number, row in records.items():
        if number in paired:
            result = overload.analyze_workload_row(row, columns)
            results[number] = result
            hours = result.overtime
            if result.questionnaire.status != "已完成":
                issues[f"問卷{result.questionnaire.status}"].append(number)
                summary.missing_answers += 1
            for question, reason in result.questionnaire.issues:
                issues[f"{columns.locations[question]}欄問卷{reason}"].append(number)
        else:
            # Count source hours without assigning a grade to an unpaired person.
            hours = columns.read_hours(row)
        summary.overtime[hours.source] += 1
        if hours.reason:
            issues[f"加班工時{hours.reason}"].append(number)
        elif hours.source == "空白補 0":
            issues["加班工時空白補 0，實際工時可能較高"].append(number)
    for reason, numbers in issues.items():
        log(f"WARNING：過負荷原稿第 {row_ranges(numbers)} 列，{reason}。")
    return results


class InterviewRecommendationAnalysis(BaseAnalysis):
    key = "interview_recommendation"
    name = "面談建議"
    required_templates = ("總表", "過負荷原稿")
    required_headers = framingham_v1.REQUIRED_HEADERS
    output_headers = OUTPUT_HEADERS

    def run(
        self, templates: dict[str, str], output_dir: str, log: LogCallback = lambda _: None,
        progress: ProgressCallback = lambda _a, _b: None, *,
        report_summary: SummaryCallback = lambda _: None,
    ) -> Path:
        missing = [name for name in self.required_templates if not templates.get(name)]
        if missing:
            raise AnalysisError(f"尚未匯入「{'」、「'.join(missing)}」，無法執行面談建議。")
        master_path, form_path = (validate_excel_input(templates[k], k) for k in self.required_templates)
        folder = validate_output_directory(output_dir)
        master_log = _source_log("總表", log)
        form_log = _source_log("過負荷原稿", log)
        headers, roster = framingham_v1.read_master(master_path, master_log, extra_headers=("身分證號",))
        columns, form_headers, form_rows = overload.read_workload(form_path, form_log)
        warn_missing_headers((key for key in ("工號", *QUESTIONS) if key not in form_headers), form_log)

        # Dictionaries use the original Excel row number, never the employee key.
        forms = dict(form_rows)
        master_index = _index(dict(roster), "總表", log)
        form_index = _index(forms, "過負荷原稿", log)
        summary = InterviewSummary(
            total=len(roster), form_count=len(forms),
            missing_key_sources=tuple(
                name for name, fields in (("總表", headers), ("過負荷原稿", form_headers)) if "工號" not in fields
            ),
        )
        extra = sorted(n for key, numbers in form_index.items() if key not in master_index for n in numbers)
        summary.only_forms = len(extra)
        if extra:
            log(f"WARNING：過負荷原稿獨有 {len(extra)} 筆，第 {row_ranges(extra)} 列未列入總表名冊。")
        matches = {}
        paired = set()
        for source_no, row in roster:
            key = _employee_key(row)
            status, number = _match(key, row, master_index, form_index, forms)
            matches[source_no] = key, status, number
            if status == "成功配對":
                paired.add(number)

        workloads = _prepare_forms(forms, paired, columns, summary, log)
        results = []
        affected = defaultdict(list)
        for output_no, (source_no, row) in enumerate(roster, 3):
            key, status, number = matches[source_no]
            matched = status == "成功配對"
            location = f"面談資料第 {output_no} 列，總表第 {source_no} 列"
            load = None
            if matched:
                load = workloads[number].overall
                if load not in WORKLOAD_POINTS:
                    log(f"WARNING：{location}，過負荷原稿第 {number} 列工作負荷無法分級。")
            elif status == "衝突":
                log(f"WARNING：{location} 與過負荷原稿第 {number} 列姓名或身分證號衝突，請人工核對。")
            else:
                affected[f"工號配對失敗（{status}）"].append(output_no)
                if status == "未配對":
                    log(f"WARNING：{location}，過負荷原稿查無對應工號。")

            summary.general_warnings += warn_blank_fields(
                row, source_no, ("姓名", "廠別", "部門"), master_log,
            )
            cardiac = framingham_v1.analyze_master_row(source_no, row, master_log)
            result = evaluate_interview(load, cardiac.risk_level, matched=matched)
            summary.record(status, result)
            if result.cardio == "NA":
                reason = "暫以 0 分計入" if result.provisional_zero else (
                    "工作負荷無效" if matched else f"配對失敗（{status}）"
                )
                affected[f"心血管評估資料不足，F 顯示 NA，{reason}"].append(output_no)
            elif result.cardio not in CARDIO_POINTS:
                affected["心血管分級未定義，未計分"].append(output_no)
            results.append([key or None, row.get("姓名"), row.get("廠別"), row.get("部門"), *result.as_cells()])
            progress(len(results), summary.total)

        unpaired = [n for n in forms if n not in paired]
        if unpaired:
            log(f"WARNING：過負荷原稿未配對共 {len(unpaired)} 筆，來源第 {row_ranges(unpaired)} 列。")
        for reason, numbers in affected.items():
            log(f"WARNING：面談資料第 {row_ranges(numbers)} 列，{reason}。")
        path = write_analysis_workbook(
            unique_output_path(folder, self.name), OUTPUT_HEADERS, results, style_sheet=style_interview,
        )
        summary.log_to(log)
        report_summary(summary)
        return path
