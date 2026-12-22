"""過負荷原稿的欄位對應、警示與工作負荷活頁簿。"""
from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Mapping, Sequence

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from analyses.base_analysis import AnalysisSummary, BaseAnalysis, LogCallback, ProgressCallback, SummaryCallback
from analyses.overload_scoring import Overtime, QUESTIONS, Questionnaire, classify, parse_overtime, score_questionnaire
from core.excel_reader import UNCACHED_FORMULA, read_active_sheet
from core.excel_writer import write_analysis_workbook
from core.exceptions import AnalysisError
from core.utils import is_blank, row_ranges, unique_output_path
from core.validator import validate_excel_input, validate_output_directory, warn_missing_headers

BASIC_HEADERS = ("工號", "身分證號", "姓名", "廠別", "部門", "課別", "輪班別", "性別", "填寫時間")
OVERTIME_HEADERS = ("加班工時", "月加班工時", "月加班時數", "每月加班工時", "每月加班時數", "加班時數")
OUTPUT_HEADERS = (
    "編號",
    "證號",
    "名稱",
    "廠區",
    "部門",
    "課別",
    "班別",
    "性別",
    "1.你常覺得疲勞嗎?",
    "2.你常覺得身體上體力透支嗎?",
    "3.你常覺得情緒上心力交瘁嗎?",
    "4.你常會覺得，「我快要撐不下去了」嗎?",
    "5.你常覺得精疲力竭嗎?",
    "6.你常常覺得虛弱，好像快要生病了嗎?",
    "1.你的工作會令人情緒上心力交瘁嗎？",
    "2.你的工作會讓你覺得快要累垮了嗎?",
    "3.你的工作會讓你覺得挫折嗎?",
    "4.工作一整天之後，你覺得精疲力竭嗎?",
    "5.上班之前只要想到又要工作一整天，你就覺得沒力嗎?",
    "6.上班時你會覺得每一刻都很難熬嗎?",
    "7.不工作的時候，你有足夠的精力陪朋友或家人嗎?",
    "1.不規則的工作：對預定之工作排程或工作內容經常性變更或無法預料、常屬於事前臨時通知狀況等。如工作時間安排，常為前一天或當日才被告知之情況。",
    "2.經常出差的工作：經常性出差，其具有時差、無法休憩、休息或適當住宿、長距離自行開車或往返兩地而無法恢復疲憊狀況等。",
    "3.異常溫度環境：於低溫、高溫、高溫與低溫間交替、有明顯溫差之環境或場所間出入等。",
    "4.噪音場所：超過80分貝的噪音環境暴露(例: FAC部門，CUP棟1F冰水主機、空壓機區域、鼓風機房、廠務設施(Cg/2柱)、PCW機房…等，工作時須配戴安全防護具，例如：耳塞、耳罩…)。",
    "5.有時差性的工作：超過5小時以上的時差、於不同環境變更頻率頻繁等。",
    "6.日常工作處於高壓力狀態，如經常負責會威脅自己或他人生命、財產的危險性工作、處理高危險物質、需在一定期間內完成困難工作、處理客戶重大衝突或複雜的勞資糾紛等工作。",
    "加班工時",
    "個人相關總平均分數",
    "個人分級",
    "工作相關總平均分數",
    "工作分級",
    "工作型態",
    "工作型態分級",
    "加班工時分級",
    "工作負荷程度",
    "填寫人",
    "填寫時間",
)


@dataclass
class OverloadSummary(AnalysisSummary):
    questionnaires: Counter[str] = field(default_factory=Counter)
    overtime: Counter[str] = field(default_factory=Counter)

    @property
    def details(self) -> tuple[str, ...]:
        q, h = self.questionnaires, self.overtime
        return (
            f"過負荷共 {self.total} 筆，可分級 {self.complete} 筆，不可分級 {self.incomplete} 筆",
            f"19 題已完成 {q['已完成']} 筆，未填答 {q['未填答']} 筆，資料不完整 {q['資料不完整']} 筆",
            f"原稿工時 {h['原稿工時']} 筆，補 0 共 {h['缺欄補 0'] + h['空白補 0']} 筆"
            f"（缺欄 {h['缺欄補 0']}、空白 {h['空白補 0']}），工時異常 {h['工時異常']} 筆",
        )


@dataclass
class SourceColumns:
    log: LogCallback
    overtime: str | None = None
    uncertain: bool = False
    locations: dict[str, str] = field(default_factory=dict)

    def inspect(self, title: str, headers: Sequence[str]) -> None:
        self.log(f"INFO：工作表「{title}」")
        candidates = []
        suspicious = []
        for i, name in enumerate(headers, 1):
            column = get_column_letter(i)
            self.locations[name] = column
            for question in QUESTIONS:
                if question in name:
                    self.locations[question] = column
            if name in OVERTIME_HEADERS:
                candidates.append(f"{column}欄「{name}」")
                self.overtime = name
            elif "加班" in name and "分級" not in name and "等級" not in name:
                suspicious.append(f"{column}欄「{name}」")
        if len(candidates) > 1:
            message = "偵測到多個加班工時欄位：" + "、".join(candidates)
            self.log(f"ERROR：{message}")
            raise AnalysisError(message)
        if candidates:
            self.log(f"INFO：月加班工時取自{candidates[0]}。")
        elif suspicious:
            self.uncertain = True
            self.log(f"WARNING：{'、'.join(suspicious)}無法確認月加班工時，工時及相依結果留白待核。")

    def read_hours(self, row: Mapping[str, object]) -> Overtime:
        if self.overtime:
            return parse_overtime(row[self.overtime])
        if self.uncertain:
            return Overtime(None, "工時異常")
        return Overtime(0, "缺欄補 0")


def read_workload(
    path: Path, log: LogCallback,
) -> tuple[SourceColumns, set[str], list[tuple[int, dict[str, Any]]]]:
    columns = SourceColumns(log)
    headers, rows = read_active_sheet(
        path, expected_headers=(*BASIC_HEADERS, *OVERTIME_HEADERS),
        containing_headers=QUESTIONS, log=log, inspect_headers=columns.inspect, check_formulas=True,
    )
    if not columns.overtime and not columns.uncertain:
        log(f"INFO：原稿無月加班工時欄，依院內模板缺欄補 0 共 {len(rows)} 筆，並非已確認零加班。")
    return columns, headers, rows


@dataclass(frozen=True)
class WorkloadResult:
    questionnaire: Questionnaire
    overtime: Overtime
    levels: tuple[str | None, str | None, str | None, str | None, str | None]

    @property
    def overall(self) -> str | None:
        return self.levels[-1]


def analyze_workload_row(row: Mapping[str, Any], columns: SourceColumns) -> WorkloadResult:
    q = score_questionnaire(row)
    overtime = columns.read_hours(row)
    return WorkloadResult(q, overtime, classify(q.personal, q.work, q.patterns, overtime.hours))


def _raw(value: Any) -> Any:
    return None if value is UNCACHED_FORMULA else value


def _text(value: Any) -> str | None:
    return None if is_blank(_raw(value)) else str(value)


def build_output_row(row: Mapping[str, Any], workload: WorkloadResult) -> list[Any]:
    q = workload.questionnaire
    employee = _text(row.get("工號"))
    personal, work, pattern, overtime, overall = workload.levels
    return [
        employee, _text(row.get("身分證號")),
        *(_raw(row.get(key)) for key in BASIC_HEADERS[2:8]),
        *(_raw(row.get(key)) for key in QUESTIONS),
        workload.overtime.hours, q.personal, personal, q.work, work, q.patterns, pattern, overtime, overall,
        employee, _text(row.get("填寫時間")),
    ]


def style_workload(sheet: Worksheet) -> None:
    sheet.title = "工作負荷"
    font = Font(name="新細明體", size=12)
    alignment = Alignment(horizontal="general", vertical="center")
    yellow = PatternFill("solid", fgColor="FFFF00")
    fills = {"中負荷": PatternFill("solid", fgColor="D6DCE4"), "高負荷": yellow}
    for column in range(1, len(OUTPUT_HEADERS) + 1):
        sheet.column_dimensions[get_column_letter(column)].width = 9
    for address in ("AD1", "AF1", "AH1", "AI1"):
        sheet[address].fill = yellow
    sheet["AJ1"].fill = PatternFill("solid", fgColor="FF0000")
    for row in sheet.iter_rows():
        for cell in row:
            cell.font = font
            cell.alignment = alignment
            if cell.data_type == "e":
                cell.data_type = "s"
        if row[0].row > 1:
            for column in (29, 31, 33):
                row[column - 1].number_format = "0"
            overall = row[35]
            if overall.value in fills:
                overall.fill = fills[overall.value]


class OverloadAnalysis(BaseAnalysis):
    key = "overload"
    name = "過負荷"
    required_templates = ("過負荷原稿",)
    required_headers = (*BASIC_HEADERS, *QUESTIONS)
    output_headers = OUTPUT_HEADERS

    def run(
        self, templates: dict[str, str], output_dir: str, log: LogCallback = lambda _: None,
        progress: ProgressCallback = lambda _a, _b: None, *,
        report_summary: SummaryCallback = lambda _: None,
    ) -> Path:
        log("INFO：個人與工作平均分數無條件捨去小數後分級，加班工時保留原值")
        source = templates.get("過負荷原稿")
        if not source:
            raise AnalysisError("尚未匯入「過負荷原稿」，無法執行過負荷分析。")
        path = validate_excel_input(source, "過負荷原稿")
        folder = validate_output_directory(output_dir)
        columns, headers, rows = read_workload(path, log)
        warn_missing_headers((key for key in self.required_headers if key not in headers), log)
        summary = OverloadSummary(total=len(rows))
        warnings = defaultdict(list)
        results = []
        for index, row in rows:
            for key in BASIC_HEADERS:
                if key in row and is_blank(_raw(row[key])):
                    reason = "公式無可用快取" if row[key] is UNCACHED_FORMULA else "資料空白"
                    warnings[f"{columns.locations[key]}欄「{key}」{reason}"].append(index)
                    summary.general_warnings += 1
            workload = analyze_workload_row(row, columns)
            q = workload.questionnaire
            summary.questionnaires[q.status] += 1
            if q.status == "未填答":
                warnings["問卷 19 題均未填答"].append(index)
            for question, reason in q.issues:
                warnings[f"{columns.locations[question]}欄「{question}」{reason}"].append(index)

            overtime = workload.overtime
            summary.overtime[overtime.source] += 1
            if columns.overtime:
                field_name = f"{columns.locations[columns.overtime]}欄「{columns.overtime}」"
                if overtime.reason:
                    warnings[f"{field_name}{overtime.reason}，工時及相依結果留白"].append(index)
                elif overtime.source == "空白補 0":
                    warnings[f"{field_name}空白補 0，實際加班可能較高"].append(index)
            results.append(build_output_row(row, workload))
            if q.status != "已完成" or overtime.hours is None:
                summary.incomplete += 1
            progress(len(results), summary.total)

        for message, numbers in warnings.items():
            log(f"WARNING：第 {row_ranges(numbers)} 列，{message}（{len(numbers)} 筆）。")
        target = unique_output_path(folder, self.name)
        result = write_analysis_workbook(target, OUTPUT_HEADERS, results, style_sheet=style_workload)
        summary.log_to(log)
        report_summary(summary)
        return result
