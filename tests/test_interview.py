"""Synthetic source workbooks and independent V3 interview expectations."""
import queue
import tempfile
import unittest
from collections import Counter
from pathlib import Path
from unittest.mock import Mock, patch

from openpyxl import Workbook, load_workbook

from analyses import framingham_v1
from analyses.interview_recommendation import InterviewRecommendationAnalysis
from analyses.interview_scoring import evaluate_interview
from analyses.overload_scoring import QUESTIONS
from config.registry import registry
from core.exceptions import AnalysisError
from gui.main_window import MainWindow

MASTER = ["工號", "姓名", "廠別", "部門", "身分證號", "性別", "年齡", "*收縮壓",
          "*舒張壓", "*膽固醇", "HDL-C", "*抽菸", "既往病史"]
FORMS = ["工號", "姓名", "身分證號", "廠別", "部門", *QUESTIONS]
NEVER = "從未或幾乎從未"
LOW = [NEVER] * 6 + ["非常輕微"] * 3 + [NEVER] * 3 + ["總是"] + ["否"] * 6
RISKS = ("低度", "中度", "高度", "極高", "NA")
MATRIX = {
    "低負荷": (0, 1, 2, 2, 0),
    "中負荷": (1, 2, 3, 3, 1),
    "高負荷": (2, 3, 4, 4, 2),
}
ADVICE = ("不需面談", "不需面談", "建議面談", "需要面談", "需要面談")
EXPECTED = (
    "不需處理，可從事一般工作。",
    "建議改變生活型態，注意工時的調整，至少每年追蹤一次。",
    "建議改變生活型態，考慮醫療協助，調整工作型態，至少每半年追蹤一次。",
    "建議尋求醫療協助及改變生活型態，需工作限制，至少每3個月追蹤一次。",
    "建議尋求醫療協助及改變生活型態，需工作限制，至少每1至3個月追蹤一次。",
)


def master(key, risk="低度", name="合成甲", identity=None):
    # Synthesize the underlying measurements, never supply V as an input.
    age, systolic, cholesterol = {
        "低度": (40, 120, 180), "中度": (70, 120, 180), "高度": (70, 160, 180),
        "極高": (70, 160, 300), "NA": (40, "未檢", 180),
    }[risk]
    return [key, name, "甲廠", "測試部", identity, "男", age, systolic, 80, cholesterol, 50, "從未吸菸", "合成病史"]


def form(key, hours=0, name="合成甲", identity=None, answers=LOW):
    return [key, name, identity, "乙廠", "其他部門", *answers, hours]


def write_source(path, headers, rows, second=False):
    book = Workbook()
    sheet = book.create_sheet("合成來源")
    book.active = 1
    if second:
        sheet.append(["SAMPLEID", "SDATE", *[f"{i:03}" for i in range(1, 20)]])
    sheet.append(headers)
    for row in rows:
        sheet.append(row)
    book.save(path)
    book.close()


def values(path):
    book = load_workbook(path, read_only=True)
    try:
        return list(book.active.values)
    finally:
        book.close()


class InterviewMatrixTests(unittest.TestCase):
    def test_all_fifteen_cases(self):
        for load, levels in MATRIX.items():
            for risk, level in zip(RISKS, levels):
                with self.subTest(load=load, risk=risk):
                    result = evaluate_interview(load, risk, matched=True)
                    self.assertIs(type(result.level), int)
                    self.assertEqual(result.level, level)
                    self.assertEqual(result.as_cells(), (load, risk, str(level), ADVICE[level], EXPECTED[level]))
                    self.assertEqual(result.provisional_zero, risk == "NA")
                    self.assertEqual(result.cardio_points, dict(zip(RISKS, [0, 1, 2, 2, 0]))[risk])

    def test_na_markers_only_score_if_matched_with_valid_workload(self):
        for marker in (None, "", " ", " 未檢 ", " na", "N/a ", "#n/a"):
            result = evaluate_interview("高負荷", marker, matched=True)
            self.assertEqual(result.as_cells(), ("高負荷", "NA", "2", "建議面談", EXPECTED[2]))
            self.assertTrue(result.provisional_zero)
            for load, matched in [(None, True), ("", True), ("未知", True), ("低負荷", False)]:
                blocked = evaluate_interview(load, marker, matched=matched)
                self.assertEqual(blocked.as_cells(), (None, "NA", None, None, None))
                self.assertIsNone(blocked.cardio_points)
                self.assertFalse(blocked.provisional_zero)
        for unknown in ("未定義", "0", "高風險", "None"):
            result = evaluate_interview("低負荷", unknown, matched=True)
            self.assertEqual(result.as_cells(), ("低負荷", unknown, None, None, None))
            self.assertFalse(result.provisional_zero)


class InterviewExcelTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.master = self.folder / "master.xlsx"
        self.forms = self.folder / "forms.xlsx"
        self.templates = {"總表": str(self.master), "過負荷原稿": str(self.forms)}
        self.analysis = registry.get("interview_recommendation")
        self.assertIsInstance(self.analysis, InterviewRecommendationAnalysis)
        self.assertEqual(self.analysis.required_templates, ("總表", "過負荷原稿"))

    def sources(self, roster, forms, *, hours=True):
        write_source(self.master, MASTER, roster)
        if hours:
            write_source(self.forms, FORMS + ["月加班工時"], forms, True)
        else:
            write_source(self.forms, FORMS, [row[:-1] for row in forms], True)

    def export(self):
        before = (self.master.read_bytes(), self.forms.read_bytes())
        logs, progress, summaries = [], [], []
        self.path = self.analysis.run(self.templates, str(self.folder), logs.append,
                                      lambda i, n: progress.append((i, n)), report_summary=summaries.append)
        self.assertEqual(before, (self.master.read_bytes(), self.forms.read_bytes()))
        self.assertRegex(self.path.name, r"^面談建議_\d{8}_\d{6}(_\d+)?\.xlsx$")
        self.logs = "\n".join(logs)
        self.summary, = summaries
        rows = values(self.path)[2:]
        total = len(rows)
        self.assertEqual(self.summary.total, total)
        self.assertEqual(self.summary.incomplete, sum(row[6] is None for row in rows))
        self.assertEqual(sum(self.summary.recommendations.values()) + self.summary.incomplete, total)
        self.assertEqual(sum(self.summary.matches.values()), total)
        self.assertEqual(progress, [(i, total) for i in range(1, total + 1)])
        return rows

    def test_full_matrix_format_and_text(self):
        people, forms, expected = [], [], []
        for load, hours in zip(MATRIX, [0, 45, 81]):
            for risk, level in zip(RISKS, MATRIX[load]):
                key = f"T{len(people):03}"
                people.append(master(key, risk))
                forms.append(form(key, hours))
                expected.append((load, risk, str(level), ADVICE[level], EXPECTED[level]))
        people.append(master("unmatched"))
        expected.append((None, "低度", None, None, None))
        self.sources(people, forms[::-1])
        rows = self.export()
        self.assertEqual([row[4:] for row in rows], expected)
        self.assertEqual(len(list(self.folder.glob("*.xlsx"))), 3)
        self.assertNotIn("待確認", self.logs)
        book = load_workbook(self.path)
        self.addCleanup(book.close)
        self.assertEqual(book.sheetnames, ["面談資料"])
        sheet = book.active
        self.assertEqual((sheet.max_row, sheet.max_column), (18, 9))
        self.assertEqual({str(r) for r in sheet.merged_cells.ranges}, {"A1:D1", "E1:I1"})
        self.assertEqual((sheet["A1"].value, sheet["E1"].value), ("基本資料", "面談評估結果與建議"))
        self.assertEqual(tuple(c.value for c in sheet[2]), (
            "員工編號", "員工姓名", "廠區", "部門", "工作負荷分級", "心血管風險分級",
            "風險等級", "面談建議", "健康管理措施",
        ))
        self.assertEqual(sheet.sheet_format.defaultRowHeight, 16.5)
        self.assertEqual([sheet.column_dimensions[col].width for col in "ABCDEFGHI"],
                         [9, 9, 7.25, 26.375, 13, 15.25, 9, 9, 71.625])
        self.assertEqual(str(sheet.page_setup.paperSize), "9")
        self.assertEqual(sheet.page_setup.orientation, "portrait")
        self.assertIsNone(sheet.freeze_panes)
        self.assertIsNone(sheet.auto_filter.ref)
        for row in sheet.rows:
            for c in row:
                if c.row == 1 and c.column not in (1, 5):
                    self.assertEqual((c.border.top.style, c.border.bottom.style), ("thin", "thin"))
                    if c.column in (4, 9):
                        self.assertEqual(c.border.right.style, "thin")
                    continue
                self.assertEqual((c.font.name, c.font.sz, c.font.bold), ("新細明體", 10, False))
                self.assertEqual(c.number_format, "@")
                self.assertEqual(c.alignment.vertical, "center")
                if c.column == 9 and c.row > 2:
                    self.assertIn(c.alignment.horizontal, ("left", "general"))
                    self.assertTrue(c.alignment.shrinkToFit)
                    self.assertNotIn("\n", c.value or "")
                else:
                    self.assertEqual(c.alignment.horizontal, "center")
                for side in (c.border.left, c.border.right, c.border.top, c.border.bottom):
                    self.assertEqual(side.style, "thin")
                color = None
                if c.row <= 2:
                    color = "F2F2F2"
                elif c.column in (5, 6, 8):
                    if c.value in ("中負荷", "中度", "建議面談"):
                        color = "D6DCE4"
                    elif c.value in ("高負荷", "高度", "極高", "需要面談"):
                        color = "FFFF00"
                if color:
                    self.assertEqual((c.fill.patternType, c.fill.fgColor.rgb[-6:]), ("solid", color))
                else:
                    self.assertIsNone(c.fill.patternType)

    def test_synthetic_728_row_distribution(self):
        pairs = [("低度", 0)] * 341 + [("中度", 0)] * 210 + [("高度", 0)] * 63 + [("高度", 45)] * 4
        pairs += [("NA", 0)] * 70 + [("NA", 45)] * 28 + [("NA", 81)] * 12
        self.sources([master(f"T{i}", risk) for i, (risk, _) in enumerate(pairs)],
                     [form(f"T{i}", hours) for i, (_, hours) in enumerate(pairs)])
        rows = self.export()
        self.assertEqual(len(rows), 728)
        self.assertEqual(Counter(r[6] for r in rows[:618]), {"0": 341, "1": 210, "2": 63, "3": 4})
        self.assertEqual(Counter(r[6] for r in rows[618:]), {"0": 70, "1": 28, "2": 12})
        self.assertEqual(Counter(r[6] for r in rows), {"0": 411, "1": 238, "2": 75, "3": 4})
        self.assertEqual(self.summary.recommendations, {"不需面談": 649, "建議面談": 75, "需要面談": 4})
        self.assertEqual((self.summary.na_count, self.summary.provisional_count), (110, 110))
        self.assertTrue(all(r[5] == "NA" and r[7] and r[8] for r in rows[618:]))
        self.assertEqual(self.logs.count("心血管風險為 NA 共 110 筆"), 1)

    def test_same_path_recalculation_overtime_and_its_exceptions(self):
        old_paths = []
        for hours, level in [(None, 1), (45, 2), (81, 3), (44.99, 1), (80, 2), (80.01, 3), (" ", 1)]:
            with self.subTest(hours=hours):
                self.sources([master("T", "中度")], [form("T", hours)], hours=hours is not None)
                row, = self.export()
                self.assertEqual(row[4:], (("低負荷", "中負荷", "高負荷")[level - 1], "中度", str(level),
                                          ADVICE[level], EXPECTED[level]))
                self.assertNotIn(self.path, old_paths)
                old_paths.append(self.path)
                if hours is None:
                    self.assertEqual(self.summary.overtime, {"缺欄補 0": 1})
                if hours == " ":
                    self.assertEqual(self.summary.overtime, {"空白補 0": 1})
                self.assertNotIn("心血管風險為 NA", self.logs)
        self.sources([master(str(i), "中度") for i in range(3)],
                     [form(str(i), h) for i, h in enumerate((-1, "未提供", "=81"))])
        rows = self.export()
        self.assertEqual([r[4:] for r in rows], [(None, "中度", None, None, None)] * 3)
        self.assertEqual(self.summary.overtime, {"工時異常": 3})
        self.assertIn("公式無可用快取", self.logs)
        self.assertIn("過負荷原稿第 5 列", self.logs)

    def test_agrees_with_standalone_reports_and_no_duplicate_outputs(self):
        p425 = ["總是"] + ["常常"] * 3 + ["有時候"] * 2
        w425 = ["嚴重"] * 3 + ["有時候"] * 4
        answers = [p425 + LOW[6:], LOW[:6] + w425 + LOW[13:], p425 + w425 + LOW[13:],
                   LOW[:12] + [NEVER] + LOW[13:], LOW]
        people = [master(f"T{i}", risk) for i, risk in enumerate(RISKS)]
        forms = [form(f"T{i}", answers=a) for i, a in enumerate(answers)]
        self.sources(people, forms[::-1], hours=False)
        rows = self.export()
        self.assertEqual(len(list(self.folder.glob("*.xlsx"))), 3)
        self.assertIn("過負荷原稿，已辨識第二列為表頭", self.logs)
        self.assertEqual(self.summary.overtime, {"缺欄補 0": 5})
        app = MainWindow.__new__(MainWindow)
        app.events = queue.Queue()
        app._worker(["interview_recommendation", "framingham_v1", "overload"], self.templates, str(self.folder))
        errors, warnings, summaries = list(app.events.queue)[-1][1]
        self.assertFalse(errors)
        self.assertTrue(warnings)
        self.assertEqual(len(summaries), 3)
        self.assertEqual(len(list(self.folder.glob("*.xlsx"))), 6)
        overload_path, = self.folder.glob("過負荷_*.xlsx")
        heart_path, = self.folder.glob("心血管風險_*.xlsx")
        second_path, = set(self.folder.glob("面談建議_*.xlsx")) - {self.path}
        self.assertEqual(values(second_path)[2:], rows)
        heart = values(heart_path)[1:]
        loads = values(overload_path)[1:][::-1]
        self.assertEqual((loads[0][28], loads[1][30], loads[2][28], loads[2][30]), (70, 60, 70, 60))
        self.assertEqual(loads[3][30], 14)
        self.assertIsNone(heart[-1][21])
        for row, v, aj in zip(rows, heart, loads, strict=True):
            self.assertEqual(row[4], aj[35])
            self.assertEqual(row[5], v[21] if v[21] is not None else "NA")
        self.assertEqual(rows[-1][5:], ("NA", "0", "不需面談", EXPECTED[0]))

    def test_paired_by_unique_normalized_key_only(self):
        roster = [
            master(" 00123 ", identity="合成證號甲"), [], master(123.0, name="良"),
            master("總表重複", "低度"), master("總表重複", "高度"),
            master("原稿重複", "中度"), master(None, "極高"), master("缺問卷", "NA"),
            master("同號異名"), master("同號異證", identity="合成證號甲"),
            master("同名不同號"), master("空白姓名", name=None), master("=字串", name="=非公式"),
        ]
        forms = [
            form("原稿重複", 0), form("原稿重複", 81), [], form("專屬原稿", 81),
            form("同號異名", name="合成乙"), form("同號異證", identity="合成證號乙"),
            form("總表重複", 45), form("123", 45, " 良 "), form("00123", 81),
            form("  ", 81), form("空白姓名"), form("=字串", name="=非公式"),
        ]
        self.sources(roster, forms)
        for path in (self.master, self.forms):
            book = load_workbook(path)
            for cell in book.active[book.active.max_row][:2]:
                cell.data_type = "s"
            book.save(path)
            book.close()
        rows = self.export()
        self.assertEqual([r[0] for r in rows], ["00123", "123", "總表重複", "總表重複", "原稿重複", None,
                                                 "缺問卷", "同號異名", "同號異證", "同名不同號", "空白姓名", "=字串"])
        self.assertEqual(rows[0][:5], ("00123", "合成甲", "甲廠", "測試部", "高負荷"))
        self.assertEqual(rows[1][4], "中負荷")
        self.assertEqual(rows[10][1:5], (None, "甲廠", "測試部", "低負荷"))
        self.assertEqual(rows[11][1], "=非公式")
        self.assertEqual(rows[11][4], "低負荷")
        book = load_workbook(self.path)
        self.assertEqual((book.active["A14"].data_type, book.active["B14"].data_type), ("s", "s"))
        book.close()
        for row, risk in zip(rows[2:10], ("低度", "高度", "中度", "極高", "NA", "低度", "低度", "低度")):
            self.assertEqual(row[4:], (None, risk, None, None, None))
        self.assertEqual(self.summary.matches, {"成功配對": 4, "缺工號": 1, "重複": 3, "衝突": 2, "未配對": 2})
        self.assertEqual(self.summary.only_forms, 1)
        self.assertEqual(self.summary.provisional_count, 0)
        self.assertIn("配對失敗 1 筆", self.summary.na_warning)
        for phrase in ("總表第 5～6 列工號重複", "過負荷原稿第 3～4 列工號重複", "第 6 列未列入總表名冊",
                       "過負荷原稿第 7 列", "過負荷原稿第 8 列", "面談資料第 9 列"):
            self.assertIn(phrase, self.logs)
        for private in ("合成甲", "合成乙", "合成證號", "00123", "合成病史", "原稿重複", "缺問卷", "專屬原稿"):
            self.assertNotIn(private, self.logs)

    def test_excel_errors_are_not_employee_keys(self):
        self.sources([master("#N/A", "中度"), master("#REF!", "NA")],
                     [form("#N/A", 81), form("#REF!", 45)])
        first, second = self.export()
        self.assertEqual(first[4:], (None, "中度", None, None, None))
        self.assertEqual(second[4:], (None, "NA", None, None, None))
        self.assertEqual(self.summary.matches, {"缺工號": 2})
        self.assertEqual(self.summary.provisional_count, 0)
        self.assertIn("工號為 Excel 錯誤", self.logs)

    def test_two_na_only_one_eligible_and_window_summary_once(self):
        self.sources([master("T1", "NA"), [], master("T2", "NA")],
                     [form("T1", 81), form("T2", 81, answers=[None] * 19)])
        first, second = self.export()
        self.assertEqual(first[4:], ("高負荷", "NA", "2", "建議面談", EXPECTED[2]))
        self.assertEqual(second[4:], (None, "NA", None, None, None))
        s = self.summary
        self.assertEqual((s.na_count, s.provisional_count, s.incomplete, s.missing_answers), (2, 1, 1, 1))
        self.assertIn("工作負荷無效 1 筆", s.na_warning)
        self.assertIn("面談資料第 3 列", self.logs)
        self.assertIn("面談資料第 4 列", self.logs)
        self.assertIn("第 4 列，*收縮壓", self.logs)
        self.assertEqual(self.logs.count("實際風險可能較高"), 1)
        app = MainWindow.__new__(MainWindow)
        app.events = queue.Queue()
        app.start, app.progress, app.progress_text = Mock(), Mock(), Mock()
        with patch("gui.main_window.messagebox") as dialogs:
            app._worker(["interview_recommendation"], self.templates, str(self.folder))
            self.assertFalse(dialogs.mock_calls)
            errors, warnings, summaries = list(app.events.queue)[-1][1]
            self.assertTrue(warnings)
            app._show_completion(errors, warnings, summaries)
            dialogs.showwarning.assert_called_once()
            self.assertEqual(len(dialogs.mock_calls), 1)
            message = dialogs.showwarning.call_args.args[1]
            self.assertEqual(message.count("心血管風險為 NA 共 2 筆，其中 1 筆"), 1)
            self.assertIn("實際風險可能較高", message)

    def test_missing_key_column_and_incomplete_answer(self):
        for side in ("總表", "過負荷原稿"):
            self.sources([master("T1")], [form("T1")])
            if side == "總表":
                write_source(self.master, MASTER[1:], [master("T1")[1:]])
            else:
                write_source(self.forms, FORMS[1:], [form("T1")[1:-1]])
            row, = self.export()
            self.assertEqual(row[4:], (None, "低度", None, None, None))
            self.assertIn(f"{side}缺少整欄「工號」", self.logs)
            self.assertIn(f"{side}缺少整欄「工號」，全部人員無法配對", self.summary.details[0])
        self.sources([master("T1")], [form("T1", answers=LOW[:12] + [None] + LOW[13:])])
        row, = self.export()
        self.assertEqual(row[4:], (None, "低度", None, None, None))
        self.assertEqual(self.summary.missing_answers, 1)
        self.assertIn("欄問卷缺答", self.logs)

    def test_unknown_risk_and_errors_are_not_na(self):
        self.sources([master("T1")], [form("T1")])
        with patch.object(framingham_v1, "calculate_risk_level", return_value="未定義"):
            row, = self.export()
        self.assertEqual(row[4:], ("低負荷", "未定義", None, None, None))
        self.assertIn("心血管分級未定義", self.logs)
        self.assertEqual(self.summary.na_count, 0)
        with patch.object(framingham_v1, "analyze_record", side_effect=RuntimeError("synthetic")):
            with self.assertRaises(RuntimeError):
                self.analysis.run(self.templates, self.folder)
        self.assertEqual(len(list(self.folder.glob("面談建議_*.xlsx"))), 1)

    def test_fatal_problems_and_isolation(self):
        for name in self.templates:
            with self.assertRaisesRegex(AnalysisError, name):
                self.analysis.run({k: v for k, v in self.templates.items() if k != name}, self.folder)
        self.sources([master("T1")], [form("T1")])
        app = MainWindow.__new__(MainWindow)
        app.events = queue.Queue()
        app._worker(["interview_recommendation", "framingham_v1"], {"總表": str(self.master)}, str(self.folder))
        errors, _, summaries = list(app.events.queue)[-1][1]
        self.assertEqual(len(errors), 1)
        self.assertIn("過負荷原稿", errors[0])
        self.assertEqual(len(summaries), 1)
        with patch.object(Workbook, "save", side_effect=OSError("disk full")):
            with self.assertRaisesRegex(AnalysisError, "無法儲存"):
                self.analysis.run(self.templates, self.folder)
        write_source(self.forms, FORMS + ["加班工時", "月加班工時"], [form("T1")])
        with self.assertRaisesRegex(AnalysisError, "多個加班工時"):
            self.analysis.run(self.templates, self.folder)
        write_source(self.forms, ["SAMPLEID", "SDATE"], [["A", "B"]])
        with self.assertRaisesRegex(AnalysisError, "表頭"):
            self.analysis.run(self.templates, self.folder)
        self.forms.write_bytes(b"invalid")
        with self.assertRaisesRegex(AnalysisError, "無法讀取"):
            self.analysis.run(self.templates, self.folder)
        self.assertFalse(list(self.folder.glob("面談建議_*.xlsx")))
