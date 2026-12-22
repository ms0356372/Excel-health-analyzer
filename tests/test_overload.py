"""Synthetic workbooks using the original and output header text independently."""
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree
from zipfile import ZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

from analyses.overload import OVERTIME_HEADERS, OverloadAnalysis
from analyses.overload_scoring import QUESTIONS, classify, parse_overtime, score_questionnaire
from config.registry import registry
from core.exceptions import AnalysisError


SOURCE = """流水號碼
體檢日期
病歷號碼
身分證號
姓名
出生日期
性別
公司代碼
公司名稱
廠別
部門
課別
輪班別
工號
填寫時間
1.你常覺得疲勞嗎?
2. 你常覺得身體上體力透支嗎?
3. 你常覺得情緒上心力交瘁嗎?
4. 你常會覺得"我快要撐不下去了"嗎?
5. 你常覺得精疲力竭嗎?
6. 你常常覺得虛弱，好像快要生病了嗎?
1. 你的工作會令人情緒上心力交瘁嗎？
2. 你的工作會讓你覺得快要累垮了嗎?
3. 你的工作會讓你覺得挫折嗎?
4. 工作一整天之後，你覺得精疲力竭嗎?
5. 上班之前只要想到又要工作一整天，你就覺得沒力嗎?
6. 上班時你會覺得每一刻都很難熬嗎?
7. 不工作的時候，你有足夠的精力陪朋友或家人嗎?(反向題)
1. 不規則的工作：對預定之工作排程或工作內容經常性變更或無法預料、常屬於事前臨時通知狀況等。如工作時間安排，常為前一天或當日才被告知之情況。
2. 經常出差的工作：經常性出差，其具有時差、無法休憩、休息或適當住宿、長距離自行開車或往返兩地而無法恢復疲憊狀況等。
3. 異常溫度環境：於低溫、高溫、高溫與低溫間交替、有明顯溫差之環境或場所間出入等。
4. 噪音場所：（工作時須配戴安全防護具，例如：耳塞、耳罩…)超過80分貝的噪音環境作暴露。
5. 有時差性的工作：超過5小時以上的時差、於不同環境變更頻率頻繁等。
6. 伴隨精神緊張的工作：日常工作處於高壓力狀態，如經常負責會威脅自己或他人生命、財產的危險性工作、處理高危險物質、需在一定期間內完成困難工作或處理客戶重大衝突或複雜的勞資糾紛等工作。""".splitlines()

TEMPLATE = """編號
證號
名稱
廠區
部門
課別
班別
性別
1.你常覺得疲勞嗎?
2.你常覺得身體上體力透支嗎?
3.你常覺得情緒上心力交瘁嗎?
4.你常會覺得，「我快要撐不下去了」嗎?
5.你常覺得精疲力竭嗎?
6.你常常覺得虛弱，好像快要生病了嗎?
1.你的工作會令人情緒上心力交瘁嗎？
2.你的工作會讓你覺得快要累垮了嗎?
3.你的工作會讓你覺得挫折嗎?
4.工作一整天之後，你覺得精疲力竭嗎?
5.上班之前只要想到又要工作一整天，你就覺得沒力嗎?
6.上班時你會覺得每一刻都很難熬嗎?
7.不工作的時候，你有足夠的精力陪朋友或家人嗎?
1.不規則的工作：對預定之工作排程或工作內容經常性變更或無法預料、常屬於事前臨時通知狀況等。如工作時間安排，常為前一天或當日才被告知之情況。
2.經常出差的工作：經常性出差，其具有時差、無法休憩、休息或適當住宿、長距離自行開車或往返兩地而無法恢復疲憊狀況等。
3.異常溫度環境：於低溫、高溫、高溫與低溫間交替、有明顯溫差之環境或場所間出入等。
4.噪音場所：超過80分貝的噪音環境暴露(例: FAC部門，CUP棟1F冰水主機、空壓機區域、鼓風機房、廠務設施(Cg/2柱)、PCW機房…等，工作時須配戴安全防護具，例如：耳塞、耳罩…)。
5.有時差性的工作：超過5小時以上的時差、於不同環境變更頻率頻繁等。
6.日常工作處於高壓力狀態，如經常負責會威脅自己或他人生命、財產的危險性工作、處理高危險物質、需在一定期間內完成困難工作、處理客戶重大衝突或複雜的勞資糾紛等工作。
加班工時
個人相關總平均分數
個人分級
工作相關總平均分數
工作分級
工作型態
工作型態分級
加班工時分級
工作負荷程度
填寫人
填寫時間""".splitlines()

CODES = ["SAMPLEID", "SDATE", *[f"CODE{i}" for i in range(13)], *[f"{i:03}" for i in range(1, 20)]]
NEVER = "從未或幾乎從未"
LOW = [NEVER] * 6 + ["非常輕微"] * 3 + [NEVER] * 3 + ["總是"] + ["否"] * 6
MEDIUM = ["有時候"] * 6 + ["有一些"] * 3 + ["有時候"] * 4 + ["是"] * 2 + ["否"] * 4
TIME = "00202601011234567890123"
BASIC = ["流水測試", "1150101", "病歷測試", "00007", "合成姓名", "0870101", "女",
         "代碼", "公司", "一廠", "部門甲", "課別乙", "是", "00123", TIME]


class ScoringTests(unittest.TestCase):
    def test_all_answers_including_reverse_and_zero(self):
        for index, (freq, severity) in enumerate(zip(
            ["總是", "常常", "有時候", "不常", NEVER],
            ["很嚴重", "嚴重", "有一些", "輕微", "非常輕微"],
        )):
            score = 100 - 25 * index
            answers = [freq] * 6 + [severity] * 3 + [freq] * 4 + ["是"] * 6
            result = score_questionnaire(dict(zip(QUESTIONS, answers)))
            self.assertEqual((result.personal, result.work, result.patterns, result.status),
                             (score, (6 * score + 100 - score) // 7, 6, "已完成"))
            for i in range(13):
                single = LOW.copy()
                single[i] = " " + answers[i].replace("不", "不") + " "
                q = score_questionnaire(dict(zip(QUESTIONS, single)))
                self.assertEqual(q.personal if i < 6 else q.work,
                                 (100 - score if i == 12 else score) // (6 if i < 6 else 7))

    def test_thresholds_and_partial_results(self):
        fatigue = ["輕微", "中度", "中度", "嚴重"]
        self.assertEqual([classify(n, 0, 0, 0)[0] for n in (49, 50, 70, 71)], fatigue)
        self.assertEqual([classify(0, n, 0, 0)[1] for n in (44, 45, 60, 61)], fatigue)
        self.assertEqual([classify(0, 0, 0, n)[3] for n in (0, 44.99, 45, 80, 80.01)],
                         ["低負荷", "低負荷", "中負荷", "中負荷", "高負荷"])
        for n in range(7):
            answers = LOW[:13] + ["是"] * n + ["否"] * (6 - n)
            self.assertEqual(score_questionnaire(dict(zip(QUESTIONS, answers))).patterns, n)
            level = "低負荷" if n < 2 else "中負荷" if n < 4 else "高負荷"
            self.assertEqual(classify(0, 0, n, 0)[2::2], (level, level))
        for i in range(4):
            values = [100, 100, 6, 90]
            values[i] = None
            self.assertIsNone(classify(*values)[-1])

    def test_overtime_parsing(self):
        for value in (None, "", "  \t"):
            self.assertEqual(parse_overtime(value).source, "空白補 0")
        for value in ("-2", True, "1-2", "未提供", "1e999", "45分鐘", "8小時/週", float("nan"), float("inf")):
            result = parse_overtime(value)
            self.assertIsNone(result.hours)
            self.assertEqual(result.source, "工時異常")
        for value, expected in ((0, 0), ("0", 0), ("45小時", 45), (45.5, 45.5), (" 80.01 ", 80.01)):
            result = parse_overtime(value)
            self.assertEqual((result.hours, result.source), (expected, "原稿工時"))


class OverloadExcelTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.folder = directory.name
        self.source = Path(directory.name) / "synthetic.xlsx"
        self.analysis = registry.get("overload")
        self.assertIsInstance(self.analysis, OverloadAnalysis)
        self.templates = {"過負荷原稿": str(self.source)}

    def write(self, headers, rows, codes=False):
        book = Workbook()
        book.active.title = "忽略"
        sheet = book.create_sheet("測試問卷")
        book.active = 1
        if codes:
            sheet.append(CODES)
        sheet.append(headers)
        for row in rows:
            sheet.append(row)
        book.save(self.source)
        book.close()

    def export(self):
        original = self.source.read_bytes()
        self.logs, summaries, progress = [], [], []
        path = self.analysis.run(self.templates, self.folder, self.logs.append,
                                 lambda i, n: progress.append((i, n)), report_summary=summaries.append)
        self.assertEqual(self.source.read_bytes(), original)
        self.assertRegex(path.name, r"^過負荷_\d{8}_\d{6}(_\d+)?\.xlsx$")
        self.summary, = summaries
        self.messages = "\n".join(self.logs)
        book = load_workbook(path)
        self.addCleanup(book.close)
        self.assertEqual(book.sheetnames, ["工作負荷"])
        self.sheet = book.active
        self.assertEqual(self.sheet.max_column, 38)
        header, *rows = self.sheet.values
        self.assertEqual(list(header), TEMPLATE)
        self.assertEqual(progress, [(i, len(rows)) for i in range(1, len(rows) + 1)])
        self.assertEqual(self.summary.total, len(rows))
        self.assertEqual(self.summary.incomplete, sum(row[35] is None for row in rows))
        return rows

    def test_second_header_no_hours_unanswered_and_privacy(self):
        self.write(SOURCE + ["填寫人"], [
            BASIC + LOW + ["不取用"], [" \t"], BASIC + [None] * 19 + ["不取用"],
            BASIC[:13] + [None, None] + LOW + ["不取用"], [None, None, "病歷測試"],
        ], codes=True)
        low, blank, no_id, other = self.export()
        self.assertEqual(low[:8], ("00123", "00007", "合成姓名", "一廠", "部門甲", "課別乙", "是", "女"))
        self.assertEqual(list(low[8:27]), LOW)
        self.assertEqual(low[27:], (0, 0, "輕微", 0, "輕微", 0, "低負荷", "低負荷", "低負荷", "00123", TIME))
        self.assertEqual(blank[27:], (0, None, None, None, None, None, None, "低負荷", None, "00123", TIME))
        self.assertEqual((no_id[0], no_id[35:]), (None, ("低負荷", None, None)))
        self.assertEqual(other[:27], (None,) * 27)
        self.assertEqual(self.summary.questionnaires, {"已完成": 2, "未填答": 2})
        self.assertEqual(self.summary.overtime, {"缺欄補 0": 4})
        self.assertIn("已辨識第二列為表頭", self.messages)
        self.assertIn("測試問卷", self.messages)
        self.assertIn("第 6～7 列", self.messages)
        self.assertEqual(self.messages.count("缺欄補 0"), 1)
        self.assertEqual(self.messages.count("個人與工作平均分數無條件捨去小數後分級，加班工時保留原值"), 1)
        for text in ("合成姓名", "00007", "病歷測試", "00123", "第 4 列", NEVER):
            self.assertNotIn(text, self.messages)

    def test_integer_averages_and_template_styles(self):
        personal = ["總是"] + ["常常"] * 3 + ["有時候"] * 2
        work = ["嚴重"] * 3 + ["有時候"] * 4
        combined = personal + work + LOW[13:]
        high = combined.copy()
        high[4], high[6] = "常常", "很嚴重"
        self.write(SOURCE + ["加班工時"], [
            BASIC + answers + [0] for answers in (
                LOW, personal + LOW[6:], LOW[:6] + work + LOW[13:], combined, high, [None] * 19,
            )
        ])
        rows = self.export()
        self.assertIn("已辨識第一列為表頭", self.messages)
        self.assertEqual([r[28:32] for r in rows[1:5]], [
            (70, "中度", 0, "輕微"), (0, "輕微", 60, "中度"),
            (70, "中度", 60, "中度"), (75, "嚴重", 64, "嚴重"),
        ])
        self.assertEqual([r[35] for r in rows], ["低負荷", "中負荷", "中負荷", "中負荷", "高負荷", None])
        sheet = self.sheet
        self.assertIsNone(sheet.freeze_panes)
        self.assertIsNone(sheet.auto_filter.ref)
        for i, cell in enumerate(sheet[1], 1):
            self.assertEqual(sheet.column_dimensions[get_column_letter(i)].width, 9)
            if i in (30, 32, 34, 35, 36):
                self.assertEqual(cell.fill.fgColor.rgb[-6:], "FF0000" if i == 36 else "FFFF00")
            else:
                self.assertIsNone(cell.fill.fill_type)
        for row in sheet.rows:
            for c in row:
                self.assertEqual((c.font.name, c.font.sz), ("新細明體", 12))
                self.assertEqual((c.alignment.vertical, c.alignment.horizontal), ("center", "general"))
        for address in ("AJ2", "AJ7"):
            self.assertIsNone(sheet[address].fill.fill_type)
        self.assertEqual(sheet["AJ3"].fill.fgColor.rgb[-6:], "D6DCE4")
        self.assertEqual(sheet["AJ6"].fill.fgColor.rgb[-6:], "FFFF00")
        for col in ("AC", "AE", "AG"):
            cell = sheet[col + "5"]
            self.assertEqual((cell.data_type, cell.number_format), ("n", "0"))
            self.assertIs(type(cell.value), int)
        for col in ("A", "B", "AK", "AL"):
            self.assertEqual(sheet[col + "5"].data_type, "s")

    def test_reordered_columns_invalid_answers_and_missing_reverse(self):
        headers = SOURCE + ["月加班時數"]
        headers[18] = "4.你常會覺得，「我快要撐不下去了」嗎？"
        headers[27] = "7.不工作的時候，你有足夠的精力陪朋友或家人嗎"
        answers = BASIC + MEDIUM + ["45小時"]
        answers[4] = None
        rows = [answers]
        for col, value in [(27, None), (15, "敏感原始文字"), (33, "不明"), (20, "=原始文字")]:
            row = answers.copy()
            row[col] = value
            rows.append(row)
        self.write(headers[::-1], [row[::-1] for row in rows])
        book = load_workbook(self.source)
        book.active.cell(6, len(headers) - 20).data_type = "s"
        book.save(self.source)
        book.close()
        full, partial, invalid, unknown, text = self.export()
        self.assertEqual(list(full[8:27]), MEDIUM)
        self.assertEqual(full[27:], (45, 50, "中度", 50, "中度", 2, "中負荷", "中負荷", "中負荷", "00123", TIME))
        self.assertEqual(partial[28:36], (50, "中度", None, None, 2, "中負荷", "中負荷", None))
        self.assertEqual(invalid[8], "敏感原始文字")
        self.assertEqual(invalid[28:32], (None, None, 50, "中度"))
        self.assertEqual(unknown[32:36], (None, None, "中負荷", None))
        self.assertEqual(text[13], "=原始文字")
        self.assertEqual(self.sheet["N6"].data_type, "s")
        self.assertEqual(self.summary.questionnaires, {"已完成": 1, "資料不完整": 4})
        self.assertNotIn("敏感原始文字", self.messages)
        self.assertEqual(self.messages.count("「姓名」"), 1)

    def test_hours_values_blank_error_formula_and_source_counts(self):
        values = [0, 44.99, 45, 45.5, "45小時", 80, "80.01", 81, None, "  ", -1,
                  "未提供", "1～2", "#DIV/0!", "=12+34"]
        self.write(SOURCE + ["加班工時"], [BASIC + LOW + [v] for v in values] + [[None] * 34 + ["=1"]], codes=True)
        rows = self.export()
        self.assertEqual([r[27] for r in rows], [0, 44.99, 45, 45.5, 45, 80, 80.01, 81, 0, 0] + [None] * 6)
        self.assertEqual([r[35] for r in rows], ["低負荷"] * 2 + ["中負荷"] * 4 + ["高負荷"] * 2
                         + ["低負荷"] * 2 + [None] * 6)
        self.assertTrue(all(r[34] == r[35] for r in rows))
        self.assertEqual(self.summary.overtime, {"原稿工時": 8, "空白補 0": 2, "工時異常": 6})
        self.assertEqual(self.summary.questionnaires, {"已完成": 15, "未填答": 1})
        self.assertEqual(self.sheet["AB9"].data_type, "n")
        for warning in ("第 11～12 列", "空白補 0", "第 13 列", "負數", "Excel 錯誤", "第 17～18 列", "公式無可用快取"):
            self.assertIn(warning, self.messages)

    def test_formula_with_cache_is_original(self):
        self.write(SOURCE + ["加班時數"], [BASIC + LOW + ["=80+1"]])
        with ZipFile(self.source) as archive:
            parts = {name: archive.read(name) for name in archive.namelist()}
        sheet = "xl/worksheets/sheet2.xml"
        xml = ElementTree.fromstring(parts[sheet])
        xml.find(".//{*}c[@r='AI2']/{*}v").text = "81"
        parts[sheet] = ElementTree.tostring(xml, encoding="utf-8")
        with ZipFile(self.source, "w") as archive:
            for name, data in parts.items():
                archive.writestr(name, data)
        row, = self.export()
        self.assertEqual((row[27], row[35]), (81, "高負荷"))
        self.assertEqual(self.summary.overtime, {"原稿工時": 1})

    def test_hour_aliases_unrelated_and_uncertain_period(self):
        for name in OVERTIME_HEADERS:
            with self.subTest(name=name):
                self.write(SOURCE + [name, "週加班時數"], [BASIC + LOW + [45.5, 99]])
                row, = self.export()
                self.assertEqual((row[27], row[35]), (45.5, "中負荷"))
        self.write(SOURCE + ["週工時", "正常工時", "總工時", "加班工時分級"], [BASIC + LOW + [99] * 4])
        row, = self.export()
        self.assertEqual((row[27], row[35]), (0, "低負荷"))
        for name in ("近三個月加班總時數", "每週加班工時", "加班分鐘數"):
            self.write(SOURCE + [name], [BASIC + LOW + [90]])
            row, = self.export()
            self.assertEqual((row[27], row[34], row[35]), (None, None, None))
            self.assertEqual(self.summary.overtime, {"工時異常": 1})
            self.assertIn("無法確認月加班工時", self.messages)

    def test_missing_question_header_and_basic_fields(self):
        self.write(SOURCE[15:-1] + ["填寫人"], [LOW[:-1] + ["不同內容"], [None] * 18 + ["只填此欄"]])
        partial, blank = self.export()
        self.assertEqual(partial[28:], (0, "輕微", 0, "輕微", None, None, "低負荷", None, None, None))
        self.assertIsNone(partial[0])
        self.assertIsNone(blank[35])
        self.assertEqual(self.summary.questionnaires, {"資料不完整": 2})
        self.assertEqual(self.messages.count("缺少表頭「工號」"), 1)
        self.assertIn("缺少表頭「伴隨精神緊張的工作」", self.messages)
        self.write(["填寫時間"] + SOURCE[15:], [[TIME] + LOW])
        record, = self.export()
        self.assertEqual((record[0], record[35:]), (None, ("低負荷", None, TIME)))

    def test_duplicates_give_actual_locations(self):
        for extra, columns in (
            ([SOURCE[15]], ("P", "AI")), ([SOURCE[15] + "另一欄"], ("P", "AI")),
            (["加班工時", "加班工時"], ("AI", "AJ")),
            (["加班工時", "每月加班時數"], ("AI", "AJ")),
        ):
            with self.subTest(extra=extra):
                self.write(SOURCE + extra, [BASIC + LOW])
                logs = []
                with self.assertRaises(AnalysisError):
                    self.analysis.run(self.templates, self.folder, logs.append)
                for col in columns:
                    self.assertIn(f"{col}欄", "\n".join(logs))
                self.assertIn(extra[-1], "\n".join(logs))
        self.assertFalse(list(Path(self.folder).glob("過負荷_*.xlsx")))

    def test_fatal_errors_and_atomic_save(self):
        with self.assertRaisesRegex(AnalysisError, "過負荷原稿"):
            self.analysis.run({}, self.folder)
        self.source.write_bytes(b"not an Excel workbook")
        with self.assertRaisesRegex(AnalysisError, "無法讀取"):
            self.analysis.run(self.templates, self.folder)
        for rows in ([BASIC + LOW], [["其他"], SOURCE, BASIC + LOW]):
            self.write(CODES, rows)
            with self.assertRaisesRegex(AnalysisError, "無法可靠辨識"):
                self.analysis.run(self.templates, self.folder)
        self.write(SOURCE, [BASIC + LOW])
        summaries = []
        with patch.object(Workbook, "save", side_effect=OSError("disk full")):
            with self.assertRaisesRegex(AnalysisError, "無法儲存"):
                self.analysis.run(self.templates, self.folder, report_summary=summaries.append)
        self.assertFalse(summaries)
        self.assertFalse(list(Path(self.folder).glob("過負荷_*.xlsx")))
        self.export()
        self.export()
        self.assertEqual(len(list(Path(self.folder).glob("過負荷_*.xlsx"))), 2)
