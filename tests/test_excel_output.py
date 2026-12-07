import tempfile,unittest
from pathlib import Path
from unittest.mock import patch
try:
 from openpyxl import Workbook,load_workbook
except ImportError:
 Workbook=load_workbook=None
from analyses.framingham_v1 import FraminghamV1Analysis,OUTPUT_HEADERS
from core.exceptions import AnalysisError
@unittest.skipIf(Workbook is None,"openpyxl 未安裝")
class Integration(unittest.TestCase):
 def test_complete_workflow_and_styles(self):
  with tempfile.TemporaryDirectory() as d:
   source=Path(d)/"source.xlsx";wb=Workbook();ws=wb.active;headers=["工號","姓名","廠別","部門","性別","年齡","*收縮壓","*舒張壓","*膽固醇","HDL-C","*抽菸","既往病史"];ws.append(headers)
   cases=[("1","正常男性","A","部","男",40,120,80,180,50,"從未吸菸",""),("2","正常女性","A","部","女",40,120,80,180,50,"從未吸菸",""),("3","高風險男性","A","部","男",70,170,105,300,30,"有","糖尿病"),("4","高風險女性","A","部","女",70,170,105,300,30,"有","糖尿病"),("5","字串數值","A","部","男","50","140 ","90","240","34","有",""),("6","部分未檢","A","部","女",50,"未檢",80,200,50,"從未吸菸","")]
   for row in cases:ws.append(row)
   wb.save(source);before=source.read_bytes();logs=[];out=FraminghamV1Analysis().run({"總表":str(source)},d,logs.append);self.assertEqual(source.read_bytes(),before)
   result=load_workbook(out);sheet=result.active;self.assertEqual(sheet.max_column,23);self.assertEqual(tuple(c.value for c in sheet[1]),OUTPUT_HEADERS)
   for row in sheet.iter_rows():
    for c in row:self.assertEqual(c.font.name,"標楷體");self.assertEqual(c.font.sz,10);self.assertEqual(c.alignment.horizontal,"center");self.assertEqual(c.alignment.vertical,"center")
   self.assertEqual(sheet["A1"].fill.fgColor.rgb[-6:],"F2F2F2");self.assertEqual(sheet.cell(4,22).fill.fgColor.rgb[-6:],"FF0000");self.assertEqual(sheet.cell(4,23).fill.fgColor.rgb[-6:],"FFFF00");self.assertTrue(any("未檢" not in x and "無法轉換" in x for x in logs))


@unittest.skipIf(Workbook is None, "openpyxl 未安裝")
class PartialFraminghamIntegrationTests(unittest.TestCase):
    headers = ("工號", "姓名", "廠別", "部門", "性別", "年齡", "*收縮壓", "*舒張壓", "*膽固醇", "HDL-C", "*抽菸", "既往病史")
    normal = ("001", "測試", "一廠", "生產部", "男", 40, 120, 80, 180, 50, "從未吸菸", "糖尿病")

    def _write(self, path, rows):
        book = Workbook()
        for row in rows:
            book.active.append(row)
        book.save(path)

    def _read(self, path):
        book = load_workbook(path, read_only=True)
        try:
            return list(book.active.values)
        finally:
            book.close()

    def test_missing_hdl_and_blood_pressure_keep_independent_scores(self):
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "input.xlsx"
            no_hdl = (*self.normal[:2], None, "\t ", *self.normal[4:9], None, *self.normal[10:])
            no_systolic = (*self.normal[:6], None, *self.normal[7:])
            no_smoking = (*self.normal[:10], " \n", None)
            self._write(source, [
                ["員工健康總表"], self.headers, no_hdl, [" \u3000\t"], no_systolic, no_smoking, self.normal,
            ])
            original = source.read_bytes()
            logs, summaries = [], []
            target = FraminghamV1Analysis().run(
                {"總表": str(source)}, folder, logs.append, report_summary=summaries.append,
            )
            self.assertEqual(source.read_bytes(), original)
            headers, hdl, pressure, smoking, normal = self._read(target)
            self.assertEqual(headers, OUTPUT_HEADERS)
            self.assertEqual(hdl[2:4], (None, None))
            self.assertIsNone(hdl[9])
            self.assertEqual(hdl[12:], (1, 0, 0, None, 0, 2, None, None, "4%", None, None))
            self.assertIsNone(pressure[6])
            self.assertEqual(pressure[12:], (1, None, 0, 0, 0, 2, None, None, "4%", None, None))
            self.assertEqual(smoking[10:12], (None, "無"))
            self.assertEqual(smoking[16:21], (None, 0, None, None, "4%"))
            self.assertEqual(normal[12:21], (1, 0, 0, 0, 0, 2, 3, "5%", "4%"))
            self.assertEqual((summaries[0].total, summaries[0].incomplete, summaries[0].general_warnings), (4, 3, 2))
            messages = "\n".join(logs)
            self.assertIn("已辨識第二列為表頭", messages)
            self.assertIn("第 3 列，廠別資料空白", messages)
            self.assertIn("第 3 列，部門資料空白", messages)
            self.assertIn("第 5 列，*收縮壓", messages)
            self.assertNotIn("第 4 列", messages)
            self.assertNotIn("糖尿病", messages)

    def test_missing_history_and_age_headers_never_supply_default_scores(self):
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "input.xlsx"
            columns = [index for index, name in enumerate(self.headers) if name not in ("年齡", "既往病史")]
            self._write(source, [
                [self.headers[index] for index in columns],
                [self.normal[index] for index in columns],
            ])
            logs = []
            result = FraminghamV1Analysis().run({"總表": str(source)}, folder, logs.append)
            _, row = self._read(result)
            self.assertEqual(row[5], None)
            self.assertEqual(row[11:], (None, None, 0, 0, 0, 0, None, None, None, None, None, None))
            self.assertIn("缺少表頭「既往病史」", "\n".join(logs))

    def test_first_recognized_header_wins_without_combining_rows(self):
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "input.xlsx"
            first = (*self.headers[:9], None, *self.headers[10:])
            self._write(source, [first, self.headers, self.normal])
            logs = []
            result = FraminghamV1Analysis().run({"總表": str(source)}, folder, logs.append)
            self.assertIn("已辨識第一列為表頭", "\n".join(logs))
            self.assertIn("缺少表頭「HDL-C」", "\n".join(logs))
            self.assertIsNone(self._read(result)[-1][15])

    def test_invalid_or_unrecognized_sources_stop_export(self):
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "input.xlsx"
            self._write(source, [["工作表標題"], ["姓名", "工號", "一般資料", "A023", "550", "60"]])
            with self.assertRaisesRegex(AnalysisError, "無法可靠辨識為表頭"):
                FraminghamV1Analysis().run({"總表": str(source)}, folder)
            source.write_bytes(b"invalid Excel")
            with self.assertRaisesRegex(AnalysisError, "Excel 無法讀取"):
                FraminghamV1Analysis().run({"總表": str(source)}, folder)
            self.assertEqual(list(Path(folder).glob("*.xlsx")), [source])

    def test_failed_save_does_not_report_completion_or_leave_partial_output(self):
        with tempfile.TemporaryDirectory() as folder:
            source = Path(folder) / "input.xlsx"
            self._write(source, [self.headers, self.normal])
            summaries = []
            with patch.object(Workbook, "save", side_effect=OSError("disk full")):
                with self.assertRaisesRegex(AnalysisError, "Excel 無法儲存"):
                    FraminghamV1Analysis().run({"總表": str(source)}, folder, report_summary=summaries.append)
            self.assertFalse(summaries)
            self.assertEqual(list(Path(folder).glob("*.xlsx")), [source])
