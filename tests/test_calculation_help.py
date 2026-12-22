import queue
import tempfile
import threading
import time
import tkinter as tk
import unittest
from pathlib import Path
from tkinter import ttk
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from analyses import framingham_v1, middle_aged
from analyses.overload_scoring import FREQUENCY, QUESTIONS, REVERSE, SEVERITY
from config.registry import registry
from gui.calculation_help import GUIDES, NOT_CONFIGURED, initial_key
from gui.main_window import MainWindow


class CalculationHelpTests(unittest.TestCase):
    def test_selection_priority(self):
        self.assertEqual(initial_key([]), "overload")
        self.assertEqual(initial_key(["middle_aged"]), "middle_aged")
        self.assertEqual(initial_key(["musculoskeletal", "overload", "middle_aged"]), "overload")
        self.assertEqual(initial_key(["framingham_v1", "middle_aged"]), "framingham_v1")
        self.assertEqual(set(GUIDES), {"overload", "middle_aged", "framingham_v1", "interview_recommendation"})

    def test_interview_help(self):
        guide = GUIDES["interview_recommendation"]()
        for phrase in ("NA 在面談中暫以 0 分計算", "F 保留 NA", "NA 不代表已評估為低度", "配對失敗"):
            self.assertIn(phrase, guide.important)
        for phrase in ("總表為主名冊", "各出現一次", "無條件捨去", "保留小數", "0 小時", "極高併 2 分"):
            self.assertIn(phrase, guide.method)
        self.assertIn("不自動作成人事或適工決定", guide.notes)
        for phrase in ("極高 → 4 需要面談", "NA → 2 建議面談", "至少每1至3個月追蹤一次。"):
            self.assertIn(phrase, guide.details)

    def test_overload_summary_and_scores(self):
        guide = GUIDES["overload"]()
        for phrase in ("院內模板", "無條件捨去", "425 ÷ 6 = 70.83… → 70 分，中度", "425 ÷ 7 = 60.71… → 60 分，中度",
                       "加班工時保留原值"):
            self.assertIn(phrase, guide.important)
        for phrase in ("第 7 題反向計分", "超過 80 小時高負荷", "空白時按 0 小時", "實際加班可能較高",
                       "無法辨識的工時", "填寫人使用工號", "最高等級"):
            self.assertIn(phrase, guide.method + guide.notes)
        for scores in (FREQUENCY, SEVERITY, REVERSE):
            self.assertIn("、".join(f"{key}＝{val}" for key, val in scores.items()), guide.details)

    def test_existing_rules_in_guides(self):
        middle = GUIDES["middle_aged"]()
        for start, end in [(7, 37), (38, 42), (43, 46), (47, 49)]:
            self.assertIn(f"{start}～{end} {middle_aged.calculate_work_ability_level(end)}", middle.method)
        for phrase in ("冒號", "頓號", "同一關鍵字只算一次", "5 項以上＝1", "10～12"):
            self.assertIn(phrase, middle.details)
        for answer in middle_aged.QUESTION4_SCORE_MAP:
            self.assertIn(f"{answer}＝{middle_aged.calculate_question4_score(answer)}", middle.details)

        guide = GUIDES["framingham_v1"]()
        male, female = guide.details.split("【女性】")
        for sex, text in (("男", male), ("女", female)):
            for score in range(0, 14):
                self.assertIn(f"{score}＝{framingham_v1.calculate_total_risk(sex, score)}", text)
            for age in (0, 35, 40, 45, 50, 55):
                self.assertIn(f"{age}～{age + 4 if age else 34}＝{framingham_v1.calculate_age_score(sex, age)}、", text)
        self.assertIn("130～未滿 140＝1", male)
        self.assertIn("＜120＝-3", female)
        self.assertIn("45～未滿 50＝1", female)
        for phrase in ("<1%", "≥53%", "≥27%", "10%～20% 中度", "超過 30% 極高"):
            self.assertIn(phrase, guide.details)

    def test_multi_selection_isolation_and_gui_summary(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "input.xlsx"
            workbook = Workbook()
            workbook.active.append(["工號", "姓名"])
            workbook.active.append(["00123", "匿名"])
            workbook.save(path)
            workbook.close()
            app = MainWindow.__new__(MainWindow)
            app.events = queue.Queue()
            app._worker(["musculoskeletal", "overload"], {"過負荷原稿": str(path)}, folder)
            events = list(app.events.queue)
            self.assertEqual(events[-1][0], "done")
            errors, warnings, summaries = events[-1][1]
            self.assertEqual(len(errors), 1)
            self.assertIn("肌肉骨骼", errors[0])
            self.assertTrue(warnings)
            self.assertEqual(len(list(Path(folder).glob("過負荷_*.xlsx"))), 1)
            self.assertEqual(summaries[0].incomplete, 1)
            self.assertIn("資料不完整 1 筆", "\n".join(summaries[0].details))


class HelpWindowTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        try:
            cls.root = tk.Tk()
        except tk.TclError as error:
            raise unittest.SkipTest(f"無可用 Tk 顯示環境：{error}") from error
        cls.addClassCleanup(cls.root.destroy)
        cls.app = MainWindow(cls.root)
        cls.root.geometry("720x620")
        cls.root.update()

    def test_larger_controls_preserve_help_button(self):
        style = ttk.Style(self.root)
        old_font = style.lookup("TCheckbutton", "font")
        try:
            style.configure("TCheckbutton", font=("TkDefaultFont", 20))
            self.root.update()
            button = self.app.help_button
            self.assertGreaterEqual(button.winfo_width(), button.winfo_reqwidth())
            self.assertLessEqual(button.winfo_x() + button.winfo_width(), button.master.winfo_width())
        finally:
            style.configure("TCheckbutton", font=old_font)
            self.root.update()

    def test_open_once_switch_and_reopen_without_input(self):
        app = self.app
        paths = {k: v.get() for k, v in app.paths.items()}
        with patch.object(app, "_worker", side_effect=AssertionError("不可開始分析")):
            app.help_button.invoke()
            self.root.update()
            window = app.help_window
            self.assertTrue(window.winfo_viewable())
            self.assertEqual(window.title(), "計算說明與注意事項")
            self.assertIsNone(window.grab_current())
            self.assertEqual(window.selector.get(), "過負荷")
            self.assertEqual(str(window.selector.cget("state")), "readonly")
            self.assertEqual(str(window.content.cget("state")), "disabled")
            self.assertEqual(tuple(window.selector.cget("values")), tuple(a.name for a in registry.all()))
            self.assertTrue(window.content.tag_ranges("important"))
            self.assertIn("無條件捨去", window.content.get("1.0", "end"))
            self.assertNotIn("頻率正向", window.content.get("1.0", "end"))
            window.toggle.invoke()
            self.root.update()
            self.assertIn("頻率正向", window.content.get("1.0", "end"))
            window.toggle.invoke()
            app.help_button.invoke()
            self.assertIs(app.help_window, window)
            for index, item in enumerate(registry.all()):
                window.selector.current(index)
                window.selector.event_generate("<<ComboboxSelected>>")
                self.root.update()
                text = window.content.get("1.0", "end-1c")
                if item.key in GUIDES:
                    for label in ("使用模板", "計算方式", "注意事項", item.required_templates[0]):
                        self.assertIn(label, text)
                else:
                    self.assertEqual(text, NOT_CONFIGURED)
                    self.assertFalse(window.toggle.winfo_ismapped())
            self.assertFalse(any(v.get() for v in app.selected.values()))
            self.assertEqual({k: v.get() for k, v in app.paths.items()}, paths)
            self.assertEqual(app.progress.get(), 0)
            self.assertEqual(app.output.get(), "")
            window.close_button.invoke()
            self.assertFalse(window.winfo_exists())
            app.selected["middle_aged"].set(True)
            app.help_button.invoke()
            self.root.update()
            self.assertIsNot(window, app.help_window)
            self.assertEqual(app.help_window.selector.get(), "中高齡")
            app.help_window.destroy()
            app.selected["middle_aged"].set(False)

    def test_button_with_and_without_image(self):
        button = self.app.help_button
        self.assertTrue(button.cget("image"))
        self.assertTrue(button.winfo_viewable())
        self.assertLessEqual(button.winfo_x() + button.winfo_width(), button.master.winfo_width())
        self.assertTrue(button.bind("<Return>"))
        self.assertTrue(self.root.bind("<F1>"))
        with patch("gui.main_window.bulb_icon", return_value=None):
            top = tk.Toplevel(self.root)
            self.addCleanup(top.destroy)
            fallback = MainWindow(top)
            top.update()
            self.assertEqual(fallback.help_button.cget("text"), "計算說明")
            fallback.help_button.invoke()
            self.assertTrue(fallback.help_window.winfo_exists())

    def test_start_with_only_overload_template(self):
        app = self.app
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "synthetic.xlsx"
            wb = Workbook()
            wb.active.append(["工號", "身分證號", "姓名", "廠別", "部門", "課別", "輪班別", "性別", "填寫時間", *QUESTIONS])
            wb.active.append(["001", "000", "合成", "甲", "乙", "丙", "日", "女", "0100",
                              *(["有時候"] * 6 + ["有一些"] * 3 + ["有時候"] * 4 + ["否"] * 6)])
            wb.save(path)
            wb.close()
            app.paths["過負荷原稿"].set(str(path))
            app.output.set(folder)
            app.selected["overload"].set(True)
            try:
                with patch("gui.main_window.messagebox") as dialogs:
                    app.start.invoke()
                    deadline = time.monotonic() + 10
                    while not dialogs.mock_calls and time.monotonic() < deadline:
                        self.root.update()
                        time.sleep(0.01)
                    dialogs.showinfo.assert_called_once()
                    self.assertEqual(len(dialogs.mock_calls), 1)
                    message = dialogs.showinfo.call_args.args[1]
                    for phrase in ("19 題已完成 1 筆", "可分級 1 筆", "缺欄 1", "工時異常 0"):
                        self.assertIn(phrase, message)
                self.assertEqual(app.progress.get(), 100)
                self.assertNotIn("disabled", app.start.state())
                output, = Path(folder).glob("過負荷_*.xlsx")
                book = load_workbook(output)
                self.assertEqual(book.active["AJ2"].value, "中負荷")
                book.close()
            finally:
                app.paths["過負荷原稿"].set("尚未選擇")
                app.output.set("")
                app.selected["overload"].set(False)
                app.progress.set(0)

    def test_interview_alone_warns_once_on_gui_thread_after_saving(self):
        app = self.app
        with tempfile.TemporaryDirectory() as folder:
            base = Path(folder)
            for name, columns, data in (
                ("總表", ["工號", "姓名", "廠別", "部門"], ["T", "合成", "甲", "乙"]),
                ("過負荷原稿", ["工號", "姓名", *QUESTIONS],
                 ["T", "合成", *(["有時候"] * 6 + ["有一些"] * 3 + ["有時候"] * 4 + ["否"] * 6)]),
            ):
                wb = Workbook()
                wb.active.append(columns)
                wb.active.append(data)
                path = base / f"{name}.xlsx"
                wb.save(path)
                wb.close()
                app.paths[name].set(str(path))
            app.output.set(folder)
            app.selected["interview_recommendation"].set(True)
            warnings = []

            def on_warning(title, message):
                warnings.append((threading.current_thread(), message, list(base.glob("面談建議_*.xlsx"))))

            try:
                app.help_button.invoke()
                self.root.update()
                window = app.help_window
                self.assertEqual(window.selector.get(), "面談建議")
                self.assertIn("總表、過負荷原稿", window.content.get("1.0", "end"))
                window.toggle.invoke()
                self.assertIn("需工作限制，至少每1至3個月追蹤一次。", window.content.get("1.0", "end"))
                window.destroy()
                with patch("gui.main_window.messagebox") as dialogs:
                    dialogs.showwarning.side_effect = on_warning
                    app.start.invoke()
                    deadline = time.monotonic() + 10
                    while not dialogs.mock_calls and time.monotonic() < deadline:
                        self.root.update()
                        time.sleep(0.01)
                    self.assertEqual(len(dialogs.mock_calls), 1)
                (thread, message, files), = warnings
                self.assertIs(thread, threading.main_thread())
                self.assertEqual(message.count("心血管風險為 NA 共 1 筆，其中 1 筆"), 1)
                self.assertEqual(len(list(base.glob("*.xlsx"))), 3)
                output, = files
                book = load_workbook(output)
                self.assertEqual([c.value for c in book.active[3][4:8]], ["中負荷", "NA", "1", "不需面談"])
                book.close()
                self.assertEqual(app.progress.get(), 100)
                self.assertNotIn("disabled", app.start.state())
            finally:
                for name in ("總表", "過負荷原稿"):
                    app.paths[name].set("尚未選擇")
                app.output.set("")
                app.selected["interview_recommendation"].set(False)
                app.progress.set(0)
                app.progress_text.set("0%")
