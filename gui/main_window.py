from __future__ import annotations
import queue,threading
from pathlib import Path
import tkinter as tk
from tkinter import filedialog,messagebox,ttk
from analyses.base_analysis import AnalysisSummary
from config.registry import registry
from core.exceptions import AnalysisError
from gui.help_window import HelpWindow, bulb_icon
TEMPLATES=("總表","肌肉骨骼原稿","過負荷原稿","中高齡原稿")
class MainWindow:
 def __init__(self,root:tk.Tk)->None:
  self.root=root;root.title("Excel 健檢分析工具");root.geometry("820x720");root.minsize(720,620);self.events:queue.Queue[tuple]=queue.Queue();self.paths={k:tk.StringVar(value="尚未選擇") for k in TEMPLATES};self.selected={a.key:tk.BooleanVar() for a in registry.all()};self.output=tk.StringVar();self.progress=tk.DoubleVar();self.progress_text=tk.StringVar(value="0%");self._build();root.after(100,self._poll)
 def _build(self)->None:
  outer=ttk.Frame(self.root,padding=12);outer.pack(fill="both",expand=True);ttk.Label(outer,text="Excel 健檢分析工具",font=("TkDefaultFont",18,"bold")).pack(pady=(0,10))
  files=ttk.LabelFrame(outer,text="模板檔案",padding=8);files.pack(fill="x")
  for i,name in enumerate(TEMPLATES):ttk.Label(files,text=name,width=16).grid(row=i,column=0,sticky="w");ttk.Label(files,textvariable=self.paths[name]).grid(row=i,column=1,sticky="w",padx=8);ttk.Button(files,text="選擇／重新選擇",command=lambda n=name:self._choose(n)).grid(row=i,column=2,padx=3);ttk.Button(files,text="清除",command=lambda n=name:self.paths[n].set("尚未選擇")).grid(row=i,column=3)
  files.columnconfigure(1,weight=1);checks=ttk.LabelFrame(outer,text="分析項目",padding=8);checks.pack(fill="x",pady=8)
  for i,a in enumerate(registry.all()):ttk.Checkbutton(checks,text=a.name,variable=self.selected[a.key]).grid(row=i//2,column=i%2,sticky="w",padx=8,pady=2)
  self.help_window: HelpWindow | None = None
  self.help_icon = bulb_icon(checks)
  self.help_button = ttk.Button(checks, text="計算說明", command=self._show_help, takefocus=True)
  if self.help_icon:
   self.help_button.configure(image=self.help_icon, compound="left")
  checks.columnconfigure(2, weight=1)
  self.help_button.grid(row=0, column=3, sticky="ne", padx=8, pady=2)
  self.help_button.bind("<Return>", self._show_help)
  self.root.bind("<F1>", self._show_help)
  # The grid knows its requested width only after Tk has measured the labels.
  checks.bind("<Configure>", lambda _: self.root.minsize(max(720, checks.winfo_reqwidth() + 24), 620))
  out=ttk.LabelFrame(outer,text="輸出位置",padding=8);out.pack(fill="x");ttk.Entry(out,textvariable=self.output).pack(side="left",fill="x",expand=True);ttk.Button(out,text="選擇資料夾",command=self._choose_output).pack(side="left",padx=5);self.start=ttk.Button(out,text="開始分析",command=self._start);self.start.pack(side="left")
  status=ttk.Frame(outer);status.pack(fill="x",pady=8);ttk.Progressbar(status,variable=self.progress,maximum=100).pack(side="left",fill="x",expand=True);ttk.Label(status,textvariable=self.progress_text,width=6).pack(side="left")
  logf=ttk.LabelFrame(outer,text="執行紀錄",padding=5);logf.pack(fill="both",expand=True);self.log=tk.Text(logf,height=14,state="disabled",wrap="word");scroll=ttk.Scrollbar(logf,command=self.log.yview);self.log.configure(yscrollcommand=scroll.set);self.log.pack(side="left",fill="both",expand=True);scroll.pack(side="right",fill="y")
 def _show_help(self, event=None):
  if self.help_window is None or not self.help_window.winfo_exists():
   keys = [k for k, v in self.selected.items() if v.get()]
   self.help_window = HelpWindow(self.root, keys)
  self.help_window.deiconify()
  self.help_window.lift()
  self.help_window.selector.focus_set()
  return "break"

 def _choose(self,name:str)->None:
  p=filedialog.askopenfilename(filetypes=[("Excel 活頁簿","*.xlsx")]);
  if p:self.paths[name].set(p);self._log(f"INFO：已載入{name}：{Path(p).name}")
 def _choose_output(self)->None:
  p=filedialog.askdirectory();
  if p:self.output.set(p)
 def _start(self)->None:
  keys=[k for k,v in self.selected.items() if v.get()]
  if not keys:return messagebox.showwarning("提醒","請至少選擇一項分析。")
  if not self.output.get():return messagebox.showwarning("提醒","請選擇輸出資料夾。")
  templates = {key: value.get() for key, value in self.paths.items() if value.get() != "尚未選擇"}
  self.start.state(["disabled"])
  self.progress.set(0)
  self.progress_text.set("0%")
  threading.Thread(target=self._worker, args=(keys, templates, self.output.get()), daemon=True).start()
 def _worker(self,keys:list[str],templates:dict[str,str],output:str)->None:
  errors = []
  summaries: list[AnalysisSummary] = []
  warnings = False
  for position, key in enumerate(keys):
   analysis = registry.get(key)
   self.events.put(("log", f"INFO：開始執行：{analysis.name}"))
   had_warning = False

   def log(message: str) -> None:
    nonlocal had_warning
    had_warning |= message.startswith("WARNING：")
    if not message.startswith(("INFO：", "WARNING：", "ERROR：")):
     message = f"INFO：{message}"
    self.events.put(("log", message))

   def progress(done: int, total: int) -> None:
    fraction = done / total if total else 1
    self.events.put(("progress", (position + fraction) / len(keys) * 100))

   try:
    path = analysis.run(templates, output, log, progress, report_summary=summaries.append)
   except AnalysisError as exc:
    errors.append(f"{analysis.name}：{exc}")
    log(f"ERROR：{errors[-1]}")
   except Exception as exc:
    errors.append(f"{analysis.name}：未預期錯誤（{type(exc).__name__}）")
    log(f"ERROR：{errors[-1]}")
   else:
    warnings |= had_warning
    log(f"INFO：輸出檔案：{path}")
   progress(1, 1)
  self.events.put(("done", (errors, warnings, summaries)))

 def _show_completion(self, errors: list[str], warnings: bool, summaries: list[AnalysisSummary]) -> None:
  self.start.state(["!disabled"])
  self.progress.set(100)
  self.progress_text.set("100%")
  sections = []
  if summaries:
   total = sum(summary.total for summary in summaries)
   complete = sum(summary.complete for summary in summaries)
   sections.append(
    "分析完成，已輸出 Excel。\n"
    f"總資料筆數：{total} 筆\n完整計算：{complete} 筆\n計算不完整：{total - complete} 筆"
   )
   sections.extend("\n".join(summary.details) for summary in summaries if summary.details)
  if warnings:
   sections.append("部分資料存在異常，無法計算的欄位已留白。請查看執行紀錄。")
  if errors:
   sections.append("以下分析無法完成：\n" + "\n".join(errors))
   messagebox.showerror("完成（含錯誤）", "\n\n".join(sections))
  elif warnings:
   messagebox.showwarning("完成（含警示）", "\n\n".join(sections))
  else:
   messagebox.showinfo("完成", "\n\n".join(sections) or "所有分析已完成。")
 def _poll(self)->None:
  try:
   while True:
    kind,value=self.events.get_nowait()
    if kind=="log":self._log(value)
    elif kind=="progress":self.progress.set(value);self.progress_text.set(f"{value:.0f}%")
    elif kind=="done":self._show_completion(*value)
  except queue.Empty:pass
  self.root.after(100,self._poll)
 def _log(self,text:str)->None:self.log.configure(state="normal");self.log.insert("end",text+"\n");self.log.see("end");self.log.configure(state="disabled")
