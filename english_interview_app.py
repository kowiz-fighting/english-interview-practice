import base64
import ctypes
import glob
import json
import os
import random
import re
import subprocess
import time
import tkinter as tk
import webbrowser
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from datetime import datetime
from tkinter import messagebox, ttk
from urllib.parse import quote


PROJECT_DIR = Path(__file__).resolve().parent
DATA_FILE = PROJECT_DIR / "english_interview_questions.json"
EXPRESSION_FILE = PROJECT_DIR / "english_expression_blocks.json"
EXPRESSION_SOURCE = PROJECT_DIR / "保研英语面试题目分类与万能表达块.docx"

COLORS = {
    "红色重点": "#d32f2f",
    "蓝色重点": "#1565c0",
    "绿色重点": "#2e7d32",
    "紫色重点": "#8e24aa",
}


def enable_high_dpi():
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except (AttributeError, OSError):
        pass


class EnglishInterviewApp:
    def __init__(self, root):
        self.root = root
        self.root.title("保研英语面试练习库")
        self.root.geometry("1400x900")
        self.root.minsize(1100, 700)
        self.root.option_add("*Font", ("SimSun", 12))
        self.root.option_add("*TButton.Font", ("SimSun", 12))
        self.records = []
        self.current_index = None
        self.speech_process = None
        self.answer_hidden = False
        self.keyword_mode = False
        self.dirty = False

        self.setup_style()
        self.build_ui()
        self.load_records()
        if not self.records:
            self.import_project_records(show_message=False)
        self.refresh_list()
        self.new_record()
        self.root.protocol("WM_DELETE_WINDOW", self.close)

    def setup_style(self):
        style = ttk.Style(self.root)
        if "clam" in style.theme_names():
            style.theme_use("clam")
        style.configure("App.TFrame", background="#f4f6f8")
        style.configure("Card.TLabelframe", background="#ffffff", bordercolor="#d9e0e7")
        style.configure("Card.TLabelframe.Label", background="#ffffff", foreground="#243447",
                        font=("SimSun", 12, "bold"))
        style.configure("Title.TLabel", background="#1f4e79", foreground="white",
                        font=("SimSun", 20, "bold"))
        style.configure("Subtitle.TLabel", background="#1f4e79", foreground="#dbeafe",
                        font=("SimSun", 10))
        style.configure("Toolbar.TFrame", background="#1f4e79")
        style.configure("TButton", padding=(12, 7), font=("SimSun", 11))
        style.configure("Primary.TButton", background="#2f75b5", foreground="white")
        style.map("Primary.TButton", background=[("active", "#245a8d")])
        style.configure("TEntry", padding=4)
        style.configure("TCombobox", padding=3)
        style.configure("TCheckbutton", padding=3)
        style.configure("TLabel", foreground="#263238")
        style.configure("Status.TLabel", background="#e8eef5", foreground="#40566d", padding=6)

    def build_ui(self):
        self.root.configure(background="#f4f6f8")
        header = ttk.Frame(self.root, style="Toolbar.TFrame", padding=(22, 16))
        header.pack(fill="x")
        ttk.Label(header, text="保研英语面试练习库", style="Title.TLabel").pack(anchor="w")
        ttk.Label(header, text="整理问题 · 标注重点 · 朗读练习", style="Subtitle.TLabel").pack(anchor="w", pady=(3, 0))
        self.stats_var = tk.StringVar(value="题库统计：准备中")
        ttk.Label(header, textvariable=self.stats_var, style="Subtitle.TLabel").pack(anchor="e")

        toolbar = ttk.Frame(self.root, style="App.TFrame", padding=(18, 12, 18, 8))
        toolbar.pack(fill="x")

        ttk.Label(toolbar, text="搜索").pack(side="left")
        self.search_var = tk.StringVar()
        search = ttk.Entry(toolbar, textvariable=self.search_var, width=24)
        search.pack(side="left", padx=(6, 12))
        self.search_var.trace_add("write", lambda *_: self.refresh_list())

        ttk.Label(toolbar, text="分类").pack(side="left")
        self.filter_var = tk.StringVar(value="全部")
        self.filter_box = ttk.Combobox(toolbar, textvariable=self.filter_var,
                                       state="readonly", width=16)
        self.filter_box.pack(side="left", padx=6)
        self.filter_box.bind("<<ComboboxSelected>>", lambda event: self.refresh_list())

        ttk.Label(toolbar, text="掌握").pack(side="left", padx=(10, 0))
        self.filter_mastery_var = tk.StringVar(value="全部")
        self.filter_mastery_box = ttk.Combobox(toolbar, textvariable=self.filter_mastery_var,
                                               state="readonly", width=10,
                                               values=["全部", "未掌握", "练习中", "已掌握"])
        self.filter_mastery_box.pack(side="left", padx=6)
        self.filter_mastery_box.bind("<<ComboboxSelected>>", lambda event: self.refresh_list())

        ttk.Label(toolbar, text="难度").pack(side="left", padx=(6, 0))
        self.filter_difficulty_var = tk.StringVar(value="全部")
        self.filter_difficulty_box = ttk.Combobox(toolbar, textvariable=self.filter_difficulty_var,
                                                  state="readonly", width=8,
                                                  values=["全部", "简单", "普通", "困难"])
        self.filter_difficulty_box.pack(side="left", padx=6)
        self.filter_difficulty_box.bind("<<ComboboxSelected>>", lambda event: self.refresh_list())

        self.only_important_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(toolbar, text="只看重点题", variable=self.only_important_var,
                        command=self.refresh_list).pack(side="left", padx=6)

        ttk.Button(toolbar, text="开始模拟面试", command=self.start_mock_interview,
                   style="Primary.TButton").pack(side="right", padx=8)
        ttk.Button(toolbar, text="万能表达库", command=self.open_expression_library).pack(side="right", padx=8)

        ttk.Button(toolbar, text="新建问答", command=self.new_record,
                   style="Primary.TButton").pack(side="right")
        ttk.Button(toolbar, text="导入项目题目", command=self.import_project_records).pack(side="right", padx=8)

        main = ttk.PanedWindow(self.root, orient="horizontal")
        main.pack(fill="both", expand=True, padx=18, pady=(0, 12))

        left = ttk.Labelframe(main, text="题库列表", style="Card.TLabelframe", padding=10)
        main.add(left, weight=1)
        list_frame = ttk.Frame(left)
        list_frame.pack(fill="both", expand=True, pady=6)
        self.listbox = tk.Listbox(list_frame, activestyle="dotbox", exportselection=False,
                                  font=("SimSun", 12), selectbackground="#d9eaf7",
                                  selectforeground="#1f2937", relief="flat", bd=0)
        self.listbox.pack(side="left", fill="both", expand=True)
        scrollbar = ttk.Scrollbar(list_frame, command=self.listbox.yview)
        scrollbar.pack(side="right", fill="y")
        self.listbox.config(yscrollcommand=scrollbar.set)
        self.listbox.bind("<<ListboxSelect>>", self.select_record)

        right = ttk.Frame(main, style="App.TFrame", padding=(12, 0, 0, 0))
        main.add(right, weight=4)
        meta = ttk.Labelframe(right, text="问答信息", style="Card.TLabelframe", padding=10)
        meta.pack(fill="x")
        ttk.Label(meta, text="分类").pack(side="left")
        self.category_var = tk.StringVar()
        ttk.Entry(meta, textvariable=self.category_var, width=22).pack(side="left", padx=8)
        ttk.Label(meta, text="题型").pack(side="left")
        self.question_type_var = tk.StringVar(value="常见题")
        ttk.Combobox(meta, textvariable=self.question_type_var, state="readonly", width=11,
                     values=["必答题", "常见题", "追问题", "专业题", "开放题"]).pack(side="left", padx=6)
        ttk.Label(meta, text="难度").pack(side="left")
        self.difficulty_var = tk.StringVar(value="普通")
        ttk.Combobox(meta, textvariable=self.difficulty_var, state="readonly", width=8,
                     values=["简单", "普通", "困难"]).pack(side="left", padx=6)
        ttk.Label(meta, text="掌握").pack(side="left")
        self.mastery_var = tk.StringVar(value="未掌握")
        ttk.Combobox(meta, textvariable=self.mastery_var, state="readonly", width=9,
                     values=["未掌握", "练习中", "已掌握"]).pack(side="left", padx=6)
        self.important_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(meta, text="重点题", variable=self.important_var).pack(side="left", padx=6)
        ttk.Label(meta, text="来源").pack(side="left")
        self.source_var = tk.StringVar(value="手动输入")
        ttk.Label(meta, textvariable=self.source_var, foreground="#607d8b").pack(side="left", padx=8)
        ttk.Label(meta, text="问题与答案将作为一组保存").pack(side="left")

        speech_box = ttk.Labelframe(right, text="朗读控制", style="Card.TLabelframe", padding=(10, 7))
        speech_box.pack(fill="x", pady=(12, 0))
        ttk.Button(speech_box, text="朗读问题", command=lambda: self.speak(self.question),
                   style="Primary.TButton").pack(side="left")
        ttk.Button(speech_box, text="朗读答案", command=lambda: self.speak(self.answer),
                   style="Primary.TButton").pack(side="left", padx=6)
        ttk.Button(speech_box, text="停止朗读", command=self.stop_speech).pack(side="left")
        ttk.Button(speech_box, text="隐藏答案", command=self.toggle_answer_visibility).pack(side="left", padx=(10, 0))
        ttk.Button(speech_box, text="关键词模式", command=self.toggle_keyword_mode).pack(side="left", padx=6)
        ttk.Button(speech_box, text="按句朗读答案", command=lambda: self.speak_sentences(self.answer)).pack(side="left")
        ttk.Label(speech_box, text="语速").pack(side="left", padx=(22, 5))
        self.rate_var = tk.IntVar(value=0)
        tk.Scale(speech_box, from_=-5, to=5, orient="horizontal", variable=self.rate_var,
                 length=150, showvalue=True, highlightthickness=0, bd=0,
                 bg="#ffffff", activebackground="#2f75b5").pack(side="left")
        ttk.Button(speech_box, text="保存当前问答", command=self.save_current,
                   style="Primary.TButton").pack(side="right")

        review_box = ttk.Labelframe(right, text="练习与资料信息", style="Card.TLabelframe", padding=(10, 7))
        review_box.pack(fill="x", pady=(10, 0))
        ttk.Label(review_box, text="自评分数").pack(side="left")
        self.score_var = tk.StringVar(value="未评分")
        ttk.Combobox(review_box, textvariable=self.score_var, state="readonly", width=8,
                     values=["未评分", "1 分", "2 分", "3 分", "4 分", "5 分"]).pack(side="left", padx=5)
        ttk.Label(review_box, text="练习次数").pack(side="left", padx=(12, 0))
        self.practice_count_var = tk.StringVar(value="0")
        ttk.Label(review_box, textvariable=self.practice_count_var, foreground="#607d8b").pack(side="left", padx=5)
        ttk.Label(review_box, text="最近练习").pack(side="left", padx=(12, 0))
        self.last_practiced_var = tk.StringVar(value="未练习")
        ttk.Label(review_box, textvariable=self.last_practiced_var, foreground="#607d8b").pack(side="left", padx=5)
        ttk.Label(review_box, text="复盘备注").pack(side="left", padx=(12, 0))
        self.review_note_var = tk.StringVar()
        ttk.Entry(review_box, textvariable=self.review_note_var, width=28).pack(side="left", padx=5)
        ttk.Label(review_box, text="资料结构").pack(side="left", padx=(12, 0))
        self.source_section_var = tk.StringVar(value="未标注")
        ttk.Label(review_box, textvariable=self.source_section_var, foreground="#607d8b").pack(side="left", padx=5)
        self.needs_customization_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(review_box, text="需按院校修改", variable=self.needs_customization_var).pack(side="right")

        editors = ttk.Frame(right, style="App.TFrame")
        editors.pack(fill="both", expand=True)
        editors.columnconfigure(0, weight=1)
        editors.rowconfigure(0, weight=1)
        editors.rowconfigure(1, weight=3)
        self.question = self.create_editor(editors, "问题", row=0, text_height=4)
        self.answer = self.create_editor(editors, "答案", row=1, text_height=10)

        self.status_var = tk.StringVar(value="准备就绪")
        ttk.Label(self.root, textvariable=self.status_var, style="Status.TLabel", anchor="w").pack(fill="x")

    def create_editor(self, parent, title, row=None, text_height=8):
        box = ttk.Labelframe(parent, text=title, style="Card.TLabelframe", padding=10)
        if row is None:
            box.pack(fill="both", expand=True, pady=(12, 0))
        else:
            box.grid(row=row, column=0, sticky="nsew", pady=(12, 0))
        mark_bar = ttk.Frame(box)
        mark_bar.pack(side="bottom", fill="x", pady=(3, 0))
        frame = ttk.Frame(box)
        frame.pack(fill="both", expand=True)
        editor = tk.Text(frame, wrap="word", undo=True, font=("Times New Roman", 14), height=text_height,
                         relief="flat", bd=0, padx=10, pady=8, insertwidth=2)
        editor.pack(side="left", fill="both", expand=True)
        scroll = ttk.Scrollbar(frame, command=editor.yview)
        scroll.pack(side="right", fill="y")
        editor.config(yscrollcommand=scroll.set)
        for name, color in COLORS.items():
            editor.tag_configure(name, foreground=color)
        editor.tag_configure("answer_mask", foreground="#ffffff", background="#ffffff")
        editor.tag_configure("font_en", font=("Times New Roman", 14))
        editor.tag_configure("font_cn", font=("SimSun", 14))
        editor.bind("<KeyRelease>", lambda _event, e=editor: self.on_editor_change(e))
        editor.bind("<<Paste>>", lambda _event, e=editor: self.on_editor_change(e))
        editor.bind("<<Cut>>", lambda _event, e=editor: self.on_editor_change(e))

        label_text = "问题重点标注：" if title == "问题" else "答案重点标注："
        ttk.Label(mark_bar, text=label_text).pack(side="left")
        for name in COLORS:
            ttk.Button(mark_bar, text=name, command=lambda n=name, e=editor: self.mark(e, n)).pack(side="left", padx=2)
        ttk.Button(mark_bar, text="取消标注", command=lambda e=editor: self.unmark(e)).pack(side="left", padx=2)
        ttk.Button(mark_bar, text="查询单词意思", command=lambda e=editor: self.lookup_selected_word(e)).pack(side="right", padx=6)
        ttk.Button(mark_bar, text="朗读选中单词", command=lambda e=editor: self.speak_selected_word(e)).pack(side="right")
        return editor

    def expression_table_rows(self):
        if not EXPRESSION_SOURCE.exists():
            return []
        namespace = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        with zipfile.ZipFile(EXPRESSION_SOURCE) as package:
            xml = package.read("word/document.xml")
        root = ET.fromstring(xml)
        body = root.find(namespace + "body")
        current_category = None
        records = []
        for child in body:
            if child.tag == namespace + "p":
                text = "".join(node.text or "" for node in child.iter(namespace + "t")).strip()
                if re.match(r"表达块\s*\d+：", text):
                    current_category = text.split("：", 1)[1].strip()
            elif child.tag == namespace + "tbl" and current_category:
                rows = []
                for row in child.findall(namespace + "tr"):
                    cells = []
                    for cell in row.findall(namespace + "tc"):
                        value = "".join(node.text or "" for node in cell.iter(namespace + "t"))
                        cells.append(re.sub(r"\s+", " ", value).strip())
                    if len(cells) >= 3:
                        rows.append(cells)
                for row in rows[1:]:
                    if row[1]:
                        records.append({
                            "category": current_category,
                            "order": row[0],
                            "expression": row[1],
                            "translation": row[2],
                            "usage": "来自万能表达块文档",
                            "source_file": EXPRESSION_SOURCE.name,
                        })
        return records

    def load_expression_records(self):
        if EXPRESSION_FILE.exists():
            try:
                with EXPRESSION_FILE.open("r", encoding="utf-8") as file:
                    return json.load(file)
            except (OSError, ValueError):
                pass
        records = self.expression_table_rows()
        with EXPRESSION_FILE.open("w", encoding="utf-8") as file:
            json.dump(records, file, ensure_ascii=False, indent=2)
        return records

    def open_expression_library(self):
        self.expression_records = self.load_expression_records()
        window = tk.Toplevel(self.root)
        self.expression_window = window
        window.title("保研英语万能表达库")
        window.geometry("1180x720")
        window.configure(background="#f4f6f8")
        ttk.Label(window, text="万能表达库", style="Title.TLabel").pack(fill="x")
        ttk.Label(window, text="按表达类型保存和复习面试中可复用的短语与句型",
                  style="Subtitle.TLabel").pack(fill="x", padx=20, pady=(0, 10))
        expression_toolbar = ttk.Frame(window, style="App.TFrame", padding=(16, 0, 16, 10))
        expression_toolbar.pack(fill="x")
        ttk.Label(expression_toolbar, text="搜索表达").pack(side="left")
        self.expression_search_var = tk.StringVar()
        expression_search = ttk.Entry(expression_toolbar, textvariable=self.expression_search_var, width=32)
        expression_search.pack(side="left", padx=8)
        self.expression_search_var.trace_add("write", lambda *_: self.refresh_expression_phrases())
        self.expression_stats_var = tk.StringVar()
        ttk.Label(expression_toolbar, textvariable=self.expression_stats_var,
                  foreground="#607d8b").pack(side="right")

        panes = ttk.PanedWindow(window, orient="horizontal")
        panes.pack(fill="both", expand=True, padx=16, pady=(0, 12))
        category_frame = ttk.Labelframe(panes, text="表达类型", style="Card.TLabelframe", padding=8)
        phrase_frame = ttk.Labelframe(panes, text="表达短语", style="Card.TLabelframe", padding=8)
        detail_frame = ttk.Labelframe(panes, text="表达内容", style="Card.TLabelframe", padding=10)
        panes.add(category_frame, weight=1)
        panes.add(phrase_frame, weight=2)
        panes.add(detail_frame, weight=3)

        self.expression_categories = tk.Listbox(category_frame, font=("SimSun", 12), relief="flat", bd=0,
                                                selectbackground="#d9eaf7")
        self.expression_categories.pack(fill="both", expand=True)
        self.expression_categories.bind("<<ListboxSelect>>", self.select_expression_category)
        phrase_list_frame = ttk.Frame(phrase_frame)
        phrase_list_frame.pack(fill="both", expand=True)
        self.expression_phrases = tk.Listbox(
            phrase_list_frame, font=("Times New Roman", 13), relief="flat", bd=0,
            selectbackground="#d9eaf7", selectforeground="#1f2937")
        self.expression_phrases.pack(side="left", fill="both", expand=True)
        phrase_scroll = ttk.Scrollbar(phrase_list_frame, command=self.expression_phrases.yview)
        phrase_scroll.pack(side="right", fill="y")
        self.expression_phrases.config(yscrollcommand=phrase_scroll.set)
        self.expression_phrases.bind("<<ListboxSelect>>", self.select_expression_phrase)
        self.expression_phrases.bind("<Double-Button-1>", lambda _event: self.read_expression())

        ttk.Label(detail_frame, text="类型").pack(anchor="w")
        self.expression_category_var = tk.StringVar()
        ttk.Entry(detail_frame, textvariable=self.expression_category_var).pack(fill="x", pady=(2, 8))
        ttk.Label(detail_frame, text="英文表达").pack(anchor="w")
        self.expression_text = tk.Text(detail_frame, height=5, wrap="word", font=("Times New Roman", 14),
                                       relief="flat", padx=8, pady=6)
        self.expression_text.pack(fill="x", pady=(2, 8))
        ttk.Label(detail_frame, text="中文翻译").pack(anchor="w")
        self.expression_translation_var = tk.StringVar()
        ttk.Entry(detail_frame, textvariable=self.expression_translation_var).pack(fill="x", pady=(2, 8))
        ttk.Label(detail_frame, text="适用场景").pack(anchor="w")
        self.expression_usage_var = tk.StringVar()
        ttk.Entry(detail_frame, textvariable=self.expression_usage_var).pack(fill="x", pady=(2, 8))
        ttk.Label(detail_frame, text="来源").pack(anchor="w")
        self.expression_source_var = tk.StringVar()
        ttk.Label(detail_frame, textvariable=self.expression_source_var,
                  foreground="#607d8b").pack(anchor="w", pady=(2, 8))
        buttons = ttk.Frame(detail_frame)
        buttons.pack(fill="x", pady=(8, 0))
        ttk.Button(buttons, text="添加表达", command=self.add_expression).pack(side="left")
        ttk.Button(buttons, text="保存新增表达", command=self.save_new_expression,
                   style="Primary.TButton").pack(side="left", padx=6)
        ttk.Button(buttons, text="朗读表达", command=self.read_expression,
                   style="Primary.TButton").pack(side="left", padx=6)
        ttk.Button(buttons, text="朗读选中单词", command=lambda: self.speak_selected_word(self.expression_text)).pack(side="left")
        ttk.Button(buttons, text="查询单词意思", command=lambda: self.lookup_selected_word(self.expression_text)).pack(side="left", padx=6)
        ttk.Button(buttons, text="停止朗读", command=self.stop_speech).pack(side="left")
        ttk.Button(buttons, text="保存修改", command=self.save_expression).pack(side="left", padx=6)
        ttk.Button(buttons, text="从 Word 重新导入", command=self.reimport_expressions).pack(side="left", padx=8)

        self.refresh_expression_categories()

    def refresh_expression_categories(self):
        categories = []
        for record in self.expression_records:
            if record.get("category") not in categories:
                categories.append(record.get("category"))
        self.expression_categories.delete(0, tk.END)
        for category in categories:
            count = sum(1 for record in self.expression_records if record.get("category") == category)
            self.expression_categories.insert(tk.END, "{0} ({1})".format(category, count))
        if categories:
            self.expression_categories.selection_set(0)
            self.select_expression_category()

    def select_expression_category(self, _event=None):
        selection = self.expression_categories.curselection()
        if not selection:
            return
        category = self.expression_categories.get(selection[0]).rsplit(" (", 1)[0]
        self.expression_category_selected = category
        self.refresh_expression_phrases()

    def refresh_expression_phrases(self):
        if not hasattr(self, "expression_phrases"):
            return
        category = getattr(self, "expression_category_selected", "")
        keyword = self.expression_search_var.get().strip().lower()
        self.expression_phrases.delete(0, tk.END)
        self.expression_visible = [record for record in self.expression_records
                                   if record.get("category") == category and
                                   (not keyword or keyword in (record.get("expression", "") + " " +
                                                               record.get("translation", "") + " " +
                                                               record.get("usage", "")).lower())]
        for record in self.expression_visible:
            self.expression_phrases.insert(tk.END, record.get("expression", ""))
        self.expression_stats_var.set("共 {0} 条表达".format(len(self.expression_records)))
        if self.expression_visible:
            self.expression_phrases.selection_set(0)
            self.select_expression_phrase()

    def select_expression_phrase(self, _event=None):
        selection = self.expression_phrases.curselection()
        if not selection:
            return
        record = self.expression_visible[selection[0]]
        self.expression_category_var.set(record.get("category", ""))
        self.expression_text.delete("1.0", tk.END)
        self.expression_text.insert("1.0", record.get("expression", ""))
        self.expression_translation_var.set(record.get("translation", ""))
        self.expression_usage_var.set(record.get("usage", ""))
        self.expression_source_var.set(record.get("source_file", ""))
        self.expression_current = record

    def add_expression(self):
        self.expression_current = None
        self.expression_category_var.set(getattr(self, "expression_category_selected", "未分类") or "未分类")
        self.expression_text.delete("1.0", tk.END)
        self.expression_translation_var.set("")
        self.expression_usage_var.set("")
        self.expression_source_var.set("手动添加")

    def read_expression(self):
        if not getattr(self, "expression_current", None):
            return
        self.speak_text(self.expression_current.get("expression", ""))

    def save_expression(self):
        expression = self.expression_text.get("1.0", "end-1c").strip()
        category = self.expression_category_var.get().strip() or "未分类"
        if not expression:
            messagebox.showinfo("内容不完整", "请填写英文表达。", parent=self.expression_window)
            return
        record = {
            "category": category,
            "order": "自定义",
            "expression": expression,
            "translation": self.expression_translation_var.get().strip(),
            "usage": self.expression_usage_var.get().strip(),
            "source_file": "手动添加",
        }
        current = getattr(self, "expression_current", None)
        if current in self.expression_records:
            self.expression_records[self.expression_records.index(current)] = record
        else:
            self.expression_records.append(record)
        with EXPRESSION_FILE.open("w", encoding="utf-8") as file:
            json.dump(self.expression_records, file, ensure_ascii=False, indent=2)
        self.expression_current = record
        self.refresh_expression_categories()

    def save_new_expression(self):
        self.expression_current = None
        self.save_expression()

    def reimport_expressions(self):
        imported = self.expression_table_rows()
        if imported:
            self.expression_records = imported
            with EXPRESSION_FILE.open("w", encoding="utf-8") as file:
                json.dump(imported, file, ensure_ascii=False, indent=2)
            self.refresh_expression_categories()

    def schedule_mixed_fonts(self, editor):
        old_job = getattr(editor, "_font_refresh_job", None)
        if old_job:
            try:
                self.root.after_cancel(old_job)
            except tk.TclError:
                pass
        editor._font_refresh_job = self.root.after_idle(lambda: self.apply_mixed_fonts(editor))

    def on_editor_change(self, editor):
        self.dirty = True
        self.schedule_mixed_fonts(editor)
        self.status_var.set("有未保存修改")

    def apply_mixed_fonts(self, editor):
        text = editor.get("1.0", "end-1c")
        editor.tag_remove("font_en", "1.0", tk.END)
        editor.tag_remove("font_cn", "1.0", tk.END)
        if not text:
            return
        editor.tag_add("font_en", "1.0", "end-1c")
        for match in re.finditer(r"[\u3400-\u9fff]+", text):
            start = "1.0+{0}c".format(match.start())
            end = "1.0+{0}c".format(match.end())
            editor.tag_add("font_cn", start, end)

    def reset_answer_practice(self):
        if hasattr(self, "answer"):
            self.answer.tag_remove("answer_mask", "1.0", tk.END)
        self.answer_hidden = False
        self.keyword_mode = False

    def toggle_answer_visibility(self):
        if not self.answer_hidden:
            self.answer.tag_add("answer_mask", "1.0", "end-1c")
            self.answer.tag_raise("answer_mask")
            self.answer_hidden = True
            self.keyword_mode = False
            self.status_var.set("答案已隐藏，可以先脱稿组织语言")
        else:
            self.answer.tag_remove("answer_mask", "1.0", tk.END)
            self.answer_hidden = False
            self.keyword_mode = False
            self.status_var.set("答案已显示")

    def toggle_keyword_mode(self):
        if not self.keyword_mode:
            marked = any(self.answer.tag_ranges(tag) for tag in COLORS)
            if not marked:
                self.status_var.set("请先用字体颜色标注答案关键词")
                return
            self.answer.tag_add("answer_mask", "1.0", "end-1c")
            self.answer.tag_raise("answer_mask")
            for tag in COLORS:
                self.answer.tag_raise(tag)
            self.answer_hidden = True
            self.keyword_mode = True
            self.status_var.set("关键词模式：只显示已标注的重点词")
        else:
            self.answer.tag_remove("answer_mask", "1.0", tk.END)
            self.answer_hidden = False
            self.keyword_mode = False
            self.status_var.set("已退出关键词模式")

    def load_records(self):
        if not DATA_FILE.exists():
            self.records = []
            return
        try:
            with DATA_FILE.open("r", encoding="utf-8") as file:
                self.records = json.load(file)
            self.records = [self.normalize_record(record) for record in self.records]
            self.write_records()
        except (OSError, ValueError):
            messagebox.showwarning("读取失败", "题库文件无法读取，将从空题库开始。")
            self.records = []

    def normalize_record(self, record):
        record.setdefault("category", "未分类")
        record.setdefault("question_type", "常见题")
        record.setdefault("difficulty", "普通")
        record.setdefault("mastery", "未掌握")
        record.setdefault("important", False)
        record.setdefault("practice_count", 0)
        record.setdefault("last_practiced", "")
        record.setdefault("self_score", "未评分")
        record.setdefault("review_note", "")
        record.setdefault("source_section", "未标注")
        record.setdefault("needs_customization", False)
        record.setdefault("question_marks", [])
        record.setdefault("answer_marks", [])
        record.setdefault("source_file", "手动输入")
        return record

    def write_records(self):
        with DATA_FILE.open("w", encoding="utf-8") as file:
            json.dump(self.records, file, ensure_ascii=False, indent=2)

    def extract_docx_text(self, path):
        namespace = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        with zipfile.ZipFile(path) as package:
            xml = package.read("word/document.xml")
        root = ET.fromstring(xml)
        paragraphs = []
        for paragraph in root.iter(namespace + "p"):
            parts = []
            for node in paragraph.iter():
                if node.tag == namespace + "t" and node.text:
                    parts.append(node.text)
                elif node.tag == namespace + "tab":
                    parts.append("\t")
                elif node.tag == namespace + "br":
                    parts.append("\n")
            text = "".join(parts).strip()
            if text:
                paragraphs.append(text)
        return "\n".join(paragraphs)

    def category_for_question(self, question):
        rules = [
            ("院校与报考动机", "学校|院校|大学|申请|选择|offer|doctoral|博士"),
            ("科研与文献", "科研|研究|文献|research|literature|论文|journal"),
            ("项目与竞赛", "项目|竞赛|比赛|project|competition"),
            ("专业与课程", "专业|课程|机械|车辆|Ansys|专业课|major|course"),
            ("个人经历", "优点|缺点|家庭|家乡|爱好|电影|书|城市|strength|weakness|hobby"),
            ("研究生规划", "规划|计划|导师|职业|postgraduate|supervisor|career"),
        ]
        for category, pattern in rules:
            if re.search(pattern, question, re.IGNORECASE):
                return category
        return "综合面试"

    def parse_source_pairs(self, text):
        pairs = []
        markers = list(re.finditer(r"英文问题：", text))
        for marker in markers:
            answer_marker = re.search(r"\n英文回答：", text[marker.end():])
            if not answer_marker:
                continue
            question_start = marker.end()
            question_end = marker.end() + answer_marker.start()
            answer_start = marker.end() + answer_marker.end()
            next_marker = re.search(r"\n(?:中文问题：|问题\s*\d|英文问题：)", text[answer_start:])
            answer_end = answer_start + next_marker.start() if next_marker else len(text)
            question = re.sub(r"\s+", " ", text[question_start:question_end]).strip()
            answer = re.sub(r"\s+", " ", text[answer_start:answer_end]).strip()
            if question and answer:
                pairs.append((question, answer))
        return pairs

    def import_project_records(self, show_message=True):
        imported = 0
        existing = {record.get("question", "").strip().lower() for record in self.records}
        for path in glob.glob(str(PROJECT_DIR / "*.docx")):
            if os.path.basename(path).startswith("~$"):
                continue
            try:
                text = self.extract_docx_text(path)
            except (OSError, KeyError, ET.ParseError, zipfile.BadZipFile):
                continue
            for question, answer in self.parse_source_pairs(text):
                key = question.lower()
                if key in existing:
                    continue
                self.records.append({
                    "category": self.category_for_question(question),
                    "question_type": "常见题",
                    "difficulty": "普通",
                    "mastery": "未掌握",
                    "important": False,
                    "practice_count": 0,
                    "last_practiced": "",
                    "self_score": "未评分",
                    "review_note": "",
                    "source_section": "英文问题 / 英文回答",
                    "needs_customization": False,
                    "question": question,
                    "answer": answer,
                    "question_marks": [],
                    "answer_marks": [],
                    "source_file": os.path.basename(path),
                })
                existing.add(key)
                imported += 1
        if imported:
            self.write_records()
            self.refresh_list()
            self.status_var.set("已从项目文件导入 {0} 组问答".format(imported))
        elif show_message:
            messagebox.showinfo("导入完成", "没有发现新的“英文问题 / 英文回答”问答。")

    def refresh_list(self):
        keyword = self.search_var.get().lower()
        category = self.filter_var.get()
        mastery = self.filter_mastery_var.get()
        difficulty = self.filter_difficulty_var.get()
        only_important = self.only_important_var.get()
        self.visible_indices = []
        self.listbox.delete(0, tk.END)
        for index, record in enumerate(self.records):
            text = record.get("question", "").replace("\n", " ").strip()
            if keyword and keyword not in (text + " " + record.get("answer", "")).lower():
                continue
            if category != "全部" and record.get("category", "未分类") != category:
                continue
            if mastery != "全部" and record.get("mastery", "未掌握") != mastery:
                continue
            if difficulty != "全部" and record.get("difficulty", "普通") != difficulty:
                continue
            if only_important and not record.get("important", False):
                continue
            mark = " ★" if record.get("important", False) else ""
            label = "[{0}][{1}]{2} {3}".format(record.get("category", "未分类"),
                                                record.get("difficulty", "普通"), mark,
                                                text or "未填写问题")
            self.visible_indices.append(index)
            self.listbox.insert(tk.END, label[:100])
        categories = sorted(set(record.get("category", "未分类") for record in self.records))
        self.filter_box["values"] = ["全部"] + categories
        total = len(self.records)
        mastered = sum(1 for record in self.records if record.get("mastery", "未掌握") == "已掌握")
        important = sum(1 for record in self.records if record.get("important", False))
        self.stats_var.set("题库统计：{0} 题 · 已掌握 {1} · 重点题 {2}".format(total, mastered, important))

    def new_record(self):
        self.current_index = None
        self.reset_answer_practice()
        self.dirty = False
        self.category_var.set("未分类")
        self.question_type_var.set("常见题")
        self.difficulty_var.set("普通")
        self.mastery_var.set("未掌握")
        self.important_var.set(False)
        self.score_var.set("未评分")
        self.practice_count_var.set("0")
        self.last_practiced_var.set("未练习")
        self.review_note_var.set("")
        self.source_section_var.set("未标注")
        self.needs_customization_var.set(False)
        self.source_var.set("手动输入")
        self.question.delete("1.0", tk.END)
        self.answer.delete("1.0", tk.END)
        self.listbox.selection_clear(0, tk.END)
        self.status_var.set("正在编辑新问答")

    def select_record(self, _event=None):
        selection = self.listbox.curselection()
        if not selection:
            return
        self.current_index = self.visible_indices[selection[0]]
        self.load_record(self.records[self.current_index])

    def load_record(self, record):
        self.reset_answer_practice()
        self.dirty = False
        self.category_var.set(record.get("category", "未分类"))
        self.question_type_var.set(record.get("question_type", "常见题"))
        self.difficulty_var.set(record.get("difficulty", "普通"))
        self.mastery_var.set(record.get("mastery", "未掌握"))
        self.important_var.set(record.get("important", False))
        self.score_var.set(record.get("self_score", "未评分"))
        self.practice_count_var.set(str(record.get("practice_count", 0)))
        self.last_practiced_var.set(record.get("last_practiced") or "未练习")
        self.review_note_var.set(record.get("review_note", ""))
        self.source_section_var.set(record.get("source_section", "未标注"))
        self.needs_customization_var.set(record.get("needs_customization", False))
        self.source_var.set(record.get("source_file", "手动输入"))
        self.load_editor(self.question, record.get("question", ""), record.get("question_marks", []))
        self.load_editor(self.answer, record.get("answer", ""), record.get("answer_marks", []))
        self.status_var.set("已加载问答，可继续编辑")

    def load_editor(self, editor, text, marks):
        editor.delete("1.0", tk.END)
        editor.insert("1.0", text)
        for mark in marks:
            try:
                editor.tag_add(mark["tag"], mark["start"], mark["end"])
            except (KeyError, tk.TclError):
                pass
        self.schedule_mixed_fonts(editor)

    def editor_marks(self, editor):
        marks = []
        for tag in COLORS:
            ranges = editor.tag_ranges(tag)
            for pos in range(0, len(ranges), 2):
                marks.append({"tag": tag, "start": str(ranges[pos]), "end": str(ranges[pos + 1])})
        return marks

    def mark(self, editor, tag):
        try:
            start, end = editor.index("sel.first"), editor.index("sel.last")
        except tk.TclError:
            self.status_var.set("请先选中文字，再选择颜色")
            return
        self.unmark(editor, start, end)
        editor.tag_add(tag, start, end)
        self.persist_editor_marks(editor)

    def unmark(self, editor, start=None, end=None):
        try:
            start = start or editor.index("sel.first")
            end = end or editor.index("sel.last")
        except tk.TclError:
            return
        for tag in COLORS:
            editor.tag_remove(tag, start, end)
        self.persist_editor_marks(editor)

    def persist_editor_marks(self, editor):
        """Save color marks immediately for an already saved question."""
        if self.current_index is None or not (0 <= self.current_index < len(self.records)):
            return
        field = "question_marks" if editor is self.question else "answer_marks"
        self.records[self.current_index][field] = self.editor_marks(editor)
        self.write_records()
        self.dirty = False
        self.status_var.set("重点词标注已自动保存")

    def save_current(self):
        question = self.question.get("1.0", "end-1c").strip()
        answer = self.answer.get("1.0", "end-1c").strip()
        if not question or not answer:
            messagebox.showinfo("内容不完整", "请填写问题和答案后再保存。")
            return
        record = {
            "category": self.category_var.get().strip() or "未分类",
            "question_type": self.question_type_var.get(),
            "difficulty": self.difficulty_var.get(),
            "mastery": self.mastery_var.get(),
            "important": self.important_var.get(),
            "practice_count": int(self.practice_count_var.get() or 0),
            "last_practiced": "" if self.last_practiced_var.get() == "未练习" else self.last_practiced_var.get(),
            "self_score": self.score_var.get(),
            "review_note": self.review_note_var.get().strip(),
            "source_section": self.source_section_var.get() or "未标注",
            "needs_customization": self.needs_customization_var.get(),
            "question": question,
            "answer": answer,
            "question_marks": self.editor_marks(self.question),
            "answer_marks": self.editor_marks(self.answer),
            "source_file": self.source_var.get() if self.current_index is not None else "手动输入",
        }
        if self.current_index is None:
            self.records.append(record)
            self.current_index = len(self.records) - 1
        else:
            self.records[self.current_index] = record
        self.write_records()
        self.refresh_list()
        self.dirty = False
        self.status_var.set("已保存到项目文件夹：" + DATA_FILE.name)

    def start_mock_interview(self):
        category = self.filter_var.get()
        mastery = self.filter_mastery_var.get()
        pool = [record for record in self.records
                if (category == "全部" or record.get("category", "未分类") == category)
                and (mastery == "全部" or record.get("mastery", "未掌握") == mastery)]
        if not pool:
            messagebox.showinfo("无法开始", "当前筛选条件下没有可用题目。")
            return
        self.stop_speech()
        if getattr(self, "mock_window", None) and self.mock_window.winfo_exists():
            self.mock_window.lift()
            return

        self.mock_records = pool[:]
        random.shuffle(self.mock_records)
        self.mock_position = 0
        self.mock_window = tk.Toplevel(self.root)
        self.mock_window.title("模拟英语面试")
        self.mock_window.geometry("960x680")
        self.mock_window.configure(background="#f4f6f8")
        self.mock_window.protocol("WM_DELETE_WINDOW", self.end_mock_interview)

        ttk.Label(self.mock_window, text="模拟英语面试", style="Title.TLabel").pack(fill="x", padx=0, pady=0)
        self.mock_progress_var = tk.StringVar()
        ttk.Label(self.mock_window, textvariable=self.mock_progress_var,
                  background="#f4f6f8", foreground="#607d8b").pack(anchor="w", padx=24, pady=(16, 4))
        self.mock_timer_var = tk.StringVar(value="点击“开始本题”进入准备阶段")
        ttk.Label(self.mock_window, textvariable=self.mock_timer_var,
                  background="#f4f6f8", foreground="#c62828",
                  font=("SimSun", 18, "bold")).pack(anchor="w", padx=24, pady=(0, 12))

        question_box = ttk.Labelframe(self.mock_window, text="面试问题", style="Card.TLabelframe", padding=16)
        question_box.pack(fill="x", padx=24, pady=6)
        self.mock_question_var = tk.StringVar()
        ttk.Label(question_box, textvariable=self.mock_question_var, wraplength=850,
                  background="#ffffff", foreground="#1f2937",
                  font=("Times New Roman", 18, "bold")).pack(anchor="w")

        self.mock_answer_box = ttk.Labelframe(self.mock_window, text="参考答案", style="Card.TLabelframe", padding=16)
        self.mock_answer_box.pack(fill="both", expand=True, padx=24, pady=6)
        self.mock_answer = tk.Text(self.mock_answer_box, wrap="word", font=("Times New Roman", 14),
                                   height=9, relief="flat", bd=0, bg="#ffffff", padx=10, pady=8)
        self.mock_answer.tag_configure("font_en", font=("Times New Roman", 14))
        self.mock_answer.tag_configure("font_cn", font=("SimSun", 14))
        self.mock_answer.pack(fill="both", expand=True)

        controls = ttk.Frame(self.mock_window, style="App.TFrame", padding=(24, 10, 24, 18))
        controls.pack(fill="x")
        self.mock_start_button = ttk.Button(controls, text="开始本题", command=self.begin_mock_question,
                                            style="Primary.TButton")
        self.mock_start_button.pack(side="left")
        ttk.Button(controls, text="朗读问题", command=lambda: self.speak_text(self.mock_question_var.get())).pack(side="left", padx=6)
        ttk.Button(controls, text="显示答案", command=self.reveal_mock_answer).pack(side="left")
        ttk.Button(controls, text="下一题", command=self.next_mock_question).pack(side="left", padx=6)
        ttk.Button(controls, text="结束模拟", command=self.end_mock_interview).pack(side="right")
        self.load_mock_question()

    def load_mock_question(self):
        record = self.mock_records[self.mock_position]
        record["practice_count"] = int(record.get("practice_count", 0)) + 1
        record["last_practiced"] = datetime.now().strftime("%Y-%m-%d %H:%M")
        self.write_records()
        self.refresh_list()
        self.mock_progress_var.set("第 {0} / {1} 题 · {2} · {3}".format(
            self.mock_position + 1, len(self.mock_records), record.get("category", "未分类"),
            record.get("difficulty", "普通")))
        self.mock_question_var.set(record.get("question", ""))
        self.mock_answer.delete("1.0", tk.END)
        self.mock_answer.insert("1.0", record.get("answer", ""))
        self.apply_mixed_fonts(self.mock_answer)
        self.mock_answer.config(state="disabled", foreground="#ffffff")
        self.mock_timer_var.set("点击“开始本题”进入准备阶段")
        self.mock_start_button.config(state="normal", text="开始本题")
        self.mock_phase = "ready"

    def begin_mock_question(self):
        self.mock_start_button.config(state="disabled")
        self.mock_phase = "prep"
        self.mock_remaining = 15
        self.mock_timer_var.set("准备时间：15 秒")
        self.mock_tick()

    def mock_tick(self):
        if not self.mock_window or not self.mock_window.winfo_exists():
            return
        if self.mock_remaining <= 0:
            if self.mock_phase == "prep":
                self.mock_phase = "answer"
                self.mock_remaining = 60
                self.mock_timer_var.set("开始回答：60 秒")
                self.mock_tick()
            else:
                self.mock_timer_var.set("回答时间结束，请查看参考答案")
            return
        label = "准备时间" if self.mock_phase == "prep" else "回答时间"
        self.mock_timer_var.set("{0}：{1} 秒".format(label, self.mock_remaining))
        self.mock_remaining -= 1
        self.mock_after_id = self.mock_window.after(1000, self.mock_tick)

    def reveal_mock_answer(self):
        self.mock_answer.config(state="normal", foreground="#263238")
        self.mock_answer.config(state="disabled")
        self.mock_timer_var.set("已显示参考答案，可进行自我复盘")

    def next_mock_question(self):
        if getattr(self, "mock_after_id", None):
            self.mock_window.after_cancel(self.mock_after_id)
            self.mock_after_id = None
        if self.mock_position >= len(self.mock_records) - 1:
            self.mock_timer_var.set("本轮模拟完成")
            self.mock_start_button.config(state="disabled")
            return
        self.mock_position += 1
        self.load_mock_question()

    def end_mock_interview(self):
        if getattr(self, "mock_after_id", None) and self.mock_window:
            self.mock_window.after_cancel(self.mock_after_id)
            self.mock_after_id = None
        if getattr(self, "mock_window", None) and self.mock_window.winfo_exists():
            self.mock_window.destroy()
        self.mock_window = None
        self.status_var.set("模拟面试已结束")

    def speak(self, editor):
        text = editor.get("1.0", "end-1c").strip()
        self.speak_text(text)

    def speak_sentences(self, editor):
        text = editor.get("1.0", "end-1c").strip()
        if not text:
            self.status_var.set("没有可朗读的内容")
            return
        sentences = re.split(r"(?<=[.!?])\s+", text)
        self.speak_text("\n".join(sentence.strip() for sentence in sentences if sentence.strip()))

    def selected_word(self, editor):
        try:
            text = editor.get("sel.first", "sel.last").strip()
        except tk.TclError:
            return None
        if not re.fullmatch(r"[A-Za-z]+(?:[-'][A-Za-z]+)*", text):
            return None
        return text

    def speak_selected_word(self, editor):
        text = self.selected_word(editor)
        if not text:
            self.status_var.set("请先选中一个英文单词")
            return
        self.speak_text(text)

    def lookup_selected_word(self, editor):
        text = self.selected_word(editor)
        if not text:
            self.status_var.set("请只选中一个英文单词，再查询词义")
            return
        url = "https://dict.youdao.com/result?word=" + quote(text.lower()) + "&lang=en"
        webbrowser.open(url)
        self.status_var.set("已打开英汉词典：" + text)

    def speak_text(self, text):
        if not text:
            self.status_var.set("没有可朗读的内容")
            return
        self.stop_speech()
        text_b64 = base64.b64encode(text.encode("utf-8")).decode("ascii")
        command = (
            "try { "
            "$t=[Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('" + text_b64 + "')); "
            "$v=New-Object -ComObject SAPI.SpVoice; $voices=$v.GetVoices(); "
            "$voice=$voices | Where-Object { $_.GetDescription() -match 'English|Natural|Jenny|Aria|Zira' } | Select-Object -First 1; "
            "if ($voice) { $v.Voice=$voice }; $v.Rate=" + str(self.rate_var.get() * 2) + "; $v.Volume=100; "
            "$e=[System.Security.SecurityElement]::Escape($t); "
            "$e=$e -replace '(\\r?\\n)+', '<silence msec=\"350\"/>'; "
            "$e=$e -replace '([,;:])', '$1<silence msec=\"220\"/>'; "
            "$e=$e -replace '([.!?])', '$1<silence msec=\"550\"/>'; "
            "$v.Speak('<speak>' + $e + '</speak>', 8); $v.Dispose() "
            "} catch { exit 2 }"
        )
        encoded = base64.b64encode(command.encode("utf-16le")).decode("ascii")
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
        self.speech_process = subprocess.Popen(
            ["powershell.exe", "-NoProfile", "-EncodedCommand", encoded],
            creationflags=flags,
        )
        self.status_var.set("正在朗读，语速：{0}".format(self.rate_var.get()))

    def stop_speech(self):
        if self.speech_process and self.speech_process.poll() is None:
            self.speech_process.terminate()
        self.speech_process = None

    def close(self):
        self.stop_speech()
        self.end_mock_interview()
        self.root.destroy()


if __name__ == "__main__":
    enable_high_dpi()
    root = tk.Tk()
    EnglishInterviewApp(root)
    root.mainloop()
