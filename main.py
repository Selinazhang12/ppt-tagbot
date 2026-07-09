"""
main.py - PPT 智能剪報與搜尋機器人 v3
========================================
v3 改善重點：
  1. 減少留白    — 窗口 960x600，行高 26px，padding 精簡
  2. 即時搜尋    — 輸入文字同時自動過濾，無需點擊搜尋按鈕
  3. 交替行顏色  — Striped Rows 讓列表更易閱讀
  4. 步驟引導    — 步驟完成時按鈕變色，引導下一步操作
  5. 導出後開啟  — 導出完成可自動開啟 PPT 檔案
"""

import os
import sys
import io
import json
import logging
import threading
from tkinter import (
    Tk, Frame, Label, Entry, Button, BooleanVar, StringVar,
    ttk, filedialog, messagebox, Scrollbar
)
from typing import List, Optional, Dict

_app_dir = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, _app_dir)

from tag_extractor import (
    SlideInfo, scan_folder, auto_tag_pptx,
    search_slides, export_selected_slides, TAG_MARKER
)

# ── 日誌 ──
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler(
            os.path.join(_app_dir, "ppt_tagbot.log"),
            encoding="utf-8",
        ),
    ],
)
logger = logging.getLogger(__name__)

# ── 設定檔 ──
CONFIG_PATH = os.path.join(_app_dir, "config.json")


def _load_config() -> dict:
    try:
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _save_config(cfg: dict):
    try:
        with open(CONFIG_PATH, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


# ══════════════════════════════════════════════
#  GUI
# ══════════════════════════════════════════════

class PPTTagBotApp:

    WINDOW_TITLE = "PPT 智能剪報與搜尋機器人"
    WINDOW_SIZE = "960x480"
    MIN_SIZE = (800, 380)
    FONT = "Microsoft JhengHei UI"

    # 色彩
    C_PRIMARY   = "#2563EB"
    C_SUCCESS   = "#16A34A"
    C_DANGER    = "#DC2626"
    C_BG        = "#F1F5F9"
    C_CARD      = "#FFFFFF"
    C_TEXT      = "#1E293B"
    C_MUTED     = "#64748B"
    C_STRIPE    = "#F8FAFC"   # 交替行底色
    C_SELECTED  = "#DBEAFE"
    C_STEP_DONE = "#FCD34D"   # 步驟完成色（醒目的金黃色）
    C_STEP_NEXT = "#FDE68A"   # 下一步引導色

    def __init__(self, root: Tk):
        self.root = root
        self.root.title(self.WINDOW_TITLE)
        self.root.geometry(self.WINDOW_SIZE)
        self.root.minsize(*self.MIN_SIZE)
        self.root.configure(bg=self.C_BG)

        # ── 狀態 ──
        self.config = _load_config()
        self.folder_path = StringVar(value="")
        self.search_keyword = StringVar(value="")
        self.export_name = StringVar(value="result")
        self.all_slides: List[SlideInfo] = []
        self.displayed_slides: List[SlideInfo] = []
        self.check_vars: Dict[str, BooleanVar] = {}
        self._is_loading = False
        self._current_step = "s1"

        # ── 建構 UI ──
        self._build_title_bar()
        self._build_toolbar()
        self._build_main_area()
        self._build_action_bar()
        self._bind_events()

        # ── 歡迎頁 ──
        self._welcome_visible = True
        self._build_welcome_overlay()

        # ── 自動載入上次資料夾 ──
        last_folder = self.config.get("last_folder", "")
        if last_folder and os.path.isdir(last_folder):
            self.folder_path.set(last_folder)

    # ══════════════════════════════════════════
    #  UI 組建
    # ══════════════════════════════════════════

    def _build_title_bar(self):
        frame = Frame(self.root, bg=self.C_PRIMARY, height=32)
        frame.grid(row=0, column=0, sticky="ew")
        frame.grid_columnconfigure(1, weight=1)

        Label(
            frame, text="  PPT 智能剪報與搜尋機器人",
            font=(self.FONT, 11, "bold"), fg="white", bg=self.C_PRIMARY,
        ).grid(row=0, column=0, sticky="w", padx=8, pady=4)

        # 步驟指示器
        self.step_frame = Frame(frame, bg=self.C_PRIMARY)
        self.step_frame.grid(row=0, column=1, sticky="e", padx=8, pady=4)
        self.step_labels = {}
        self._step_texts = {}
        step_defs = [
            ("s1", "1.選擇資料夾"), ("s2", "2.提取標籤"),
            ("s3", "3.搜尋勾選"), ("s4", "4.導出"),
        ]
        for col_i, (key, text) in enumerate(step_defs):
            lbl = Label(
                self.step_frame, text=text,
                font=(self.FONT, 8), fg="#93C5FD", bg=self.C_PRIMARY,
            )
            lbl.grid(row=0, column=col_i, padx=(0, 10))
            self.step_labels[key] = lbl
            self._step_texts[key] = text
        self._update_step("s1")

    def _update_step(self, active_key: str):
        self._current_step = active_key
        keys = list(self.step_labels.keys())
        active_idx = keys.index(active_key)
        for i, (key, lbl) in enumerate(self.step_labels.items()):
            orig_text = self._step_texts[key]
            if i < active_idx:
                lbl.config(fg=self.C_STEP_DONE, font=(self.FONT, 8),
                           text=f"✓{orig_text}")
            elif i == active_idx:
                lbl.config(fg="white", font=(self.FONT, 9, "bold"),
                           text=orig_text)
            else:
                lbl.config(fg="#93C5FD", font=(self.FONT, 8),
                           text=orig_text)

    def _pulse_search_hint(self, count: int = 6):
        """搜尋提示閃爍動畫（引導下一步）"""
        if count <= 0:
            self.search_hint.config(text="輸入即搜尋", fg=self.C_MUTED,
                                    font=(self.FONT, 8))
            return
        if count % 2 == 0:
            self.search_hint.config(text="▼ 在這裡輸入關鍵字", fg=self.C_PRIMARY,
                                    font=(self.FONT, 9, "bold"))
        else:
            self.search_hint.config(text="▼ 在這裡輸入關鍵字", fg="#F59E0B",
                                    font=(self.FONT, 9, "bold"))
        self.root.after(400, lambda: self._pulse_search_hint(count - 1))

    def _build_toolbar(self):
        frame = Frame(self.root, bg=self.C_CARD, relief="flat", bd=1)
        frame.grid(row=1, column=0, sticky="ew", padx=4, pady=(3, 1))
        frame.grid_columnconfigure(0, weight=1)

        self.folder_entry = Entry(
            frame, textvariable=self.folder_path,
            font=(self.FONT, 9), state="readonly",
            readonlybackground="#F8FAFC",
        )
        self.folder_entry.grid(row=0, column=0, sticky="ew", padx=(4, 2), pady=3)

        Button(
            frame, text="資料夾...", font=(self.FONT, 9),
            bg="#E2E8F0", relief="flat", cursor="hand2",
            command=self._on_browse_folder,
        ).grid(row=0, column=1, padx=2, pady=3)

        Button(
            frame, text="單檔...", font=(self.FONT, 9),
            bg="#E2E8F0", relief="flat", cursor="hand2",
            command=self._on_browse_file,
        ).grid(row=0, column=2, padx=2, pady=3)

        self.btn_extract = Button(
            frame, text=" 提取標籤 ", font=(self.FONT, 9, "bold"),
            fg="white", bg=self.C_PRIMARY,
            relief="flat", cursor="hand2",
            command=self._on_extract_tags, state="disabled",
        )
        self.btn_extract.grid(row=0, column=3, padx=(3, 4), pady=3)

    def _build_main_area(self):
        self.main_pane = Frame(self.root, bg=self.C_BG)
        self.main_pane.grid(row=2, column=0, sticky="nsew", padx=4, pady=1)
        self.main_pane.grid_rowconfigure(1, weight=1)
        self.main_pane.grid_columnconfigure(0, weight=1)

        # ── 搜尋列（即時搜尋，無搜尋按鈕）──
        search_frame = Frame(self.main_pane, bg=self.C_CARD, relief="flat", bd=1)
        search_frame.grid(row=0, column=0, sticky="new", pady=0)
        search_frame.grid_columnconfigure(0, weight=1)

        self.search_entry = Entry(
            search_frame, textvariable=self.search_keyword,
            font=(self.FONT, 10), relief="solid", bd=1,
        )
        self.search_entry.grid(row=0, column=0, sticky="ew", padx=(4, 3), pady=3)

        self.search_hint = Label(
            search_frame, text="輸入即搜尋",
            font=(self.FONT, 8), fg=self.C_MUTED, bg=self.C_CARD,
        )
        self.search_hint.grid(row=0, column=1, padx=(0, 6), pady=3)

        # ── 結果清單 ──
        list_container = Frame(self.main_pane, bg=self.C_CARD, relief="flat", bd=1)
        list_container.grid(row=1, column=0, sticky="nsew", pady=0)
        list_container.grid_rowconfigure(0, weight=1)
        list_container.grid_columnconfigure(0, weight=1)

        columns = ("select", "filename", "page", "tags", "preview")
        self.tree = ttk.Treeview(
            list_container, columns=columns, show="headings",
            selectmode="extended",
        )

        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Treeview",
            font=(self.FONT, 9), rowheight=26,
            background=self.C_CARD, fieldbackground=self.C_CARD)
        style.configure("Treeview.Heading",
            font=(self.FONT, 9, "bold"),
            background="#E2E8F0", foreground=self.C_TEXT)
        style.map("Treeview",
            background=[("selected", self.C_SELECTED)],
            foreground=[("selected", self.C_TEXT)])

        self.tree.heading("select", text="☐")
        self.tree.heading("filename", text="檔案")
        self.tree.heading("page", text="頁")
        self.tree.heading("tags", text="標籤")
        self.tree.heading("preview", text="內容摘要")
        self.tree.column("select", width=35, minwidth=30, anchor="center")
        self.tree.column("filename", width=300, minwidth=120)
        self.tree.column("page", width=38, minwidth=30, anchor="center")
        self.tree.column("tags", width=250, minwidth=100)
        self.tree.column("preview", width=309, minwidth=100)

        vsb = Scrollbar(list_container, orient="vertical", command=self.tree.yview)
        hsb = Scrollbar(list_container, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")

        # 綁定事件來刷新交替行顏色
        self.tree.bind("<Configure>", lambda e: self._apply_stripes())
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._apply_stripes())

    def _build_action_bar(self):
        frame = Frame(self.root, bg=self.C_CARD, relief="flat", bd=1)
        frame.grid(row=3, column=0, sticky="ew", padx=4, pady=(1, 2))
        frame.grid_columnconfigure(2, weight=1)

        self.count_label = Label(
            frame, text="尚未載入",
            font=(self.FONT, 9), bg=self.C_CARD, fg=self.C_MUTED,
        )
        self.count_label.grid(row=0, column=0, padx=6, pady=2, sticky="w")

        Button(frame, text="全選", font=(self.FONT, 9), width=4,
               bg="#E2E8F0", relief="flat", cursor="hand2",
               command=self._on_select_all).grid(row=0, column=1, padx=2, pady=2)

        Button(frame, text="取消", font=(self.FONT, 9), width=4,
               bg="#E2E8F0", relief="flat", cursor="hand2",
               command=self._on_deselect_all).grid(row=0, column=2, padx=2, pady=2, sticky="w")

        Entry(frame, textvariable=self.export_name,
              font=(self.FONT, 9), width=14).grid(row=0, column=3, padx=(4, 2), pady=2, sticky="e")

        self.btn_export = Button(
            frame, text=" 導出 ", font=(self.FONT, 9, "bold"),
            fg="white", bg=self.C_DANGER,
            relief="flat", cursor="hand2",
            command=self._on_export,
        )
        self.btn_export.grid(row=0, column=4, padx=(2, 4), pady=2, sticky="e")

        # 狀態文字
        self.status_label = Label(
            self.root, text="", font=(self.FONT, 8),
            bg=self.C_BG, fg=self.C_MUTED, anchor="w",
        )
        self.status_label.grid(row=4, column=0, sticky="ew", padx=10)

    # ──────────────────────────────────────────
    #  歡迎頁
    # ──────────────────────────────────────────

    def _build_welcome_overlay(self):
        self.welcome_frame = Frame(self.root, bg="#FFFFFF")
        self.welcome_frame.place(relx=0, rely=0, relwidth=1, relheight=1)

        inner = Frame(self.welcome_frame, bg="#FFFFFF")
        inner.place(relx=0.5, rely=0.45, anchor="center")

        Label(
            inner, text="PPT 智能剪報與搜尋機器人",
            font=(self.FONT, 20, "bold"), fg=self.C_PRIMARY, bg="#FFFFFF",
        ).grid(row=0, column=0, columnspan=3, pady=(0, 4))

        Label(
            inner, text="從大量 PPT 中快速篩選內容並導出",
            font=(self.FONT, 10), fg=self.C_MUTED, bg="#FFFFFF",
        ).grid(row=1, column=0, columnspan=3, pady=(0, 16))

        steps = [
            ("1", "選擇資料夾", self.C_PRIMARY),
            ("2", "提取標籤", "#7C3AED"),
            ("3", "搜尋導出", self.C_SUCCESS),
        ]
        for i, (num, title, color) in enumerate(steps):
            card = Frame(inner, bg="#F8FAFC", relief="flat", bd=0,
                         highlightbackground="#E2E8F0", highlightthickness=1)
            card.grid(row=2, column=i, padx=8, pady=4, ipadx=12, ipady=6)
            Label(card, text=num, font=(self.FONT, 15, "bold"),
                  fg="white", bg=color, width=2).grid(row=0, column=0, pady=(8, 3))
            Label(card, text=title, font=(self.FONT, 10, "bold"),
                  fg=self.C_TEXT, bg="#F8FAFC").grid(row=1, column=0, pady=(2, 8))

        btn_frame = Frame(inner, bg="#FFFFFF")
        btn_frame.grid(row=3, column=0, columnspan=3, pady=(16, 4))

        self.btn_start_folder = Button(
            btn_frame, text="  選擇資料夾  ",
            font=(self.FONT, 11, "bold"), fg="white",
            bg=self.C_PRIMARY, relief="flat", cursor="hand2",
            command=self._on_start_folder, padx=14, pady=5,
        )
        self.btn_start_folder.grid(row=0, column=0, padx=8)

        self.btn_start_file = Button(
            btn_frame, text="  選擇單檔  ",
            font=(self.FONT, 11), fg=self.C_PRIMARY,
            bg="#DBEAFE", relief="flat", cursor="hand2",
            command=self._on_start_file, padx=14, pady=5,
        )
        self.btn_start_file.grid(row=0, column=1, padx=8)

        last = self.config.get("last_folder", "")
        if last and os.path.isdir(last):
            short = os.path.basename(last) if len(last) > 30 else last
            hint = Label(
                inner, text=f"上次: {short}  (點擊快速載入)",
                font=(self.FONT, 9), fg=self.C_PRIMARY,
                bg="#FFFFFF", cursor="hand2",
            )
            hint.grid(row=4, column=0, columnspan=3, pady=(6, 4))
            hint.bind("<Button-1>", lambda e: self._quick_load(last))

    def _dismiss_welcome(self):
        if self._welcome_visible:
            self.welcome_frame.place_forget()
            self._welcome_visible = False

    # ──────────────────────────────────────────
    #  事件處理
    # ──────────────────────────────────────────

    def _bind_events(self):
        # 即時搜尋：搜尋框文字變動時自動觸發
        self.search_keyword.trace_add("write", self._on_instant_search)
        self.tree.bind("<ButtonRelease-1>", self._on_tree_click)
        self.folder_path.trace_add("write", self._on_folder_changed)

    def _on_instant_search(self, *args):
        """即時搜尋 — 輸入文字的同時過濾列表"""
        if not self.all_slides:
            return
        keyword = self.search_keyword.get().strip()
        results = search_slides(self.all_slides, keyword)

        # 保留已勾選的項目（透過 identity 追蹤）
        prev_selected = set()
        old_items = self.tree.get_children()
        for item_id, var in self.check_vars.items():
            if var.get():
                try:
                    idx = old_items.index(item_id)
                    prev_selected.add(id(self.displayed_slides[idx]))
                except (ValueError, IndexError):
                    pass

        self.displayed_slides = results
        self._refresh_table()

        # 恢復勾選狀態
        new_items = self.tree.get_children()
        for item_id in new_items:
            try:
                idx = new_items.index(item_id)
                if idx < len(self.displayed_slides):
                    if id(self.displayed_slides[idx]) in prev_selected:
                        self.check_vars[item_id].set(True)
                        self._update_select_display(item_id)
            except (ValueError, IndexError):
                pass

        self._update_count(keyword)
        self._apply_stripes()

    def _on_start_folder(self):
        self._on_browse_folder()
        if self.folder_path.get():
            self._dismiss_welcome()

    def _on_start_file(self):
        self._on_browse_file()
        if self.folder_path.get():
            self._dismiss_welcome()

    def _quick_load(self, path: str):
        self._single_file = None  # 清除單檔記憶
        self.folder_path.set(path)
        self._dismiss_welcome()
        self.root.after(300, self._on_extract_tags)

    def _on_browse_folder(self):
        init_dir = self.folder_path.get() or self.config.get("last_folder", "") or os.path.expanduser("~")
        if not os.path.isdir(init_dir):
            init_dir = os.path.expanduser("~")
        path = filedialog.askdirectory(title="選擇包含 PPT 檔案的資料夾", initialdir=init_dir)
        if path:
            self._single_file = None  # 清除單檔記憶
            self.folder_path.set(path)

    def _on_browse_file(self):
        init_dir = self.folder_path.get() or self.config.get("last_folder", "") or os.path.expanduser("~")
        if not os.path.isdir(init_dir):
            init_dir = os.path.expanduser("~")
        path = filedialog.askopenfilename(
            title="選擇 PPT 檔案", initialdir=init_dir,
            filetypes=[("PowerPoint 簡報", "*.pptx"), ("所有檔案", "*.*")],
        )
        if path:
            folder = os.path.dirname(path)
            self.folder_path.set(folder)
            self._single_file = path

    def _on_folder_changed(self, *args):
        path = self.folder_path.get()
        if path and os.path.isdir(path):
            self.btn_extract.config(state="normal")
            self.config["last_folder"] = path
            _save_config(self.config)
            pptx_count = len([f for f in os.listdir(path) if f.lower().endswith(".pptx") and not f.startswith("~$")])
            self.count_label.config(text=f"{pptx_count} 個 PPT — 點擊「提取標籤」開始")
        else:
            self.btn_extract.config(state="disabled")

    def _on_extract_tags(self):
        if self._is_loading:
            return
        folder = self.folder_path.get()
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("提示", "請先選擇有效的資料夾！")
            return

        self._is_loading = True
        self.btn_extract.config(state="disabled", text="提取中...")
        self.count_label.config(text="掃描提取中...")
        self._update_step("s2")

        single = getattr(self, "_single_file", None)
        # 確保單檔屬於當前資料夾，否則清除
        if single:
            norm_folder = os.path.normcase(os.path.normpath(folder))
            norm_single_dir = os.path.normcase(os.path.normpath(os.path.dirname(single)))
            if norm_single_dir != norm_folder:
                single = None
                self._single_file = None

        def _worker():
            try:
                if single:
                    if not os.path.isfile(single):
                        raise FileNotFoundError(
                            f"選擇的檔案不存在: {os.path.basename(single)}\n"
                            f"路徑: {single}"
                        )
                    slides = auto_tag_pptx(single, write_notes=True)
                else:
                    slides = scan_folder(folder, write_notes=True)
                self.root.after(0, lambda: self._on_extract_done(slides))
            except Exception as err:
                self.root.after(0, lambda error=err: self._on_extract_error(error))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_extract_done(self, slides: List[SlideInfo]):
        self._is_loading = False
        # 按鈕變色：表示已完成
        self.btn_extract.config(state="normal", text="✓ 已完成", bg=self.C_SUCCESS)
        self.all_slides = slides
        self.displayed_slides = slides
        self._refresh_table()
        self._apply_stripes()

        # 步驟引導：高亮 s3 + 搜尋框閃爍動畫
        self._update_step("s3")
        self._pulse_search_hint(count=6)

        tag_count = sum(len(s.tags) for s in slides)
        self.count_label.config(text=f"共 {len(slides)} 頁 / {tag_count} 個標籤")
        self._set_status("提取完成 — 輸入關鍵字即時搜尋，或直接勾選頁面")

    def _on_extract_error(self, error: Exception):
        self._is_loading = False
        self.btn_extract.config(state="normal", text="提取標籤", bg=self.C_PRIMARY)
        self.count_label.config(text="提取失敗")
        self._set_status(f"提取失敗: {error}")
        messagebox.showerror("錯誤", f"提取標籤時發生錯誤：\n{error}")

    def _on_tree_click(self, event):
        item_id = self.tree.identify_row(event.y)
        col_id = self.tree.identify_column(event.x)
        if not item_id:
            return
        if col_id == "#1":
            var = self.check_vars.get(item_id)
            if var:
                var.set(not var.get())
                self._update_select_display(item_id)
                self._update_count()
                self._apply_stripes()

    def _on_select_all(self):
        for item_id, var in self.check_vars.items():
            var.set(True)
            self._update_select_display(item_id)
        self._update_count()
        self._apply_stripes()

    def _on_deselect_all(self):
        for item_id, var in self.check_vars.items():
            var.set(False)
            self._update_select_display(item_id)
        self._update_count()
        self._apply_stripes()

    def _on_export(self):
        selected = self._get_selected_slides()
        if not selected:
            messagebox.showwarning("提示",
                "請先勾選要導出的頁面！\n\n"
                "點擊清單最左側「☐」欄位切換勾選\n"
                "或點擊「全選」按鈕")
            return

        self._update_step("s4")
        default_name = self.export_name.get().strip() or "result"
        save_path = filedialog.asksaveasfilename(
            title="儲存導出檔案", defaultextension=".pptx",
            initialdir=self.folder_path.get() or os.path.expanduser("~"),
            initialfile=f"{default_name}.pptx",
            filetypes=[("PowerPoint 簡報", "*.pptx")],
        )
        if not save_path:
            return

        self._set_status("導出中...")
        self.btn_export.config(state="disabled")

        def _worker():
            try:
                export_selected_slides(selected, save_path)
                self.root.after(0, lambda: self._on_export_done(save_path, len(selected)))
            except Exception as err:
                self.root.after(0, lambda error=err: self._on_export_error(error))

        threading.Thread(target=_worker, daemon=True).start()

    def _on_export_done(self, path: str, count: int):
        self.btn_export.config(state="normal")
        self._set_status(f"導出完成 — {count} 頁")

        result = messagebox.askyesnocancel(
            "導出成功",
            f"已導出 {count} 頁至：\n{path}\n\n"
            f"點「是」直接開啟 PPT 檔案\n"
            f"點「否」開啟檔案所在資料夾\n"
            f"點「取消」關閉此對話",
        )
        if result is True:
            os.startfile(path)
        elif result is False:
            os.startfile(os.path.dirname(path))

    def _on_export_error(self, error: Exception):
        self.btn_export.config(state="normal")
        self._set_status(f"導出失敗: {error}")
        messagebox.showerror("錯誤", f"導出時發生錯誤：\n{error}")

    # ──────────────────────────────────────────
    #  交替行顏色 (Striped Rows)
    # ──────────────────────────────────────────

    def _apply_stripes(self):
        """為 Treeview 套用交替行顏色 + 勾選行高亮"""
        items = self.tree.get_children()
        for i, item_id in enumerate(items):
            var = self.check_vars.get(item_id)
            is_checked = var.get() if var else False

            if is_checked:
                tag = "checked"
            elif i % 2 == 0:
                tag = "even"
            else:
                tag = "odd"
            self.tree.item(item_id, tags=(tag,))

        self.tree.tag_configure("even", background=self.C_CARD)
        self.tree.tag_configure("odd", background=self.C_STRIPE)
        self.tree.tag_configure("checked", background="#ECFDF5")

    # ──────────────────────────────────────────
    #  輔助方法
    # ──────────────────────────────────────────

    def _refresh_table(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.check_vars.clear()

        for slide in self.displayed_slides:
            var = BooleanVar(value=False)
            tags_str = " | ".join(slide.tags) if slide.tags else "(無標籤)"
            values = (
                "☐",
                slide.file_name,
                slide.slide_number,
                tags_str,
                slide.preview_text[:60],
            )
            item_id = self.tree.insert("", "end", values=values)
            self.check_vars[item_id] = var

    def _update_select_display(self, item_id: str):
        var = self.check_vars.get(item_id)
        if var:
            mark = "☑" if var.get() else "☐"
            values = list(self.tree.item(item_id, "values"))
            values[0] = mark
            self.tree.item(item_id, values=values)

    def _update_count(self, keyword: str = ""):
        total = len(self.displayed_slides)
        sel = sum(1 for v in self.check_vars.values() if v.get())
        if keyword:
            self.count_label.config(text=f"「{keyword}」{total} 筆 / 已選 {sel}")
        else:
            self.count_label.config(text=f"共 {total} 頁 / 已選 {sel}")

    def _get_selected_slides(self) -> List[SlideInfo]:
        selected = []
        items = self.tree.get_children()
        for item_id in items:
            var = self.check_vars.get(item_id)
            if var and var.get():
                try:
                    idx = items.index(item_id)
                    selected.append(self.displayed_slides[idx])
                except (ValueError, IndexError):
                    pass
        return selected

    def _set_status(self, text: str):
        self.status_label.config(text=text)
        self.root.update_idletasks()


# ══════════════════════════════════════════════
#  入口
# ══════════════════════════════════════════════

def main():
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass

    root = Tk()
    app = PPTTagBotApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
