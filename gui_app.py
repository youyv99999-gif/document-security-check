# -*- coding: utf-8 -*-
"""文档安全扫描工具的 Tkinter 图形界面。"""
from __future__ import annotations

import json
import queue
import sys
import threading
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from scanner_core import (
    APP_DISPLAY_NAME,
    SUPPORTED_EXTS,
    VERSION,
    get_report_dir,
    scan_paths,
    timestamp,
    write_csv_report,
    write_json_report,
    write_txt_report,
    format_text_report,
)
from system_theme import taskbar_icon_filename, taskbar_is_dark

try:
    from word_pages import word_com_available
except Exception:  # 页码功能为可选增强。
    def word_com_available() -> bool:
        return False

try:
    from tkinterdnd2 import DND_FILES, TkinterDnD

    DND_AVAILABLE = True
except Exception:  # 未安装拖拽库时仍可通过按钮使用。
    DND_FILES = None
    TkinterDnD = None
    DND_AVAILABLE = False


BASE_WINDOW = TkinterDnD.Tk if DND_AVAILABLE else tk.Tk
SEVERITY_FILTERS = ["全部", "高", "中", "低", "信息"]
FONT_FAMILY = "Microsoft YaHei UI"
ICON_FONT_FAMILY = "Segoe Fluent Icons"
GLYPH_SUN = "\uE706"
GLYPH_MOON = "\uE708"
GLYPH_CHECKED_BOX = "\uE73A"
GLYPH_EMPTY_BOX = "\uE739"

THEMES = {
    "light": {
        "bg": "#F5F7FB",
        "surface": "#FFFFFF",
        "surface_alt": "#EDF1F6",
        "hover": "#E2E8F1",
        "border": "#D8DFE9",
        "text": "#1F2937",
        "muted": "#667085",
        "accent": "#2563EB",
        "accent_hover": "#1D4ED8",
        "accent_text": "#FFFFFF",
        "selection": "#DCE7FF",
        "high": "#C93A3A",
        "medium": "#A86A00",
        "low": "#526071",
        "info": "#8A94A6",
    },
    "dark": {
        "bg": "#141821",
        "surface": "#1B212C",
        "surface_alt": "#232C3A",
        "hover": "#2D3748",
        "border": "#323C4D",
        "text": "#E6EAF0",
        "muted": "#98A2B3",
        "accent": "#6EA8FE",
        "accent_hover": "#8BB8FF",
        "accent_text": "#101828",
        "selection": "#273A52",
        "high": "#F08A8A",
        "medium": "#E5B65C",
        "low": "#AEB8C7",
        "info": "#7C8798",
    },
}


def app_directory() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def resource_path(filename: str) -> Path:
    base = Path(getattr(sys, "_MEIPASS", app_directory()))
    return base / filename


SETTINGS_PATH = app_directory() / "ui-settings.json"


def load_theme_preference() -> str:
    try:
        data = json.loads(SETTINGS_PATH.read_text(encoding="utf-8"))
        theme = data.get("theme")
        if theme in THEMES:
            return theme
    except Exception:
        pass
    return "light"


def save_theme_preference(theme: str) -> None:
    try:
        SETTINGS_PATH.write_text(
            json.dumps({"theme": theme}, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
    except Exception:
        pass


def enable_dpi_awareness():
    if sys.platform != "win32":
        return
    try:
        import ctypes

        ctypes.windll.shcore.SetProcessDpiAwareness(1)
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID(
            "DocumentSecurityCheck.Desktop"
        )
    except Exception:
        try:
            import ctypes

            ctypes.windll.user32.SetProcessDPIAware()
        except Exception:
            pass


class DocumentScannerApp(BASE_WINDOW):
    def __init__(self, initial_paths=None):
        super().__init__()
        self.title(f"{APP_DISPLAY_NAME} v{VERSION}")
        self.geometry("1200x780")
        self.minsize(980, 640)
        self.theme_name = load_theme_preference()
        self.taskbar_dark = taskbar_is_dark()

        self.file_paths: list[str] = []
        self.findings: list[dict] = []
        self.filtered_findings: list[dict] = []
        self.scanned_paths: list[Path] = []
        self.last_report: Path | None = None

        self.stop_event: threading.Event | None = None
        self.worker: threading.Thread | None = None
        self.ui_queue: queue.Queue = queue.Queue()
        self.page_var = tk.BooleanVar(value=True)
        self._win_icon_handles: list[int] = []

        self._build_ui()
        self._apply_theme()
        self._set_window_icon()
        if not word_com_available():
            self.page_var.set(False)
            self.page_check.configure(state=tk.DISABLED, text="未检测到 Word，页码不可用")
        self._enable_drag_drop()
        self.after(120, self._drain_queue)
        self.after(150, self._set_window_icon)
        self.after(600, self._set_window_icon)
        self.after(2000, self._poll_system_icon_theme)

        if initial_paths:
            self.add_paths(initial_paths)
            if self.file_paths:
                self.after(300, self.start_scan)

    def _build_ui(self):
        outer = ttk.Frame(self, style="App.TFrame", padding=(22, 18, 22, 16))
        outer.pack(fill=tk.BOTH, expand=True)

        header = ttk.Frame(outer, style="App.TFrame")
        header.pack(fill=tk.X)
        title_box = ttk.Frame(header, style="App.TFrame")
        title_box.pack(side=tk.LEFT, fill=tk.X, expand=True)
        ttk.Label(title_box, text="本地文档安全扫描", style="Title.TLabel").pack(anchor=tk.W)

        self.dnd_hint_var = tk.StringVar(
            value="可将 Word、Excel、PPT、PDF 文件或文件夹拖入窗口；所有扫描均在本机完成。"
            if DND_AVAILABLE
            else "当前未启用窗口拖拽，可使用右侧按钮添加文件；安装 tkinterdnd2 后支持拖拽。"
        )
        ttk.Label(title_box, textvariable=self.dnd_hint_var, style="Muted.TLabel").pack(
            anchor=tk.W, pady=(4, 0)
        )

        self.theme_btn = ttk.Button(
            header,
            text=GLYPH_MOON,
            style="Icon.TButton",
            command=self.toggle_theme,
            width=3,
        )
        self.theme_btn.pack(side=tk.RIGHT, padx=(12, 0), anchor=tk.N)

        file_header = ttk.Frame(outer, style="App.TFrame")
        file_header.pack(fill=tk.X, pady=(18, 8))
        ttk.Label(file_header, text="待扫描文件", style="Section.TLabel").pack(side=tk.LEFT)
        self.file_count_var = tk.StringVar(value="0 个文件")
        ttk.Label(file_header, textvariable=self.file_count_var, style="Muted.TLabel").pack(
            side=tk.LEFT, padx=(10, 0)
        )

        list_row = ttk.Frame(outer, style="App.TFrame")
        list_row.pack(fill=tk.X)

        self.file_list = tk.Listbox(
            list_row,
            height=6,
            selectmode=tk.EXTENDED,
            relief=tk.FLAT,
            borderwidth=0,
            highlightthickness=1,
            font=(FONT_FAMILY, 9),
        )
        file_scrollbar = ttk.Scrollbar(list_row, orient=tk.VERTICAL, command=self.file_list.yview)
        self.file_list.configure(yscrollcommand=file_scrollbar.set)
        self.file_list.pack(side=tk.LEFT, fill=tk.X, expand=True)
        file_scrollbar.pack(side=tk.LEFT, fill=tk.Y, padx=(2, 0))

        file_buttons = ttk.Frame(list_row, style="App.TFrame")
        file_buttons.pack(side=tk.RIGHT, fill=tk.Y, padx=(12, 0))
        self.add_files_btn = ttk.Button(
            file_buttons, text="添加文件", style="Secondary.TButton", command=self.choose_files, width=10
        )
        self.add_files_btn.pack(fill=tk.X, pady=(0, 6))
        self.add_folder_btn = ttk.Button(
            file_buttons, text="添加文件夹", style="Secondary.TButton", command=self.choose_folder, width=10
        )
        self.add_folder_btn.pack(fill=tk.X, pady=6)
        self.remove_btn = ttk.Button(
            file_buttons, text="移除选中", style="Secondary.TButton", command=self.remove_selected, width=10
        )
        self.remove_btn.pack(fill=tk.X, pady=6)
        self.clear_btn = ttk.Button(
            file_buttons, text="清空列表", style="Secondary.TButton", command=self.clear_files, width=10
        )
        self.clear_btn.pack(fill=tk.X, pady=(6, 0))
        self.file_control_buttons = [
            self.add_files_btn,
            self.add_folder_btn,
            self.remove_btn,
            self.clear_btn,
        ]

        scan_row = ttk.Frame(outer, style="App.TFrame")
        scan_row.pack(fill=tk.X, pady=(16, 4))

        self.start_btn = ttk.Button(scan_row, text="开始扫描", style="Primary.TButton", command=self.start_scan)
        self.start_btn.pack(side=tk.LEFT)
        self.stop_btn = ttk.Button(
            scan_row, text="停止", style="Secondary.TButton", command=self.stop_scan, state=tk.DISABLED
        )
        self.stop_btn.pack(side=tk.LEFT, padx=(8, 12))
        self.page_check = ttk.Button(
            scan_row,
            style="CheckToggle.TButton",
            command=self.toggle_page_option,
        )
        self.page_check.pack(side=tk.LEFT, padx=(0, 14))
        self.page_var.trace_add("write", lambda *_args: self._sync_page_check())
        self._sync_page_check()

        self.progress = ttk.Progressbar(scan_row, mode="determinate", style="Horizontal.TProgressbar")
        self.progress.pack(side=tk.LEFT, fill=tk.X, expand=True)

        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(outer, textvariable=self.status_var, style="Muted.TLabel").pack(
            anchor=tk.W, pady=(7, 0)
        )

        action_frame = ttk.Frame(outer, style="App.TFrame")
        action_frame.pack(fill=tk.X, pady=(12, 0))

        self.report_btn = ttk.Button(
            action_frame, text="打开 TXT 报告", style="Secondary.TButton",
            command=self.open_last_report, state=tk.DISABLED,
        )
        self.report_btn.pack(side=tk.LEFT, padx=(0, 8))
        self.report_dir_btn = ttk.Button(
            action_frame, text="报告目录", style="Secondary.TButton", command=self.open_report_dir
        )
        self.report_dir_btn.pack(side=tk.LEFT, padx=(0, 8))
        self.open_file_btn = ttk.Button(
            action_frame, text="打开原文件", style="Secondary.TButton",
            command=self.open_selected_file, state=tk.DISABLED,
        )
        self.open_file_btn.pack(side=tk.LEFT, padx=(0, 8))
        self.copy_snippet_btn = ttk.Button(
            action_frame,
            text="复制命中内容",
            style="Secondary.TButton",
            command=self.copy_selected_snippet,
            state=tk.DISABLED,
        )
        self.copy_snippet_btn.pack(side=tk.LEFT, padx=(0, 14))

        ttk.Separator(action_frame, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=(0, 14))
        ttk.Button(
            action_frame, text="导出 TXT", style="Secondary.TButton",
            command=lambda: self.export_findings("txt"),
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(
            action_frame, text="导出 CSV", style="Secondary.TButton",
            command=lambda: self.export_findings("csv"),
        ).pack(side=tk.LEFT, padx=(0, 8))
        ttk.Button(
            action_frame, text="导出 JSON", style="Secondary.TButton",
            command=lambda: self.export_findings("json"),
        ).pack(side=tk.LEFT)

        filter_frame = ttk.Frame(outer, style="App.TFrame")
        filter_frame.pack(fill=tk.X, pady=(16, 8))
        ttk.Label(filter_frame, text="级别筛选").pack(side=tk.LEFT)
        self.severity_var = tk.StringVar(value="全部")
        severity_box = ttk.Combobox(
            filter_frame,
            textvariable=self.severity_var,
            values=SEVERITY_FILTERS,
            state="readonly",
            width=8,
        )
        severity_box.pack(side=tk.LEFT, padx=(8, 16))
        severity_box.bind("<<ComboboxSelected>>", lambda _event: self.populate_findings())

        ttk.Label(filter_frame, text="搜索").pack(side=tk.LEFT)
        self.search_var = tk.StringVar()
        search_entry = ttk.Entry(filter_frame, textvariable=self.search_var)
        search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(8, 12))
        self.search_var.trace_add("write", lambda *_args: self.populate_findings())

        self.count_var = tk.StringVar(value="0/0 项")
        ttk.Label(filter_frame, textvariable=self.count_var, style="Muted.TLabel").pack(side=tk.RIGHT)

        paned = ttk.PanedWindow(outer, orient=tk.VERTICAL)
        paned.pack(fill=tk.BOTH, expand=True)

        tree_frame = ttk.Frame(paned, style="App.TFrame")
        paned.add(tree_frame, weight=3)

        columns = ("severity", "category", "file", "location", "snippet")
        self.tree = ttk.Treeview(tree_frame, columns=columns, show="headings", selectmode="browse")
        headings = {
            "severity": ("级别", 64),
            "category": ("分类", 130),
            "file": ("文件", 180),
            "location": ("位置", 250),
            "snippet": ("命中内容", 420),
        }
        for column, (text, width) in headings.items():
            self.tree.heading(column, text=text)
            self.tree.column(column, width=width, anchor=tk.W)

        tree_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=tree_scrollbar.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tree_scrollbar.pack(side=tk.RIGHT, fill=tk.Y, padx=(2, 0))

        self.tree.bind("<<TreeviewSelect>>", lambda _event: self.show_selected_detail())
        self.tree.bind("<Double-1>", lambda _event: self.open_selected_file())

        detail_box = ttk.Frame(paned, style="App.TFrame")
        paned.add(detail_box, weight=1)
        ttk.Label(detail_box, text="命中详情", style="Section.TLabel").pack(anchor=tk.W, pady=(10, 7))
        detail_row = ttk.Frame(detail_box, style="App.TFrame")
        detail_row.pack(fill=tk.BOTH, expand=True)
        self.detail_text = tk.Text(
            detail_row,
            height=8,
            wrap=tk.WORD,
            relief=tk.FLAT,
            borderwidth=0,
            highlightthickness=1,
            font=(FONT_FAMILY, 9),
            padx=10,
            pady=9,
        )
        detail_scrollbar = ttk.Scrollbar(detail_row, orient=tk.VERTICAL, command=self.detail_text.yview)
        self.detail_text.configure(yscrollcommand=detail_scrollbar.set, state=tk.DISABLED)
        self.detail_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        detail_scrollbar.pack(side=tk.RIGHT, fill=tk.Y, padx=(2, 0))

        ttk.Separator(outer, orient=tk.HORIZONTAL).pack(fill=tk.X, pady=(14, 9))
        self.status_bar_var = tk.StringVar(value="所有处理均在本地进行，不会上传文档。")
        ttk.Label(outer, textvariable=self.status_bar_var, style="Muted.TLabel", anchor=tk.W).pack(fill=tk.X)

    def _set_window_icon(self):
        try:
            icon_path = resource_path(taskbar_icon_filename(self.taskbar_dark))
            if not icon_path.exists():
                return

            # Tk 的 iconbitmap 作为跨平台兜底；Windows 下再按系统 DPI
            # 显式加载对应尺寸并发送 WM_SETICON，避免标题栏/任务栏缩放发虚。
            try:
                self.iconbitmap(str(icon_path))
                self.iconbitmap(default=str(icon_path))
            except Exception:
                pass

            if sys.platform == "win32":
                self._set_windows_icons(icon_path)
        except Exception:
            pass

    def _set_windows_icons(self, icon_path: Path):
        import ctypes
        from ctypes import wintypes

        self.update_idletasks()
        child_hwnd = wintypes.HWND(self.winfo_id())
        user32 = ctypes.WinDLL("user32", use_last_error=True)

        user32.GetAncestor.restype = wintypes.HWND
        user32.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
        user32.LoadImageW.restype = wintypes.HICON
        user32.LoadImageW.argtypes = [
            wintypes.HINSTANCE,
            wintypes.LPCWSTR,
            wintypes.UINT,
            ctypes.c_int,
            ctypes.c_int,
            wintypes.UINT,
        ]
        user32.SendMessageW.restype = ctypes.c_ssize_t
        user32.SendMessageW.argtypes = [
            wintypes.HWND,
            wintypes.UINT,
            wintypes.WPARAM,
            wintypes.LPARAM,
        ]
        user32.DestroyIcon.argtypes = [wintypes.HICON]

        # Tk 在 Windows 上可能存在 wrapper 顶层窗口和内部子窗口；
        # 标题栏图标必须设置到 GA_ROOT 最外层窗口。
        ga_root = 2
        root_hwnd = user32.GetAncestor(child_hwnd, ga_root) or child_hwnd
        target_hwnds = []
        for candidate in (root_hwnd, child_hwnd):
            if candidate and candidate not in target_hwnds:
                target_hwnds.append(candidate)

        dpi = 96
        try:
            dpi = int(user32.GetDpiForWindow(root_hwnd)) or 96
        except Exception:
            pass

        def system_metric(index: int, fallback: int) -> int:
            try:
                value = int(user32.GetSystemMetricsForDpi(index, dpi))
                if value > 0:
                    return value
            except Exception:
                pass
            try:
                value = int(user32.GetSystemMetrics(index))
                if value > 0:
                    return value
            except Exception:
                pass
            return fallback

        # SM_CXSMICON=49，SM_CXICON=11。
        small_size = system_metric(49, 16)
        large_size = system_metric(11, 32)

        image_icon = 1
        load_from_file = 0x00000010
        wm_seticon = 0x0080
        icon_small = 0
        icon_big = 1

        loaded_handles: list[int] = []
        try:
            for size, icon_type in (
                (small_size, icon_small),
                (large_size, icon_big),
            ):
                handle = user32.LoadImageW(
                    None,
                    str(icon_path),
                    image_icon,
                    size,
                    size,
                    load_from_file,
                )
                if handle:
                    for target_hwnd in target_hwnds:
                        user32.SendMessageW(
                            target_hwnd,
                            wm_seticon,
                            icon_type,
                            handle,
                        )
                    loaded_handles.append(int(handle))
        finally:
            # 替换成功后再释放上一轮由 LoadImage 加载的图标句柄。
            old_handles = getattr(self, "_win_icon_handles", [])
            self._win_icon_handles = loaded_handles
            for handle in old_handles:
                try:
                    user32.DestroyIcon(wintypes.HICON(handle))
                except Exception:
                    pass

    def _poll_system_icon_theme(self):
        try:
            current_dark = taskbar_is_dark()
            if current_dark != self.taskbar_dark:
                self.taskbar_dark = current_dark
                self._set_window_icon()
        except Exception:
            pass
        self.after(2000, self._poll_system_icon_theme)

    def toggle_theme(self):
        self.theme_name = "dark" if self.theme_name == "light" else "light"
        save_theme_preference(self.theme_name)
        self._apply_theme()

    def toggle_page_option(self):
        if self.page_check.instate(["disabled"]):
            return
        self.page_var.set(not self.page_var.get())

    def _sync_page_check(self):
        if not hasattr(self, "page_check") or self.page_check.instate(["disabled"]):
            return
        checked = bool(self.page_var.get())
        glyph = GLYPH_CHECKED_BOX if checked else GLYPH_EMPTY_BOX
        style_name = "CheckOn.TButton" if checked else "CheckOff.TButton"
        self.page_check.configure(style=style_name, text=f"{glyph}  Word 精确页码")

    def _apply_native_titlebar_theme(self):
        if sys.platform != "win32":
            return
        try:
            import ctypes

            self.update_idletasks()
            hwnd = self.winfo_id()
            dark = ctypes.c_int(1 if self.theme_name == "dark" else 0)
            dwm = ctypes.windll.dwmapi
            # 20 用于较新的 Windows 10/11，19 兼容早期版本。
            for attribute in (20, 19):
                dwm.DwmSetWindowAttribute(
                    hwnd,
                    attribute,
                    ctypes.byref(dark),
                    ctypes.sizeof(dark),
                )
        except Exception:
            pass

    def _apply_theme(self):
        palette = THEMES.get(self.theme_name, THEMES["light"])
        self.configure(bg=palette["bg"])
        self._apply_native_titlebar_theme()

        self.option_add("*TCombobox*Listbox.background", palette["surface"])
        self.option_add("*TCombobox*Listbox.foreground", palette["text"])
        self.option_add("*TCombobox*Listbox.selectBackground", palette["selection"])
        self.option_add("*TCombobox*Listbox.selectForeground", palette["text"])

        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure(".", background=palette["bg"], foreground=palette["text"], font=(FONT_FAMILY, 9))
        style.configure("App.TFrame", background=palette["bg"])
        style.configure("TLabel", background=palette["bg"], foreground=palette["text"])
        style.configure("Muted.TLabel", background=palette["bg"], foreground=palette["muted"])
        style.configure(
            "Title.TLabel",
            background=palette["bg"],
            foreground=palette["text"],
            font=(FONT_FAMILY, 17, "bold"),
        )
        style.configure(
            "Section.TLabel",
            background=palette["bg"],
            foreground=palette["text"],
            font=(FONT_FAMILY, 10, "bold"),
        )

        style.configure(
            "TButton",
            padding=(12, 7),
            background=palette["surface_alt"],
            foreground=palette["text"],
            bordercolor=palette["border"],
            focusthickness=0,
            relief="flat",
        )
        style.configure(
            "Secondary.TButton",
            padding=(12, 7),
            background=palette["surface_alt"],
            foreground=palette["text"],
            bordercolor=palette["border"],
            focusthickness=0,
        )
        style.map(
            "Secondary.TButton",
            background=[("active", palette["hover"]), ("disabled", palette["surface"])],
            foreground=[("disabled", palette["muted"])],
            bordercolor=[("active", palette["border"])],
        )
        style.configure(
            "Primary.TButton",
            padding=(14, 7),
            background=palette["accent"],
            foreground=palette["accent_text"],
            bordercolor=palette["accent"],
            focusthickness=0,
        )
        style.map(
            "Primary.TButton",
            background=[("active", palette["accent_hover"]), ("disabled", palette["surface_alt"])],
            foreground=[("disabled", palette["muted"])],
        )

        for style_name, foreground in (
            ("Icon.TButton", palette["muted"]),
            ("CheckOn.TButton", palette["accent"]),
            ("CheckOff.TButton", palette["muted"]),
        ):
            style.configure(
                style_name,
                background=palette["bg"],
                foreground=foreground,
                bordercolor=palette["bg"],
                lightcolor=palette["bg"],
                darkcolor=palette["bg"],
                focusthickness=0,
                relief="flat",
                padding=(9, 7) if style_name == "Icon.TButton" else (8, 6),
                font=(ICON_FONT_FAMILY, 13) if style_name == "Icon.TButton" else (FONT_FAMILY, 9),
            )
            style.map(
                style_name,
                background=[("active", palette["hover"]), ("disabled", palette["bg"])],
                foreground=[("disabled", palette["muted"])],
                bordercolor=[("active", palette["bg"])],
            )

        style.configure(
            "TCheckbutton",
            background=palette["bg"],
            foreground=palette["text"],
            indicatorbackground=palette["surface"],
            indicatorforeground=palette["muted"],
            upperbordercolor=palette["border"],
            lowerbordercolor=palette["border"],
            focusthickness=0,
        )
        style.map(
            "TCheckbutton",
            background=[("active", palette["bg"])],
            indicatorbackground=[("selected", palette["accent"]), ("active", palette["surface"])],
            indicatorforeground=[("selected", palette["accent_text"])],
            upperbordercolor=[("selected", palette["accent"]), ("focus", palette["accent"])],
            lowerbordercolor=[("selected", palette["accent"]), ("focus", palette["accent"])],
        )

        style.configure(
            "TEntry",
            fieldbackground=palette["surface"],
            foreground=palette["text"],
            bordercolor=palette["border"],
            lightcolor=palette["border"],
            darkcolor=palette["border"],
            insertcolor=palette["text"],
            padding=6,
        )
        style.configure(
            "TCombobox",
            fieldbackground=palette["surface"],
            background=palette["surface"],
            foreground=palette["text"],
            bordercolor=palette["border"],
            lightcolor=palette["border"],
            darkcolor=palette["border"],
            arrowcolor=palette["muted"],
            padding=5,
        )
        style.map(
            "TCombobox",
            fieldbackground=[("readonly", palette["surface"])],
            foreground=[("readonly", palette["text"])],
            selectbackground=[("readonly", palette["surface"])],
            selectforeground=[("readonly", palette["text"])],
        )

        style.configure(
            "Horizontal.TProgressbar",
            background=palette["accent"],
            troughcolor=palette["surface_alt"],
            bordercolor=palette["bg"],
            lightcolor=palette["accent"],
            darkcolor=palette["accent"],
            thickness=8,
        )
        style.configure("TPanedwindow", background=palette["bg"])
        style.configure("TSeparator", background=palette["border"])
        style.configure(
            "Vertical.TScrollbar",
            background=palette["border"],
            troughcolor=palette["bg"],
            arrowcolor=palette["muted"],
            bordercolor=palette["bg"],
            lightcolor=palette["border"],
            darkcolor=palette["border"],
        )

        style.configure(
            "Treeview",
            background=palette["surface"],
            fieldbackground=palette["surface"],
            foreground=palette["text"],
            bordercolor=palette["border"],
            rowheight=29,
            font=(FONT_FAMILY, 9),
        )
        style.configure(
            "Treeview.Heading",
            background=palette["surface_alt"],
            foreground=palette["muted"],
            relief="flat",
            font=(FONT_FAMILY, 9, "bold"),
            padding=(8, 7),
        )
        style.map(
            "Treeview",
            background=[("selected", palette["selection"])],
            foreground=[("selected", palette["text"])],
            bordercolor=[("focus", palette["border"])],
        )
        style.map("Treeview.Heading", background=[("active", palette["hover"])])

        if hasattr(self, "tree"):
            self.tree.tag_configure("高", foreground=palette["high"])
            self.tree.tag_configure("中", foreground=palette["medium"])
            self.tree.tag_configure("低", foreground=palette["low"])
            self.tree.tag_configure("信息", foreground=palette["info"])

        native_common = {
            "background": palette["surface"],
            "foreground": palette["text"],
            "selectbackground": palette["selection"],
            "selectforeground": palette["text"],
            "highlightbackground": palette["border"],
            "highlightcolor": palette["accent"],
        }
        if hasattr(self, "file_list"):
            self.file_list.configure(disabledforeground=palette["muted"], **native_common)
        if hasattr(self, "detail_text"):
            self.detail_text.configure(insertbackground=palette["text"], **native_common)

        if hasattr(self, "theme_btn"):
            self.theme_btn.configure(text=GLYPH_SUN if self.theme_name == "dark" else GLYPH_MOON)
        self._sync_page_check()

    def _enable_drag_drop(self):
        if not DND_AVAILABLE:
            return
        for widget in (self, self.file_list):
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", self.on_drop)

    def on_drop(self, event):
        try:
            paths = self.tk.splitlist(event.data)
        except Exception:
            paths = [event.data]
        self.add_paths(paths)

    def choose_files(self):
        paths = filedialog.askopenfilenames(
            title="选择需要扫描的文档",
            filetypes=[
                ("支持的文档", "*.docx *.xlsx *.pptx *.pdf *.doc *.xls *.ppt"),
                ("所有文件", "*.*"),
            ],
        )
        if paths:
            self.add_paths(paths)

    def choose_folder(self):
        folder = filedialog.askdirectory(title="选择包含文档的文件夹")
        if folder:
            self.add_paths([folder])

    def add_paths(self, raw_paths):
        added = 0
        for raw in raw_paths:
            raw = str(raw).strip().strip('"')
            if not raw:
                continue

            path = Path(raw).expanduser()
            if path.is_dir():
                try:
                    children = list(path.rglob("*"))
                except OSError:
                    children = []
                for child in children:
                    if child.is_file() and child.suffix.lower() in SUPPORTED_EXTS:
                        added += self._append_file(child)
            else:
                added += self._append_file(path)

        total = len(self.file_paths)
        self._update_file_count()
        if added:
            self.status_var.set(f"已添加 {total} 个文件路径。")
        elif total:
            self.status_var.set(f"列表中已有 {total} 个路径，未重复添加。")

    def _update_file_count(self):
        if hasattr(self, "file_count_var"):
            self.file_count_var.set(f"{len(self.file_paths)} 个文件")

    def _append_file(self, path) -> int:
        value = str(path)
        if value in self.file_paths:
            return 0
        self.file_paths.append(value)
        self.file_list.insert(tk.END, value)
        return 1

    def remove_selected(self):
        for index in reversed(self.file_list.curselection()):
            self.file_list.delete(index)
            del self.file_paths[index]
        self._update_file_count()

    def clear_files(self):
        self.file_list.delete(0, tk.END)
        self.file_paths.clear()
        self._update_file_count()

    def start_scan(self):
        if self.worker and self.worker.is_alive():
            return
        if not self.file_paths:
            messagebox.showwarning("没有文件", "请先添加或拖入需要扫描的文档。")
            return

        self.findings = []
        self.filtered_findings = []
        self.scanned_paths = []
        self.last_report = None
        self.tree.delete(*self.tree.get_children())
        self._set_detail("")
        self.report_btn.configure(state=tk.DISABLED)
        self.open_file_btn.configure(state=tk.DISABLED)
        self.copy_snippet_btn.configure(state=tk.DISABLED)

        self.progress.configure(value=0, maximum=max(1, len(self.file_paths)))
        self.start_btn.configure(state=tk.DISABLED)
        self.stop_btn.configure(state=tk.NORMAL)
        for button in self.file_control_buttons:
            button.configure(state=tk.DISABLED)

        self.stop_event = threading.Event()
        self.status_var.set("开始扫描…")
        self.status_bar_var.set("扫描中，界面仍可响应；可在当前文件结束后停止。")

        paths_snapshot = list(self.file_paths)
        compute_pages = bool(self.page_var.get())
        self.page_check.configure(state=tk.DISABLED)
        self.worker = threading.Thread(
            target=self._run_scan,
            args=(paths_snapshot, compute_pages),
            daemon=True,
        )
        self.worker.start()

    def stop_scan(self):
        if self.stop_event:
            self.stop_event.set()
        self.stop_btn.configure(state=tk.DISABLED)
        self.status_var.set("将在当前文件扫描结束后停止…")

    def _run_scan(self, paths, compute_pages):
        def progress(index, total, current_path, status):
            self.ui_queue.put(("progress", index, total, current_path, status))

        try:
            scanned_paths, findings = scan_paths(
                paths,
                progress=progress,
                stop_event=self.stop_event,
                compute_pages=compute_pages,
            )
            report_path, counts = write_txt_report(scanned_paths, findings)
            self.ui_queue.put(("done", scanned_paths, findings, report_path, counts))
        except Exception as exc:
            self.ui_queue.put(("error", f"{type(exc).__name__}: {exc}"))

    def _drain_queue(self):
        try:
            while True:
                message = self.ui_queue.get_nowait()
                kind = message[0]
                if kind == "progress":
                    _, index, total, current_path, status = message
                    self.progress.configure(value=index)
                    name = Path(str(current_path)).name if current_path else ""
                    action = "Word 分页计算" if status == "pages" else "扫描"
                    self.status_var.set(f"({index}/{total}) {action}：{name}")
                elif kind == "done":
                    _, paths, findings, report_path, counts = message
                    self._finish_scan(paths, findings, Path(report_path), counts)
                elif kind == "error":
                    self._reset_running_state()
                    self.status_var.set("扫描失败。")
                    messagebox.showerror("扫描失败", message[1])
        except queue.Empty:
            pass
        self.after(120, self._drain_queue)

    def _finish_scan(self, paths, findings, report_path, counts):
        self.scanned_paths = paths
        self.findings = findings
        self.last_report = report_path
        self.progress.configure(value=len(paths))
        self.populate_findings()
        self._reset_running_state()
        self.report_btn.configure(state=tk.NORMAL)
        self.status_var.set(
            f"扫描完成：高 {counts.get('高', 0)}，中 {counts.get('中', 0)}，"
            f"低 {counts.get('低', 0)}，信息 {counts.get('信息', 0)}"
        )
        self.status_bar_var.set(f"TXT 报告：{report_path}")

    def _reset_running_state(self):
        self.start_btn.configure(state=tk.NORMAL)
        self.stop_btn.configure(state=tk.DISABLED)
        if word_com_available():
            self.page_check.configure(state=tk.NORMAL)
            self._sync_page_check()
        for button in self.file_control_buttons:
            button.configure(state=tk.NORMAL)

    def populate_findings(self):
        if not hasattr(self, "tree"):
            return

        severity = self.severity_var.get()
        keyword = self.search_var.get().strip().lower()
        self.filtered_findings = []

        for item in self.findings:
            if severity != "全部" and item.get("severity") != severity:
                continue
            if keyword:
                haystack = " ".join(
                    str(item.get(key, ""))
                    for key in ("category", "file", "location", "xml_part", "rule", "snippet")
                ).lower()
                if keyword not in haystack:
                    continue
            self.filtered_findings.append(item)

        self.tree.delete(*self.tree.get_children())
        for index, item in enumerate(self.filtered_findings):
            file_name = Path(item.get("file", "")).name if item.get("file") else ""
            self.tree.insert(
                "",
                tk.END,
                iid=str(index),
                values=(
                    item.get("severity", "信息"),
                    item.get("category", ""),
                    file_name,
                    item.get("location", ""),
                    item.get("snippet", ""),
                ),
                tags=(item.get("severity", "信息"),),
            )

        self.count_var.set(f"{len(self.filtered_findings)}/{len(self.findings)} 项")
        self._set_detail("")
        self.open_file_btn.configure(state=tk.DISABLED)
        self.copy_snippet_btn.configure(state=tk.DISABLED)

    def show_selected_detail(self):
        selection = self.tree.selection()
        if not selection:
            return
        item = self.filtered_findings[int(selection[0])]
        self.open_file_btn.configure(state=tk.NORMAL if item.get("file") else tk.DISABLED)
        self.copy_snippet_btn.configure(state=tk.NORMAL if item.get("snippet") else tk.DISABLED)

        location = item.get("location", "")
        xml_part = item.get("xml_part", "")
        if xml_part and xml_part not in location:
            location = f"{location}（内部部件：{xml_part}）"

        detail = [
            f"级别：{item.get('severity', '')}",
            f"分类：{item.get('category', '')}",
            f"文件：{item.get('file', '')}",
            f"位置：{location}",
            f"规则/对象：{item.get('rule', '')}",
            "",
            "内容（可复制后到原文档 Ctrl+F 搜索）：",
            item.get("snippet", ""),
        ]
        self._set_detail("\n".join(detail))

    def _set_detail(self, text):
        self.detail_text.configure(state=tk.NORMAL)
        self.detail_text.delete("1.0", tk.END)
        if text:
            self.detail_text.insert(tk.END, text)
        self.detail_text.configure(state=tk.DISABLED)

    def copy_selected_snippet(self):
        selection = self.tree.selection()
        if not selection:
            return
        item = self.filtered_findings[int(selection[0])]
        snippet = item.get("snippet", "")
        if not snippet:
            return
        self.clipboard_clear()
        self.clipboard_append(snippet)
        self.status_bar_var.set("已复制命中内容，可在原文档中按 Ctrl+F 搜索定位。")

    def open_selected_file(self):
        selection = self.tree.selection()
        if not selection:
            return
        item = self.filtered_findings[int(selection[0])]
        file_path = item.get("file")
        if file_path and Path(file_path).exists():
            try:
                import os

                os.startfile(file_path)  # type: ignore[attr-defined]
            except Exception as exc:
                messagebox.showerror("无法打开文件", str(exc))
        else:
            messagebox.showinfo("文件不存在", "该记录没有可打开的本地原文件，或文件已被移动。")

    def open_last_report(self):
        if self.last_report and self.last_report.exists():
            import os

            os.startfile(self.last_report)  # type: ignore[attr-defined]
        else:
            messagebox.showinfo("暂无报告", "请先完成一次扫描。")

    def open_report_dir(self):
        report_dir = get_report_dir()
        report_dir.mkdir(parents=True, exist_ok=True)
        try:
            import os

            os.startfile(report_dir)  # type: ignore[attr-defined]
        except Exception as exc:
            messagebox.showerror("无法打开目录", str(exc))

    def export_findings(self, fmt: str):
        if not self.findings:
            messagebox.showwarning("没有结果", "请先扫描文档，再导出结果。")
            return

        default_name = f"扫描结果_{timestamp()}.{fmt}"
        if fmt == "csv":
            filetypes = [("CSV 文件", "*.csv")]
        elif fmt == "json":
            filetypes = [("JSON 文件", "*.json")]
        else:
            filetypes = [("文本报告", "*.txt")]

        output = filedialog.asksaveasfilename(
            title="导出扫描结果",
            initialdir=get_report_dir(),
            initialfile=default_name,
            defaultextension=f".{fmt}",
            filetypes=filetypes,
        )
        if not output:
            return

        try:
            if fmt == "csv":
                write_csv_report(self.findings, output)
            elif fmt == "json":
                write_json_report(self.findings, output)
            else:
                Path(output).write_text(
                    format_text_report(self.scanned_paths, self.findings),
                    encoding="utf-8-sig",
                )
        except Exception as exc:
            messagebox.showerror("导出失败", f"{type(exc).__name__}: {exc}")
            return

        if messagebox.askyesno("导出完成", f"已导出到：\n{output}\n\n是否打开所在目录？"):
            import os

            os.startfile(Path(output).parent)  # type: ignore[attr-defined]


def main() -> int:
    enable_dpi_awareness()
    app = DocumentScannerApp(sys.argv[1:])
    app.mainloop()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
