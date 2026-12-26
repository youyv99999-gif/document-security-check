# -*- coding: utf-8 -*-
"""文档安全扫描工具的 Tkinter 图形界面。"""
from __future__ import annotations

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


def enable_dpi_awareness():
    if sys.platform != "win32":
        return
    try:
        import ctypes

        ctypes.windll.shcore.SetProcessDpiAwareness(1)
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
        self.geometry("1180x760")
        self.minsize(960, 620)

        self.file_paths: list[str] = []
        self.findings: list[dict] = []
        self.filtered_findings: list[dict] = []
        self.scanned_paths: list[Path] = []
        self.last_report: Path | None = None

        self.stop_event: threading.Event | None = None
        self.worker: threading.Thread | None = None
        self.ui_queue: queue.Queue = queue.Queue()
        self.page_var = tk.BooleanVar(value=True)

        self._build_ui()
        if not word_com_available():
            self.page_var.set(False)
            self.page_check.configure(state=tk.DISABLED, text="未检测到 Word，页码不可用")
        self._enable_drag_drop()
        self.after(120, self._drain_queue)

        if initial_paths:
            self.add_paths(initial_paths)
            if self.file_paths:
                self.after(300, self.start_scan)

    def _build_ui(self):
        style = ttk.Style(self)
        try:
            style.theme_use("vista")
        except tk.TclError:
            pass
        style.configure("Treeview", rowheight=25, font=("Microsoft YaHei UI", 9))
        style.configure("Treeview.Heading", font=("Microsoft YaHei UI", 9, "bold"))
        style.configure("TButton", padding=(10, 5))

        outer = ttk.Frame(self, padding=12)
        outer.pack(fill=tk.BOTH, expand=True)

        ttk.Label(
            outer,
            text="本地文档安全扫描",
            font=("Microsoft YaHei UI", 15, "bold"),
        ).pack(anchor=tk.W)

        self.dnd_hint_var = tk.StringVar(
            value="可将 Word、Excel、PPT、PDF 文件或文件夹拖入窗口；所有扫描均在本机完成。"
            if DND_AVAILABLE
            else "当前未启用窗口拖拽，可使用右侧按钮添加文件；安装 tkinterdnd2 后支持拖拽。"
        )
        ttk.Label(outer, textvariable=self.dnd_hint_var, foreground="#555555").pack(
            anchor=tk.W, pady=(3, 8)
        )

        files_frame = ttk.LabelFrame(outer, text="待扫描文件", padding=8)
        files_frame.pack(fill=tk.X)

        list_row = ttk.Frame(files_frame)
        list_row.pack(fill=tk.X)

        self.file_list = tk.Listbox(list_row, height=6, selectmode=tk.EXTENDED)
        file_scrollbar = ttk.Scrollbar(list_row, orient=tk.VERTICAL, command=self.file_list.yview)
        self.file_list.configure(yscrollcommand=file_scrollbar.set)
        self.file_list.pack(side=tk.LEFT, fill=tk.X, expand=True)
        file_scrollbar.pack(side=tk.LEFT, fill=tk.Y)

        file_buttons = ttk.Frame(files_frame)
        file_buttons.pack(side=tk.RIGHT, fill=tk.Y, padx=(8, 0))
        self.add_files_btn = ttk.Button(file_buttons, text="添加文件", command=self.choose_files)
        self.add_files_btn.pack(fill=tk.X, pady=2)
        self.add_folder_btn = ttk.Button(file_buttons, text="添加文件夹", command=self.choose_folder)
        self.add_folder_btn.pack(fill=tk.X, pady=2)
        self.remove_btn = ttk.Button(file_buttons, text="移除选中", command=self.remove_selected)
        self.remove_btn.pack(fill=tk.X, pady=2)
        self.clear_btn = ttk.Button(file_buttons, text="清空列表", command=self.clear_files)
        self.clear_btn.pack(fill=tk.X, pady=2)
        self.file_control_buttons = [
            self.add_files_btn,
            self.add_folder_btn,
            self.remove_btn,
            self.clear_btn,
        ]

        progress_frame = ttk.Frame(outer)
        progress_frame.pack(fill=tk.X, pady=(10, 6))
        self.progress = ttk.Progressbar(progress_frame, mode="determinate")
        self.progress.pack(fill=tk.X)
        self.status_var = tk.StringVar(value="就绪")
        ttk.Label(progress_frame, textvariable=self.status_var, foreground="#444444").pack(
            anchor=tk.W, pady=(5, 0)
        )

        action_frame = ttk.Frame(outer)
        action_frame.pack(fill=tk.X, pady=(0, 8))

        self.start_btn = ttk.Button(action_frame, text="开始扫描", command=self.start_scan)
        self.start_btn.pack(side=tk.LEFT)
        self.stop_btn = ttk.Button(action_frame, text="停止", command=self.stop_scan, state=tk.DISABLED)
        self.stop_btn.pack(side=tk.LEFT, padx=(8, 12))
        self.page_check = ttk.Checkbutton(
            action_frame,
            text="Word 精确页码",
            variable=self.page_var,
        )
        self.page_check.pack(side=tk.LEFT, padx=(0, 12))

        ttk.Separator(action_frame, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=(0, 12))
        self.report_btn = ttk.Button(action_frame, text="打开 TXT 报告", command=self.open_last_report, state=tk.DISABLED)
        self.report_btn.pack(side=tk.LEFT, padx=(0, 8))
        self.report_dir_btn = ttk.Button(action_frame, text="报告目录", command=self.open_report_dir)
        self.report_dir_btn.pack(side=tk.LEFT, padx=(0, 8))
        self.open_file_btn = ttk.Button(action_frame, text="打开原文件", command=self.open_selected_file)
        self.open_file_btn.pack(side=tk.LEFT, padx=(0, 8))
        self.copy_snippet_btn = ttk.Button(
            action_frame,
            text="复制命中内容",
            command=self.copy_selected_snippet,
            state=tk.DISABLED,
        )
        self.copy_snippet_btn.pack(side=tk.LEFT, padx=(0, 16))

        ttk.Separator(action_frame, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=(0, 12))
        ttk.Button(action_frame, text="导出 TXT", command=lambda: self.export_findings("txt")).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(action_frame, text="导出 CSV", command=lambda: self.export_findings("csv")).pack(side=tk.LEFT, padx=(0, 6))
        ttk.Button(action_frame, text="导出 JSON", command=lambda: self.export_findings("json")).pack(side=tk.LEFT)

        filter_frame = ttk.Frame(outer)
        filter_frame.pack(fill=tk.X, pady=(2, 6))
        ttk.Label(filter_frame, text="级别筛选：").pack(side=tk.LEFT)
        self.severity_var = tk.StringVar(value="全部")
        severity_box = ttk.Combobox(
            filter_frame,
            textvariable=self.severity_var,
            values=SEVERITY_FILTERS,
            state="readonly",
            width=8,
        )
        severity_box.pack(side=tk.LEFT)
        severity_box.bind("<<ComboboxSelected>>", lambda _event: self.populate_findings())

        ttk.Label(filter_frame, text="搜索：").pack(side=tk.LEFT, padx=(14, 4))
        self.search_var = tk.StringVar()
        search_entry = ttk.Entry(filter_frame, textvariable=self.search_var)
        search_entry.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.search_var.trace_add("write", lambda *_args: self.populate_findings())

        self.count_var = tk.StringVar(value="0/0 项")
        ttk.Label(filter_frame, textvariable=self.count_var, foreground="#555555").pack(
            side=tk.RIGHT, padx=(10, 0)
        )

        paned = ttk.PanedWindow(outer, orient=tk.VERTICAL)
        paned.pack(fill=tk.BOTH, expand=True)

        tree_frame = ttk.Frame(paned)
        paned.add(tree_frame, weight=3)

        columns = ("severity", "category", "file", "location", "snippet")
        self.tree = ttk.Treeview(tree_frame, columns=columns, show="headings", selectmode="browse")
        headings = {
            "severity": ("级别", 60),
            "category": ("分类", 130),
            "file": ("文件", 180),
            "location": ("位置", 230),
            "snippet": ("命中内容", 380),
        }
        for column, (text, width) in headings.items():
            self.tree.heading(column, text=text)
            self.tree.column(column, width=width, anchor=tk.W)

        tree_scrollbar = ttk.Scrollbar(tree_frame, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscrollcommand=tree_scrollbar.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        tree_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.tag_configure("高", foreground="#B00020")
        self.tree.tag_configure("中", foreground="#B26A00")
        self.tree.tag_configure("低", foreground="#555555")
        self.tree.tag_configure("信息", foreground="#777777")
        self.tree.bind("<<TreeviewSelect>>", lambda _event: self.show_selected_detail())
        self.tree.bind("<Double-1>", lambda _event: self.open_selected_file())

        detail_frame = ttk.LabelFrame(paned, text="命中详情", padding=8)
        paned.add(detail_frame, weight=1)
        self.detail_text = tk.Text(detail_frame, height=8, wrap=tk.WORD, relief=tk.FLAT)
        detail_scrollbar = ttk.Scrollbar(detail_frame, orient=tk.VERTICAL, command=self.detail_text.yview)
        self.detail_text.configure(yscrollcommand=detail_scrollbar.set, state=tk.DISABLED)
        self.detail_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        detail_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)

        self.status_bar_var = tk.StringVar(value="所有处理均在本地进行，不会上传文档。")
        ttk.Label(outer, textvariable=self.status_bar_var, relief=tk.SUNKEN, anchor=tk.W, padding=(6, 3)).pack(
            fill=tk.X, pady=(8, 0)
        )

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
        if added:
            self.status_var.set(f"已添加 {total} 个文件路径。")
        elif total:
            self.status_var.set(f"列表中已有 {total} 个路径，未重复添加。")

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

    def clear_files(self):
        self.file_list.delete(0, tk.END)
        self.file_paths.clear()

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
