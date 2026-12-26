# -*- coding: utf-8 -*-
"""命令行入口：保留拖拽 BAT 和终端批量扫描用法。"""
from __future__ import annotations

import os
import sys

from scanner_core import scan_paths, write_txt_report


def main(argv=None) -> int:
    argv = list(sys.argv if argv is None else argv)
    compute_pages = "--pages" in argv or os.environ.get("DOC_SCAN_COMPUTE_PAGES") == "1"
    file_args = [arg for arg in argv[1:] if arg != "--pages"]

    if not file_args:
        print("请把一个或多个 Word/Excel/PPT/PDF 文件拖到“拖拽文档到这里扫描.bat”图标上。")
        print("如需调用 Word 计算页码，可使用：python scan_document.py --pages 文件.docx")
        if not os.environ.get("DOC_SCAN_NO_PAUSE"):
            input("按回车退出...")
        return 1

    findings = []

    def progress(index, total, current_path, status):
        if status == "start":
            print(f"[{index + 1}/{total}] 扫描：{current_path}")
        elif status == "pages":
            print(f"[{index + 1}/{total}] 正在调用 Word 计算页码：{current_path}")

    paths, findings = scan_paths(file_args, progress=progress, compute_pages=compute_pages)
    report, counts = write_txt_report(paths, findings)

    print("=" * 70)
    print(f"扫描完成：高 {counts['高']}，中 {counts['中']}，低 {counts['低']}，信息 {counts['信息']}")
    print(f"报告：{report}")
    print("=" * 70)

    if not os.environ.get("DOC_SCAN_NO_OPEN"):
        try:
            os.startfile(report)  # type: ignore[attr-defined]
        except Exception:
            pass

    if not os.environ.get("DOC_SCAN_NO_PAUSE"):
        input("按回车退出...")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
