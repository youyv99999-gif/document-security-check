# -*- coding: utf-8 -*-
"""使用本机 Word COM 计算 DOCX 段落的实际分页。

DOCX 的 XML 不保存稳定页码，页码由 Word/WPS 根据字体、页边距和分页符实时排版。
本模块在安装了桌面版 Word 时只读打开文档，按段落文本顺序对齐扫描器统计的段落号。
"""
from __future__ import annotations

import re
import zipfile
from collections import defaultdict, deque
from pathlib import Path
from xml.etree import ElementTree as ET

from scanner_core import local_name


def word_com_available() -> bool:
    """检查 Word.Application COM 注册项；不实际启动 Word。"""
    try:
        import winreg
    except ImportError:
        return False

    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application"):
            return True
    except OSError:
        return False


def _match_key(text: str, prefix_only: bool = False) -> str:
    # Word Range.Text 会包含制表符、单元格结束符和回车；扫描器只拼接 w:t 文本。
    text = re.sub(r"\s+", "", text or "")
    text = "".join(ch for ch in text if ord(ch) >= 32)
    if prefix_only and len(text) > 40:
        return text[:40]
    return text


def extract_docx_paragraph_texts(path: Path) -> list[str]:
    """按 scanner_core 的 Word 正文遍历顺序提取段落文本。"""
    paragraphs: list[str] = []
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("word/document.xml"))
        for elem in root.iter():
            if local_name(elem.tag) != "p":
                continue
            text = "".join(t.text or "" for t in elem.iter() if local_name(t.tag) == "t")
            paragraphs.append(_match_key(text))
    return paragraphs


def _word_paragraph_pages(path: Path) -> list[tuple[int | None, str]]:
    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        try:
            word.AutomationSecurity = 3  # msoAutomationSecurityForceDisable
        except Exception:
            pass

        doc = word.Documents.Open(
            str(path),
            ReadOnly=True,
            ConfirmConversions=False,
            AddToRecentFiles=False,
        )
        result: list[tuple[int | None, str]] = []
        for paragraph in doc.Paragraphs:
            page: int | None
            try:
                # wdActiveEndAdjustedPageNumber = 1，使用文档显示的页码编号。
                page = int(paragraph.Range.Information(1))
            except Exception:
                page = None
            try:
                text = str(paragraph.Range.Text or "")
            except Exception:
                text = ""
            result.append((page, _match_key(text)))
        return result
    finally:
        if doc is not None:
            try:
                doc.Close(SaveChanges=False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def compute_docx_page_map(path: str | Path) -> dict[int, int]:
    """返回 {扫描器段落序号: Word 页码}。"""
    path = Path(path)
    if path.suffix.lower() != ".docx" or not path.exists():
        return {}

    scanner_paragraphs = extract_docx_paragraph_texts(path)
    word_paragraphs = _word_paragraph_pages(path)

    exact_queues: dict[str, deque[tuple[int, int | None]]] = defaultdict(deque)
    prefix_queues: dict[str, deque[tuple[int, int | None]]] = defaultdict(deque)

    for word_index, (page, text) in enumerate(word_paragraphs, 1):
        if not text or page is None:
            continue
        exact_queues[text].append((word_index, page))
        prefix_queues[text[:40]].append((word_index, page))

    mapping: dict[int, int] = {}
    for paragraph_no, text in enumerate(scanner_paragraphs, 1):
        if not text:
            continue

        candidate = None
        exact_queue = exact_queues.get(text)
        if exact_queue:
            candidate = exact_queue.popleft()
        else:
            prefix_queue = prefix_queues.get(text[:40])
            if prefix_queue:
                candidate = prefix_queue.popleft()

        if candidate is not None:
            _word_index, page = candidate
            mapping[paragraph_no] = page

    return mapping


def apply_page_mapping(findings: list[dict], page_map: dict[int, int]) -> int:
    """把页码写入属于 Word 正文段落的 findings，返回更新条数。"""
    updated = 0
    paragraph_re = re.compile(r"第\s*(\d+)\s*段")

    for item in findings:
        xml_part = item.get("xml_part", "")
        location = item.get("location", "")
        if xml_part != "word/document.xml" or not location.startswith("Word 正文"):
            continue

        match = paragraph_re.search(location)
        if not match:
            continue

        paragraph_no = int(match.group(1))
        page = page_map.get(paragraph_no)
        if not page:
            continue

        item["page"] = page
        if f"第 {page} 页" not in location:
            item["location"] = location.replace(
                "Word 正文·",
                f"Word 正文·第 {page} 页",
                1,
            )
        updated += 1

    return updated


def enrich_docx_findings(path: str | Path, findings: list[dict]) -> int:
    """打开 DOCX 计算页码并更新本文件的 findings。"""
    page_map = compute_docx_page_map(path)
    if not page_map:
        return 0
    return apply_page_mapping(findings, page_map)
