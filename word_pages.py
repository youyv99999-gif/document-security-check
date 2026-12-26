# -*- coding: utf-8 -*-
"""使用本机 Word COM 计算 DOCX 段落的实际分页。

DOCX 的 XML 不保存稳定页码，页码由 Word/WPS 根据字体、页边距和分页符实时排版。
本模块只处理扫描结果中确实需要页码的 Word 正文段落，通过 Word Find 定向定位，
避免对大文档的全部 COM 段落逐一读取（893 段文档全量遍历可能耗时数十秒）。
"""
from __future__ import annotations

import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from scanner_core import local_name


PARAGRAPH_RE = re.compile(r"第\s*(\d+)\s*段")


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


def _match_key(text: str) -> str:
    # Word Range.Text 会包含制表符、单元格结束符和回车；扫描器只拼接 w:t 文本。
    text = re.sub(r"\s+", "", text or "")
    return "".join(ch for ch in text if ord(ch) >= 32)


def extract_docx_paragraph_records(path: str | Path) -> list[dict[str, str]]:
    """按 scanner_core 的 Word 正文遍历顺序提取段落原文和归一化文本。"""
    records: list[dict[str, str]] = []
    with zipfile.ZipFile(path) as z:
        root = ET.fromstring(z.read("word/document.xml"))
        for elem in root.iter():
            if local_name(elem.tag) != "p":
                continue
            raw = "".join(t.text or "" for t in elem.iter() if local_name(t.tag) == "t")
            records.append({"raw": raw, "key": _match_key(raw)})
    return records


def extract_docx_paragraph_texts(path: str | Path) -> list[str]:
    """兼容旧调用：返回归一化后的段落文本。"""
    return [item["key"] for item in extract_docx_paragraph_records(path)]


def body_paragraph_no(finding: dict) -> int | None:
    """从一条 finding 中解析 Word 正文段落号；不适用时返回 None。"""
    if finding.get("xml_part") != "word/document.xml":
        return None
    location = finding.get("location", "")
    if not location.startswith("Word 正文"):
        return None
    match = PARAGRAPH_RE.search(location)
    if not match:
        return None
    try:
        return int(match.group(1))
    except (TypeError, ValueError):
        return None


def build_page_targets(findings: list[dict]) -> dict[int, dict]:
    """收集需要计算页码的正文段落及其命中片段。"""
    targets: dict[int, dict] = {}
    for item in findings:
        paragraph_no = body_paragraph_no(item)
        if paragraph_no is None:
            continue
        entry = targets.setdefault(paragraph_no, {"snippets": []})
        snippet = str(item.get("snippet") or "").strip()
        if snippet and len(entry["snippets"]) < 3 and snippet not in entry["snippets"]:
            entry["snippets"].append(snippet[:120])
    return targets


def _search_candidates(raw: str, snippets: list[str] | None = None):
    """生成适合传给 Word Find 的短文本前缀。"""
    seen: set[str] = set()

    def add_from(text: str):
        text = (text or "").strip()
        # Word Find.Text 最长 255；这里只取更短前缀，降低跨域和特殊结构影响。
        for length in (40, 24, 12):
            candidate = text[:length].strip()
            if len(candidate) < 4:
                continue
            if candidate in seen:
                continue
            seen.add(candidate)
            yield candidate

    yield from add_from(raw)
    for snippet in snippets or []:
        yield from add_from(snippet)


def _page_for_target(doc, start_pos: int, end_pos: int, target: dict) -> tuple[int | None, int | None]:
    """从 start_pos 向后查找一个目标段落，返回页码和该段落结束位置。"""
    expected_key = target.get("key") or _match_key(target.get("raw", ""))
    expected_prefix = expected_key[:40]

    for candidate in _search_candidates(target.get("raw", ""), target.get("snippets")):
        try:
            search_range = doc.Range(start_pos, end_pos)
            find = search_range.Find
            find.ClearFormatting()
            find.Text = candidate
            find.Forward = True
            find.Wrap = 0  # wdFindStop，避免重复从头搜索。
            find.MatchWildcards = False
            if not find.Execute():
                continue

            paragraph_range = search_range.Paragraphs(1).Range
            paragraph_key = _match_key(str(paragraph_range.Text or ""))
            candidate_key = _match_key(candidate)

            # 原文前缀应落在同一段；若前缀因域/制表符差异不匹配，再用命中片段校验。
            if expected_prefix and expected_prefix not in paragraph_key and candidate_key not in paragraph_key:
                continue

            page = int(paragraph_range.Information(1))  # wdActiveEndAdjustedPageNumber
            paragraph_end = int(paragraph_range.End)
            return page, paragraph_end
        except Exception:
            # 单个候选失败时尝试更短前缀；最终失败则保留原段落位置。
            continue

    return None, None


def _word_target_pages(path: Path, targets: dict[int, dict]) -> dict[int, int]:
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
        end_pos = int(doc.Content.End)
        search_start = 0
        page_map: dict[int, int] = {}

        # 按段落顺序向后查找，重复前缀也能依次对应。
        for paragraph_no in sorted(targets):
            page, paragraph_end = _page_for_target(
                doc,
                search_start,
                end_pos,
                targets[paragraph_no],
            )
            if page is not None:
                page_map[paragraph_no] = page
            if paragraph_end is not None and paragraph_end > search_start:
                search_start = paragraph_end

        return page_map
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


def compute_target_page_map(path: str | Path, targets: dict[int, dict]) -> dict[int, int]:
    """只计算指定段落的页码。targets 可由 build_page_targets 生成。"""
    path = Path(path)
    if path.suffix.lower() != ".docx" or not path.exists() or not targets:
        return {}

    records = extract_docx_paragraph_records(path)
    prepared: dict[int, dict] = {}
    for paragraph_no, meta in targets.items():
        if paragraph_no < 1 or paragraph_no > len(records):
            continue
        record = records[paragraph_no - 1]
        prepared[paragraph_no] = {
            "raw": record["raw"],
            "key": record["key"],
            "snippets": (meta or {}).get("snippets", []) if isinstance(meta, dict) else [],
        }

    if not prepared:
        return {}
    return _word_target_pages(path, prepared)


def apply_page_mapping(findings: list[dict], page_map: dict[int, int]) -> int:
    """把页码写入属于 Word 正文段落的 findings，返回更新条数。"""
    updated = 0

    for item in findings:
        paragraph_no = body_paragraph_no(item)
        if paragraph_no is None:
            continue

        page = page_map.get(paragraph_no)
        if not page:
            continue

        item["page"] = page
        location = item.get("location", "")
        if f"第 {page} 页" not in location:
            item["location"] = location.replace(
                "Word 正文·",
                f"Word 正文·第 {page} 页",
                1,
            )
        updated += 1

    return updated


def enrich_docx_findings(path: str | Path, findings: list[dict]) -> int:
    """仅当存在可映射的正文结果时打开 Word，并更新这些 findings。"""
    targets = build_page_targets(findings)
    if not targets:
        return 0
    page_map = compute_target_page_map(path, targets)
    if not page_map:
        return 0
    return apply_page_mapping(findings, page_map)
