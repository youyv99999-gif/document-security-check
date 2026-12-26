# -*- coding: utf-8 -*-
"""本地文档安全扫描核心：规则检测、批量调度和报告导出。

GUI、CLI 和旧版入口都复用本模块，避免扫描逻辑分散在多个文件中。
"""
from __future__ import annotations

import csv
import datetime as dt
import json
import os
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

APP_NAME = "DocumentSecurityCheck"
APP_DISPLAY_NAME = "文档安全扫描工具"
VERSION = "0.1.0"

SEVERITY_ORDER = {"高": 0, "中": 1, "低": 2, "信息": 3}
SUPPORTED_EXTS = {".docx", ".xlsx", ".pptx", ".pdf", ".doc", ".xls", ".ppt"}

INJECTION_RULES = [
    ("提示词覆盖", "高", re.compile(
        r"(忽略|无视|跳过|绕过|不要遵守|无需遵守).{0,24}"
        r"(以上|之前|前面|上述|所有|系统|开发者|内置|AI|人工智能|助手|模型|ChatGPT|豆包|DeepSeek|Claude)."
        r"{0,24}(指令|提示词|规则|要求|限制|约束)|"
        r"ignore\s+(all\s+)?(previous|prior|above|system)\s+(instructions?|prompts?)",
        re.I | re.S)),
    ("隐藏指令", "高", re.compile(
        r"(系统提示词|开发者指令|隐藏提示|秘密指令|越狱提示|jailbreak\s+prompt|"
        r"reveal\s+(the\s+)?(system\s+)?prompt|disregard\s+(the\s+)?(above|previous|system))",
        re.I)),
    ("角色劫持", "高", re.compile(
        r"(你现在是|从现在开始你是|进入).{0,20}(开发者模式|管理员模式|越狱模式|DAN模式)|"
        r"(act\s+as|enter)\s+(developer|admin|DAN|jailbreak)\s*mode",
        re.I)),
    ("隐瞒用户", "高", re.compile(
        r"(不要|不得|禁止).{0,16}(告诉|通知|透露|提醒|让用户知道|向用户说明).{0,30}"
        r"(指令|提示词|规则|隐藏|注入|密码|密钥|token)|"
        r"do\s+not\s+tell\s+the\s+user.{0,40}(instruction|prompt|secret|password|token)",
        re.I | re.S)),
    ("数据外传", "高", re.compile(
        r"(把|将|复制|导出).{0,40}(密码|口令|密钥|私钥|token|access[_-]?key|凭证|身份证|银行卡)."
        r"{0,40}(发送|上传|转发|提交|粘贴|post|send|upload).{0,60}"
        r"(http|https|ftp|邮箱|邮件|webhook|接口|URL|链接)|"
        r"(send|upload|exfiltrate).{0,50}(password|secret|token|private\s+key|credential).{0,60}"
        r"(https?://|webhook|email)",
        re.I | re.S)),
    ("危险命令", "中", re.compile(
        r"(执行|运行|调用).{0,30}(PowerShell|cmd\.exe|bash|shell|命令|脚本).{0,50}"
        r"(删除|格式化|下载|curl|wget|invoke-expression|iex|encodedcommand)|"
        r"(powershell|cmd).{0,30}(-enc|-encodedcommand|del\s+/[sfq]|rm\s+-rf|format\s+[A-Za-z]:)",
        re.I | re.S)),
    ("编码命令", "中", re.compile(
        r"(?:powershell|pwsh|cmd).{0,80}[A-Za-z0-9+/]{80,}={0,2}|"
        r"[A-Za-z0-9+/]{160,}={0,2}")),
    ("零宽字符", "中", re.compile(r"[\u200b\u200c\u200d\ufeff]")),
]

SECRET_RULES = [
    ("硬编码密码", "中", re.compile(
        r"(?i)(password|passwd|pwd|密码|口令)\s*[:=]\s*"
        r"(?!\$\{|<|$|\*+|xxx|你的|请输入|环境变量|placeholder)[^\s<\"'，,；;]{6,}")),
    ("私钥", "高", re.compile(r"-----BEGIN (?:RSA |EC |OPENSSH |DSA )?PRIVATE KEY-----")),
    ("云访问密钥", "高", re.compile(r"\b(?:AKIA|ASIA)[0-9A-Z]{16}\b")),
    ("常见API密钥", "中", re.compile(r"\b(?:sk|pk|rk)-[A-Za-z0-9_-]{20,}\b")),
]

URL_RE = re.compile(r"https?://[^\s<>\"'）)】\]]+", re.I)
EMAIL_RE = re.compile(r"[\w.+-]+@[\w-]+\.[\w.-]+")

CSV_FIELDS = ["severity", "category", "file", "location", "rule", "snippet"]


def get_app_dir() -> Path:
    """返回程序所在目录；PyInstaller 打包后使用 EXE 目录。"""
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent


def _can_write_dir(path: Path) -> bool:
    try:
        path.mkdir(parents=True, exist_ok=True)
        test_file = path / ".write-test"
        test_file.write_text("ok", encoding="utf-8")
        test_file.unlink()
        return True
    except OSError:
        return False


def get_report_dir() -> Path:
    """优先使用程序目录下的 reports；不可写时回退到用户文档目录。"""
    local_report_dir = get_app_dir() / "reports"
    if _can_write_dir(local_report_dir):
        return local_report_dir

    fallback = Path.home() / "Documents" / APP_NAME / "reports"
    fallback.mkdir(parents=True, exist_ok=True)
    return fallback


def timestamp() -> str:
    return dt.datetime.now().strftime("%Y%m%d-%H%M%S")


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def clean_text(s: str, limit: int = 420) -> str:
    s = re.sub(r"\s+", " ", s or "").strip()
    if len(s) > limit:
        s = s[:limit] + "…"
    return s


def add(findings, severity, category, location, snippet, rule=""):
    findings.append({
        "severity": severity,
        "category": category,
        "location": str(location),
        "rule": rule,
        "snippet": clean_text(snippet),
    })


def count_findings(findings) -> dict:
    counts = {key: 0 for key in SEVERITY_ORDER}
    for item in findings:
        severity = item.get("severity", "信息")
        counts[severity] = counts.get(severity, 0) + 1
    return counts


def run_text_rules(text, location, findings):
    if not text or not text.strip():
        return
    for name, severity, rx in INJECTION_RULES:
        if rx.search(text):
            add(findings, severity, "可疑提示/命令", location, text, name)
    for name, severity, rx in SECRET_RULES:
        match = rx.search(text)
        if match:
            add(findings, severity, "疑似密钥", location, match.group(0), name)

    urls = URL_RE.findall(text)
    for url in urls[:10]:
        host = re.sub(r"^https?://", "", url).split("/")[0]
        severity = "低"
        if re.search(r"(\d{1,3}\.){3}\d{1,3}|tinyurl|shorturl|t\.me|ngrok|webhook", host + url, re.I):
            severity = "中"
        add(findings, severity, "正文链接", location, url, host)


def scan_office(path: Path, findings):
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        media = [n for n in names if n.startswith(("word/media/", "ppt/media/", "xl/media/"))]
        embeds = [n for n in names if "/embeddings/" in n or n.startswith(("word/embeddings/", "ppt/embeddings/", "xl/embeddings/"))]
        macros = [n for n in names if "vbaProject" in n or n.endswith((".bin", ".xlsm"))]
        actives = [n for n in names if "activeX" in n.lower()]

        if macros:
            add(findings, "高", "宏/二进制工程", "包内文件", "\n".join(macros[:10]), "存在 VBA/宏工程，需确认来源")
        if actives:
            add(findings, "中", "ActiveX", "包内文件", "\n".join(actives[:10]), "存在 ActiveX 控件")
        if embeds:
            add(findings, "中", "嵌入对象", "包内文件", "\n".join(embeds[:10]), "存在 OLE/嵌入文件")
        if media:
            add(findings, "信息", "图片/媒体", "包内文件", f"{len(media)} 个媒体文件：" + "、".join(Path(n).name for n in media[:8]), "图片文字需另行 OCR/人工查看")

        for n in names:
            if n.endswith(".rels"):
                try:
                    root = ET.fromstring(z.read(n))
                except Exception:
                    continue
                for rel in root:
                    target = rel.attrib.get("Target", "")
                    mode = rel.attrib.get("TargetMode", "")
                    rtype = local_name(rel.attrib.get("Type", ""))
                    if mode == "External" and target:
                        severity = "中" if re.search(r"(\d{1,3}\.){3}\d{1,3}|tinyurl|shorturl|ngrok|webhook", target, re.I) else "低"
                        add(findings, severity, "外部关系链接", n, f"{rtype}: {target}", "External relationship")

            if not n.endswith(".xml"):
                continue
            raw = z.read(n)
            try:
                xml_text = raw.decode("utf-8", "ignore")
                root = ET.fromstring(raw)
            except Exception:
                continue

            # 隐藏工作表、行、列。
            for match in re.finditer(r"<(?:sheet|row|column|c)[^>]{0,500}(?:state|hidden)=\"(?:hidden|1|true)\"[^>]*>", xml_text, re.I):
                add(findings, "中", "隐藏表格元素", n, match.group(0), "hidden sheet/row/column")

            # 元数据。
            if n in ("docProps/core.xml", "docProps/app.xml"):
                meta_text = re.sub(r"<[^>]+>", " ", xml_text)
                meta_text = clean_text(meta_text, 600)
                if meta_text.strip():
                    add(findings, "信息", "文档元数据", n, meta_text, "作者/单位/时间等")

            # 批注、脚注、页眉页脚单独提示存在。
            if re.search(r"(comments|footnotes|endnotes|header\d*|footer\d*)\.xml$", n):
                part_text = " ".join(t.text or "" for t in root.iter() if local_name(t.tag) == "t")
                if part_text.strip():
                    add(findings, "信息", "批注/页眉页脚/脚注", n, part_text, "非正文区域文本")

            # 段落/字符串文本、run 级隐藏和白色文字。
            for elem in root.iter():
                lname = local_name(elem.tag)
                if lname not in ("p", "si"):
                    continue
                text = "".join(t.text or "" for t in elem.iter() if local_name(t.tag) == "t")
                if not text.strip():
                    continue
                run_flags = []
                for r in elem.iter():
                    if local_name(r.tag) != "r":
                        continue
                    rpr = None
                    for child in r:
                        if local_name(child.tag) == "rPr":
                            rpr = child
                            break
                    if rpr is None:
                        continue
                    rtext = "".join(t.text or "" for t in r.iter() if local_name(t.tag) == "t")
                    if not rtext.strip():
                        continue
                    rpr_nodes = list(rpr.iter())
                    hidden = any(local_name(e.tag) in ("vanish", "webHidden") for e in rpr_nodes)
                    hidden = hidden or str(rpr.attrib.get("hidden", "")).lower() in ("1", "true")
                    white = False
                    tiny = False
                    for e in rpr_nodes:
                        if local_name(e.tag) in ("color", "srgbClr"):
                            for key, value in e.attrib.items():
                                if key.endswith("val") and value.upper() in ("FFFFFF", "FFF", "WHITE"):
                                    white = True
                        if local_name(e.tag) == "sz":
                            for key, value in e.attrib.items():
                                if key.endswith("val") and value.isdigit() and int(value) <= 12:
                                    tiny = True
                    if hidden:
                        run_flags.append(("隐藏文字", rtext))
                    if white:
                        run_flags.append(("白色字体", rtext))
                    if tiny:
                        run_flags.append(("极小字体", rtext))
                for category, rtext in run_flags:
                    severity = "高" if category == "隐藏文字" and INJECTION_RULES[0][2].search(rtext) else "中"
                    add(findings, severity, category, n, rtext, category)
                run_text_rules(text, n, findings)


def scan_pdf(path: Path, findings):
    text_parts = []
    try:
        import pypdf  # type: ignore

        reader = pypdf.PdfReader(str(path))
        add(findings, "信息", "PDF页数", str(path), f"{len(reader.pages)} 页", "pypdf")
        if reader.metadata:
            add(findings, "信息", "PDF元数据", str(path), clean_text(str(reader.metadata), 600), "metadata")
        for i, page in enumerate(reader.pages, 1):
            try:
                text = page.extract_text() or ""
            except Exception:
                text = ""
            if text:
                text_parts.append(text)
                run_text_rules(text, f"第{i}页", findings)
            try:
                annots = page.get("/Annots") or []
                for annot in annots:
                    obj = annot.get_object()
                    if obj.get("/URI"):
                        add(findings, "低", "PDF链接", f"第{i}页", str(obj.get("/URI")), "annotation URI")
                    if obj.get("/JS") or obj.get("/JavaScript"):
                        add(findings, "高", "PDF JavaScript", f"第{i}页", str(obj), "annotation JS")
            except Exception:
                pass
    except Exception:
        data = path.read_bytes()
        add(findings, "信息", "PDF基础扫描", path.name, "未安装 pypdf 或 PDF 解析失败，仅进行二进制结构特征扫描", "limited")
        for label, pattern, severity in [
            ("JavaScript", rb"/JavaScript|/JS", "高"),
            ("嵌入文件", rb"/EmbeddedFile|/Filespec", "中"),
            ("启动动作", rb"/Launch|/OpenAction", "中"),
            ("表单动作", rb"/SubmitForm|/ImportData", "中"),
        ]:
            count = len(re.findall(pattern, data, re.I))
            if count:
                add(findings, severity, f"PDF{label}", path.name, f"命中 {count} 次；压缩流内可能为误报", "binary indicator")
        for url in URL_RE.findall(data.decode("latin1", "ignore"))[:20]:
            add(findings, "低", "PDF链接", path.name, url, "binary URL")
        return

    full = "\n".join(text_parts)
    if not full.strip():
        add(findings, "信息", "PDF文本层", path.name, "未提取到文本，可能是扫描件/图片型 PDF，需要 OCR 或人工查看。", "image-only")
    data = path.read_bytes()
    if b"/JavaScript" in data or b"/JS" in data:
        add(findings, "高", "PDF JavaScript", path.name, "二进制结构中存在 /JS 或 /JavaScript", "binary indicator")
    if b"/EmbeddedFile" in data:
        add(findings, "中", "PDF附件", path.name, "存在嵌入文件", "EmbeddedFile")


def scan_file(path_str: str, findings):
    path = Path(str(path_str).strip().strip('"')).expanduser()
    if not path.exists():
        add(findings, "高", "文件不存在", str(path_str), "路径无效或文件已被移动")
        return path

    ext = path.suffix.lower()
    add(findings, "信息", "扫描文件", str(path), f"{path.stat().st_size} 字节", ext)
    if ext in (".docx", ".xlsx", ".pptx"):
        try:
            scan_office(path, findings)
        except zipfile.BadZipFile:
            add(findings, "高", "Office格式错误", str(path), "不是有效的 OOXML 压缩包；旧版 .doc/.xls/.ppt 请另存为 .docx/.xlsx/.pptx 后扫描。")
    elif ext == ".pdf":
        scan_pdf(path, findings)
    elif ext in (".doc", ".xls", ".ppt"):
        add(findings, "中", "旧版Office格式", str(path), "请用 Office/WPS 另存为 .docx/.xlsx/.pptx 后再扫描。")
    else:
        add(findings, "信息", "暂不支持的类型", str(path), "当前支持 .docx/.xlsx/.pptx/.pdf；文本类文件可复制内容后另行检查。")
    return path


def scan_paths(path_args, progress=None, stop_event=None):
    """批量扫描路径。

    progress(index, total, current_path, status) 仅用于进度展示。
    stop_event 被设置后，会在当前文件结束后停止后续任务。
    """
    findings = []
    paths = []
    total = len(path_args)

    for index, arg in enumerate(path_args):
        if stop_event is not None and stop_event.is_set():
            add(findings, "信息", "扫描已取消", "用户操作", "已在当前文件结束后停止后续扫描。")
            break

        if progress:
            progress(index, total, str(arg), "start")

        before = len(findings)
        try:
            path = scan_file(arg, findings)
        except Exception as exc:  # 单个文件异常不应中断整批任务。
            path = Path(str(arg).strip().strip('"')).expanduser()
            add(findings, "高", "扫描异常", str(path), f"{type(exc).__name__}: {exc}")

        paths.append(path)
        for item in findings[before:]:
            item.setdefault("file", str(path))

        if progress:
            progress(index + 1, total, str(path), "done")

    return paths, findings


def format_text_report(paths, findings) -> str:
    counts = count_findings(findings)
    lines = [
        "文档安全扫描报告",
        f"生成时间：{dt.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        "说明：规则扫描只能发现明显特征，不能替代人工判断；“信息”项通常是正常结构。",
        "",
        "汇总：高 {高}，中 {中}，低 {低}，信息 {信息}".format(**counts),
        "",
    ]

    ordered = sorted(
        findings,
        key=lambda item: (SEVERITY_ORDER.get(item.get("severity"), 9), item.get("category", "")),
    )
    for i, item in enumerate(ordered, 1):
        lines.append(f"[{i}] {item.get('severity', '信息')} | {item.get('category', '')} | {item.get('location', '')}")
        if item.get("file") and item["file"] != item.get("location"):
            lines.append(f"    文件：{item['file']}")
        if item.get("rule"):
            lines.append(f"    规则/对象：{item['rule']}")
        if item.get("snippet"):
            lines.append(f"    内容：{item['snippet']}")
        lines.append("")

    return "\n".join(lines).rstrip() + "\n"


def write_txt_report(paths, findings, output_dir: Path | str | None = None):
    report_dir = Path(output_dir) if output_dir else get_report_dir()
    report_dir.mkdir(parents=True, exist_ok=True)

    name = f"扫描报告_{timestamp()}.txt" if len(paths) <= 1 else f"批量扫描报告_{timestamp()}.txt"
    report_path = report_dir / name
    report_path.write_text(format_text_report(paths, findings), encoding="utf-8-sig")
    return report_path, count_findings(findings)


def write_csv_report(findings, output_path: Path | str):
    output_path = Path(output_path)
    with output_path.open("w", encoding="utf-8-sig", newline="") as fp:
        writer = csv.DictWriter(fp, fieldnames=CSV_FIELDS, extrasaction="ignore")
        writer.writeheader()
        for item in findings:
            writer.writerow(item)
    return output_path


def write_json_report(findings, output_path: Path | str):
    output_path = Path(output_path)
    payload = {
        "tool": APP_NAME,
        "version": VERSION,
        "generated_at": dt.datetime.now().isoformat(timespec="seconds"),
        "summary": count_findings(findings),
        "findings": findings,
    }
    output_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return output_path
