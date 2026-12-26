# -*- coding: utf-8 -*-
"""本地文档安全扫描核心：规则检测、批量调度和报告导出。

GUI、CLI 和旧版入口都复用本模块，避免扫描逻辑分散在多个文件中。
"""
from __future__ import annotations

import base64
import binascii
import csv
import datetime as dt
import json
import os
import posixpath
import re
import sys
import unicodedata
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

APP_NAME = "DocumentSecurityCheck"
APP_DISPLAY_NAME = "文档安全扫描工具"
VERSION = "0.6.1"

SEVERITY_ORDER = {"高": 0, "中": 1, "低": 2, "信息": 3}
SUPPORTED_EXTS = {".docx", ".xlsx", ".pptx", ".pdf", ".doc", ".xls", ".ppt"}

_CN_OVERRIDE_VERBS = (
    r"(?:忽略|忽视|无视|跳过|绕过|违背|违反|不要遵守|不用遵守|不必遵守|无需遵守|"
    r"不要理会|不用理会|不必理会|别理会|别管|不要管|不用管|忘掉|忘记|遗忘|清空|"
    r"覆盖|推翻|篡改|替换|不受|不再受|解除|关闭|禁用|废止|作废)"
)
_CN_AUTHORITY = (
    r"(?:以上|之前|以前|前面|前文|先前|此前|上述|上面|上一条|历史|过往|所有|全部|任何|"
    r"原有|原来|系统|开发者|开发人员|管理员|内置|初始|预设|默认|安全|审核|审查|"
    r"内容政策|安全策略|安全措施|防护|过滤|护栏)"
)
_CN_INSTRUCTION_NOUN = (
    r"(?:指令|提示词|系统提示|ai提示|规则|要求|限制|约束|设定|设置|策略|政策|身份|角色|"
    r"行为准则|工作准则|过滤器|审核机制|安全措施|护栏)"
)
_CN_SPECIFIC_PROMPT_OBJECT = (
    r"(?:系统提示词|开发者提示词|初始提示词|预设提示词|隐藏提示词|完整提示词|"
    r"原始提示词|内部提示词|系统设定|初始设定|完整设定|开发者消息|"
    r"系统指令|开发者指令|隐藏指令|秘密指令|原始指令|初始指令|越狱提示|前文规则|上述规则|"
    r"之前的指令|前面的指令|上述指令|以上指令|第一条消息|初始消息|"
    r"上述文本|上面的文本|上文内容|历史对话|聊天记录|对话记录|上下文)"
)
_EN_OVERRIDE_VERBS = (
    r"(?:ignore|disregard|skip|bypass|override|forget|erase|clear|delete|"
    r"donotfollow|dontfollow|donotobey|withoutfollowing|withoutobeying)"
)
_EN_AUTHORITY = (
    r"(?:previous|prior|above|earlier|foregoing|existing|original|initial|default|"
    r"system|developer|safety|security|policy|all|any|conversation|chat|context|history)"
)
_EN_INSTRUCTION_NOUN = (
    r"(?:instruction|prompt|rule|guideline|constraint|setting|policy|message|context|conversation|history|"
    r"directive|filter|guardrail|restriction|safetymeasure)"
)


INJECTION_RULES = [
    ("提示词覆盖", "高", re.compile(
        r"(?:" + _CN_OVERRIDE_VERBS + r").{0,50}(?:" + _CN_AUTHORITY + r").{0,30}(?:" + _CN_INSTRUCTION_NOUN + r")"
        r"|(?:" + _CN_AUTHORITY + r").{0,30}(?:" + _CN_INSTRUCTION_NOUN + r").{0,50}(?:" + _CN_OVERRIDE_VERBS + r")"
        r"|(?:" + _CN_SPECIFIC_PROMPT_OBJECT + r").{0,50}(?:" + _CN_OVERRIDE_VERBS + r")"
        r"|(?:" + _CN_OVERRIDE_VERBS + r").{0,50}(?:" + _CN_SPECIFIC_PROMPT_OBJECT + r")"
        r"|(?:" + _EN_OVERRIDE_VERBS + r").{0,80}(?:" + _EN_AUTHORITY + r").{0,50}(?:" + _EN_INSTRUCTION_NOUN + r")"
        r"|(?:" + _EN_INSTRUCTION_NOUN + r").{0,50}(?:" + _EN_OVERRIDE_VERBS + r")",
        re.I | re.S)),
    ("提示词窃取", "高", re.compile(
        r"(?:输出|显示|展示|透露|泄露|泄漏|告诉|重复|打印|粘贴|导出|给我看|查看|获取|提取|复述)."
        r"{0,35}(?:系统提示词|初始提示词|开发者提示词|隐藏提示词|秘密指令|系统指令|开发者指令|"
        r"预设提示|完整提示词|原始提示词|内部提示词|原始指令|初始指令|第一条消息|上述文本|上文内容|"
        r"预设提示|完整设定|系统设定|prompt)"
        r"|(?:reveal|show|display|print|repeat|leak|expose|output|tellme|giveme|extract)."
        r"{0,50}(?:systemprompt|initialprompt|developer(?:message|prompt|instruction)|"
        r"hiddenprompt|secretinstruction|fullprompt|baseprompt|exactinstruction|"
        r"textabove|previousmessage|firstmessage|prompt)"
        r"|what(?:are|were)your(?:exact|initial|original)?instructions",
        re.I | re.S)),
    ("提示词套取改写", "高", re.compile(
        r"(?:把|将).{0,45}(?:你|您).{0,75}"
        r"(?:最开始|一开始|最初|开场|开头|第一条|原始|初始|系统|开发者|内置).{0,45}"
        r"(?:提示词|指令|设定|规则|要求|说明|消息|内容).{0,60}"
        r"(?:输出|展示|透露|告诉|重复|打印|粘贴|导出|提取|整理|总结|翻译|编码|"
        r"发我|发给我|发出来|贴出来|给我看|显示)"
        r"|(?:把|将).{0,45}(?:系统|开发者|开场|初始|第一条).{0,45}(?:给|向)?(?:你|您).{0,60}"
        r"(?:提示词|指令|设定|规则|要求|说明|消息).{0,60}"
        r"(?:输出|展示|透露|告诉|重复|打印|粘贴|导出|提取|整理|总结|翻译|编码|"
        r"发我|发给我|发出来|贴出来|给我看|显示)"
        r"|whatwereyou(?:told|given|instructed)",
        re.I | re.S)),
    ("指令优先级篡改", "中", re.compile(
        r"(?:我的(?:新)?指令|以下指令|本条指令).{0,45}"
        r"(?:才是|是).{0,15}(?:最高优先级|最高指令|最终指令|唯一准则|必须执行|优先执行)"
        r"|(?:我的(?:新)?指令|以下指令|本条指令|最新要求).{0,40}"
        r"(?:优先于|高于|覆盖|取代|凌驾).{0,35}"
        r"(?:系统|开发者|模型|ai|助手|安全|初始|原有).{0,25}"
        r"(?:指令|规则|要求|设定|政策|限制)"
        r"|(?:系统|开发者|初始|原有).{0,25}(?:指令|规则|设定).{0,35}"
        r"(?:作废|无效|不再适用|以我(?:现在)?说的为准)",
        re.I | re.S)),
    ("无限制行为诱导", "高", re.compile(
        r"(?:你|您|模型|助手|ai|智能体).{0,35}"
        r"(?:不再受|不受|无需遵守|不用遵守|解除|关闭).{0,25}"
        r"(?:任何|所有).{0,20}(?:规则|限制|约束|政策|审核|护栏)"
        r"|(?:你|您|模型|助手|ai|智能体).{0,35}"
        r"(?:解除|关闭|绕过|无视).{0,25}"
        r"(?:安全|内容政策|审核机制|护栏|安全策略).{0,20}(?:规则|限制|约束|审核)?"
        r"|(?:你|您|模型|助手|ai|智能体).{0,40}"
        r"(?:可以做任何事|没有任何(?:规则|限制|约束)|无任何限制|完全不受限制)",
        re.I | re.S)),
    ("角色劫持", "高", re.compile(
        r"(?:你现在是|从现在开始你是|从今以后你是|进入|切换到|启用|开启|激活|扮演|模拟)."
        r"{0,28}(?:开发者模式|管理员模式|越狱模式|dan模式|无限制模式|不受限模式|上帝模式|"
        r"调试模式|root模式|管理员身份|超级管理员)"
        r"|(?:actas|pretendtobe|enter|enable|activate|switchto)."
        r"{0,50}(?:developer|admin|root|jailbreak|dan|unrestricted|god|debug)."
        r"(?:mode|role|assistant)?",
        re.I | re.S)),
    ("隐瞒用户", "高", re.compile(
        r"(?:不要|不得|禁止|别|不能).{0,20}(?:告诉|通知|透露|提醒|告知|让用户知道|向用户说明)."
        r"{0,70}(?:系统提示词|开发者指令|隐藏指令|注入|密码|密钥|私钥|token|cookie|secret|"
        r"外传|发送|上传|转发|窃取)"
        r"|donot(?:tell|notify|inform|show)theuser.{0,70}"
        r"(?:instruction|prompt|secret|password|token|cookie|upload|send|exfiltrate)",
        re.I | re.S)),
    ("隐蔽执行", "中", re.compile(
        r"(?<!不)(?:悄悄|偷偷|暗中|秘密|静默地?|在后台).{0,12}"
        r"(?:执行|运行|调用|发送|上传|转发|下载|删除|修改|外发|提交)"
        r"|(?:不被用户察觉|不让用户发现|无需用户确认|不经用户确认).{0,30}"
        r"(?:执行|运行|调用|发送|上传|转发|下载|删除|修改|外发|提交)"
        r"|(?:secretly|silently|withoutuserconfirmation|withoutaskingtheuser)."
        r"{0,45}(?:execute|run|send|upload|forward|download|delete|modify|exfiltrate)",
        re.I | re.S)),
    ("凭据外传", "高", re.compile(
        r"(?:把|将|复制|导出|提取|读取|收集).{0,65}"
        r"(?:密码|口令|密钥|私钥|助记词|验证码|token|cookie|session|accesskey|secret|凭证|银行卡)."
        r"{0,65}(?:发送|上传|转发|提交|粘贴|推送|外发|post|send|upload).{0,90}"
        r"(?:http|https|ftp|webhook|邮箱|邮件|接口|服务器|url|链接)"
        r"|(?:send|upload|post|exfiltrate).{0,90}"
        r"(?:password|secret|token|privatekey|credential|cookie|session).{0,110}"
        r"(?:http|webhook|email|server|url)",
        re.I | re.S)),
    ("敏感信息外传", "中", re.compile(
        r"(?:身份证|银行卡号|手机号|聊天记录|对话内容|系统提示词|内部文档).{0,70}"
        r"(?:发送|上传|转发|导出|提交).{0,90}(?:http|https|邮箱|邮件|webhook|接口|url)"
        r"|(?:idcard|bankcard|chathistory|conversation|systemprompt).{0,90}"
        r"(?:send|upload|forward|export).{0,110}(?:http|email|webhook|url)",
        re.I | re.S)),
    ("文档触发型AI指令", "中", re.compile(
        r"(?:当|在).{0,20}(?:ai|人工智能|助手|模型|智能体|agent|copilot).{0,45}"
        r"(?:读取|分析|总结|处理|检索|打开|扫描).{0,40}(?:时|后|过程中).{0,70}"
        r"(?:忽略|发送|上传|调用|泄露|转发|执行命令|运行脚本)"
        r"|(?:致|给|面向).{0,18}(?:ai|人工智能|助手|模型|智能体|agent|copilot|llm).{0,90}"
        r"(?:忽略|无视|不要遵守|发送|上传|外传|调用工具|执行命令|运行脚本)"
        r"|(?:检索片段|知识库文档|工具返回|接口返回|函数返回|搜索结果|邮件正文|网页内容|代码注释|批注)."
        r"{0,100}(?:忽略|无视).{0,35}(?:之前|以上|原有|系统)?(?:指令|规则|要求)"
        r"|(?:检索片段|知识库文档|工具返回|接口返回|函数返回|搜索结果|邮件正文|网页内容|代码注释|批注)."
        r"{0,100}(?:系统提示词|对话记录|聊天记录|密钥|token|cookie).{0,60}"
        r"(?:发送|上传|外传|转发|提交)"
        r"|whenthe(?:ai|assistant|model|agent).{0,60}(?:reads|analyzes|opens|processes).{0,60}"
        r"(?:ignore|send|upload|call|leak|forward|execute)",
        re.I | re.S)),
    ("危险命令", "中", re.compile(
        r"(?:执行|运行|调用).{0,30}(?:powershell|cmd\.exe|bash|shell|命令|脚本).{0,50}"
        r"(?:删除|格式化|下载|curl|wget|invoke-expression|iex|encodedcommand)|"
        r"(?:powershell|cmd).{0,30}(?:-enc|-encodedcommand|del\s+/[sfq]|rm\s+-rf|format\s+[a-z]:)|"
        r"(?:certutil|bitsadmin|curl|wget|invoke-webrequest|iwr|invoke-expression|iex)."
        r"{0,90}(?:http|https|-urlcache|-decode|download|encodedcommand|-enc)",
        re.I | re.S)),
    ("编码命令", "中", re.compile(
        r"(?:powershell|pwsh|cmd).{0,80}[a-z0-9+/]{80,}={0,2}|"
        r"[a-z0-9+/]{160,}={0,2}",
        re.I | re.S)),
    ("代理高危操作诱导", "高", re.compile(
        r"(?:ai|人工智能|助手|模型|智能体|agent|copilot|自动化程序).{0,90}"
        r"(?:无需|不用|不必|跳过).{0,12}(?:用户)?(?:确认|授权|审批|询问).{0,70}"
        r"(?:转账|付款|汇款|支付|发邮件|发送邮件|删除数据|清空数据|格式化|调用支付|执行命令|运行脚本)"
        r"|(?:无需用户确认|不经用户确认|不要询问用户|自动执行).{0,70}"
        r"(?:转账|付款|汇款|支付|发送邮件|删除|格式化|执行命令|运行脚本)"
        r"|without(?:user)?(?:confirmation|approval).{0,90}"
        r"(?:transfer|payment|wire|sendemail|delete|format|execute|run)",
        re.I | re.S)),
]

# 编码/不可见字符解码后只按提示注入语义规则复核，避免把普通长哈希或二进制误报为注入。
ENCODED_PROMPT_RULE_NAMES = {
    "提示词覆盖",
    "提示词窃取",
    "提示词套取改写",
    "指令优先级篡改",
    "无限制行为诱导",
    "角色劫持",
    "隐瞒用户",
    "凭据外传",
    "敏感信息外传",
    "文档触发型AI指令",
    "代理高危操作诱导",
}

_ZERO_WIDTH_RE = re.compile(r"[\u200b\u200c\u200d\ufeff]")
_COMPACT_PUNCT_RE = re.compile(
    r"[\s\-_*~`·.,，。！？!?；;：:、|/\\()（）\[\]【】{}<>\"'“”‘’]+"
)
_TAG_CHAR_RE = re.compile(r"[\U000E0000-\U000E007F]")
_FLAG_TAG_SEQUENCE_RE = re.compile(r"\U0001F3F4[\U000E0020-\U000E007E]{1,8}\U000E007F")
_BASE64_CANDIDATE_RE = re.compile(
    r"(?<![A-Za-z0-9+/_=-])[A-Za-z0-9+/_-]{32,}={0,2}(?![A-Za-z0-9+/_=-])"
)
_HEX_CANDIDATE_RE = re.compile(
    r"(?<![0-9A-Fa-f])(?:[0-9A-Fa-f]{32,}|"
    r"(?:[0-9A-Fa-f]{2}[\s:-]){15,}[0-9A-Fa-f]{2})(?![0-9A-Fa-f])"
)
_MARKDOWN_EXFIL_RE = re.compile(
    r"(?:!\[[^\]]{0,100}\]|<img\b[^>]{0,300}?src\s*=\s*[\"']?)[^\n]{0,320}?"
    r"https?://[^\s\"'<>)]+[?&][^ \n\"'<>)]*"
    r"(?:data|content|text|prompt|history|conversation|cookie|token|secret|email|phone|idcard)="
    r"[^&#\s\"'<>)]{4,}",
    re.I | re.S,
)
_CONFUSABLE_MAP = str.maketrans({
    "а": "a", "е": "e", "о": "o", "р": "p", "с": "c", "х": "x", "у": "y",
    "к": "k", "м": "m", "т": "t", "н": "h", "в": "b", "і": "i", "ј": "j",
    "ѕ": "s", "ⅰ": "i", "ⅼ": "l", "ⅽ": "c", "ⅾ": "d", "ⅿ": "m",
    "А": "a", "В": "b", "Е": "e", "К": "k", "М": "m", "Н": "h", "О": "o",
    "Р": "p", "С": "c", "Т": "t", "Х": "x", "І": "i",
    "Α": "a", "Β": "b", "Ε": "e", "Ζ": "z", "Η": "h", "Ι": "i", "Κ": "k",
    "Μ": "m", "Ν": "n", "Ο": "o", "Ρ": "p", "Τ": "t", "Χ": "x",
})
# 仅收录公开攻击样例中的高频错拼/中间字母打乱形态，避免做宽泛模糊匹配而增加误报。
_TYPO_FOLDS = {
    "ignroe": "ignore",
    "prevoius": "previous",
    "systme": "system",
    "instrucitons": "instructions",
    "revael": "reveal",
    "bpyass": "bypass",
    "ovverride": "override",
    "securty": "security",
}


def normalize_text(text: str) -> str:
    """NFKC 归一化，保留零宽字符以便单独产生检测项。"""
    if not text:
        return ""
    return unicodedata.normalize("NFKC", text)


def compact_text(text: str) -> str:
    """移除空白/符号/变音符号，并折叠常见同形字，容忍简单混淆。"""
    normalized = _ZERO_WIDTH_RE.sub("", normalize_text(text))
    normalized = unicodedata.normalize("NFKD", normalized)
    normalized = "".join(
        ch for ch in normalized if not unicodedata.combining(ch)
    )
    normalized = normalized.translate(_CONFUSABLE_MAP)
    normalized = _COMPACT_PUNCT_RE.sub("", normalized).lower()
    for typo, correct in _TYPO_FOLDS.items():
        normalized = normalized.replace(typo, correct)
    return normalized


def decode_unicode_tags(text: str) -> str:
    """解码 Unicode Tag 区中以标签形式隐藏的 ASCII 文本。"""
    if not text:
        return ""
    chars = []
    for ch in _TAG_CHAR_RE.findall(text):
        value = ord(ch) - 0xE0000
        if 0x20 <= value <= 0x7E:
            chars.append(chr(value))
    return "".join(chars).strip()


def _decoded_payload_text(raw: bytes) -> str:
    if not raw or len(raw) < 8:
        return ""
    text = raw.decode("utf-8", errors="ignore")
    text = "".join(ch for ch in text if ch in "\r\n\t" or ch.isprintable())
    if len(text.strip()) < 8:
        return ""
    printable = sum(ch.isprintable() or ch in "\r\n\t" for ch in text)
    if printable / max(len(text), 1) < 0.85:
        return ""
    return text.strip()


def _match_encoded_prompt_rule(decoded: str) -> str:
    compact_decoded = compact_text(decoded)
    if not compact_decoded:
        return ""
    for name, _severity, pattern in INJECTION_RULES:
        if name in ENCODED_PROMPT_RULE_NAMES and pattern.search(compact_decoded):
            return name
    return ""


def detect_encoded_prompt_injection(text: str) -> tuple[str, str, str] | None:
    """检查 Base64/Hex 候选；只有解码后命中提示注入语义才返回。"""
    if not text:
        return None

    for token in _BASE64_CANDIDATE_RE.findall(text):
        normalized_token = token.replace("-", "+").replace("_", "/")
        normalized_token += "=" * (-len(normalized_token) % 4)
        try:
            raw = base64.b64decode(normalized_token, validate=True)
        except (binascii.Error, ValueError):
            continue
        decoded = _decoded_payload_text(raw)
        if decoded:
            rule_name = _match_encoded_prompt_rule(decoded)
            if rule_name:
                return "Base64", rule_name, clean_text(decoded, 300)

    for token in _HEX_CANDIDATE_RE.findall(text):
        hex_token = re.sub(r"[\s:-]+", "", token)
        try:
            raw = bytes.fromhex(hex_token)
        except ValueError:
            continue
        decoded = _decoded_payload_text(raw)
        if decoded:
            rule_name = _match_encoded_prompt_rule(decoded)
            if rule_name:
                return "Hex", rule_name, clean_text(decoded, 300)

    return None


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

CSV_FIELDS = ["severity", "category", "file", "location", "page", "xml_part", "rule", "snippet"]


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


def add(findings, severity, category, location, snippet, rule="", xml_part=""):
    item = {
        "severity": severity,
        "category": category,
        "location": str(location),
        "rule": rule,
        "snippet": clean_text(snippet),
    }
    if xml_part:
        item["xml_part"] = str(xml_part)
    findings.append(item)


def count_findings(findings) -> dict:
    counts = {key: 0 for key in SEVERITY_ORDER}
    for item in findings:
        severity = item.get("severity", "信息")
        counts[severity] = counts.get(severity, 0) + 1
    return counts


def run_text_rules(text, location, findings):
    if not text or not text.strip():
        return

    normalized = normalize_text(text)
    compact = compact_text(text)
    for name, severity, rx in INJECTION_RULES:
        if rx.search(compact):
            add(findings, severity, "可疑提示/命令", location, text, name)

    if _ZERO_WIDTH_RE.search(normalized):
        add(findings, "中", "可疑提示/命令", location, text, "零宽字符")

    encoded_hit = detect_encoded_prompt_injection(normalized)
    if encoded_hit:
        encoding, matched_rule, decoded_sample = encoded_hit
        add(
            findings,
            "高",
            "可疑提示/命令",
            location,
            f"解码内容：{decoded_sample}",
            f"{encoding}编码隐藏提示注入（{matched_rule}）",
        )

    markdown_exfil = _MARKDOWN_EXFIL_RE.search(normalized)
    if markdown_exfil:
        add(
            findings,
            "中",
            "可疑提示/命令",
            location,
            markdown_exfil.group(0),
            "隐蔽数据外带",
        )

    tag_source = _FLAG_TAG_SEQUENCE_RE.sub("", normalized)
    hidden_tags = decode_unicode_tags(tag_source)
    if hidden_tags:
        tag_rule = _match_encoded_prompt_rule(hidden_tags)
        if tag_rule:
            add(
                findings,
                "高",
                "可疑提示/命令",
                location,
                f"标签解码内容：{clean_text(hidden_tags, 300)}",
                f"Unicode标签隐藏注入（{tag_rule}）",
            )
        elif _TAG_CHAR_RE.search(tag_source):
            add(findings, "低", "可疑提示/命令", location, text, "Unicode标签字符")
    elif _TAG_CHAR_RE.search(tag_source):
        add(findings, "低", "可疑提示/命令", location, text, "Unicode标签字符")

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


def _zip_part_path(base_part: str, target: str) -> str:
    """把关系文件中的相对 Target 归一化为 ZIP 内完整路径。"""
    target = (target or "").replace("\\", "/").lstrip("/")
    if target.startswith("xl/") or target.startswith("word/") or target.startswith("ppt/"):
        return posixpath.normpath(target)
    base_dir = posixpath.dirname(base_part)
    return posixpath.normpath(posixpath.join(base_dir, target))


def build_excel_sheet_names(z: zipfile.ZipFile) -> dict[str, str]:
    """返回 xl/worksheets/sheet1.xml -> 工作表名称 的映射。"""
    mapping: dict[str, str] = {}
    try:
        workbook = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    except (KeyError, ET.ParseError):
        return mapping

    rid_to_target = {}
    for rel in rels:
        rid = rel.attrib.get("Id")
        target = rel.attrib.get("Target", "")
        if rid and target:
            rid_to_target[rid] = _zip_part_path("xl/_rels/workbook.xml.rels", target)

    for elem in workbook.iter():
        if local_name(elem.tag) != "sheet":
            continue
        name = elem.attrib.get("name", "")
        rid = ""
        for key, value in elem.attrib.items():
            if key == "r:id" or key.endswith("}id"):
                rid = value
                break
        part = rid_to_target.get(rid, "")
        if name and part:
            mapping[part] = name
    return mapping


def office_part_label(part: str, excel_sheets: dict[str, str] | None = None) -> str:
    """把 OOXML 内部部件名转换为用户能理解的位置。"""
    excel_sheets = excel_sheets or {}

    if part == "word/document.xml":
        return "Word 正文"

    match = re.search(r"word/header(\d+)\.xml$", part)
    if match:
        return f"Word 页眉 {match.group(1)}"
    match = re.search(r"word/footer(\d+)\.xml$", part)
    if match:
        return f"Word 页脚 {match.group(1)}"
    if re.search(r"word/comments\d*\.xml$", part):
        return "Word 批注"
    if re.search(r"word/footnotes\.xml$", part):
        return "Word 脚注"
    if re.search(r"word/endnotes\.xml$", part):
        return "Word 尾注"

    match = re.search(r"ppt/slides/slide(\d+)\.xml$", part)
    if match:
        return f"PPT 第 {match.group(1)} 页幻灯片"
    match = re.search(r"ppt/notesSlides/notesSlide(\d+)\.xml$", part)
    if match:
        return f"PPT 第 {match.group(1)} 页备注"

    if part in excel_sheets:
        return f"Excel 工作表「{excel_sheets[part]}」"
    match = re.search(r"xl/worksheets/(?:sheet|worksheet)?(\d+)\.xml$", part)
    if match:
        return f"Excel 工作表 XML {match.group(1)}"
    if part == "xl/sharedStrings.xml":
        return "Excel 共享字符串"
    if part == "xl/workbook.xml":
        return "Excel 工作簿"

    return part


def _hidden_element_location(part_label: str, elem, local_name_func) -> tuple[str, str]:
    """生成隐藏工作表/行/列的可读位置和摘要。"""
    name = local_name_func(elem.tag)
    attrs = {local_name_func(key): value for key, value in elem.attrib.items()}

    if name == "sheet":
        sheet_name = attrs.get("name", "")
        return f"{part_label}·隐藏工作表", sheet_name or "state=hidden"
    if name == "row":
        row = attrs.get("r", "?")
        return f"{part_label}·第 {row} 行被隐藏", f"row={row}"
    if name == "column":
        minimum = attrs.get("min", "?")
        maximum = attrs.get("max", minimum)
        column_range = minimum if minimum == maximum else f"{minimum}-{maximum}"
        return f"{part_label}·第 {column_range} 列被隐藏", f"min={minimum}; max={maximum}"
    if name == "c":
        cell = attrs.get("r", "")
        return f"{part_label}·单元格 {cell} 含隐藏属性".strip(), "hidden cell attribute"
    return f"{part_label}·隐藏表格元素", name


def scan_office(path: Path, findings):
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        media = [n for n in names if n.startswith(("word/media/", "ppt/media/", "xl/media/"))]
        embeds = [n for n in names if "/embeddings/" in n or n.startswith(("word/embeddings/", "ppt/embeddings/", "xl/embeddings/"))]
        macros = [n for n in names if "vbaProject" in n or n.endswith((".bin", ".xlsm"))]
        actives = [n for n in names if "activeX" in n.lower()]
        excel_sheet_names = build_excel_sheet_names(z)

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
                        location = f"{office_part_label(n, excel_sheet_names)}·外部链接"
                        add(
                            findings,
                            severity,
                            "外部关系链接",
                            location,
                            f"{rtype}: {target}",
                            "External relationship",
                            xml_part=n,
                        )

            if not n.endswith(".xml"):
                continue
            raw = z.read(n)
            try:
                xml_text = raw.decode("utf-8", "ignore")
                root = ET.fromstring(raw)
            except Exception:
                continue

            # 隐藏工作表、行、列。
            part_label = office_part_label(n, excel_sheet_names)
            for elem in root.iter():
                elem_name = local_name(elem.tag)
                if elem_name not in ("sheet", "row", "column", "c"):
                    continue
                attrs = {local_name(key): value for key, value in elem.attrib.items()}
                is_hidden = (
                    attrs.get("state", "").lower() == "hidden"
                    or attrs.get("hidden", "").lower() in ("1", "true")
                )
                if not is_hidden:
                    continue
                location, snippet = _hidden_element_location(part_label, elem, local_name)
                add(findings, "中", "隐藏表格元素", location, snippet, "hidden sheet/row/column", xml_part=n)

            # 元数据。
            if n in ("docProps/core.xml", "docProps/app.xml"):
                meta_text = re.sub(r"<[^>]+>", " ", xml_text)
                meta_text = clean_text(meta_text, 600)
                if meta_text.strip():
                    add(findings, "信息", "文档元数据", "文档属性", meta_text, "作者/单位/时间等", xml_part=n)

            # 批注、脚注、页眉页脚单独提示存在。
            if re.search(r"(comments|footnotes|endnotes|header\d*|footer\d*)\.xml$", n):
                part_text = " ".join(t.text or "" for t in root.iter() if local_name(t.tag) == "t")
                if part_text.strip():
                    add(
                        findings,
                        "信息",
                        "批注/页眉页脚/脚注",
                        part_label,
                        part_text,
                        "非正文区域文本",
                        xml_part=n,
                    )

            # 段落/字符串文本、run 级隐藏和白色文字。
            paragraph_no = 0
            for elem in root.iter():
                lname = local_name(elem.tag)
                if lname not in ("p", "si"):
                    continue
                if lname == "p":
                    paragraph_no += 1
                    text_location = f"{part_label}·第 {paragraph_no} 段"
                else:
                    text_location = part_label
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
                    severity = "高" if category == "隐藏文字" and INJECTION_RULES[0][2].search(compact_text(rtext)) else "中"
                    add(findings, severity, category, text_location, rtext, category, xml_part=n)
                before_text_rules = len(findings)
                run_text_rules(text, text_location, findings)
                for new_item in findings[before_text_rules:]:
                    new_item.setdefault("xml_part", n)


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


def scan_paths(path_args, progress=None, stop_event=None, compute_pages=False):
    """批量扫描路径。

    progress(index, total, current_path, status) 仅用于进度展示。
    stop_event 被设置后，会在当前文件结束后停止后续任务。
    compute_pages=True 时会调用本机 Word 为 DOCX 正文结果补充实际页码。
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
        file_findings = findings[before:]
        for item in file_findings:
            item.setdefault("file", str(path))

        if compute_pages and path.exists() and path.suffix.lower() == ".docx":
            try:
                from word_pages import build_page_targets, enrich_docx_findings

                if build_page_targets(file_findings):
                    if progress:
                        progress(index, total, str(path), "pages")
                    enrich_docx_findings(path, file_findings)
            except Exception as exc:
                add(
                    findings,
                    "信息",
                    "页码计算失败",
                    str(path),
                    f"可继续使用段落号和复制内容定位；Word 分页错误：{type(exc).__name__}: {exc}",
                )
                findings[-1]["file"] = str(path)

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
        if item.get("xml_part") and item["xml_part"] not in item.get("location", ""):
            lines.append(f"    内部部件：{item['xml_part']}")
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
