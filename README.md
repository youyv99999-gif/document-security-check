# 文档安全扫描工具

一个完全在本地运行的 Windows 文档安全初筛工具，支持图形界面、命令行拖拽和报告导出。适用于课程作业、办公文档提交前的自查。

> 本工具基于固定规则和文档结构特征进行检测，不能替代专业杀毒软件、EDR 或人工安全审查；结果可能存在误报和漏报。

## 快速下载与运行

普通 Windows 用户不需要安装 Python：

1. 打开 [Releases 下载页](https://github.com/youyv99999-gif/document-security-check/releases/latest)，在页面底部的 **Assets** 中下载最新 ZIP 便携版；v0.6.1 的附件名为 `DocumentSecurityCheck_v0.6.1_portable.zip`。
2. 右键 ZIP 文件选择“全部解压”，**不要直接在压缩包窗口里运行 EXE**。
3. 进入解压后的 `DocumentSecurityCheck` 文件夹。
4. 双击 `DocumentSecurityCheck.exe` 启动。

首次运行未进行代码签名时，Windows SmartScreen 可能显示“未知发布者”，确认文件来自本项目 Release 后可选择“更多信息 → 仍要运行”。

## 功能

- 支持 `.docx`、`.xlsx`、`.pptx`、`.pdf`，并对旧版 `.doc/.xls/.ppt` 给出转换提示。
- 检测常见提示词注入、提示词窃取、中文委婉套取、指令优先级篡改、无限制行为诱导、角色劫持、要求隐瞒用户、隐蔽执行、诱导高危代理操作和外传密钥等文本特征。
- 覆盖文档段落、代码注释、批注、工具返回/RAG 片段等间接注入语境；注入规则会做 NFKC 全角/半角归一化、变音符号和常见同形字折叠，并容忍空白、常见标点插入和部分同义表达。
- 对 Base64、连续/空格分隔 Hex 和 Unicode Tag 隐藏文本做“仅解码检查”，解码后命中注入语义才报告；同时识别 Markdown/HTML 图片参数中的疑似数据外传。规则匹配仍可能误报或漏报。
- 检查 Office 文档中的隐藏文字、白色字体、极小字体、隐藏行列或工作表。
- 检查外部链接、批注、页眉页脚、嵌入对象、宏工程、ActiveX 和媒体文件。
- 检查硬编码密码、私钥、常见 API Key、可疑编码命令和零宽字符。
- 检查 PDF 链接、JavaScript、附件、启动动作等基础结构特征。
- 图形界面支持拖拽文件或文件夹、后台扫描、级别筛选、关键词搜索、命中内容预览、一键复制，以及浅色/深色主题切换；运行时任务栏图标可跟随 Windows 任务栏深浅色切换黑/白线稿。
- Word/Excel/PPT 结果显示正文段落、页眉页脚、批注、工作表、幻灯片等可读位置，并保留 OOXML 内部部件名。
- 安装桌面版 Word 时，可选用 Word 实际分页结果，将 DOCX 正文位置补充为“第几页第几段”；仅在存在正文段落类命中时启动 Word，并按命中段落定向查找，无 Word 或分页失败时保留段落号。
- 报告可导出为 TXT、CSV、JSON；TXT 报告默认保存在 `reports/`。

## 目录结构

```text
document-security-check/
├─ gui_app.py              # Tkinter 图形界面入口
├─ assets/app.ico          # EXE 与浅色任务栏使用的黑色线性图标
├─ assets/icon-on-dark.ico # 深色任务栏使用的白色线性图标
├─ system_theme.py         # Windows 任务栏主题检测与图标选择
├─ scanner_core.py         # 扫描、统计和报告导出核心
├─ word_pages.py           # 调用本机 Word 计算 DOCX 实际页码
├─ cli.py                  # 命令行入口
├─ scan_document.py        # 兼容旧 BAT 的入口
├─ 启动图形界面.bat         # Windows 图形界面启动脚本
├─ 拖拽文档到这里扫描.bat   # 命令行拖拽入口
├─ build_windows.ps1       # PyInstaller 打包脚本
├─ requirements.txt
├─ requirements-build.txt
└─ reports/                # 本地报告目录，不提交 Git
```

## 源码运行

建议使用 Python 3.13，Windows 下可使用 `py -3` 或指定 Python 路径。

```powershell
cd document-security-check
py -3 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

启动图形界面：

```powershell
.\.venv\Scripts\pythonw.exe .\gui_app.py
```

也可以双击 `启动图形界面.bat`。

命令行扫描：

```powershell
.\.venv\Scripts\python.exe .\scan_document.py 文件1.docx 文件2.pdf
```

需要调用本机 Word 补充 DOCX 页码时：

```powershell
.\.venv\Scripts\python.exe .\scan_document.py --pages 文件.docx
```

也可以把一个或多个文件拖到 `拖拽文档到这里扫描.bat` 图标上；拖拽模式默认不启动 Word，以保持较快速度。

## 打包 Windows 程序

安装打包依赖并执行：

```powershell
.\.venv\Scripts\python.exe -m pip install -r requirements-build.txt
.\build_windows.ps1
```

默认使用 PyInstaller `onedir` 模式，产物位于：

```text
dist\DocumentSecurityCheck\DocumentSecurityCheck.exe
```

可将整个 `DocumentSecurityCheck` 文件夹压缩为便携版 ZIP 分发。

## 报告位置

- 源码或便携版可写时：程序目录下的 `reports/`。
- 安装到受保护目录或程序目录不可写时：`文档\DocumentSecurityCheck\reports/`。

报告可能包含本机路径、文档元数据和命中片段，因此不要将真实扫描报告提交到公开 Git 仓库。

## 隐私与网络行为

- 文档解析、规则匹配和报告生成都在本机完成。
- 源码未引入 `requests`、`httpx`、`urllib` 等网络客户端，不会主动上传被扫描文档。
- Word 页码功能通过本机 Word COM 自动化实现；未安装 Word 或调用失败时会保留原有段落位置。
- 导出的报告仍可能包含文件路径、作者、正文片段和链接，分享前请自行脱敏。

## 测试

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

测试会在临时目录生成最小化 DOCX 样本，不依赖真实作业文档。

## 公开仓库注意事项

提交前请确认：

- `reports/`、`.venv/`、`build/`、`dist/` 未被提交。
- 没有提交真实作业、合同、证件、密钥或他人文档。
- 测试样本由程序生成，不包含真实宏病毒或个人信息。
- README 中的截图和示例数据均已脱敏。

## 许可证

[MIT License](LICENSE)
