# 构建 Windows onedir 便携版。
param(
    [switch]$SkipInstall
)

$ErrorActionPreference = "Stop"
Set-Location -LiteralPath $PSScriptRoot

$pythonCandidates = @("D:\Python313\python.exe", "python")
$basePython = $pythonCandidates | Where-Object {
    try { & $_ --version *> $null; $LASTEXITCODE -eq 0 } catch { $false }
} | Select-Object -First 1

if (-not $basePython) {
    throw "未找到可用的 Python，请先安装 Python 3.10+。"
}

if (-not (Test-Path -LiteralPath ".venv\Scripts\python.exe")) {
    Write-Host "使用 $basePython 创建虚拟环境..."
    & $basePython -m venv .venv
}

$venvPython = ".\.venv\Scripts\python.exe"

if (-not $SkipInstall) {
    & $venvPython -m pip install --upgrade pip
    & $venvPython -m pip install -r requirements.txt -r requirements-build.txt
}

& $venvPython -m PyInstaller `
    --noconfirm `
    --clean `
    --windowed `
    --onedir `
    --name DocumentSecurityCheck `
    --collect-all tkinterdnd2 `
    --icon "assets\app.ico" `
    --add-data "使用说明.txt;." `
    --add-data "assets\app.ico;assets" `
    --add-data "assets\icon-on-dark.ico;assets" `
    gui_app.py

Write-Host ""
Write-Host "构建完成：$PSScriptRoot\dist\DocumentSecurityCheck\DocumentSecurityCheck.exe"
