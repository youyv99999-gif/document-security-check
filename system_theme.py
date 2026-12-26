# -*- coding: utf-8 -*-
"""Windows 系统外观主题检测。

任务栏使用 ``SystemUsesLightTheme``，应用模式使用 ``AppsUseLightTheme``。
图标需要贴合任务栏背景，因此优先读取系统任务栏对应的键值。
"""
from __future__ import annotations

import sys
from pathlib import Path

PERSONALIZE_KEY = r"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"


def resolve_taskbar_dark(
    system_uses_light_theme: int | None,
    apps_use_light_theme: int | None = None,
) -> bool:
    """根据注册表值判断任务栏是否为深色。

    值为 ``0`` 表示深色；优先使用任务栏/系统主题，缺失时回退到应用主题。
    两个值都无法读取时按浅色处理，以保证静态黑线图标的基本可见性。
    """
    value = system_uses_light_theme
    if value is None:
        value = apps_use_light_theme
    if value is None:
        return False
    return int(value) == 0


def read_taskbar_theme_values() -> tuple[int | None, int | None]:
    """返回 ``(SystemUsesLightTheme, AppsUseLightTheme)``。"""
    if sys.platform != "win32":
        return None, None

    try:
        import winreg
    except ImportError:
        return None, None

    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, PERSONALIZE_KEY) as key:
            values: list[int | None] = []
            for name in ("SystemUsesLightTheme", "AppsUseLightTheme"):
                try:
                    raw_value, _ = winreg.QueryValueEx(key, name)
                    values.append(int(raw_value))
                except OSError:
                    values.append(None)
            return values[0], values[1]
    except OSError:
        return None, None


def taskbar_is_dark() -> bool:
    """判断当前 Windows 任务栏是否使用深色外观。"""
    return resolve_taskbar_dark(*read_taskbar_theme_values())


def taskbar_icon_filename(is_dark: bool | None = None) -> str:
    """返回运行时窗口/任务栏图标资源路径。

    浅色任务栏使用与 EXE 静态图标一致的黑线版本；深色任务栏使用白线版本。
    """
    if is_dark is None:
        is_dark = taskbar_is_dark()
    return str(Path("assets") / ("icon-on-dark.ico" if is_dark else "app.ico"))
