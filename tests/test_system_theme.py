# -*- coding: utf-8 -*-
import unittest

from system_theme import resolve_taskbar_dark, taskbar_icon_filename


class SystemThemeTests(unittest.TestCase):
    def test_system_theme_overrides_app_theme(self):
        # 任务栏为浅色时，即使应用模式是深色，也应使用黑线图标。
        self.assertFalse(resolve_taskbar_dark(1, 0))
        # 任务栏为深色时，即使应用模式是浅色，也应使用白线图标。
        self.assertTrue(resolve_taskbar_dark(0, 1))

    def test_fallback_to_app_theme(self):
        self.assertTrue(resolve_taskbar_dark(None, 0))
        self.assertFalse(resolve_taskbar_dark(None, 1))

    def test_missing_values_default_light(self):
        self.assertFalse(resolve_taskbar_dark(None, None))

    def test_icon_filename(self):
        self.assertEqual(taskbar_icon_filename(False), r"assets\app.ico")
        self.assertEqual(taskbar_icon_filename(True), r"assets\icon-on-dark.ico")


if __name__ == "__main__":
    unittest.main()
