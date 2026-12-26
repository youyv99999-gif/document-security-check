# -*- coding: utf-8 -*-
"""Word 页码结果格式化测试（不启动 Word）。"""
from __future__ import annotations

import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from word_pages import apply_page_mapping


class PageMappingTest(unittest.TestCase):
    def test_apply_page_to_body_paragraph(self):
        findings = [
            {
                "xml_part": "word/document.xml",
                "location": "Word 正文·第 17 段",
            },
            {
                "xml_part": "word/header1.xml",
                "location": "Word 页眉 1",
            },
        ]

        updated = apply_page_mapping(findings, {17: 3})

        self.assertEqual(updated, 1)
        self.assertEqual(findings[0]["page"], 3)
        self.assertEqual(findings[0]["location"], "Word 正文·第 3 页第 17 段")
        self.assertNotIn("page", findings[1])

    def test_existing_page_is_not_duplicated(self):
        finding = {
            "xml_part": "word/document.xml",
            "location": "Word 正文·第 3 页第 17 段",
        }
        apply_page_mapping([finding], {17: 3})
        self.assertEqual(finding["location"], "Word 正文·第 3 页第 17 段")


if __name__ == "__main__":
    unittest.main()
