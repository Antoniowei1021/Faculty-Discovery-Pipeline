import unittest
from pathlib import Path
from tempfile import TemporaryDirectory

import openpyxl

from demo import HOME, discover, profiles


class PipelineTests(unittest.TestCase):
    def test_workbook_handoffs_and_duplicate_anchors(self):
        with TemporaryDirectory() as tmp:
            rows = discover(Path(tmp))
            self.assertEqual(len(rows), 1)
            book = openpyxl.load_workbook(Path(tmp) / "profiles.xlsx")
            row = list(book.worksheets[1].values)[1]
            self.assertEqual(row[1:3], ("示范大学", "计算机科学学院"))
            self.assertEqual(row[4:7], ("陈明远", HOME + "info/1012/1234.htm", "found"))
            book.close()

    def test_navigation_is_not_a_profile(self):
        html = '<a href="/news/">新闻动态</a><a href="/">首页</a>'
        self.assertEqual(profiles.extract_teacher_links_from_html(html, HOME), [])
