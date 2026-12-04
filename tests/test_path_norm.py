# -*- coding: utf-8 -*-
"""路径归一化测试。

背景：1.3.4 在 Linux 上导入文件后报「没有找到可处理的 Word 文档」，
原因是前端把所有 / 换成了 \，绝对路径变相对路径，被拼到程序目录下。
这组用例锁住后端的兜底行为。
"""
import os
import shutil
import sys
import tempfile
import unittest

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if BASE not in sys.path:
    sys.path.insert(0, BASE)

from utils import file_utils as fu


class NormPathTest(unittest.TestCase):
    def test_backslash_becomes_sep_on_posix(self):
        if os.sep != "/":
            self.skipTest("只在 POSIX 上验证反斜杠还原")
        got = fu.norm_path("\\tmp\\a\\b.docx")
        self.assertEqual(got, "/tmp/a/b.docx")

    def test_already_native_kept(self):
        got = fu.norm_path("/tmp/a/b.docx")
        self.assertEqual(got, os.path.normpath("/tmp/a/b.docx"))

    def test_strip_quotes_and_spaces(self):
        got = fu.norm_path('  "/tmp/a b/c.docx"  ')
        self.assertEqual(got, "/tmp/a b/c.docx")

    def test_trailing_sep_removed(self):
        got = fu.norm_path("/tmp/a/")
        self.assertEqual(got, "/tmp/a")

    def test_empty(self):
        self.assertEqual(fu.norm_path(""), "")
        self.assertEqual(fu.norm_path(None), "")
        self.assertEqual(fu.norm_path("   "), "")

    def test_newline_from_copy(self):
        got = fu.norm_path("/tmp/a/b.docx\r\n")
        self.assertEqual(got, "/tmp/a/b.docx")

    def test_dot_segments(self):
        got = fu.norm_path("/tmp/./a//b.docx")
        self.assertEqual(got, "/tmp/a/b.docx")


class CollectBackslashTest(unittest.TestCase):
    """核心回归：反斜杠路径必须还能收集到文件。"""

    def setUp(self):
        self.dir = tempfile.mkdtemp(prefix="oa_norm_")
        self.path = os.path.join(self.dir, "个人档案（2025年度）.docx")
        # 只要是个文件就行，收集阶段不解析内容
        with open(self.path, "wb") as f:
            f.write(b"PK\x03\x04stub")

    def tearDown(self):
        shutil.rmtree(self.dir, ignore_errors=True)

    def test_collect_with_backslash(self):
        if os.sep != "/":
            self.skipTest("只在 POSIX 上验证")
        win = self.path.replace("/", "\\")
        got = fu.collect_files([win], fu.WORD_ALL_EXT)
        self.assertEqual(len(got), 1)
        self.assertEqual(os.path.basename(got[0]), "个人档案（2025年度）.docx")

    def test_collect_dir_with_backslash(self):
        if os.sep != "/":
            self.skipTest("只在 POSIX 上验证")
        win = self.dir.replace("/", "\\")
        got = fu.collect_files([win], fu.WORD_ALL_EXT)
        self.assertEqual(len(got), 1)

    def test_describe_not_broken(self):
        if os.sep != "/":
            self.skipTest("只在 POSIX 上验证")
        win = self.path.replace("/", "\\")
        desc = fu.describe_targets([win])
        # 归一后应该认出是文件，而不是「不存在」
        self.assertIn("文件", desc)
        self.assertNotIn("不存在", desc)

    def test_stats_sees_file(self):
        if os.sep != "/":
            self.skipTest("只在 POSIX 上验证")
        win = self.path.replace("/", "\\")
        self.assertIn(".docx", fu.ext_stats([win]))


if __name__ == "__main__":
    unittest.main(verbosity=2)
