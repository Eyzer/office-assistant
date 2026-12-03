# -*- coding: utf-8 -*-
"""老格式（.doc/.wps）转换链路的测试。

不需要真装 LibreOffice：往 PATH 里塞一个假的 soffice，验证
「找转换器 → 独立 profile → 落到 outdir → 清理临时目录」这套流程。
真机上的转换质量没法在这里验，那部分靠实机。
"""
import os
import shutil
import stat
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from utils import doc_convert
from utils.file_utils import collect_word, cleanup

FAKE = """#!/bin/sh
out=''
src=''
prev=''
for a in "$@"; do
  if [ "$prev" = '--outdir' ]; then out="$a"; fi
  prev="$a"
  src="$a"
done
base=$(basename "$src")
stem=${base%.*}
cp "$src" "$out/$stem.docx" || exit 1
"""


class LegacyConvertTest(unittest.TestCase):
    def setUp(self):
        self.dir = tempfile.mkdtemp(prefix="oa_t_")
        self.bin = os.path.join(self.dir, "bin")
        os.makedirs(self.bin)
        self.src = os.path.join(self.dir, "src")
        os.makedirs(self.src)
        # 造一个内容非空的假 doc
        with open(os.path.join(self.src, "老表.doc"), "wb") as f:
            f.write(b"PK\x03\x04fake-doc-bytes" + b"\0" * 200)
        self._old_path = os.environ.get("PATH", "")

    def tearDown(self):
        os.environ["PATH"] = self._old_path
        shutil.rmtree(self.dir, ignore_errors=True)

    def _install_fake(self):
        p = os.path.join(self.bin, "soffice")
        with open(p, "w") as f:
            f.write(FAKE)
        os.chmod(p, os.stat(p).st_mode | stat.S_IEXEC | stat.S_IXGRP | stat.S_IXOTH)
        os.environ["PATH"] = self.bin + os.pathsep + self._old_path

    def test_is_legacy(self):
        self.assertTrue(doc_convert.is_legacy("a.doc"))
        self.assertTrue(doc_convert.is_legacy("a.WPS"))
        self.assertFalse(doc_convert.is_legacy("a.docx"))

    def test_docx_passthrough(self):
        p = os.path.join(self.src, "x.docx")
        with open(p, "wb") as f:
            f.write(b"anything")
        self.assertEqual(doc_convert.to_docx(p, self.dir), p)

    def test_convert_and_cleanup(self):
        self._install_fake()
        files, tmps = collect_word([self.src])
        self.assertEqual(len(files), 1)
        self.assertTrue(files[0].lower().endswith(".docx"))
        self.assertTrue(os.path.exists(files[0]))
        cleanup(tmps)
        for t in tmps:
            self.assertFalse(os.path.exists(t))

    def test_no_converter_raises(self):
        """没有转换器时必须报错并点明装什么，不能静默返回空。"""
        old = doc_convert.find_converter
        doc_convert.find_converter = lambda: None
        try:
            with self.assertRaises(ValueError) as cm:
                collect_word([self.src])
            self.assertIn("libreoffice", str(cm.exception).lower())
        finally:
            doc_convert.find_converter = old


if __name__ == "__main__":
    unittest.main()
