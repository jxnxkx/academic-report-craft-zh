"""Tests for the read-only software manual audit. The manuals here are made up."""

import importlib.util
import runpy
import unittest
import zipfile
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.sax.saxutils import escape


SCRIPT = Path(__file__).resolve().parents[1] / "skills" / "software-copyright-docs" / "scripts" / "audit_manual.py"
audit = runpy.run_path(str(SCRIPT))
NAMESPACE = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
HAS_PYMUPDF = importlib.util.find_spec("pymupdf") is not None


def paragraph(text, style=None):
    properties = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ""
    return f'<w:p>{properties}<w:r><w:t xml:space="preserve">{escape(text)}</w:t></w:r></w:p>'


def write_docx(path, items, header="温室环境监测系统 V1.0"):
    body = "".join(paragraph(*item) if isinstance(item, tuple) else paragraph(item) for item in items)
    margins = '<w:sectPr><w:pgMar w:top="1440" w:bottom="1440"/></w:sectPr>'
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("word/document.xml", f"<w:document {NAMESPACE}><w:body>{body}{margins}</w:body></w:document>")
        archive.writestr(
            "word/styles.xml",
            f'<w:styles {NAMESPACE}><w:style w:styleId="1"><w:name w:val="heading 1"/></w:style>'
            f'<w:style w:styleId="T"><w:name w:val="toc 1"/></w:style></w:styles>',
        )
        archive.writestr("word/header1.xml", f"<w:hdr {NAMESPACE}>{paragraph(header)}</w:hdr>")


class ManualAuditTests(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.folder = Path(directory.name)

    def manual(self, items, **options):
        path = self.folder / "manual.docx"
        write_docx(path, items, **options)
        return audit["Manual"](path)

    def test_clean_numbering_has_no_notes(self):
        manual = self.manual(
            ["流程如图 1 所示。", "图 1 数据处理流程", "各页面见表 1 和图 2。", "表 1 页面用途", "图 2 实时数据页面"]
        )
        self.assertEqual(audit["audit_numbering"](manual), [])

    def test_numbering_problems_are_listed(self):
        manual = self.manual(["图 1 总体结构", "结构如图 1 所示。", "图 3 登录页面", "详见表 4。"])
        notes = "\n".join(audit["audit_numbering"](manual))
        for expected in ("之前：图 1", "不连续：图 3", "没有提到：图 3", "不存在：表 4"):
            self.assertIn(expected, notes)
        self.assertEqual(notes.count("\n"), 3)

    def test_ranges_and_chapter_numbers(self):
        manual = self.manual(["见图 2-1 至图 2-3。", "图 2-1 甲", "图 2-2 乙", "图 2-3 丙", "见图 3-1。", "图 3-1 丁"])
        self.assertEqual(audit["audit_numbering"](manual), [])

    def test_contents_and_sentences_are_not_captions(self):
        manual = self.manual([("图 1 总体结构 .......... 5", "T"), "图 1 使用模拟数据绘制。", "图 1 总体结构"])
        self.assertEqual(audit["audit_numbering"](manual), [])

    def test_wording_header_version_and_empty_fields(self):
        manual = self.manual(
            [("1 引言", "1"), "开发者：", "任务来源：", ("2 设计", "1"), "频率可到 1 766 MHz，本例使用 V2.3 固件。"],
            header="温室监测系统 V1.0",
        )
        notes = "\n".join(audit["audit_wording"](manual, "温室环境监测系统", "V1.0"))
        for expected in ("软件全称", "没填：“开发者：”", "没填：“任务来源：”", "“1 766”", "“本例”", "版本号：V2.3"):
            self.assertIn(expected, notes)
        self.assertNotIn("找到版本号", notes)

    def test_ordinary_numbers_pass(self):
        manual = self.manual(["2026 年采集 3000 帧，编号从 1 到 1024，时延 0.85 ms。"])
        self.assertEqual(audit["audit_wording"](manual, None, "V1.0"), [])

    @unittest.skipUnless(HAS_PYMUPDF, "PyMuPDF is not installed")
    def test_short_last_line_and_blank_bottom(self):
        import pymupdf

        full = "系统每分钟读取一次温度和湿度并把结果写入"
        rows = [full, "数据库。"] + [full] * 3 + ["数据库供管理人员随时查询和导出。"]
        short, long = "".join(rows[:2]), "".join(rows[2:])
        path = self.folder / "manual.pdf"
        with pymupdf.open() as document:
            page = document.new_page(width=595, height=842)
            for index, row in enumerate(rows):
                page.insert_text((90, 100 + 30 * index), row, fontname="china-s", fontsize=14)
            document.new_page(width=595, height=842).insert_text((90, 100), "结束", fontname="china-s", fontsize=14)
            document.save(path)
        manual = self.manual([short, long])
        notes, summary = audit["audit_layout"](manual, audit["read_pages"](path, manual.margins), 6, 2)
        self.assertEqual(len(notes), 2, notes)
        self.assertIn("段落末行约 4.0 个字", notes[0])
        self.assertIn("第 1 页底部约空", notes[1])
        self.assertIn("核对 2 段", summary)
        self.assertNotIn("没有对上", summary)


if __name__ == "__main__":
    unittest.main()
