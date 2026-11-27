# SPDX-License-Identifier: Apache-2.0

from contextlib import contextmanager
from importlib.util import find_spec
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree

if find_spec("docx") is None:
    raise unittest.SkipTest("Phase 1 Writer tests require requirements-core.txt")

from docx import Document
from docx.oxml.ns import qn

from core._package import read_xml
from core.native_host import HostFailure
from core.package_edit import rewrite_opc, xml_bytes
from ofd.ofd_engine import OfdDocument, OfdPage, TextObject, create_ofd, inspect_and_verify_ofd
from verify.ofd_inspector import inspect_ofd
from writer.com_writer import refresh_writer
from writer.official_doc import OfficialDocument, ThesisDocument, create_official_doc, create_thesis, node
from writer.oxml_writer import WriterEdit, edit_writer, inspect_writer, writer_drc


def official():
    return OfficialDocument(
        organization="地学研究院", document_number="地研〔2026〕12号", title="关于开展野外工作的通知",
        recipients="各研究所", signatory="地学研究院", date="2026年11月26日",
        body=[
            {"kind": "paragraph", "text": "工作安排", "level": 1, "bookmark": "Schedule"},
            {"kind": "paragraph", "text": "采样要求", "level": 2},
            {"kind": "paragraph", "text": "统一记录坐标。"},
            {"kind": "table", "rows": [["编号", "名称"]] + [[f"{i:03}", "样点"] for i in range(32)]},
            {"kind": "reference", "target": "Schedule", "prefix": "见"},
        ],
    )


def thesis():
    return ThesisDocument(
        title="矿床成因讨论", author="研究生", institution="地学学院",
        sections=[
            {"title": "方法", "odd_header": "第一章 方法", "even_header": "学院论文",
             "body": [
                 {"kind": "math", "expression": {"kind": "fraction", "args": [
                     {"kind": "superscript", "args": ["x", "2"]}, {"kind": "sqrt", "args": ["y"]},
                 ]}, "bookmark": "Ratio"},
                 {"kind": "caption", "text": "剖面图", "label": "Figure", "bookmark": "SectionFig"},
                 {"kind": "reference", "target": "Ratio", "prefix": "公式"},
                 {"kind": "reference", "target": "SectionFig", "field": "PAGEREF"},
             ]},
            {"title": "结果", "body": [{"kind": "paragraph", "text": "结果正文"}]},
        ],
    )


class WriterOfdTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def test_official_and_thesis_native_parts_and_drc(self):
        official_path, thesis_path = self.root / "official.docx", self.root / "thesis.docx"
        create_official_doc(official_path, official())
        create_thesis(thesis_path, thesis())
        report = writer_drc(official_path)
        self.assertEqual(report["issues"], [])
        for key, mm in {"w": 210, "h": 297, "top": 37, "bottom": 35, "left": 28, "right": 26}.items():
            self.assertAlmostEqual(report["sections_mm"][0][key], mm, delta=.02)
        opened = Document(official_path)
        self.assertEqual(opened.paragraphs[0].text, "地学研究院文件")
        self.assertTrue(opened.settings.odd_and_even_pages_header_footer)
        self.assertNotEqual(opened.sections[0].footer.paragraphs[0].alignment,
                            opened.sections[0].even_page_footer.paragraphs[0].alignment)
        data = inspect_writer(official_path)
        self.assertEqual(data["tables"][0]["header_rows"], [1])
        self.assertIn("REF Schedule \\h", [field["instruction"] for field in data["fields"]])
        self.assertTrue(writer_drc(thesis_path)["ok"])
        data = inspect_writer(thesis_path)
        self.assertEqual(len(data["math"]), 1)
        self.assertIn("<m:f>", data["math"][0]["omml"])
        kinds = [field["instruction"].split()[0] for field in data["fields"]]
        self.assertTrue({"TOC", "SEQ", "REF", "PAGEREF", "PAGE"} <= set(kinds))
        accessed = Document(thesis_path)
        self.assertEqual(accessed.sections[1].header.paragraphs[0].text, "第一章 方法")
        self.assertEqual(accessed.sections[1].even_page_header.paragraphs[0].text, "学院论文")

    def test_writer_faults_and_opc_local_byte_preservation(self):
        source, broken, edited = [self.root / name for name in ("base.docx", "bad.docx", "edit.docx")]
        create_official_doc(source, official())
        with ZipFile(source) as archive:
            root = read_xml(archive, "word/document.xml")
        margin = next(root.iter(qn("w:pgMar")))
        margin.set(qn("w:left"), "200")
        for item in root.iter(qn("w:tblHeader")):
            item.getparent().remove(item)
        reference = next(item for item in root.iter(qn("w:instrText")) if "Schedule" in (item.text or ""))
        reference.text = " REF MissingBookmark \\h "
        custom = etree.SubElement(root, "{urn:phase1:custom}payload")
        custom.text = "keep-original-extension"
        rewrite_opc(source, broken, changed={"word/document.xml": xml_bytes(root)})
        report = writer_drc(broken, available_fonts=["宋体"])
        self.assertEqual({item["code"] for item in report["issues"]},
                         {"PAGE_MARGINS", "MISSING_REPEAT_HEADER", "BROKEN_CROSS_REFERENCE"})
        self.assertIn("仿宋", report["missing_fonts"])
        edit_writer(broken, edited, [
            WriterEdit(paragraph=5, text="新增内容", style="OfficialHeading1", bookmark="MissingBookmark",
                       math={"kind": "subscript", "args": ["C", "0"]}),
            WriterEdit(table=1, header_rows=1),
        ])
        self.assertEqual([item["code"] for item in writer_drc(edited)["issues"]], ["PAGE_MARGINS"])
        with ZipFile(broken) as before, ZipFile(edited) as after:
            self.assertEqual(set(before.namelist()), set(after.namelist()))
            for part in before.namelist():
                if part != "word/document.xml":
                    self.assertEqual(before.read(part), after.read(part), part)
            self.assertEqual(next(read_xml(after, "word/document.xml").iter("{urn:phase1:custom}payload")).text,
                             "keep-original-extension")
        rejected = self.root / "rejected.docx"
        reference_index = next(item["index"] for item in inspect_writer(edited)["paragraphs"] if item["text"] == "见")
        with self.assertRaisesRegex(ValueError, "field|structured"):
            edit_writer(edited, rejected, [WriterEdit(paragraph=reference_index, text="erase field")])
        self.assertFalse(rejected.exists())

    def test_ofd_determinism_pages_and_bad_resource_reference(self):
        spec = OfdDocument(title="独立 OFD", pages=[
            OfdPage(objects=[TextObject(text="第一页 Alpha", x_mm=20, y_mm=32)]),
            OfdPage(width_mm=120, height_mm=160, objects=[TextObject(text="第二页 Beta", x_mm=8, y_mm=12)]),
        ])
        first, second, bad = (self.root / name for name in ("one.ofd", "two.ofd", "bad.ofd"))
        report = create_ofd(first, spec)
        create_ofd(second, spec)
        self.assertEqual(first.read_bytes(), second.read_bytes())
        self.assertEqual(report["page_count"], 2)
        self.assertEqual(inspect_ofd(first)["text"], "第一页 Alpha\n第二页 Beta")
        self.assertEqual(report["signatures"]["presence"], "absent")
        with ZipFile(first) as src, ZipFile(bad, "w") as out:
            for info in src.infolist():
                data = src.read(info)
                if info.filename.endswith("Page_0/Content.xml"):
                    data = data.replace(b'Font="1"', b'Font="999"')
                out.writestr(info, data)
        invalid = inspect_and_verify_ofd(bad)
        self.assertFalse(invalid["ok"])
        self.assertTrue(any("unknown resource ID" in item["message"] for item in invalid["issues"]))

    def test_reads_comments_and_tracked_changes(self):
        source = self.root / "review.docx"
        document = Document()
        paragraph = document.add_paragraph()
        run = paragraph.add_run("样品")
        document.add_comment(run, "检查标注", author="Reviewer", initials="R")
        insertion = node("w:ins", id=4, author="Editor")
        inserted_run, inserted_text = node("w:r"), node("w:t")
        inserted_text.text = "补入"
        inserted_run.append(inserted_text)
        insertion.append(inserted_run)
        paragraph._p.append(insertion)
        document.save(source)
        readback = inspect_writer(source)
        self.assertEqual([(x["author"], x["text"]) for x in readback["comments"]], [("Reviewer", "检查标注")])
        self.assertEqual([(x["kind"], x["author"], x["text"]) for x in readback["revisions"]], [("ins", "Editor", "补入")])

    @unittest.skipUnless(find_spec("pythoncom"), "Writer COM contract test uses the Windows binding")
    def test_writer_fixed_format_constants_and_pagination(self):
        path = self.root / "src.docx"
        create_official_doc(path, official())
        calls = []

        class Extension:
            def __init__(self):
                self.values = iter((True, False, True, True))

            @property
            def IsTypographyFinished(self):
                return next(self.values)

        class Native:
            build = "12.1.0.29690"
            options = {}

            def __init__(self):
                self.document = self
                self.TablesOfContents = self.Sections = SimpleNamespace(Count=0)
                self.Content = SimpleNamespace(Fields=SimpleNamespace(Count=0))

            def extension(self, name, *, required):
                calls.append(name)
                return Extension()

            def Repaginate(self):
                calls.append("Repaginate")

            def ComputeStatistics(self, statistic, include_notes):
                calls.append(("page_count", statistic, include_notes))
                return 1

            def font_status(self):
                return {"status": "passed", "value": False}

            def ExportAsFixedFormat(self, target, code):
                calls.append(("PDF", code))
                Path(target).write_bytes(b"%PDF-1.4\nfixture\n%%EOF\n")

            def SaveAs2(self, target, code):
                calls.append(("OFD", code))
                create_ofd(target, OfdDocument(text="原生接口测试"))

        @contextmanager
        def host(source, component):
            self.assertEqual((source, component), (path, "writer"))
            yield Native()

        with patch("writer.com_writer.open_working_copy", host):
            for name in ("export.pdf", "export.ofd"):
                result = refresh_writer(path, self.root / name, timeout=5)
                self.assertEqual(result["typography"]["transitions"], [False, True])
        self.assertIn(("PDF", 17), calls)
        self.assertIn(("OFD", 25), calls)
        self.assertIn(("page_count", 2, False), calls)
        self.assertEqual(inspect_ofd(self.root / "export.ofd")["text"], "原生接口测试")
        with patch("writer.com_writer.open_working_copy", side_effect=HostFailure("LICENSE_REQUIRED_IN_HOST", "license")):
            fallback = refresh_writer(path, self.root / "fallback.ofd", fallback_ofd=True)
        self.assertEqual(fallback["host_result"]["code"], "LICENSE_REQUIRED_IN_HOST")
        self.assertEqual(fallback["engine"], "independent_text_ofd")
