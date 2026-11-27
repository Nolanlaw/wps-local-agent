import csv
import importlib.util
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile

if any(importlib.util.find_spec(name) is None for name in ("docx", "lxml", "xlsxwriter")):
    raise unittest.SkipTest("Phase 2–3 Writer tests require requirements-core.txt")

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from lxml import etree

from core.handoff import Handoff
from core.opc_parts import Parts
from ir.plan_schema import WpsOpPlan
from writer import collaboration
from writer.collaboration import add_comment, list_comments, resolve_comment, set_document_protection, set_watermark
from writer.review import M, compare_documents, list_revisions, accept_or_reject_revisions, q


PRIVATE_PART = "customXml/phase23-demo.bin"
PRIVATE_PAYLOAD = b"an opaque extension\x00\xff"


class WriterExtensionTests(unittest.TestCase):
    def setUp(self):
        sandbox = TemporaryDirectory()
        self.addCleanup(sandbox.cleanup)
        self.root = Path(sandbox.name)

    def path(self, label):
        return self.root / (label + ".docx")

    def original(self, label, text, *, revised=False, merge=False):
        doc = Document()
        style = doc.styles.add_style("Contract clause", WD_STYLE_TYPE.PARAGRAPH)
        style.font.size = Pt(14 if revised else 12)
        paragraph = doc.add_paragraph(style=style)
        if merge:
            paragraph.add_run("Dear {{na").bold = True
            paragraph.add_run("me}},").italic = True
            another = doc.add_paragraph()
            control = OxmlElement("w:sdt")
            control_props = OxmlElement("w:sdtPr")
            field = OxmlElement("w:tag")
            field.set(qn("w:val"), "city")
            control_props.append(field)
            control.append(control_props)
            content = OxmlElement("w:sdtContent")
            run = OxmlElement("w:r")
            first = OxmlElement("w:t")
            first.text = "City"
            run.append(first)
            content.append(run)
            control.append(content)
            another._p.append(control)
        else:
            paragraph.add_run(text)
            table = doc.add_table(rows=2 if revised else 1, cols=1)
            table.cell(0, 0).text = "New table" if revised else "Old table"
            if revised:
                table.cell(1, 0).text = "Added row"
            formula = etree.Element(f"{{{M}}}oMath")
            etree.SubElement(etree.SubElement(formula, f"{{{M}}}r"), f"{{{M}}}t").text = "y" if revised else "x"
            doc.add_paragraph()._p.append(formula)
        doc.save(self.path(label))
        return self.path(label)

    def with_unknown_part(self, source, label):
        target = self.path(label)
        with ZipFile(source) as archive:
            package = Parts(archive)
            package.add(PRIVATE_PART, PRIVATE_PAYLOAD, "application/octet-stream")
            package.commit(source, target)
        return target

    def test_comparison_native_revisions_accept_and_reject(self):
        source = self.with_unknown_part(self.original("original", "Old clause"), "original-opaque")
        revised = self.original("revised", "New clause", revised=True)
        comparison = self.path("review")
        result = compare_documents(source, revised, comparison, author="Reviewer")
        self.assertEqual(result["style_difference_count"], 1)
        self.assertEqual(result["difference_count"], 3)
        self.assertTrue(any(item["original"]["formulas"] != item["revised"]["formulas"]
                            for item in result["differences"]))
        entries = list_revisions(comparison)["revisions"]
        self.assertTrue({"ins", "del", "pPrChange"} <= {revision["kind"] for revision in entries})
        self.assertTrue(all(revision["author"] == "Reviewer" for revision in entries))
        for action, text, formula, cell in (("accept", "New clause", "y", "New table"),
                                            ("reject", "Old clause", "x", "Old table")):
            target = self.path(action)
            accept_or_reject_revisions(comparison, target, action=action)
            reopened = Document(target)
            self.assertEqual(reopened.paragraphs[0].text, text)
            self.assertEqual(reopened.tables[0].cell(0, 0).text, cell)
            self.assertEqual(list_revisions(target)["total"], 0)
            with ZipFile(target) as archive:
                self.assertEqual(archive.read(PRIVATE_PART), PRIVATE_PAYLOAD)
                root = etree.fromstring(archive.read("word/document.xml"))
                self.assertEqual([item.text for item in root.iter(f"{{{M}}}t")], [formula])

    def test_comments_replies_and_reopening_preserve_original_anchor(self):
        source = self.original("sample", "Clause")
        first = add_comment(source, self.path("first"), text="Question", paragraph=1)["id"]
        second = add_comment(self.path("first"), self.path("reply"), text="Answer", reply_to=first)["id"]
        resolve_comment(self.path("reply"), self.path("done"), comment_id=first)
        items = list_comments(self.path("done"))["comments"]
        self.assertEqual([(item["id"], item["paragraph"], item["reply_to"], item["resolved"]) for item in items],
                         [(first, 1, None, True), (second, None, first, False)])
        resolve_comment(self.path("done"), self.path("reopened"), comment_id=first, resolved=False)
        self.assertFalse(list_comments(self.path("reopened"))["comments"][0]["resolved"])
        self.assertEqual(Document(self.path("reopened")).paragraphs[0].text, "Clause")

    def test_50_row_csv_checkpoints_resume_native_controls_and_manifest(self):
        original = self.with_unknown_part(self.original("template", "", merge=True), "template-opaque")
        data = self.root / "records.csv"
        with data.open("w", encoding="utf-8", newline="") as stream:
            rows = csv.writer(stream)
            rows.writerow(["name", "city"])
            rows.writerows((f"Person {i}", "福州") for i in range(50))
        plan = WpsOpPlan.model_validate({
            "operation_key": "mail-50", "handoff_manifest": "handoff.manifest.v1.json",
            "operations": [{"op": "mail_merge_batch", "params": {"source": original.name, "data": data.name,
                                                                  "output_dir": ".", "prefix": "letter"}}],
        })
        handoff = Handoff(self.root)
        original_merge = collaboration.merge_one

        def interrupt(source, output, record, *, strict):
            if record["name"] == "Person 3":
                raise OSError("injected interruption")
            return original_merge(source, output, record, strict=strict)

        with patch.object(collaboration, "merge_one", side_effect=interrupt):
            with self.assertRaisesRegex(OSError, "injected interruption"):
                handoff.apply(plan)
        self.assertFalse(list(self.root.glob("letter_*.docx")))
        self.assertEqual(handoff.status("mail-50")["state"], "needs_reconcile")
        targets = handoff.apply(plan)
        self.assertEqual(targets["operations"][0]["result"],
                         {"records": 50, "resumed": 3, "placeholders": 50, "content_controls": 50})
        self.assertEqual(len(targets["artifacts"]), 51)
        manifest = json.loads((self.root / "handoff.manifest.v1.json").read_text(encoding="utf-8"))
        self.assertEqual(len(manifest["artifacts"]), 50)
        for i in (0, 3, 49):
            output = self.path(f"letter_{i + 1:04d}")
            doc = Document(output)
            self.assertEqual(doc.paragraphs[0].text, f"Dear Person {i},")
            self.assertEqual(doc.paragraphs[0].style.name, "Contract clause")
            self.assertTrue(doc.paragraphs[0].runs[0].bold)
            self.assertTrue(doc.paragraphs[0].runs[1].italic)
            with ZipFile(output) as archive:
                self.assertEqual(archive.read(PRIVATE_PART), PRIVATE_PAYLOAD)
                tree = etree.fromstring(archive.read("word/document.xml"))
                control = next(tree.iter(q("sdt")))
                self.assertEqual(next(control.iter(q("t"))).text, "福州")
        self.assertTrue(handoff.apply(plan)["idempotent_replay"])

    def test_watermark_and_protection_are_local_edits(self):
        source = self.with_unknown_part(self.original("draft", "Keep this"), "draft-opaque")
        set_watermark(source, self.path("watermarked"), text="仅供审阅", color="AAAAAA")
        set_document_protection(self.path("watermarked"), self.path("protected"), mode="readOnly",
                                recommend_read_only=True)
        with ZipFile(self.path("protected")) as archive:
            self.assertEqual(archive.read(PRIVATE_PART), PRIVATE_PAYLOAD)
            header = etree.fromstring(archive.read("word/header1.xml"))
            shape = next(header.iter("{urn:schemas-microsoft-com:vml}textpath"))
            all_text_paths = list(header.iter(shape.tag))
            self.assertEqual(all_text_paths[-1].get("string"), "仅供审阅")
            settings = etree.fromstring(archive.read("word/settings.xml"))
            self.assertEqual(settings.find(q("documentProtection")).get(q("edit")), "readOnly")
            self.assertEqual(settings.find(q("writeProtection")).get(q("recommended")), "1")
