# SPDX-License-Identifier: Apache-2.0
"""Saved-file metamorphic relations and controlled faults with matched clean controls."""

from collections import Counter
from copy import deepcopy
from importlib.util import find_spec
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

if any(find_spec(name) is None for name in ("docx", "openpyxl", "xlsxwriter")):
    raise unittest.SkipTest("Phase 4 office scenarios require requirements-core.txt")

from docx.oxml.ns import qn
from pptx import Presentation
from pptx.util import Pt

from benchmarks.checks import CheckFailure, OpaquePartAudit, verify_manifest
from benchmarks.fixtures import (
    OFD_IMAGE, OFD_SIGNATURE, OPAQUE, add_opaque_parts, apply, deck_seed, ofd_fixture,
    ofd_tag, official_spec, operation as op, rewrite_package, sheet_values,
)
from benchmarks.presentation_ofd_cases import CHART, EVENTS
from benchmarks.writer_et_cases import baseline_sheet, formula, split_and_merge
from core._package import read_xml
from core.opc_guard import OpcViolation, assert_local_edit
from core.opc_parts import rel_part
from core.package_edit import xml_bytes
from core.session import disk_token
from presentation._package import saved_slide
from presentation.oxml_animations import inspect_animations
from presentation.oxml_charts_masters import inspect_combo_chart
from verify.office_drc import verify_office


WRITER_OPTIONS = {"profile": "official", "required_table_headers": True}
WORD_MAIN = "word/document.xml"


def change_xml(source, output, part, mutate):
    with ZipFile(source) as archive:
        root = read_xml(archive, part)
    mutate(root)
    return rewrite_package(source, output, {part: xml_bytes(root)})


class Phase4Files(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory(prefix="wps-phase4-")
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)

    def official(self):
        path = self.root / "notice.docx"
        apply(self.root, "official-case", op("writer.create_official", output=path.name, spec=official_spec()))
        return path

    def assert_clean(self, report):
        self.assertTrue(report["ok"], report["issues"])
        self.assertEqual(report["issues"], [])


class MetamorphicTests(Phase4Files):
    def test_writer_rechecking_an_official_document_is_idempotent(self):
        path = self.official()
        before = disk_token(path)
        first = verify_office(path, options=WRITER_OPTIONS)
        second = verify_office(path, options=WRITER_OPTIONS)
        self.assert_clean(first)
        self.assertEqual(first, second)
        self.assertEqual(disk_token(path), before)
        self.assertTrue(second["opc"]["valid"])

    def test_et_split_and_merge_conserve_the_row_multiset_including_duplicates(self):
        before, after = split_and_merge(self.root)
        header, *rows = sheet_values(before)
        merged_header, *merged = sheet_values(after)
        self.assertEqual(merged_header, header)
        self.assertNotEqual(merged, rows)
        self.assertEqual(Counter(merged), Counter(rows))
        self.assertEqual(Counter(merged)[("东站", "0009", 19)], 2)
        self.assert_clean(verify_office(after))

    def test_wpp_animation_then_chart_preserves_opaque_parts_and_timing(self):
        root = self.root
        source = add_opaque_parts(deck_seed(root / "seed.pptx"), root / "vendor.pptx", slide_extension=True)
        animated, charted = root / "animated.pptx", root / "charted.pptx"
        apply(root, "edit-two-features",
              op("wpp.animate", source=source.name, output=animated.name, slide=1, steps=EVENTS),
              op("wpp.combo_chart", source=animated.name, output=charted.name, slide=1, spec=CHART))
        with ZipFile(animated) as archive:
            slide, _ = saved_slide(archive, 1)
        chart = inspect_combo_chart(charted, 1, CHART["name"])
        self.assertTrue(chart["synchronized"])
        self.assertEqual(inspect_animations(charted, 1), inspect_animations(animated, 1))
        audit = OpaquePartAudit()
        audit.compare(source, animated, OPAQUE, allow_changed={slide})
        audit.compare(animated, charted, OPAQUE, allow_changed={slide, rel_part(slide), "[Content_Types].xml"},
                      allow_added={chart["chart_part"], rel_part(chart["chart_part"]), chart["workbook_part"]})
        self.assertEqual((audit.checked, audit.damaged), (4, 0))

    def test_ofd_extract_rebuild_and_extract_round_trip(self):
        first, second = self.root / "first.ofd", self.root / "second.ofd"
        lines = ["  测站 0007 · North Bank  ", "水位 12.55 m", "音标 Cafe\u0301 / 福州"]
        text = "\n".join(lines)
        apply(self.root, "ofd-first", op("ofd.create", output=first.name, spec={"text": text}))
        original = verify_office(first)
        self.assert_clean(original)
        self.assertEqual(original["text"], text)
        spec = {"pages": [{"objects": [
            {"text": line, "x_mm": 20, "y_mm": 20 + 10 * index}
            for index, line in enumerate(original["text"].split("\n"))
        ]}]}
        apply(self.root, "ofd-rebuild", op("ofd.create", output=second.name, spec=spec))
        rebuilt = verify_office(second)
        self.assert_clean(rebuilt)
        self.assertEqual(rebuilt["text"], text)


class ChaosTests(Phase4Files):
    def test_writer_detects_margin_ref_and_repeat_header_faults(self):
        good = self.official()
        self.assert_clean(verify_office(good, options=WRITER_OPTIONS))

        def mismatch_margin(root):
            next(root.iter(qn("w:pgMar"))).set(qn("w:left"), "200")

        def missing_bookmark(root):
            mark = next(x for x in root.iter(qn("w:bookmarkStart")) if x.get(qn("w:name")) == "TransferScope")
            mark.getparent().remove(mark)

        def missing_header(root):
            header = next(root.iter(qn("w:tblHeader")))
            header.getparent().remove(header)

        for expected, mutate in [
            ("PAGE_MARGINS", mismatch_margin), ("BROKEN_CROSS_REFERENCE", missing_bookmark),
            ("MISSING_REPEAT_HEADER", missing_header),
        ]:
            with self.subTest(expected=expected):
                bad = change_xml(good, self.root / f"{expected}.docx", WORD_MAIN, mutate)
                report = verify_office(bad, options=WRITER_OPTIONS)
                self.assertFalse(report["ok"])
                self.assertIn(expected, {item["code"] for item in report["issues"]}, report["issues"])

    def test_et_reports_new_cell_errors_cycles_and_type_loss(self):
        good = self.root / "before.xlsx"
        apply(self.root, "et-baseline", op("et.create", output=good.name, sheets=[baseline_sheet()]))
        report = verify_office(good, baseline=good, options={"expected_ids": {"Ledger": {"A2": "0007"}}})
        self.assert_clean(report)
        self.assertEqual([(item["cell"], item["error"]) for item in report["existing"]], [("B2", "#N/A")])
        cases = [
            ("bad-ref", "D3", formula("=#REF!"), "FORMULA_ERROR", "#REF!"),
            ("bad-div", "D3", formula("=C3/0"), "FORMULA_ERROR", "#DIV/0!"),
            ("cycle", "C2", formula("=D2"), "CIRCULAR_REFERENCE", None),
            ("stripped-id", "A2", 7, "LEADING_ZERO_LOST", None),
        ]
        for name, cell, value, code, detail in cases:
            with self.subTest(fault=name):
                bad = self.root / f"{name}.xlsx"
                apply(self.root, name, op("et.edit", source=good.name, output=bad.name, writes=[
                    {"sheet": "Ledger", "start_cell": cell, "rows": [[value]]},
                ]))
                report = verify_office(bad, baseline=good, options={"expected_ids": {"Ledger": {"A2": "0007"}}})
                self.assertFalse(report["ok"])
                self.assertEqual({item["code"] for item in report["issues"]}, {code})
                issue = report["issues"][0]
                if detail:
                    self.assertEqual((issue["cell"], issue["error"]), (cell, detail))
                if code == "CIRCULAR_REFERENCE":
                    self.assertEqual({item["cell"] for item in issue["cells"]}, {"C2", "D2"})

    def test_wpp_flags_overflow_overlap_and_off_slide_separately(self):
        good = deck_seed(self.root / "clean.pptx")
        self.assert_clean(verify_office(good))
        for code in ("TEXT_OVERFLOW", "FOREGROUND_OVERLAP", "OFF_CANVAS"):
            with self.subTest(expected=code):
                deck = Presentation(good)
                trend, evidence, *_ = deck.slides[0].shapes
                if code == "TEXT_OVERFLOW":
                    trend.height = Pt(12)
                    trend.text_frame.text = "采样点时间序列与误差范围说明" * 4
                    trend.text_frame.paragraphs[0].font.size = Pt(24)
                elif code == "FOREGROUND_OVERLAP":
                    evidence.left = trend.left + Pt(6)
                else:
                    trend.left = deck.slide_width - Pt(6)
                bad = self.root / f"{code}.pptx"
                deck.save(bad)
                report = verify_office(bad)
                self.assertFalse(report["ok"])
                self.assertEqual({item["code"] for item in report["issues"]}, {code})
                issue = report["issues"][0]
                actual = ({issue["lower"]["shape"], issue["upper"]["shape"]} if code == "FOREGROUND_OVERLAP"
                          else {issue["shape"]})
                self.assertEqual(actual, {"Trend", "Evidence"} if code == "FOREGROUND_OVERLAP" else {"Trend"})

    def test_ofd_flags_missing_resources_and_forged_signature_declarations(self):
        good = ofd_fixture(self.root, with_signature=True)
        self.assert_clean(verify_office(good))

        def forge_ref(root):
            next(root.iter(ofd_tag("Reference"))).set("FileRef", "/Doc_0/Pages/fake.xml")

        def remove_check_value(root):
            entry = next(root.iter(ofd_tag("Reference")))
            entry.remove(entry.find(ofd_tag("CheckValue")))

        malformed = [
            (rewrite_package(good, self.root / "missing-image.ofd", {OFD_IMAGE: None}), "MediaFile points to a missing"),
            (change_xml(good, self.root / "forged.ofd", OFD_SIGNATURE, forge_ref), "Signature FileRef points to a missing"),
            (change_xml(good, self.root / "empty-digest.ofd", OFD_SIGNATURE, remove_check_value), "Missing CheckValue"),
        ]
        for path, expected in malformed:
            with self.subTest(fault=path.name):
                report = verify_office(path)
                self.assertFalse(report["ok"])
                self.assertEqual(len(report["issues"]), 1, report["issues"])
                self.assertIn(expected, report["issues"][0]["message"])
                self.assertEqual(report["signatures"]["cryptographic_verification"], "not_performed")

    def test_opc_allowlist_flags_opaque_parts_that_were_changed_or_removed(self):
        root = self.root
        tagged = add_opaque_parts(deck_seed(root / "seed.pptx"), root / "tagged.pptx")
        good = root / "animated.pptx"
        apply(root, "animation", op("wpp.animate", source=tagged.name, output=good.name, slide=1, steps=EVENTS))
        with ZipFile(good) as archive:
            slide, _ = saved_slide(archive, 1)
        protected = next(iter(OPAQUE))
        permissions = {"allow_changed": {slide}}
        self.assertEqual(assert_local_edit(tagged, good, **permissions).changed, {slide})

        altered = rewrite_package(good, root / "changed.pptx", {protected: b"altered despite allowlist"})
        with self.subTest(fault="opaque bytes changed"):
            with self.assertRaisesRegex(OpcViolation, "Unauthorized changed parts: " + protected):
                assert_local_edit(tagged, altered, **permissions)

        # Remove the member and its manifest override together so that the mutant is still valid OPC.
        def remove_override(root):
            node = next(item for item in root if item.get("PartName") == "/" + protected)
            root.remove(node)

        referenced = change_xml(good, root / "no-override.pptx", "[Content_Types].xml", remove_override)
        removed = rewrite_package(referenced, root / "removed.pptx", {protected: None})
        with self.subTest(fault="opaque member removed"):
            with self.assertRaisesRegex(OpcViolation, "Unauthorized removed parts: " + protected):
                assert_local_edit(tagged, removed, allow_changed={slide, "[Content_Types].xml"})

    def test_handoff_consumer_flags_traversal_digest_and_duplicate_entries(self):
        root = self.root
        name = "handoff.manifest.v1.json"
        apply(root, "scope-proof", op("ofd.create", output="notice.ofd", spec={"text": "Scope proof"}),
              handoff_manifest=name)
        clean = verify_manifest(root, name)
        self.assertEqual([item["path"] for item in clean["artifacts"]], ["notice.ofd"])
        for kind, expected in [
            ("path", "Invalid handoff path"), ("digest", "Handoff SHA-256 mismatch"),
            ("duplicate", "Duplicate handoff path"),
        ]:
            with self.subTest(fault=kind):
                mutant = deepcopy(clean)
                if kind == "path":
                    mutant["artifacts"][0]["path"] = "../notice.ofd"
                elif kind == "digest":
                    mutant["artifacts"][0]["sha256"] = "0" * 64
                else:
                    mutant["artifacts"].append(mutant["artifacts"][0].copy())
                path = root / f"mutant-{kind}.json"
                path.write_text(json.dumps(mutant), encoding="utf-8")
                with self.assertRaisesRegex(CheckFailure, expected):
                    verify_manifest(root, path.name)


if __name__ == "__main__":
    unittest.main()
