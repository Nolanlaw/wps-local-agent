import csv
import importlib.util
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import patch
import wave
from zipfile import ZipFile

if any(importlib.util.find_spec(name) is None for name in ("docx", "lxml", "xlsxwriter")):
    raise unittest.SkipTest("Phase 2–3 ET and WPP tests require requirements-core.txt")

from lxml import etree
from openpyxl import load_workbook
from pptx import Presentation
from pptx.util import Inches

from core.capability_profile import CapabilityProfile, ProfileStore, Status
from core.handoff import Handoff
from core.opc_guard import verify_opc
from core.opc_parts import OFFICE, RID, Parts
from ir.plan_schema import WpsOpPlan
from ir.router import NATIVE_MAX_CELLS, WorkbookFacts, choose_et, workbook_facts
from presentation._package import saved_slide, shape_tree
from presentation.deck_parts import copy_slide, create_layout, create_master
from presentation.document_features import (
    DGM, REL_NS, a, configure_media, edit_smartart, embed_media, list_notes, list_smartart, set_notes_batch,
)
from presentation.oxml_animations import AnimationStep, NS, PRESETS, apply_animations, q as pq, sub
from spreadsheet.extended import SheetOptions, audit_pivots, configure_workbook
from spreadsheet.oxml_et import SheetSpec, create_workbook, q as eq, workbook_parts


class OfficeFixtures(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)

    def apply(self, key, *operations, **settings):
        plan = WpsOpPlan.model_validate({"operation_key": key, "operations": [
            {"op": name, "params": params} for name, params in operations], **settings})
        return Handoff(self.root).apply(plan)

    def workbook(self, name, rows):
        path = self.root / (name + ".xlsx")
        create_workbook(path, [SheetSpec(name="Data", rows=rows)])
        return path

    def deck(self, name):
        path = self.root / (name + ".pptx")
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        for index in range(3):
            shape = slide.shapes.add_textbox(Inches(index + 1), Inches(1), Inches(1), Inches(1))
            shape.name = f"Shape {index + 1}"
            shape.text = f"{name} {index + 1}"
        deck.save(path)
        return path


class SpreadsheetExtensions(OfficeFixtures):
    def test_sheet_validation_format_outlines_locks_and_print_setup(self):
        source = self.workbook("in", [["Region", "Cost"], ["North", 8], ["South", 20]])
        options = SheetOptions.model_validate_json("""
        {"validations":[{"kind":"list","area":"A2:A3","choices":["North","South"]},
                        {"kind":"whole","area":"B2:B3","minimum":0,"maximum":40}],
         "conditional_formats":[{"kind":"color_scale","area":"B2:B3","colors":["FFFFFF","88AA00","FF1100"]},
                                {"kind":"data_bar","area":"B2:B3"},
                                {"kind":"formula","area":"B2:B3","formula":"=B2>8"}],
         "outlines":[{"first_row":2,"last_row":3,"summary_row":4,"collapsed":true,"subtotals":[{"column":"B"}]}],
         "protection":{"locks":[{"area":"B2","locked":false}]},
         "print_layout":{"area":"A1:B4","repeat_rows":[1,1],"header":"Report","footer":"&C&P",
                         "orientation":"landscape","fit_to_one_page":true}}""")
        target = self.root / "out.xlsx"
        configure_workbook(source, target, "Data", options)
        sheet = load_workbook(target).active
        self.assertEqual([item.type for item in sheet.data_validations.dataValidation], ["list", "whole"])
        self.assertEqual([item.type for area in sheet.conditional_formatting for item in area.rules],
                         ["colorScale", "dataBar", "expression"])
        self.assertEqual(sheet["B4"].value, "=SUBTOTAL(9,B2:B3)")
        self.assertTrue(sheet.row_dimensions[2].hidden)
        self.assertEqual(sheet.row_dimensions[3].outlineLevel, 1)
        self.assertTrue(sheet.row_dimensions[4].collapsed)
        self.assertTrue(sheet.protection.sheet)
        self.assertFalse(sheet["B2"].protection.locked)
        self.assertEqual(sheet.print_title_rows, "$1:$1")
        self.assertTrue(sheet.sheet_properties.pageSetUpPr.fitToPage)
        self.assertEqual(sheet.oddHeader.center.text, "Report")
        self.assertTrue(verify_opc(target)["valid"])

    def test_filter_merge_split_and_large_csv_plan(self):
        self.workbook("first", [["Region", "Cost"], ["North", 8], ["South", 20]])
        self.workbook("second", [["Cost", "Region"], [11, "North"], [24, "South"]])
        output = self.apply(
            "filter-and-split",
            ("et.merge_by_condition", {"sources": [{"path": "first.xlsx", "sheet": "Data"},
                                                   {"path": "second.xlsx", "sheet": "Data"}],
                                       "output": "merged.xlsx", "output_sheet": "Saved",
                                       "conditions": [{"column": "Cost", "operator": "gt", "value": 9}]}),
            ("split_workbook_by_column", {"source": "merged.xlsx", "sheet": "Saved", "column": "Region",
                                          "outputs": {"North": "north.xlsx", "South": "south.xlsx"}}),
        )
        self.assertEqual(output["state"], "published")
        self.assertEqual(output["operations"][0]["result"]["matching_rows"], 3)
        with ZipFile(self.root / "south.xlsx") as archive:
            self.assertIsNone(archive.testzip())
        sheet = load_workbook(self.root / "south.xlsx", data_only=True).active
        self.assertEqual(list(sheet.values), [("Region", "Cost"), ("South", 20), ("South", 24)])

        data = self.root / "input.csv"
        with data.open("w", encoding="utf-8", newline="") as stream:
            writer = csv.writer(stream)
            writer.writerows((index, "001", "=SUM(1,2)", "local") for index in range(40000))
        result = self.apply(
            "large-external-csv",
            ("et.create", {"output": "large.xlsx", "sheets": [{"name": "Stream", "data": {"path": data.name}}]}),
            ("et.write_routed", {"source": "large.xlsx", "output": "large-edited.xlsx",
                                  "writes": [{"sheet": "Stream", "rows": [["updated"]]}]}),
        )
        self.assertEqual(result["operations"][0]["result"]["cells"], 160000)
        self.assertEqual(result["operations"][1]["result"]["route"]["plane"], "B")
        self.assertIn("large_workload", result["operations"][1]["result"]["route"]["reasons"])
        book = load_workbook(self.root / "large-edited.xlsx", read_only=True)
        try:
            self.assertEqual(book.active["A1"].value, "updated")
            self.assertEqual(book.active["B40000"].value, "001")
            self.assertEqual(book.active["C40000"].data_type, "s")
        finally:
            book.close()

    def test_dynamic_route_exact_profile_and_package_complexity(self):
        source = self.workbook("small", [["A"], [1]])
        facts = workbook_facts(source)
        build = "12.1.0.29690"
        profile = CapabilityProfile(build, et_native={"layout": Status.PASSED, "recalculate": Status.PASSED})
        store = ProfileStore(self.root / ".wps-core-state" / "profiles")
        store.save(profile)
        self.assertTrue(store.load(build).allows_et(build, "layout"))
        self.assertEqual(choose_et("layout", facts=facts, build=build, profile=profile)["plane"], "A")
        for given in (WorkbookFacts(cells=NATIVE_MAX_CELLS + 1), WorkbookFacts(has_macros=True),
                      WorkbookFacts(has_external=True), WorkbookFacts(unknown_parts=("vendor/file.bin",))):
            self.assertEqual(choose_et("layout", facts=given, build=build, profile=profile)["plane"], "B")
        self.assertEqual(choose_et("layout", facts=facts, build="12.1.0.29691", profile=profile)["plane"], "B")
        self.assertIsNone(choose_et("print", facts=facts, build=build, profile=profile, require_native=True)["plane"])

        def native(source, output, sheet, layout):
            return configure_workbook(source, output, sheet, SheetOptions(print_layout=layout))

        with patch("core.native_host.installed_wps", return_value=(Path("et.exe"), build)), patch(
                "ir.op_catalog.configure_print_native", side_effect=native) as called:
            result = self.apply("native-dispatch",
                                ("et.configure", {"source": "small.xlsx", "output": "native-result.xlsx",
                                                  "sheet": "Data", "options": {"print_layout": {"header": "Test"}}}))
        called.assert_called_once()
        self.assertEqual(result["operations"][0]["result"]["route"]["plane"], "A")
        self.assertEqual(load_workbook(self.root / "native-result.xlsx").active.oddHeader.center.text, "Test")

    def test_pivot_cache_metadata_identifies_record_mismatch(self):
        source = self.workbook("pivot-base", [["Label", "Cost"], ["A", 2]])
        target = self.root / "pivot.xlsx"
        prefix = "application/vnd.openxmlformats-officedocument.spreadsheetml."
        cache_name, records_name, pivot_name = ("xl/pivotCache/pivotCacheDefinition1.xml",
                                                "xl/pivotCache/pivotCacheRecords1.xml",
                                                "xl/pivotTables/pivotTable1.xml")
        with ZipFile(source) as archive:
            owner, workbook, sheets = workbook_parts(archive)
            package = Parts(archive)
            definition = etree.Element(eq("pivotCacheDefinition"), recordCount="2")
            cache_source = etree.SubElement(definition, eq("cacheSource"), type="worksheet")
            etree.SubElement(cache_source, eq("worksheetSource"), ref="A1:B2", sheet="Data")
            fields = etree.SubElement(definition, eq("cacheFields"), count="2")
            etree.SubElement(fields, eq("cacheField"), name="Label")
            etree.SubElement(fields, eq("cacheField"), name="Cost")
            records = etree.Element(eq("pivotCacheRecords"), count="2")
            etree.SubElement(records, eq("r"))
            pivot = etree.Element(eq("pivotTableDefinition"), name="Audit", cacheId="1")
            package.add(cache_name, definition, prefix + "pivotCacheDefinition+xml")
            package.add(records_name, records, prefix + "pivotCacheRecords+xml")
            package.add(pivot_name, pivot, prefix + "pivotTable+xml")
            cache_rid = package.relate(owner, cache_name, OFFICE + "pivotCacheDefinition")
            etree.SubElement(etree.SubElement(workbook, eq("pivotCaches")), eq("pivotCache"),
                             {"cacheId": "1", RID: cache_rid})
            package.relate(sheets["Data"], pivot_name, OFFICE + "pivotTable")
            package.relate(cache_name, records_name, OFFICE + "pivotCacheRecords")
            package.set(owner, workbook)
            package.commit(source, target)
        report = audit_pivots(target)
        self.assertEqual(report["cache_count"], 1)
        self.assertEqual(report["pivots"][0]["cache"]["status"], "record_count_mismatch")
        self.assertEqual(report["pivots"][0]["cache"]["fields"], ["Label", "Cost"])


class PresentationExtensions(OfficeFixtures):
    def test_22_presets_schedule_two_click_groups_and_repeat(self):
        source = self.deck("animation")
        out = self.root / "animated.pptx"
        names = list(PRESETS)
        steps = [AnimationStep(id=name, shape_name="Shape 1", preset=name, duration_ms=200,
                               start="onClick" if index in (0, 11) else
                               "withPrevious" if index == 1 else "afterPrevious",
                               trigger={0: "Shape 2", 11: "Shape 3"}.get(index),
                               repeat_count=3 if index == 0 else 1)
                 for index, name in enumerate(names)]
        result = apply_animations(source, out, 1, steps=steps)
        self.assertGreaterEqual(len(result["schedule"]), 16)
        self.assertEqual(len({item["trigger_shape_id"] for item in result["schedule"]}), 2)
        self.assertEqual(result["schedule"][0]["finish_ms"], 600)
        self.assertEqual(result["schedule"][1]["start_ms"], 0)
        with ZipFile(out) as archive:
            _, root = saved_slide(archive, 1)
            self.assertEqual(len(root.findall(".//p:animMotion", NS)), 3)
            self.assertIsNotNone(root.find(".//p:animRot", NS))
            self.assertIsNotNone(root.find(".//p:cTn[@repeatCount='3000']", NS))
            ids = [item.get("id") for item in root.iter(pq("cTn"))]
            self.assertEqual(len(ids), len(set(ids)))

    def test_smartart_text_patch_preserves_layout_color_and_quick_style(self):
        source = self.deck("art")
        enriched, edited = self.root / "diagram.pptx", self.root / "edited.pptx"
        parts = {"dm": ("data1", "dataModel", "diagramData"), "lo": ("layout1", "layoutDef", "diagramLayout"),
                 "qs": ("quickStyle1", "styleDef", "diagramQuickStyle"), "cs": ("colors1", "colorsDef", "diagramColors")}
        with ZipFile(source) as archive:
            slide, root = saved_slide(archive, 1)
            package = Parts(archive)
            frame = sub(shape_tree(root), "graphicFrame")
            nv = sub(frame, "nvGraphicFramePr")
            sub(nv, "cNvPr", id=22).set("name", "Workflow")
            sub(nv, "cNvGraphicFramePr")
            sub(nv, "nvPr")
            sub(frame, "xfrm")
            graph = etree.SubElement(frame, a("graphic"))
            data = etree.SubElement(graph, a("graphicData"), uri=DGM)
            links = etree.SubElement(data, f"{{{DGM}}}relIds")
            for attr, (stem, tag, kind) in parts.items():
                part = f"ppt/diagrams/{stem}.xml"
                body = etree.Element(f"{{{DGM}}}{tag}")
                if attr == "dm":
                    items = etree.SubElement(body, f"{{{DGM}}}ptLst")
                    node = etree.SubElement(items, f"{{{DGM}}}pt", modelId="{11111111-1111-1111-1111-111111111111}")
                    text = etree.SubElement(node, f"{{{DGM}}}t")
                    etree.SubElement(text, a("bodyPr"))
                    etree.SubElement(text, a("lstStyle"))
                    etree.SubElement(etree.SubElement(etree.SubElement(text, a("p")), a("r")), a("t")).text = "Original"
                package.add(part, body, "application/vnd.openxmlformats-officedocument.drawingml." + kind + "+xml")
                links.set(REL_NS + attr, package.relate(slide, part, OFFICE + kind))
            package.set(slide, root)
            package.commit(source, enriched)
        node = list_smartart(enriched)["nodes"][0]
        self.assertEqual(node["text"], "Original")
        report = edit_smartart(enriched, edited, slide=1, shape_name="Workflow", texts={node["node_id"]: "Edited"})
        self.assertEqual(report["changed_parts"], ["ppt/diagrams/data1.xml"])
        self.assertEqual(list_smartart(edited)["nodes"][0]["text"], "Edited")
        self.assertTrue(verify_opc(edited)["valid"])

    def test_notes_media_master_layout_and_cross_deck_relationships(self):
        original, donor = self.deck("target"), self.deck("donor")
        donor_deck = Presentation(donor)
        linked_slide = donor_deck.slides.add_slide(donor_deck.slide_layouts[1])
        linked_slide.shapes.title.text = "Linked page"
        donor_deck.slides[0].shapes[0].click_action.target_slide = linked_slide
        donor_deck.save(donor)
        original_media = self.root / "clip.wav"
        with wave.open(str(original_media), "wb") as output:
            output.setparams((1, 2, 8000, 0, "NONE", "not compressed"))
            output.writeframes(bytes(1600))
        notes, media, automatic, copied = (self.root / (name + ".pptx")
                                             for name in ("notes", "media", "automatic", "copied"))
        set_notes_batch(donor, notes, [SimpleNamespace(slide=1, text="Line one\nLine two")])
        embed_media(notes, media, slide=1, media=original_media, shape_name="Clip", playback="on_click",
                    bounds_emu=(10000, 10000, 100000, 100000))
        configure_media(media, automatic, slide=1, shape_name="Clip", playback="automatic")
        result = copy_slide(original, copied, copy_source=automatic, copy_slide=1)
        self.assertEqual(result["slide"], 2)
        self.assertEqual(result["copied_linked_slides"], [2])
        imported = Presentation(copied)
        self.assertEqual(len(imported.slides), 3)
        self.assertEqual(len(imported.slide_masters), 2)
        self.assertEqual(imported.slides[1].shapes[0].click_action.target_slide.slide_id, imported.slides[2].slide_id)
        self.assertEqual(list_notes(copied, slide=2)["slides"][0]["notes"], "Line one\nLine two")
        self.assertEqual(Presentation(copied).slides[1].notes_slide.notes_text_frame.text, "Line one\nLine two")
        with ZipFile(copied) as archive:
            slide, root = saved_slide(archive, 2)
            self.assertTrue(root.find(".//p:audio/p:cMediaNode/p:cTn/p:stCondLst/p:cond", NS).get("evt") is None)
            part = Parts(archive).related(slide, OFFICE + "audio")
            self.assertEqual(archive.read(part), original_media.read_bytes())
        master, layout = (self.root / (name + ".pptx") for name in ("master", "layout"))
        create_master(copied, master, name="New master")
        create_layout(master, layout, master=3, name="Notes Layout",
                      placeholders=[SimpleNamespace(kind="body", bounds_emu=(0, 0, 100000, 100000))])
        self.assertEqual(Presentation(layout).slide_masters[2].slide_layouts[-1].name, "Notes Layout")
        self.assertTrue(verify_opc(layout)["valid"])
