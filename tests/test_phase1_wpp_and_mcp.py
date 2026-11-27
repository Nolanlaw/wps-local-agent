# SPDX-License-Identifier: Apache-2.0

from base64 import b64decode
from importlib.util import find_spec
from io import BytesIO
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile

if any(find_spec(package) is None for package in ("docx", "openpyxl", "xlsxwriter")):
    raise unittest.SkipTest("Phase 1 presentation/MCP tests require requirements-core.txt")

from anyio import fail_after
from lxml import etree
from mcp.client.session import ClientSession
from mcp.client.stdio import StdioServerParameters, stdio_client
from mcp.types import PaginatedRequestParams
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Pt

from core._package import read_xml
from core.handoff import Handoff
from core.package_edit import rewrite_opc, xml_bytes
from core.session import SessionGuard
from core.wal import Ledger, LedgerConflict, State
from ir.plan_schema import WpsOpPlan
from presentation._package import saved_slide
from presentation.layout_drc import LayoutOptions, layout_drc, save_contact_sheet
from presentation.oxml_animations import AnimationStep, Morph, apply_animations, copy_slide_objects, inspect_animations
from presentation.oxml_charts_masters import ComboChart, SlideLink, add_combo_chart, inspect_combo_chart, inspect_masters, set_navigation
from wps_saved_presentation import NS, q


ROOT = Path(__file__).resolve().parents[1]


def _deck(path, *, layout_faults=False):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    return_slide = deck.slides.add_slide(deck.slide_layouts[5])
    return_slide.shapes.title.text = "Result"
    if layout_faults:
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, deck.slide_width, deck.slide_height)
        bg.name = "Canvas"
    positions = [(40, 40), (160, 40), (280, 40), (400, 40), (520, 40), (640, 40), (40, 130)]
    names = ["Alpha", "Beta", "Gamma", "Zoom", "Pulse", "Exit", "Trigger"]
    for (x, y), name in zip(positions, names):
        box = slide.shapes.add_textbox(Pt(x), Pt(y), Pt(64), Pt(26))
        box.name = name
        box.text_frame.text = name
        box.text_frame.paragraphs[0].font.size = Pt(10)
    if layout_faults:
        box = slide.shapes.add_textbox(Pt(49), Pt(42), Pt(58), Pt(17))
        box.name = "Overflow"
        box.text_frame.text = "这里是用于验证文字溢出的长句"
        box.text_frame.paragraphs[0].font.size = Pt(20)
        box = slide.shapes.add_textbox(deck.slide_width - Pt(15), Pt(250), Pt(40), Pt(30))
        box.name = "Outside"
    deck.save(path)


class PresentationTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def test_event_tree_morph_and_preserved_opc(self):
        base, tagged, output = [self.root / name for name in ("base.pptx", "tagged.pptx", "out.pptx")]
        _deck(base)
        with ZipFile(base) as archive:
            part, root = saved_slide(archive, 1)
        marker = etree.SubElement(etree.SubElement(root, q("extLst")), q("ext"), uri="urn:phase1:wpp")
        etree.SubElement(marker, "{urn:phase1:wpp}private").text = "keep me"
        rewrite_opc(base, tagged, changed={part: xml_bytes(root)})
        steps = [
            AnimationStep(id="first", shape_name="Alpha", preset="fade", trigger="Trigger", duration_ms=300, repeat_count=3),
            AnimationStep(id="parallel", shape_name="Beta", preset="fly_in", start="withPrevious", duration_ms=280, delay_ms=40),
            AnimationStep(id="later", shape_name="Gamma", preset="wipe", start="afterPrevious", depends_on=["first", "parallel"], delay_ms=100),
            AnimationStep(id="zoom", shape_name="Zoom", preset="zoom", duration_ms=400),
            AnimationStep(id="pulse", shape_name="Pulse", preset="emphasis_pulse", start="withPrevious"),
            AnimationStep(id="exit", shape_name="Exit", preset="exit_fade", start="afterPrevious", depends_on=["zoom", "pulse"]),
        ]
        applied = apply_animations(tagged, output, 1, steps=steps, morph=Morph(option="byWord", duration_ms=1500))
        self.assertEqual([row["start_ms"] for row in applied["schedule"]], [0, 40, 1000, 0, 0, 500])
        reopened = inspect_animations(output, 1)
        self.assertEqual(reopened["morph"], {"option": "byWord"})
        rows = reopened["effects"]
        self.assertEqual({item["node_type"] for item in rows}, {"clickEffect", "withEffect", "afterEffect"})
        first = next(item for item in rows if item["shape_names"] == ["Alpha"])
        self.assertEqual((first["repeat_count"], first["trigger_shape_names"]), (3, ["Trigger"]))
        with ZipFile(tagged) as before, ZipFile(output) as after:
            for name in set(before.namelist()) - {part}:
                self.assertEqual(before.read(name), after.read(name), name)
            root = read_xml(after, part)
            timing = root.find(q("timing"))
            ids = [item.get("id") for item in timing.iter(q("cTn"))]
            self.assertEqual(len(ids), len(set(ids)))
            self.assertEqual(next(root.iter("{urn:phase1:wpp}private")).text, "keep me")
            self.assertTrue(timing.findall(".//p:animScale", NS))
            self.assertTrue(timing.findall(".//p:anim", NS))
        self.assertEqual(len(Presentation(output).slides), 2)

    def test_chart_masters_navigation_and_cross_package_shape_relationships(self):
        deck, animated, chart, navigation, target, copied = [
            self.root / name for name in ("base.pptx", "animate.pptx", "combo.pptx", "nav.pptx", "target.pptx", "copied.pptx")
        ]
        _deck(deck)
        _deck(target)
        apply_animations(deck, animated, 1, steps=[AnimationStep(id="step", shape_name="Alpha", trigger="Trigger")])
        spec = ComboChart(categories=["一月", "二月"], column={"name": "吨数", "values": [5, 12]},
                          line={"name": "品位", "values": [.12, .25]}, x_pt=180, y_pt=170,
                          width_pt=360, height_pt=240, primary_axis_title="吨", secondary_axis_title="百分比")
        chart_report = add_combo_chart(animated, chart, 1, spec)
        self.assertTrue(chart_report["dual_axis"])
        self.assertTrue(chart_report["synchronized"])
        self.assertEqual(chart_report["series"][1]["values"], [.12, .25])
        self.assertEqual(len(Presentation(chart).slides[0].shapes[-1].chart.plots), 2)
        set_navigation(chart, navigation, [
            SlideLink(slide=1, shape_name="Beta", target_slide=2),
            SlideLink(slide=2, shape_name=Presentation(chart).slides[1].shapes.title.name, target_slide=1),
        ])
        reopened = Presentation(navigation)
        self.assertEqual(reopened.slides[0].shapes[1].click_action.target_slide.slide_id, reopened.slides[1].slide_id)
        self.assertEqual(reopened.slides[1].shapes.title.click_action.target_slide.slide_id, reopened.slides[0].slide_id)
        self.assertTrue(inspect_masters(navigation, slide=2)["ok"])
        self.assertIsNotNone(inspect_masters(navigation, slide=2)["selected"]["placeholders"][0]["bounds_pt"])
        result = copy_slide_objects(target, copied, 1, copy_source=navigation, copy_slide=1,
                                    shapes=["Combination Chart", "Beta"], shape_map={"Alpha": "Gamma", "Trigger": "Trigger"},
                                    slide_map={2: 2})
        self.assertEqual(result["shapes_copied"], 2)
        self.assertEqual(len(result["relationship_id_map"]), 2)
        self.assertEqual(result["effects"][0]["shape_names"], ["Gamma"])
        self.assertTrue(inspect_combo_chart(copied, 1, spec.name)["synchronized"])
        reopened = Presentation(copied)
        beta = next(shape for shape in reopened.slides[0].shapes if shape.name == "Beta (2)")
        self.assertEqual(beta.click_action.target_slide.slide_id, reopened.slides[1].slide_id)

    def test_layout_faults_allowlist_and_contact_sheet(self):
        path = self.root / "layout.pptx"
        _deck(path, layout_faults=True)
        result = layout_drc(path, slide=1)
        self.assertTrue(any(item.get("shape") == "Overflow" and item["code"] == "TEXT_OVERFLOW" for item in result["issues"]))
        self.assertTrue(any(item.get("shape") == "Outside" and item["code"] == "OFF_CANVAS" for item in result["issues"]))
        overlaps = [item for item in result["issues"] if item["code"] == "FOREGROUND_OVERLAP"]
        self.assertEqual([(item["lower"]["shape"], item["upper"]["shape"]) for item in overlaps], [("Alpha", "Overflow")])
        check = layout_drc(path, slide=1, options=LayoutOptions(allowed_overlaps=[("Alpha", "Overflow")]))
        self.assertNotIn("FOREGROUND_OVERLAP", {item["code"] for item in check["issues"]})
        images = [self.root / f"slide{number}.png" for number in (1, 2)]
        for path, color in zip(images, ("red", "blue")):
            Image.new("RGB", (320, 180), color).save(path)
        out = self.root / "contact.png"
        report = save_contact_sheet(out, images, columns=2, thumb_width=160)
        self.assertEqual(report["pages"], 2)
        with Image.open(out) as readback:
            self.assertEqual(readback.getpixel((80, 55)), (255, 0, 0))
            self.assertEqual(readback.getpixel((256, 55)), (0, 0, 255))


class HandoffTests(unittest.TestCase):
    def test_recovery_uses_hashes_after_partial_publish_and_keys_reject_other_intent(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            handoff = Handoff(root)
            plan = WpsOpPlan(operation_key="partial-01", operations=[
                {"op": "ofd.create", "params": {"output": "one.ofd", "spec": {"text": "one"}}},
                {"op": "ofd.create", "params": {"output": "two.ofd", "spec": {"text": "two"}}},
            ])
            publish = SessionGuard.publish
            original = []

            def first_only(guard, staged, expected):
                if original:
                    raise OSError("fault between atomic file publications")
                publish(guard, staged, expected)
                original.append(expected.path.read_bytes())

            with patch.object(SessionGuard, "publish", first_only):
                with self.assertRaisesRegex(OSError, "fault"):
                    handoff.apply(plan)
            self.assertEqual(handoff.status("partial-01")["state"], State.NEEDS_RECONCILE)
            self.assertTrue((root / "one.ofd").exists())
            self.assertFalse((root / "two.ofd").exists())
            result = handoff.apply(plan)
            self.assertTrue(result["idempotent_replay"])
            self.assertEqual(len(result["artifacts"]), 2)
            self.assertEqual((root / "one.ofd").read_bytes(), original[0])
            self.assertEqual(handoff.apply(plan)["artifacts"], result["artifacts"])
            reused = plan.model_copy(update={"operations": plan.operations[:1]})
            with self.assertRaises(LedgerConflict):
                handoff.apply(reused)
            self.assertEqual(list(handoff.state.glob("stage-*")), [])


class StdioTests(unittest.IsolatedAsyncioTestCase):
    async def test_every_tool_against_real_stdio_server(self):
        with TemporaryDirectory() as directory:
            workspace = Path(directory)
            (workspace / "rows.csv").write_text("ID,Name\n000912,Sample\n", encoding="utf-8")
            _deck(workspace / "slide.pptx")
            Image.new("RGB", (320, 180), "#cfbb8e").save(workspace / "slide.png")
            params = StdioServerParameters(command=sys.executable,
                                           args=["-B", str(ROOT / "wps_core_mcp.py"), "--root", str(workspace)])
            with fail_after(40):
                async with stdio_client(params) as (reader, writer):
                    async with ClientSession(reader, writer) as client:
                        await client.initialize()
                        tools = {}
                        cursor = None
                        while True:
                            page = await client.list_tools(params=PaginatedRequestParams(cursor=cursor))
                            tools.update({tool.name: tool for tool in page.tools})
                            cursor = page.next_cursor
                            if not cursor:
                                break
                        read_only = {"wps_status", "wps_discover_ops", "wps_inspect", "wps_verify_and_preview", "wps_job_status"}
                        self.assertEqual(set(tools), read_only | {"wps_execute_op", "wps_apply_plan", "wps_job_cancel"})
                        self.assertEqual({key for key, tool in tools.items() if tool.annotations.read_only_hint}, read_only)

                        async def call(name, arguments=None, *, error=False):
                            output = await client.call_tool("wps_" + name, arguments or {})
                            self.assertEqual(output.is_error, error, repr(output))
                            return output

                        status = (await call("status")).structured_content
                        self.assertEqual((status["registered_tools"], status["animation_authority"]), (8, "saved_ooxml"))
                        self.assertFalse((workspace / ".wps-core-state").exists())
                        discovery = (await call("discover_ops", {"query": "前导零"})).structured_content
                        self.assertEqual(discovery["operations"][0]["op"], "et.create")
                        first = (await call("discover_ops", {"limit": 1})).structured_content
                        second = (await call("discover_ops", {"limit": 1, "offset": first["next_offset"]})).structured_content
                        self.assertNotEqual(first["operations"], second["operations"])
                        schema = (await call("discover_ops", {"operation": "et.create", "language": "en"})).structured_content
                        self.assertIn("sheets", schema["params_schema"]["properties"])
                        op = {"operation_key": "one", "expected_revision": 0, "operation": {
                            "op": "ofd.create", "params": {"output": "test.ofd", "spec": {"text": "UTF-8 地质样点"}},
                        }}
                        commit = (await call("execute_op", op)).structured_content
                        self.assertEqual(commit["state"], "published")
                        replay = (await call("execute_op", op)).structured_content
                        self.assertTrue(replay["idempotent_replay"])
                        self.assertEqual(replay["artifacts"], commit["artifacts"])
                        self.assertEqual((await call("inspect", {"path": "test.ofd"})).structured_content["text"], "UTF-8 地质样点")
                        plan = {"version": 1, "operation_key": "plan-fixture", "operations": [
                            {"op": "et.create", "params": {"output": "source.xlsx", "sheets": [{"name": "Data", "data": {"path": "rows.csv"}}]}},
                            {"op": "et.edit", "params": {"source": "source.xlsx", "output": "final.xlsx",
                                                        "writes": [{"sheet": "Data", "start_cell": "B2", "rows": [["Updated"]]}]}},
                        ]}
                        result = (await call("apply_plan", {"plan": plan})).structured_content
                        self.assertEqual([item["path"] for item in result["artifacts"]], ["source.xlsx", "final.xlsx"])
                        rows = (await call("inspect", {"path": "final.xlsx", "sheet": "Data"})).structured_content
                        self.assertEqual(rows["selected"]["rows"][1], ["000912", "Updated"])
                        preview = await call("verify_and_preview", {"path": "slide.pptx", "page_images": ["slide.png"]})
                        self.assertEqual(preview.structured_content["preview"]["pages"], 1)
                        image_content = next(item for item in preview.content if item.type == "image")
                        with Image.open(BytesIO(b64decode(image_content.data))) as image:
                            self.assertEqual(image.format, "PNG")
                        job = (await call("job_status", {"operation_key": "plan-fixture"})).structured_content
                        self.assertEqual([item["state"] for item in job["history"]],
                                         ["accepted", "applying", "staged", "verified", "verified", "published"])
                        cancel = (await call("job_cancel", {"operation_key": "plan-fixture"})).structured_content
                        self.assertEqual(cancel["result"], "too_late")
                        pending = WpsOpPlan(operation_key="cancel-fixture", operations=plan["operations"])
                        ledger = Ledger(workspace / ".wps-core-state" / "operations.sqlite")
                        ledger.accept("cancel-fixture", pending.intent())
                        cancellation = (await call("job_cancel", {"operation_key": "cancel-fixture"})).structured_content
                        self.assertEqual(cancellation["state"], "cancelled")
                        cancelled = (await call("apply_plan", {"plan": pending.model_dump(mode="json")})).structured_content
                        self.assertEqual(cancelled["state"], "cancelled")
                        await call("inspect", {"path": "../outside.docx"}, error=True)
                        await call("apply_plan", {"plan": {**plan, "version": 8}}, error=True)
