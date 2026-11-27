"""Lock the public saved-PPTX animation, chart and navigation behavior."""

from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from zipfile import ZipFile

from lxml import etree

from core.opc_guard import assert_local_edit
from tests.fixtures import HAS_MCP_2, MCP_SKIP, rewrite_zip
from tests.p0_probes.wpp import make_seed

if HAS_MCP_2:
    from mcp.server.mcpserver.exceptions import ToolError
    from pptx import Presentation
    from wps_saved_presentation import (
        NS, add_editable_chart, add_fade, add_triggered_sequence, clone_trigger_group,
        clone_triggered_rows, edit_timing, effects, inspect_saved, named_shape, q, saved_slide, set_slide_navigation,
    )


_SLIDE = "ppt/slides/slide1.xml"
_RELS = "ppt/slides/_rels/slide1.xml.rels"
_NS_CHART = {
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "x": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
}


def _step(identifier, shape, duration, delay=0, after=()):
    return SimpleNamespace(id=identifier, shape_name=shape, duration_ms=duration, delay_ms=delay, after=after)


class _Series(SimpleNamespace):
    def model_dump(self):
        return vars(self)


@unittest.skipUnless(HAS_MCP_2, MCP_SKIP)
class SavedPresentationTests(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(TemporaryDirectory()))
        self.src = self.root / "seed.pptx"
        make_seed(self.src, extra_shapes=("BoxC", "BoxD", "BoxE", "BoxF", "BoxG", "BoxH"), slides=3)

    def _edit(self, filename, action, *, source=None):
        source = self.src if source is None else source
        output = self.root / filename
        written = edit_timing(source, output, 1, action)
        self.assertEqual(
            assert_local_edit(source, output, allow_changed={_SLIDE}).changed, {_SLIDE},
        )
        self.assertEqual(written["effects"], inspect_saved(output, 1)["effects"])
        self.assertFalse(written["includes_unsaved_changes"])
        return output, written

    def _fade(self, root, button="ButtonA", box="BoxA", duration=300, delay=40):
        add_fade(root, named_shape(root, box), named_shape(root, button), duration, delay)
        return 1

    def _xml(self, path, index=1):
        with ZipFile(path) as archive:
            return saved_slide(archive, index)[1]

    def test_fades_share_one_button_and_preserve_unknown_slide_markup(self):
        root = self._xml(self.src)
        extensions = etree.SubElement(root, q("extLst"))
        marker = etree.SubElement(extensions, q("ext"), uri="{C4601F82-8A37-4FE4-9A2C-4C11D2A68C52}")
        etree.SubElement(marker, "{urn:p0:opaque}payload").text = "keep this value"
        extended = self.root / "opaque-extension.pptx"
        rewrite_zip(self.src, extended, {_SLIDE: etree.tostring(root, encoding="UTF-8")})

        def add(root):
            return (
                self._fade(root) + self._fade(root, "ButtonA", "BoxC", 420, 75)
                + self._fade(root, "ButtonB", "BoxB", 500, 0)
            )

        path, output = self._edit("fade.pptx", add, source=extended)
        actual = {effect["shape_names"][0]: effect for effect in output["effects"]}
        for shape, button, delay, duration, node_type in (
            ("BoxA", "ButtonA", 40, 300, "clickEffect"), ("BoxC", "ButtonA", 75, 420, "withEffect"),
            ("BoxB", "ButtonB", 0, 500, "clickEffect"),
        ):
            with self.subTest(shape=shape):
                row = actual[shape]
                self.assertEqual(row["trigger_shape_names"], [button])
                self.assertEqual(row["delay_ms"], delay)
                self.assertEqual(row["durations_ms"], [duration])
                self.assertEqual(row["node_type"], node_type)
                self.assertEqual(row["filters"], ["fade"])
                self.assertEqual(row["shape_ids"], [named_shape(root, shape)])
        saved = self._xml(path)
        self.assertEqual(saved.find("p:extLst/p:ext/{urn:p0:opaque}payload", NS).text, "keep this value")
        ids = [n.get("id") for n in saved.findall(".//p:cTn", NS)]
        self.assertEqual(len(ids), len(set(ids)))
        self.assertEqual(inspect_saved(path, 2)["effect_count"], 0)

    def test_dependency_schedule_parallel_branches_and_forward_references(self):
        steps = [
            _step("join", "BoxD", 80, 20, ("east", "west")),
            _step("east", "BoxB", 100, 20, ("intro",)),
            _step("west", "BoxC", 200, 10, ("intro",)),
            _step("intro", "BoxA", 120, 30),
        ]
        schedule = {}

        def add(root):
            count, plan = add_triggered_sequence(root, "ButtonA", steps)
            schedule.update({entry["id"]: (entry["start_ms"], entry["finish_ms"]) for entry in plan})
            return count

        path, result = self._edit("sequence.pptx", add)
        self.assertEqual(schedule, {"intro": (30, 150), "east": (170, 270), "west": (160, 360), "join": (380, 460)})
        rows = result["effects"]
        self.assertEqual([e["delay_ms"] for e in rows], [30, 160, 170, 380])
        self.assertEqual([e["shape_names"][0] for e in rows], ["BoxA", "BoxC", "BoxB", "BoxD"])
        self.assertTrue(all(e["trigger_shape_names"] == ["ButtonA"] for e in rows))
        sequences = self._xml(path).xpath(".//p:cTn[@nodeType='interactiveSeq']", namespaces=NS)
        self.assertEqual(len(sequences), 1)

    def test_invalid_dependency_does_not_publish_a_partial_timing_file(self):
        output = self.root / "bad.pptx"
        for steps, error in (
            ([_step("p", "BoxA", 100, after=("absent",))], "Unknown prerequisite"),
            ([_step("p", "BoxA", 100, after=("q",)), _step("q", "BoxB", 100, after=("p",))], "cycle"),
            ([_step("p", "BoxA", 100), _step("p", "BoxB", 100)], "IDs must be unique"),
        ):
            with self.subTest(error=error):
                with self.assertRaisesRegex(ToolError, error):
                    edit_timing(self.src, output, 1, lambda root: add_triggered_sequence(root, "ButtonA", steps)[0])
                self.assertFalse(output.exists())

    def test_clone_group_remaps_shape_and_internal_timing_id_references(self):
        def existing(root):
            self._fade(root, "ButtonA", "BoxA")
            self._fade(root, "ButtonA", "BoxB", 200, 320)
            a, b = root.xpath(".//p:cTn[@presetID]", namespaces=NS)
            condition = b.find("p:stCondLst/p:cond", NS)
            etree.SubElement(condition, q("tn"), val=a.get("id"))
            return 2

        base, _ = self._edit("with-internal-reference.pptx", existing)
        path, result = self._edit(
            "group-clone.pptx", lambda root: clone_trigger_group(
                root, "ButtonA", "ButtonB", {"BoxA": "BoxC", "BoxB": "BoxD"},
            ), source=base,
        )
        rows = {row["shape_names"][0]: row for row in result["effects"]}
        self.assertEqual(rows["BoxB"]["referenced_timing_node_ids"], [rows["BoxA"]["timing_node_id"]])
        self.assertEqual(rows["BoxD"]["referenced_timing_node_ids"], [rows["BoxC"]["timing_node_id"]])
        self.assertEqual(rows["BoxD"]["trigger_shape_names"], ["ButtonB"])
        self.assertEqual(rows["BoxD"]["delay_ms"], 320)
        self.assertEqual(rows["BoxD"]["durations_ms"], [200])
        all_ids = [n.get("id") for n in self._xml(path).findall(".//p:cTn", NS)]
        self.assertEqual(len(set(all_ids)), len(all_ids))
        with self.assertRaisesRegex(ToolError, "Map every referenced"):
            clone_trigger_group(self._xml(base), "ButtonA", "ButtonB", {"BoxA": "BoxC"})

    def test_clone_rows_inherit_or_override_trigger(self):
        base, _ = self._edit("row-source.pptx", self._fade)

        def clone(root):
            a, c, d, button = (named_shape(root, n) for n in ("BoxA", "BoxC", "BoxD", "ButtonB"))
            return clone_triggered_rows(root, a, c, None) + clone_triggered_rows(root, a, d, button)

        _, result = self._edit("cloned-rows.pptx", clone, source=base)
        rows = {r["shape_names"][0]: r for r in result["effects"]}
        self.assertEqual(rows["BoxC"]["trigger_shape_names"], ["ButtonA"])
        self.assertEqual(rows["BoxC"]["node_type"], "withEffect")
        self.assertEqual(rows["BoxD"]["trigger_shape_names"], ["ButtonB"])
        self.assertEqual(rows["BoxD"]["node_type"], "clickEffect")
        for shape in ("BoxC", "BoxD"):
            self.assertEqual(rows[shape]["durations_ms"], [300])
            self.assertEqual(rows[shape]["delay_ms"], 40)

    def test_editable_column_bar_line_pie_and_embedded_workbook_values(self):
        for kind, xml_name, direction in (
            ("column", "barChart", "col"), ("bar", "barChart", "bar"),
            ("line", "lineChart", None), ("pie", "pieChart", None),
        ):
            with self.subTest(kind=kind):
                output = self.root / f"{kind}.pptx"
                series = [_Series(name="Series A", values=[2.0, 7.0])]
                if kind != "pie":
                    series.append(_Series(name="Series B", values=[11.0, 13.0]))
                result = add_editable_chart(
                    self.src, output, 1, kind, ["Region 1", "Region 2"], series, (30, 40, 250, 220), "P0 chart",
                )
                self.assertTrue(result["editable"])
                changed = assert_local_edit(
                    self.src, output, allow_changed={_SLIDE, _RELS, "[Content_Types].xml"},
                    allow_added={
                        "ppt/charts/chart1.xml", "ppt/charts/_rels/chart1.xml.rels",
                        "ppt/embeddings/Microsoft_Excel_Sheet1.xlsx",
                    },
                )
                self.assertIn("ppt/charts/chart1.xml", changed.added)
                chart = next(shape.chart for shape in Presentation(output).slides[0].shapes if shape.has_chart)
                self.assertEqual(chart.chart_title.text_frame.text, "P0 chart")
                self.assertEqual([c.label for c in chart.plots[0].categories], ["Region 1", "Region 2"])
                self.assertEqual([(row.name, list(row.values)) for row in chart.series],
                                 [(row.name, row.values) for row in series])
                with ZipFile(output) as package:
                    xml = etree.fromstring(package.read("ppt/charts/chart1.xml"))
                    content = xml.find(f".//c:{xml_name}", _NS_CHART)
                    self.assertIsNotNone(content)
                    if direction is not None:
                        self.assertEqual(content.find("c:barDir", _NS_CHART).get("val"), direction)
                    self.assertIsNotNone(xml.find(".//c:externalData", _NS_CHART))
                    book = package.read("ppt/embeddings/Microsoft_Excel_Sheet1.xlsx")
                with ZipFile(BytesIO(book)) as workbook:
                    strings = etree.fromstring(workbook.read("xl/sharedStrings.xml"))
                    stored_texts = [item.text for item in strings.findall(".//x:t", _NS_CHART)]
                    self.assertTrue({"Region 1", "Region 2", "Series A"} <= set(stored_texts))
                    sheet = etree.fromstring(workbook.read("xl/worksheets/sheet1.xml"))
                    cells = {c.get("r"): c.findtext("x:v", namespaces=_NS_CHART)
                             for c in sheet.findall(".//x:c", _NS_CHART)}
                    self.assertEqual([float(cells["B2"]), float(cells["B3"])], [2.0, 7.0])
                    if kind != "pie":
                        self.assertEqual([float(cells["C2"]), float(cells["C3"])], [11.0, 13.0])

    def test_navigation_and_saved_timing_survive_package_roundtrip(self):
        timed, timing = self._edit("before-link.pptx", self._fade)
        linked = self.root / "linked.pptx"
        result = set_slide_navigation(timed, linked, 1, "ButtonB", 3)
        self.assertEqual(result["target_slide_index"], 3)
        changed = assert_local_edit(timed, linked, allow_changed={_SLIDE, _RELS})
        self.assertEqual(changed.changed, {_SLIDE, _RELS})
        deck = Presentation(linked)
        button = next(shape for shape in deck.slides[0].shapes if shape.name == "ButtonB")
        self.assertEqual(button.click_action.target_slide.slide_id, deck.slides[2].slide_id)
        self.assertEqual(inspect_saved(linked, 1)["effects"], timing["effects"])
        with self.assertRaises(ToolError):
            inspect_saved(linked, 4)

    def test_read_compatibility_branch_without_rewriting_it(self):
        root = self._xml(self.src)
        self._fade(root)
        mc = "http://schemas.openxmlformats.org/markup-compatibility/2006"
        timing = root.find("p:timing", NS)
        alternate = etree.SubElement(root, f"{{{mc}}}AlternateContent", nsmap={"mc": mc, "p0": "urn:p0"})
        etree.SubElement(alternate, f"{{{mc}}}Choice", Requires="p0").append(timing)
        wrapped = self.root / "compatibility.pptx"
        rewrite_zip(self.src, wrapped, {_SLIDE: etree.tostring(root, encoding="UTF-8")})
        self.assertEqual(effects(root), inspect_saved(wrapped, 1)["effects"])
        self.assertEqual(inspect_saved(wrapped, 1)["effect_count"], 1)
        output = self.root / "refuse.pptx"
        with self.assertRaisesRegex(ToolError, "compatibility-dependent"):
            edit_timing(wrapped, output, 1, self._fade)
        self.assertFalse(output.exists())
