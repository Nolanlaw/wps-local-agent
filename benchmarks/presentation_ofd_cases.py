# SPDX-License-Identifier: Apache-2.0
"""WPP and OFD scenarios graded using saved native objects and resources."""

from io import BytesIO
from zipfile import ZipFile

from openpyxl import load_workbook
from PIL import Image
from pptx import Presentation
from pptx.util import Pt

from core._package import read_xml
from core.opc_parts import rel_part
from presentation._package import saved_slide
from presentation.document_features import list_notes, list_smartart
from presentation.oxml_animations import NS, PRESETS, inspect_animations, q
from presentation.oxml_charts_masters import inspect_combo_chart
from verify.office_drc import verify_office

from .checks import require, verify_manifest
from .fixtures import (
    OFD_DOC, OFD_IMAGE, OFD_PAGE, OFD_PAGE_RES, OPAQUE, SMARTART_DATA, SMARTART_NODE, add_opaque_parts,
    apply, csv_seed, deck_seed, ofd_fixture, ofd_tag, official_spec, operation as op, smartart_seed,
)


EVENTS = [
    {"id": "entry", "shape_name": "Trend", "preset": "fade", "trigger": "Start",
     "duration_ms": 300, "repeat_count": 3},
    {"id": "compare", "shape_name": "Evidence", "preset": "wipe", "start": "withPrevious",
     "duration_ms": 220, "delay_ms": 40},
    {"id": "reveal", "shape_name": "Detail", "preset": "zoom", "start": "afterPrevious",
     "depends_on": ["entry", "compare"], "delay_ms": 100},
]
CHART = {
    "categories": ["10月", "11月", "12月"],
    "column": {"name": "成本", "values": [28, 34, 39]},
    "line": {"name": "完成率", "values": [.34, .56, .82]},
    "name": "Quarterly performance", "title": "成本与完成率",
    "primary_axis_title": "万元", "secondary_axis_title": "完成率",
    "x_pt": 330, "y_pt": 120, "width_pt": 330, "height_pt": 245,
}


def event_tree(root, audit):
    base = add_opaque_parts(deck_seed(root / "seed.pptx"), root / "base.pptx", slide_extension=True)
    path = root / "animation.pptx"
    receipt = apply(root, "wpp-timeline",
                    op("wpp.animate", source=base.name, output=path.name, slide=1, steps=EVENTS,
                       morph={"option": "byChar", "duration_ms": 1350, "advance_after_ms": 2800}))
    schedule = receipt["operations"][0]["result"]["schedule"]
    require([row["start_ms"] for row in schedule] == [0, 40, 1000], "Parallel or dependent timings differ")
    report = inspect_animations(path, 1)
    effects = {item["shape_names"][0]: item for item in report["effects"]}
    require({name: row["node_type"] for name, row in effects.items()}
            == {"Trend": "clickEffect", "Evidence": "withEffect", "Detail": "afterEffect"},
            "The saved timing event tree differs")
    require(effects["Trend"]["repeat_count"] == 3 and effects["Trend"]["trigger_shape_names"] == ["Start"],
            "Repeat or trigger relationship differs")
    require(report["morph"] == {"option": "byChar"}, "Native Morph marker was not retained")
    with ZipFile(path) as archive:
        part, slide = saved_slide(archive, 1)
        require(slide.find(".//p:cTn[@repeatCount='3000']", NS) is not None, "Native repeatCount is missing")
    audit.compare(base, path, OPAQUE, allow_changed={part})
    return {"effects": len(effects), "repeat_count": 3, "morph": "byChar", "latest_start_ms": 1000}


def animation_presets(root, _audit):
    base = deck_seed(root / "base.pptx")
    steps = [
        {"id": name, "shape_name": "Trend" if index < 11 else "Evidence", "preset": name,
         "start": {0: "onClick", 1: "withPrevious", 11: "onClick"}.get(index, "afterPrevious"),
         "duration_ms": 180, "trigger": {0: "Start", 11: "Detail"}.get(index)}
        for index, name in enumerate(PRESETS)
    ]
    path = root / "reveal.pptx"
    apply(root, "wpp-presets", op("wpp.animate", source=base.name, output=path.name, slide=1, steps=steps))
    view = inspect_animations(path, 1)
    require(len(view["effects"]) == len(PRESETS) >= 16, "A preset is absent from the saved tree")
    require({tuple(row["trigger_shape_names"]) for row in view["effects"]} >= {("Start",), ("Detail",)},
            "Both button triggers must survive")
    with ZipFile(path) as archive:
        _, slide = saved_slide(archive, 1)
        timing = [int(node.get("id")) for node in slide.iter(q("cTn"))]
        preset_counts = sorted((int(node.get("presetID")), node.get("presetClass"), int(node.get("presetSubtype")))
                               for node in slide.iter(q("cTn")) if node.get("presetID") is not None)
        require(preset_counts == sorted(PRESETS.values()), "Preset classes or identifiers differ in XML")
        require(len(timing) == len(set(timing)) and all(identifier > 0 for identifier in timing),
                "Timing identifiers are not unique positive integers")
        require(len(slide.findall(".//p:animMotion", NS)) == 3 and slide.find(".//p:animRot", NS) is not None,
                "Motion and rotation presets require editable native behavior elements")
    return {"presets": len(preset_counts), "trigger_groups": 2}


def combo_chart(root, audit):
    base = add_opaque_parts(deck_seed(root / "seed.pptx"), root / "base.pptx", slide_extension=True)
    path = root / "board.pptx"
    apply(root, "wpp-combo", op("wpp.combo_chart", source=base.name, output=path.name, slide=1, spec=CHART))
    chart = inspect_combo_chart(path, 1, CHART["name"])
    require(chart["dual_axis"] and chart["synchronized"] and chart["categories"] == CHART["categories"],
            "The two editable chart axes or synchronized cache differ")
    with ZipFile(path) as archive:
        owner, _ = saved_slide(archive, 1)
        book = load_workbook(BytesIO(archive.read(chart["workbook_part"])), read_only=True, data_only=True)
        try:
            values = list(book.active.values)
        finally:
            book.close()
    require(values[0][1:] == ("成本", "完成率") and values[1:] == [
        ("10月", 28, .34), ("11月", 34, .56), ("12月", 39, .82),
    ], "Embedded workbook cells do not match the requested series")
    audit.compare(base, path, OPAQUE, allow_changed={owner, rel_part(owner), "[Content_Types].xml"},
                  allow_added={chart["chart_part"], rel_part(chart["chart_part"]), chart["workbook_part"]})
    return {"axis_groups": len(chart["axis_pairs"]), "chart_series": len(chart["series"]), "data_rows": 3}


def smartart(root, audit):
    base = deck_seed(root / "seed.pptx")
    tagged = add_opaque_parts(smartart_seed(base, root / "diagram.pptx"), root / "tagged.pptx")
    path = root / "approved.pptx"
    apply(root, "wpp-smartart", op("wpp.edit_smartart", source=tagged.name, output=path.name, slide=1,
                                  shape_name="Review flow", texts={SMARTART_NODE: "完成复核 / Verified"}))
    nodes = list_smartart(path, slide=1, shape_name="Review flow")["nodes"]
    require([(item["node_id"], item["text"]) for item in nodes] == [(SMARTART_NODE, "完成复核 / Verified")],
            "The SmartArt text or logical node identity differs")
    changed = audit.compare(tagged, path, OPAQUE, allow_changed={SMARTART_DATA})
    require(changed.changed == {SMARTART_DATA}, "Only SmartArt data should have changed")
    return {"nodes_edited": 1, "unchanged_diagram_design_parts": 3}


def cross_deck(root, _audit):
    source = deck_seed(root / "donor.pptx", linked=True)
    target = deck_seed(root / "target.pptx")
    path = root / "briefing.pptx"
    apply(root, "wpp-cross-deck",
          op("wpp.set_notes_batch", source=source.name, output="noted.pptx",
             notes=[{"slide": 1, "text": "Review threshold\n复核阈值"}]),
          op("wpp.copy_slide", source=target.name, copy_source="noted.pptx", output=path.name, copy_slide=1))
    deck = Presentation(path)
    require(len(deck.slides) == 3 and len(deck.slide_masters) == 2,
            "The copied slide, linked slide, or its source master is absent")
    linked = deck.slides[1].shapes[0].click_action.target_slide
    require(linked is not None and linked.slide_id == deck.slides[2].slide_id
            and linked.shapes.title.text == "采样明细 / Sampling detail", "The internal link targets the wrong slide")
    require(list_notes(path, slide=2)["slides"][0]["notes"] == "Review threshold\n复核阈值",
            "Speaker notes did not survive the cross-deck import")
    require(verify_office(path)["opc"]["valid"], "A copied relationship is broken")
    return {"slides": len(deck.slides), "masters": len(deck.slide_masters), "checked_internal_links": 1}


def layout(root, _audit):
    normal = deck_seed(root / "clean.pptx")
    deck = Presentation(normal)
    slide = deck.slides[0]
    spill = slide.shapes.add_textbox(Pt(410), Pt(42), Pt(64), Pt(17))
    spill.name = "Unreadable caption"
    spill.text_frame.text = "用于识别严重文字溢出的水位预警说明"
    spill.text_frame.paragraphs[0].font.size = Pt(22)
    slide.shapes[1].left = slide.shapes[0].left + Pt(10)
    candidate = root / "needs-review.pptx"
    deck.save(candidate)
    clean, flagged = verify_office(normal), verify_office(candidate)
    require(clean["ok"] and clean["slides"] == [{"slide": 1, "checked_shapes": 4}],
            f"Valid layout was flagged: {clean['issues']}")
    found = {item["code"]: item for item in flagged["issues"]}
    require(not flagged["ok"] and found["TEXT_OVERFLOW"]["shape"] == "Unreadable caption"
            and {found["FOREGROUND_OVERLAP"][role]["shape"] for role in ("lower", "upper")} == {"Trend", "Evidence"},
            f"Layout diagnostics missed the specified objects: {found}")
    return {"text_method": flagged["text_method"], "overflow": 1, "overlap": 1}


def ofd_structure(root, _audit):
    path = root / "letter.ofd"
    apply(root, "ofd-page-structure", op("ofd.create", output=path.name, spec={
        "title": "移交记录 / Transfer record", "pages": [
            {"width_mm": 210, "height_mm": 297, "objects": [{"text": "封面", "x_mm": 20, "y_mm": 20}]},
            {"width_mm": 297, "height_mm": 210, "objects": [{"text": "Appendix", "x_mm": 22, "y_mm": 25}]},
        ],
    }))
    report = verify_office(path)
    require(report["ok"] and report["version"] == "1.0" and report["page_count"] == 2, report["issues"])
    require(len(report["documents"]) == 1, "The package must contain one document")
    with ZipFile(path) as saved:
        declaration = read_xml(saved, "OFD.xml")
        boxes = [read_xml(saved, part["part"]).find(".//" + ofd_tag("PhysicalBox")).text
                 for part in report["documents"][0]["pages"]]
        require(declaration.get("DocType") == "OFD" and boxes == ["0 0 210 297", "0 0 297 210"],
                "GB/T 33190 document or page geometry differs")
    return {"ofd_version": report["version"], "pages": 2, "physical_boxes_mm": boxes}


def ofd_text(root, _audit):
    text = "巡查编号 0007  待归档\n水位 12.55 m · Archive A\nFuzhou / 福州"
    path = root / "ledger.ofd"
    apply(root, "ofd-text", op("ofd.create", output=path.name, spec={"text": text}))
    report = verify_office(path)
    require(report["ok"] and report["text"] == text, "OFD text changed in saved logical order")
    return {"characters": len(text), "lines": len(text.splitlines())}


def ofd_resources(root, _audit):
    path = ofd_fixture(root)
    report = verify_office(path)
    require(report["ok"] and report["documents"][0]["pages"][0]["resource_parts"] == [OFD_PAGE_RES],
            f"Page resource reference broken: {report['issues']}")
    with ZipFile(path) as archive:
        with Image.open(BytesIO(archive.read(OFD_IMAGE))) as image:
            require(image.format == "PNG" and image.size == (8, 8) and image.getpixel((3, 3)) == (56, 101, 131),
                    "Image resource is absent or differs from the expected PNG")
    return {"page_resources": 1, "png_dimensions": [8, 8]}


def ofd_signature(root, _audit):
    path = ofd_fixture(root, with_signature=True)
    report = verify_office(path)
    signatures = report["signatures"]
    entry = signatures["declarations"][0]["entries"][0]
    require(report["ok"] and signatures["presence"] == "declared"
            and signatures["cryptographic_verification"] == "not_performed", "Signature declaration status differs")
    require(entry["check_method"] == "SM3" and not entry["document_and_pages_not_declared"]
            and {item["part"] for item in entry["coverage"] if item["exists"] and item["check_value_present"]}
            == {OFD_DOC, OFD_PAGE} and entry["signed_value_part"].endswith("/SignedValue.dat"),
            f"Declared coverage differs: {entry}")
    return {"declared_parts": 2, "cryptographic_verification": signatures["cryptographic_verification"]}


def ofd_coverage_gap(root, _audit):
    path = ofd_fixture(root, with_signature=True, partial=True)
    partial, unsigned = verify_office(path), verify_office(root / "generated.ofd")
    signatures = partial["signatures"]
    entry = signatures["declarations"][0]["entries"][0]
    require(partial["ok"] and signatures["presence"] == "declared"
            and entry["document_and_pages_not_declared"] == [OFD_PAGE]
            and unsigned["ok"] and unsigned["signatures"]["presence"] == "absent",
            "Unsigned and partially declared coverage were conflated")
    return {"declared_but_uncovered_parts": 1, "unsigned_presence": "absent"}


def ofd_handoff(root, _audit):
    source = csv_seed(root / "records.csv", [("档案号", "Status"), ("0007", "verified")])
    receipt = apply(root, "ofd-handoff",
                    op("et.create", output="ledger.xlsx", sheets=[{"name": "Archive", "data": {"path": source.name}}]),
                    op("writer.create_official", output="notice.docx", spec=official_spec()),
                    op("ofd.create", output="dispatch.ofd", spec={"text": "移交清单 0007\nArchive verified"}),
                    op("ofd.inspect", path="dispatch.ofd"), handoff_manifest="handoff.manifest.v1.json")
    payload = verify_manifest(root, "handoff.manifest.v1.json")
    require(receipt["state"] == "published" and payload["operation_key"] == "ofd-handoff"
            and set(payload["inputs"]) == {"records.csv"}
            and {item["path"] for item in payload["artifacts"]} == {"ledger.xlsx", "notice.docx", "dispatch.ofd"},
            "The manifest did not bind the expected published input and artifacts")
    require(verify_office(root / "dispatch.ofd")["text"] == "移交清单 0007\nArchive verified",
            "OFD handoff failed saved text read-back")
    return {"hashed_outputs": 3, "hashed_inputs": 1, "plan_operations": len(payload["operations"])}
