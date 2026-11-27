# SPDX-License-Identifier: Apache-2.0
"""Editable combination charts, slide layout inventory, and internal navigation."""

from copy import deepcopy
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from lxml import etree
from openpyxl import load_workbook
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Pt
from pydantic import BaseModel, ConfigDict, Field, FiniteFloat, model_validator

from core._package import read_xml
from core.package_edit import add_relationship, internal_target, relation_part, relationships, rewrite_opc, xml_bytes
from wps_saved_presentation import NS, R, q
from ._package import A, SlideRelationships, deck_slides, saved_slide, shape_element, shape_tree


C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CNS = {"c": C}


def _c(name):
    return f"{{{C}}}{name}"


class ChartSeries(BaseModel):
    model_config = ConfigDict(extra="forbid")

    name: str = Field(min_length=1)
    values: list[FiniteFloat] = Field(min_length=1)


class ComboChart(BaseModel):
    model_config = ConfigDict(extra="forbid", allow_inf_nan=False)

    categories: list[str] = Field(min_length=1)
    column: ChartSeries
    line: ChartSeries
    name: str = Field("Combination Chart", min_length=1)
    title: str | None = None
    primary_axis_title: str | None = None
    secondary_axis_title: str | None = None
    x_pt: float = Field(ge=0)
    y_pt: float = Field(ge=0)
    width_pt: float = Field(gt=0)
    height_pt: float = Field(gt=0)

    @model_validator(mode="after")
    def check_lengths(self):
        if len(self.categories) != len(self.column.values) or len(self.categories) != len(self.line.values):
            raise ValueError("Categories, columns, and lines must have the same length")
        return self


class SlideLink(BaseModel):
    model_config = ConfigDict(extra="forbid")

    slide: int = Field(ge=1)
    shape_name: str = Field(min_length=1)
    target_slide: int = Field(ge=1)


def _axis_value(axis, name, value):
    item = axis.find(_c(name))
    if item is None:
        raise ValueError(f"Expected chart axis {name}")
    item.set("val", str(value))


def _axis_title(axis, title):
    if not title:
        axis_title = axis.find(_c("title"))
        if axis_title is not None:
            axis.remove(axis_title)
        return
    axis_title = axis.find(_c("title"))
    if axis_title is None:
        raise ValueError("Expected a formatted chart axis title template")
    texts = axis_title.findall(f".//{{{A}}}t")
    texts[0].text = title
    for text in texts[1:]:
        text.text = ""


def _combo_xml(root, spec):
    plot = root.find("c:chart/c:plotArea", CNS)
    bars = plot.find(_c("barChart"))
    columns = bars.findall(_c("ser"))
    line_series = columns[1]
    bars.remove(line_series)
    for child in list(line_series):
        if child.tag not in {_c(k) for k in ("idx", "order", "tx", "spPr", "cat", "val")}:
            line_series.remove(child)
    line = etree.Element(_c("lineChart"))
    etree.SubElement(line, _c("grouping"), val="standard")
    line.append(line_series)
    etree.SubElement(line, _c("marker"), val="1")
    etree.SubElement(line, _c("smooth"), val="0")
    bars.addnext(line)

    cat, val = plot.find(_c("catAx")), plot.find(_c("valAx"))
    cat2, val2 = deepcopy(cat), deepcopy(val)
    for primary_id, item in zip((100, 200), bars.findall(_c("axId"))):
        item.set("val", str(primary_id))
    for item in (300, 400):
        etree.SubElement(line, _c("axId"), val=str(item))
    for axis, own, cross in ((cat, 100, 200), (val, 200, 100), (cat2, 300, 400), (val2, 400, 300)):
        _axis_value(axis, "axId", own)
        _axis_value(axis, "crossAx", cross)
    _axis_value(cat, "axPos", "b")
    _axis_value(val, "axPos", "l")
    _axis_value(cat2, "axPos", "b")
    _axis_value(cat2, "delete", 1)
    _axis_value(val2, "axPos", "r")
    _axis_value(val2, "crosses", "max")
    for item in val2.findall(_c("majorGridlines")):
        val2.remove(item)
    _axis_title(val, spec.primary_axis_title)
    _axis_title(val2, spec.secondary_axis_title)
    val.addnext(cat2)
    cat2.addnext(val2)
    return xml_bytes(root)


def _chart_donor(spec):
    data = CategoryChartData()
    data.categories = spec.categories
    data.add_series(spec.column.name, spec.column.values)
    data.add_series(spec.line.name, spec.line.values)
    donor = Presentation()
    slide = donor.slides.add_slide(donor.slide_layouts[6])
    shape = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Pt(spec.x_pt), Pt(spec.y_pt),
                                  Pt(spec.width_pt), Pt(spec.height_pt), data)
    shape.name = spec.name
    chart = shape.chart
    if spec.title:
        chart.chart_title.text_frame.text = spec.title
    if spec.primary_axis_title or spec.secondary_axis_title:
        chart.value_axis.axis_title.text_frame.text = spec.primary_axis_title or spec.secondary_axis_title
    memory = BytesIO()
    donor.save(memory)
    return memory


def add_combo_chart(source, output, slide, spec):
    if Path(source).suffix.lower() != Path(output).suffix.lower():
        raise ValueError("The chart copy must keep the source file extension")
    with ZipFile(source) as deck, ZipFile(_chart_donor(spec)) as donor:
        dest_part, root = saved_slide(deck, slide)
        _, presentation, _ = deck_slides(deck)
        size = presentation.find(q("sldSz"))
        if size is None or Pt(spec.x_pt + spec.width_pt) > int(size.get("cx")) or Pt(spec.y_pt + spec.height_pt) > int(size.get("cy")):
            raise ValueError("The chart must fit inside the slide")
        tree = shape_tree(root)
        if any(item.get("name") == spec.name for item in tree.iter(q("cNvPr"))):
            raise ValueError(f"Slide already has a shape named {spec.name!r}")
        donor_part, donor_slide = saved_slide(donor, 1)
        graphic = deepcopy(shape_element(donor_slide, spec.name))
        props = graphic.find("p:nvGraphicFramePr/p:cNvPr", NS)
        props.set("id", str(max(int(item.get("id")) for item in tree.iter(q("cNvPr"))) + 1))
        rel_id = graphic.find(f".//{_c('chart')}").get(f"{{{R}}}id")
        importer = SlideRelationships(donor, deck, donor_part, dest_part)
        chart_part = internal_target(donor_part, importer.source_rels[rel_id])
        importer.attributes(graphic)
        name = importer.part_map[chart_part]
        importer.added[name] = _combo_xml(read_xml(donor, chart_part), spec)
        ext = tree.find(q("extLst"))
        if ext is None:
            tree.append(graphic)
        else:
            ext.addprevious(graphic)
        changed, added = importer.updates()
        changed[dest_part] = xml_bytes(root)
    from core.package_edit import new_output

    with new_output(output) as candidate:
        delta = rewrite_opc(source, candidate, changed=changed, added=added)
        report = inspect_combo_chart(candidate, slide, spec.name)
        expected = [(spec.column.name, list(spec.column.values)), (spec.line.name, list(spec.line.values))]
        observed = [(item["name"], item["values"]) for item in report["series"]]
        if not report["synchronized"] or report["categories"] != spec.categories or observed != expected:
            raise ValueError("Editable combination chart and workbook failed synchronized readback")
    return report | {"changed_parts": sorted(delta.changed), "added_parts": sorted(delta.added)}


def _points(series, type_, field):
    cache = series.find(f".//c:{field}/c:{type_}Ref/c:{type_}Cache", CNS)
    if cache is None:
        raise ValueError(f"Missing chart series {field} cache")
    points = sorted(cache.findall(_c("pt")), key=lambda item: int(item.get("idx")))
    return [item.findtext(_c("v")) for item in points]


def inspect_combo_chart(path, slide, shape_name):
    with ZipFile(path) as archive:
        owner, root = saved_slide(archive, slide)
        shape = shape_element(root, shape_name)
        reference = shape.find(f".//{_c('chart')}")
        if reference is None:
            raise ValueError("The shape does not contain a classic editable chart")
        rels = {item.get("Id"): item for item in relationships(archive, owner)}
        chart_part = internal_target(owner, rels[reference.get(f"{{{R}}}id")])
        chart = read_xml(archive, chart_part)
        plot = chart.find("c:chart/c:plotArea", CNS)
        series, categories, pairs = [], [], []
        for kind in ("barChart", "lineChart"):
            child = plot.find(_c(kind))
            if child is None:
                raise ValueError("Expected column and line plots")
            pairs.append([node.get("val") for node in child.findall(_c("axId"))])
            for assignment in child.findall(_c("ser")):
                series.append({"name": _points(assignment, "str", "tx")[0], "kind": kind,
                               "values": [float(value) for value in _points(assignment, "num", "val")]})
                categories.append(_points(assignment, "str", "cat"))
        defined = {axis.find(_c("axId")).get("val"): axis.find(_c("crossAx")).get("val")
                   for axis in (*plot.findall(_c("catAx")), *plot.findall(_c("valAx")))}
        dual_axis = (len(defined) == 4 and all(len(pair) == 2 and defined.get(pair[0]) == pair[1] and
                    defined.get(pair[1]) == pair[0] for pair in pairs) and not set(pairs[0]) & set(pairs[1]))
        workbook_rel = chart.find(_c("externalData"))
        if workbook_rel is None:
            raise ValueError("The chart has no embedded workbook reference")
        rels = {item.get("Id"): item for item in relationships(archive, chart_part)}
        workbook_part = internal_target(chart_part, rels[workbook_rel.get(f"{{{R}}}id")])
        workbook = load_workbook(BytesIO(archive.read(workbook_part)), read_only=True, data_only=True)
        try:
            rows = iter(workbook.active.values)
            header = next(rows, ())
            values = list(rows)
        finally:
            workbook.close()
    synchronized = (
        dual_axis and len(categories) == len(series) == 2 and categories[0] == categories[1]
        and header[1:] == tuple(item["name"] for item in series)
        and values == list(zip(categories[0], *(item["values"] for item in series)))
    )
    return {"slide": slide, "shape_name": shape_name, "chart_part": chart_part, "workbook_part": workbook_part,
            "dual_axis": dual_axis, "axis_pairs": pairs, "synchronized": synchronized,
            "categories": categories[0], "series": series}


def _part_placeholders(root):
    result = []
    for shape in shape_tree(root):
        placeholder = shape.find("./*/p:nvPr/p:ph", NS)
        if placeholder is None:
            continue
        props = shape.find("./*/p:cNvPr", NS)
        transform = shape.find(f"./p:spPr/{{{A}}}xfrm", NS)
        position = None
        if transform is not None:
            off, ext = transform.find(f"{{{A}}}off"), transform.find(f"{{{A}}}ext")
            if off is not None and ext is not None:
                position = [round(int(item.get(key)) / 12700, 2)
                            for item, key in ((off, "x"), (off, "y"), (ext, "cx"), (ext, "cy"))]
        result.append({"name": props.get("name"), "shape_id": props.get("id"),
                       "index": int(placeholder.get("idx", "0")), "kind": placeholder.get("type", "obj"),
                       "bounds_pt": position})
    return result


def inspect_masters(path, *, slide=None):
    with ZipFile(path) as archive:
        owner, root, slides = deck_slides(archive)
        issues, masters = [], []
        master_ids = {item.get("Id"): item for item in relationships(archive, owner)}
        layouts_by_name = {}
        for entry in root.findall("p:sldMasterIdLst/p:sldMasterId", NS):
            relation = master_ids[entry.get(f"{{{R}}}id")]
            part = internal_target(owner, relation)
            master = read_xml(archive, part)
            if master.tag != q("sldMaster"):
                raise ValueError(f"Expected a slide master at {part}")
            master_ph = _part_placeholders(master)
            rels = {rel.get("Id"): rel for rel in relationships(archive, part)}
            layouts = []
            for item in master.findall("p:sldLayoutIdLst/p:sldLayoutId", NS):
                layout_part = internal_target(part, rels[item.get(f"{{{R}}}id")])
                layout = read_xml(archive, layout_part)
                if layout.tag != q("sldLayout"):
                    raise ValueError(f"Expected a slide layout at {layout_part}")
                placeholders = _part_placeholders(layout)
                if len({item["index"] for item in placeholders}) != len(placeholders):
                    issues.append({"code": "DUPLICATE_PLACEHOLDER_INDEX", "part": layout_part})
                for ph in placeholders:
                    if ph["bounds_pt"] is None:
                        inherited = next((item for item in master_ph if item["kind"] == ph["kind"]), None)
                        if inherited:
                            ph["bounds_pt"] = inherited["bounds_pt"]
                record = {"part": layout_part, "name": layout.find(q("cSld")).get("name"),
                          "kind": layout.get("type"), "placeholders": placeholders}
                layouts.append(record)
                layouts_by_name[layout_part] = record
            if not layouts:
                issues.append({"code": "MASTER_WITHOUT_LAYOUTS", "part": part})
            masters.append({"part": part, "placeholders": master_ph, "layouts": layouts})
        selected = None
        if slide is not None:
            part, slide_root = saved_slide(archive, slide)
            links = [rel for rel in relationships(archive, part) if rel.get("Type", "").endswith("/slideLayout")]
            layout = layouts_by_name.get(internal_target(part, links[0])) if len(links) == 1 else None
            if layout is None:
                issues.append({"code": "SLIDE_LAYOUT_NOT_REGISTERED", "slide": slide, "part": part})
            placeholders = _part_placeholders(slide_root)
            for ph in placeholders:
                if ph["bounds_pt"] is None and layout:
                    inherited = next((item for item in layout["placeholders"] if item["index"] == ph["index"]), None)
                    if inherited:
                        ph["bounds_pt"] = inherited["bounds_pt"]
            selected = {"slide": slide, "part": part, "layout": layout["part"] if layout else None,
                        "placeholders": placeholders}
        if not masters:
            issues.append({"code": "NO_SLIDE_MASTERS"})
    return {"ok": not issues, "issues": issues, "slide_count": len(slides), "masters": masters, "selected": selected}


def set_navigation(source, output, links):
    if not links or Path(source).suffix.lower() != Path(output).suffix.lower():
        raise ValueError("Supply links and keep the presentation extension")
    with ZipFile(source) as archive:
        _, _, slides = deck_slides(archive)
        edits, observed, seen = {}, [], set()
        for spec in links:
            if not 1 <= spec.slide <= len(slides) or not 1 <= spec.target_slide <= len(slides):
                raise ValueError("Navigation target or source slide is outside the presentation")
            key = (spec.slide, spec.shape_name)
            if key in seen:
                raise ValueError(f"Multiple links assigned to {key}")
            seen.add(key)
            owner = slides[spec.slide - 1]
            if owner not in edits:
                edits[owner] = read_xml(archive, owner), relationships(archive, owner)
            root, rels = edits[owner]
            shape = shape_element(root, spec.shape_name)
            props = shape.find("./*/p:cNvPr", NS)
            tag = f"{{{A}}}hlinkClick"
            link = props.find(tag)
            if link is None:
                link = etree.Element(tag)
                props.insert(0, link)
            target = slides[spec.target_slide - 1]
            link.set(f"{{{R}}}id", add_relationship(rels, R + "/slide", owner, target))
            link.set("action", "ppaction://hlinksldjump")
            observed.append(spec.model_dump())
        changed, added = {}, {}
        for owner, (root, rels) in edits.items():
            rel_part = relation_part(owner)
            changed[owner] = xml_bytes(root)
            (changed if rel_part in archive.namelist() else added)[rel_part] = xml_bytes(rels)
    rewrite_opc(source, output, changed=changed, added=added)
    return {"links": observed}
