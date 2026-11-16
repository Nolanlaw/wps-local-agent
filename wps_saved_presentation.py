"""Edit native chart and animation parts on saved presentation copies."""

from __future__ import annotations

from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import BadZipFile, ZipFile

from lxml import etree as X
from mcp.server.mcpserver.exceptions import ToolError

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"p": P, "r": R}


def q(name: str) -> str:
    return "{" + P + "}" + name


def element(name: str, **attrs) -> X._Element:
    return X.Element(q(name), {key: str(value) for key, value in attrs.items()})


def sub(parent, name: str, **attrs) -> X._Element:
    child = element(name, **attrs)
    parent.append(child)
    return child


def path_for(value: str, exists: bool) -> Path:
    path = Path(value)
    if not path.is_absolute() or path.suffix.lower() != ".pptx":
        raise ToolError("Use an absolute local .pptx path")
    path = path.resolve()
    if exists:
        if not path.is_file():
            raise ToolError("Save the presentation first: " + str(path))
    elif path.exists() or not path.parent.is_dir():
        raise ToolError("Use a new .pptx destination in an existing directory")
    return path


def saved_slide(archive: ZipFile, index: int) -> tuple[str, X._Element]:
    import posixpath

    presentation = X.fromstring(archive.read("ppt/presentation.xml"))
    slides = presentation.findall("./p:sldIdLst/p:sldId", NS)
    if not 1 <= index <= len(slides):
        raise ToolError(f"Slide index must be in 1..{len(slides)}")
    rel_id = slides[index - 1].get("{" + R + "}id")
    relationships = X.fromstring(archive.read("ppt/_rels/presentation.xml.rels"))
    relation = next((item for item in relationships if item.get("Id") == rel_id), None)
    if relation is None or relation.get("TargetMode") == "External":
        raise ToolError("Slide relationship is not an internal slide part")
    target = relation.get("Target", "")
    part = posixpath.normpath(target.lstrip("/") if target.startswith("/") else posixpath.join("ppt", target))
    if not part.startswith("ppt/slides/") or not part.endswith(".xml"):
        raise ToolError("Slide relationship has an invalid target")
    return part, X.fromstring(archive.read(part))


def named_shape(root, name: str) -> str:
    shapes = [shape.get("id") for shape in root.findall("./p:cSld/p:spTree/*/*/p:cNvPr", NS)
              if shape.get("name") == name]
    if len(shapes) != 1:
        raise ToolError(f"Expected one top-level shape named {name!r}, found {len(shapes)}")
    return shapes[0]


def shape_targets(node) -> list[str]:
    return sorted({item.get("spid") for item in node.findall(".//p:spTgt", NS) if item.get("spid")})


def trigger_ids(node) -> list[str]:
    for ancestor in node.iterancestors(q("cTn")):
        if ancestor.get("nodeType") == "interactiveSeq":
            return sorted({item.get("spid") for item in
                           ancestor.xpath("p:stCondLst/p:cond[@evt='onClick']/p:tgtEl/p:spTgt", namespaces=NS)})
    return []


def effects(root) -> list[dict]:
    shapes = {node.get("id"): node.get("name") for node in root.findall(".//p:cNvPr", NS)}
    found = []
    timing = root.find("p:timing", NS)
    if timing is None:
        # Read one compatibility branch. Editing branch-dependent timing is
        # handled explicitly below so an AlternateContent branch survives.
        branches = root.xpath("./*[local-name()='AlternateContent']/*[local-name()='Choice']/p:timing", namespaces=NS)
        timing = branches[0] if branches else None
    scope = timing if timing is not None else root
    for node in scope.xpath(".//p:cTn[@presetID]", namespaces=NS):
        targets = shape_targets(node)
        durations = sorted({int(child.get("dur")) for child in node.findall(".//p:cTn", NS)
                            if child.get("dur", "").isdigit()})
        triggers = trigger_ids(node)
        delays = [int(c.get("delay")) for c in node.findall("./p:stCondLst/p:cond", NS)
                  if c.get("delay", "").isdigit()]
        references = [ref.get("val") for ref in node.findall("./p:stCondLst/p:cond/p:tn", NS)]
        found.append({"preset_id": int(node.get("presetID")), "preset_class": node.get("presetClass"),
                      "timing_node_id": node.get("id"), "referenced_timing_node_ids": references,
                      "node_type": node.get("nodeType"), "shape_ids": targets,
                      "shape_names": [shapes.get(item) for item in targets],
                      "filters": [item.get("filter") for item in node.findall(".//p:animEffect", NS)],
                      "durations_ms": durations, "delay_ms": delays[0] if delays else 0,
                      "trigger_shape_ids": triggers, "trigger_shape_names": [shapes.get(i) for i in triggers]})
    return found


def inspect_saved(path: Path, slide: int) -> dict:
    try:
        with ZipFile(path) as archive:
            _, root = saved_slide(archive, slide)
        information = effects(root)
    except (OSError, BadZipFile, KeyError, X.XMLSyntaxError) as error:
        raise ToolError(f"Cannot read saved slide {slide}: {error}") from error
    return {"file_path": str(path), "slide_index": slide, "source": "saved PPTX OOXML",
            "effect_count": len(information), "effects": information, "includes_unsaved_changes": False}


def add_conditions(parent, name: str, *, click_shape: str | None = None, delay: int = 0):
    condition = sub(sub(parent, name), "cond", delay=delay)
    if click_shape is not None:
        condition.set("evt", "onClick")
        sub(sub(condition, "tgtEl"), "spTgt", spid=click_shape)


def timing_children(root):
    timing = root.find("p:timing", NS)
    if timing is None:
        if root.xpath("./*[local-name()='AlternateContent']/*/p:timing", namespaces=NS):
            raise ToolError("This slide has compatibility-dependent timing; use a plain timing source")
        timing = element("timing")
        extensions = root.find("p:extLst", NS)
        if extensions is None:
            root.append(timing)
        else:
            extensions.addprevious(timing)
        main = sub(sub(sub(timing, "tnLst"), "par"), "cTn", id=1, dur="indefinite",
                   restart="never", nodeType="tmRoot")
        return sub(main, "childTnLst")
    main = timing.xpath("./p:tnLst/*/p:cTn[@nodeType='tmRoot']/p:childTnLst", namespaces=NS)
    if len(main) != 1:
        raise ToolError("The slide has an unrecognized timing root")
    return main[0]


def leading_id(root) -> int:
    values = [int(node.get("id")) for node in root.findall(".//p:cTn", NS) if node.get("id", "").isdigit()]
    return max(values, default=0) + 1


def interactive_sequences(timeline, trigger):
    return timeline.xpath(
        "./p:seq[p:cTn[@nodeType='interactiveSeq']/p:stCondLst/p:cond[@evt='onClick']/p:tgtEl/p:spTgt/@spid=$trigger]",
        namespaces=NS, trigger=trigger,
    )


def append_interactive(timeline, row, trigger: str, first_id: int):
    matches = interactive_sequences(timeline, trigger)
    if matches:
        if len(matches) != 1:
            raise ToolError("This button starts multiple existing timing sequences")
        parents = matches[0].xpath(
            "p:cTn/p:childTnLst/p:par/p:cTn/p:childTnLst/p:par/p:cTn/p:childTnLst[p:par/p:cTn/@presetID]",
            namespaces=NS,
        )
        if len(parents) != 1:
            raise ToolError("The existing trigger uses several dependent timing groups")
        # WPS consumes one click per interactive sequence; sibling effects share its click group.
        row.set("nodeType", "withEffect")
        sub(parents[0], "par").append(row)
        return
    seq = sub(timeline, "seq", concurrent=1, nextAc="seek")
    time = sub(seq, "cTn", id=first_id, restart="whenNotActive", fill="hold",
               evtFilter="cancelBubble", nodeType="interactiveSeq")
    add_conditions(time, "stCondLst", click_shape=trigger)
    sub(sub(time, "endSync", evt="end", delay=0), "rtn", val="all")
    nodes = sub(time, "childTnLst")
    for i in (1, 2):
        container = sub(sub(nodes, "par"), "cTn", id=first_id+i, fill="hold")
        add_conditions(container, "stCondLst")
        nodes = sub(container, "childTnLst")
    sub(nodes, "par").append(row)
    add_conditions(seq, "nextCondLst", click_shape=trigger)


def add_fade(root, shape: str, trigger: str, duration: int, delay: int):
    timeline = timing_children(root)
    start = leading_id(root)
    row = element("cTn", id=start+3, presetID=10, presetClass="entr", presetSubtype=0,
                  fill="hold", grpId=0, nodeType="clickEffect")
    add_conditions(row, "stCondLst", delay=delay)
    children = sub(row, "childTnLst")
    visibility = sub(children, "set")
    c = sub(visibility, "cBhvr")
    add_conditions(sub(c, "cTn", id=start+4, dur=duration, fill="hold"), "stCondLst")
    sub(sub(c, "tgtEl"), "spTgt", spid=shape)
    sub(sub(c, "attrNameLst"), "attrName").text = "style.visibility"
    sub(sub(visibility, "to"), "strVal", val="visible")
    c = sub(sub(children, "animEffect", transition="in", filter="fade"), "cBhvr")
    sub(c, "cTn", id=start+5, dur=duration)
    sub(sub(c, "tgtEl"), "spTgt", spid=shape)
    append_interactive(timeline, row, trigger, start)


def add_triggered_sequence(root, trigger_name, steps):
    """Compile dependencies to start times in one native click group."""
    trigger = named_shape(root, trigger_name)
    if interactive_sequences(timing_children(root), trigger):
        raise ToolError("Choose a button that does not already own an interactive sequence")

    # Keep an explicit DFS state so forward references are allowed and cycles fail
    # before any effect is added.
    by_id = {step.id: step for step in steps}
    if len(by_id) != len(steps):
        raise ToolError("Animation step IDs must be unique")
    starts, visiting = {}, set()

    def schedule(step):
        if step.id in starts:
            return starts[step.id]
        if step.id in visiting:
            raise ToolError(f"Animation dependency cycle at {step.id!r}")
        visiting.add(step.id)
        prereqs = []
        for ref in step.after:
            if ref not in by_id:
                raise ToolError(f"Unknown prerequisite {ref!r} for {step.id!r}")
            before = by_id[ref]
            prereqs.append(schedule(before) + before.duration_ms)
        start = max(prereqs, default=0) + step.delay_ms
        if start + step.duration_ms > 600_000:
            raise ToolError("The click sequence must finish within 600000 ms")
        starts[step.id] = start
        visiting.remove(step.id)
        return start

    planned = [(schedule(step), named_shape(root, step.shape_name), step) for step in steps]
    targets = [shape for _, shape, _ in planned]
    if trigger in targets or len(targets) != len(set(targets)):
        raise ToolError("Use distinct animated shapes, separate from the button")
    for start, shape, step in sorted(planned, key=lambda entry: entry[0]):
        add_fade(root, shape, trigger, step.duration_ms, start)
    return len(planned), [
        {"id": step.id, "shape_name": step.shape_name, "start_ms": start,
         "finish_ms": start + step.duration_ms}
        for start, _, step in planned
    ]


def clone_trigger_group(root, source_name, trigger_name, target_map):
    source, trigger = named_shape(root, source_name), named_shape(root, trigger_name)
    timeline = timing_children(root)
    matches = interactive_sequences(timeline, source)
    if len(matches) != 1 or interactive_sequences(timeline, trigger):
        raise ToolError("Choose one existing source sequence and an unused destination button")
    clone = deepcopy(matches[0])
    if clone.xpath(".//p:txEl | .//p:subSp | .//p:graphicEl", namespaces=NS):
        raise ToolError("The sequence needs paragraph, subgroup or SmartArt build metadata")
    mappings = {named_shape(root, a): named_shape(root, b) for a, b in target_map.items()}
    if source in mappings:
        raise ToolError("Set the new trigger with trigger_shape")
    mappings[source] = trigger
    used = set(shape_targets(clone))
    if used != set(mappings) or len(set(mappings.values())) != len(used):
        raise ToolError("Map every referenced shape exactly once to distinct destination shapes")
    if used.intersection(mappings.values()):
        raise ToolError("The new group must use a separate set of shapes")
    nodes = list(clone.iter(q("cTn")))
    ids = [node.get("id") for node in nodes]
    if None in ids or len(set(ids)) != len(ids):
        raise ToolError("The source timing sequence has invalid node IDs")
    id_map = {value: str(n) for n, value in enumerate(ids, leading_id(root))}
    for ref in clone.iter(q("tn")):
        if ref.get("val") not in id_map:
            raise ToolError("The source depends on a timing node outside this trigger group")
        ref.set("val", id_map[ref.get("val")])
    for node in nodes:
        node.set("id", id_map[node.get("id")])
    for shape in clone.iter(q("spTgt")):
        shape.set("spid", mappings[shape.get("spid")])
    added = sum(node.get("presetID") is not None for node in nodes)
    if not added:
        raise ToolError("The selected button has no copyable preset effects")
    timeline.append(clone)
    return added


def clone_triggered_rows(root, source: str, target: str, override_trigger: str | None) -> int:
    timeline = timing_children(root)
    rows = [row for row in timeline.xpath(".//p:cTn[@presetID]", namespaces=NS)
            if shape_targets(row) == [source]]
    eligible = [(row, trigger_ids(row)) for row in rows]
    eligible = [(row, triggers) for row, triggers in eligible if len(triggers) == 1]
    if not eligible:
        raise ToolError("The source shape has no supported single-trigger effects")
    for row, triggers in eligible:
        if row.findall(".//p:tn", NS) or row.get("nodeType") not in {"clickEffect", "withEffect"}:
            raise ToolError("Cannot copy dependent timing nodes or grouped follow-up effects")
        trigger = override_trigger or triggers[0]
        if trigger == target:
            raise ToolError("The trigger and animated shapes must differ")
        clone = deepcopy(row)
        clone.set("nodeType", "clickEffect")
        start = leading_id(root)
        for new_id, node in enumerate(clone.iter(q("cTn")), start + 3):
            node.set("id", str(new_id))
        for child in clone.findall(".//p:spTgt", NS):
            child.set("spid", target)
        append_interactive(timeline, clone, trigger, start)
    return len(eligible)


def edit_timing(source: Path, output: Path, slide: int, action) -> dict:
    try:
        with TemporaryDirectory(prefix=".pptx-timing-", dir=output.parent) as staging:
            candidate = Path(staging) / output.name
            with ZipFile(source) as incoming, ZipFile(candidate, "w") as outgoing:
                part, root = saved_slide(incoming, slide)
                before = effects(root)
                changed = action(root)
                after = effects(root)
                xml = X.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)
                for item in incoming.infolist():
                    outgoing.writestr(item, xml if item.filename == part else incoming.read(item))
            summary = inspect_saved(candidate, slide)
            if summary["effects"] != after or len(after) != len(before) + changed:
                raise ToolError("Saved animation timing did not match the requested change")
            candidate.rename(output)
    except (OSError, BadZipFile, KeyError, X.XMLSyntaxError) as error:
        raise ToolError(f"Cannot edit saved slide {slide}: {error}") from error
    return {**summary, "file_path": str(output), "effects_added": changed}


def add_editable_chart(source: Path, output: Path, slide_index: int, kind: str, categories: list[str],
                       series, rect: tuple[float, float, float, float], title: str | None) -> dict:
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Pt

    presentation = Presentation(source)
    if not 1 <= slide_index <= len(presentation.slides):
        raise ToolError(f"Slide index must be in 1..{len(presentation.slides)}")
    choices = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
               "line": XL_CHART_TYPE.LINE, "pie": XL_CHART_TYPE.PIE}
    if kind == "pie" and len(series) != 1:
        raise ToolError("A pie chart requires exactly one series")
    x, y, w, h = rect
    if Pt(x+w) > presentation.slide_width or Pt(y+h) > presentation.slide_height:
        raise ToolError("Chart must fit on the slide")
    data = CategoryChartData()
    data.categories = categories
    for item in series:
        data.add_series(item.name, item.values)
    slide = presentation.slides[slide_index-1]
    shape = slide.shapes.add_chart(choices[kind], Pt(x), Pt(y), Pt(w), Pt(h), data)
    if title:
        shape.chart.chart_title.text_frame.text = title
    shape_name = shape.name
    with TemporaryDirectory(prefix=".pptx-chart-", dir=output.parent) as staging:
        candidate = Path(staging) / output.name
        presentation.save(candidate)
        reopened = Presentation(candidate)
        chart = next((s.chart for s in reopened.slides[slide_index-1].shapes
                      if s.name == shape_name and s.has_chart), None)
        if chart is None or [c.label for c in chart.plots[0].categories] != categories:
            raise ToolError("The editable chart's category data did not survive reopening")
        actual = [(item.name, list(item.values)) for item in chart.series]
        if actual != [(item.name, item.values) for item in series] or chart.part.chart_workbook.xlsx_part is None:
            raise ToolError("The chart's series or embedded workbook did not survive reopening")
        candidate.rename(output)
    return {"file_path": str(output), "slide_index": slide_index, "shape_name": shape_name,
            "categories": categories, "series": [item.model_dump() for item in series], "editable": True}


def set_slide_navigation(source: Path, output: Path, source_index: int, shape_name: str, target_index: int) -> dict:
    from pptx import Presentation

    presentation = Presentation(source)
    count = len(presentation.slides)
    if not 1 <= source_index <= count or not 1 <= target_index <= count:
        raise ToolError(f"Source and destination slide indices must be in 1..{count}")

    def action_for(deck):
        matches = [shape for shape in deck.slides[source_index - 1].shapes if shape.name == shape_name]
        if len(matches) != 1:
            raise ToolError(f"Expected one top-level shape named {shape_name!r}, found {len(matches)}")
        return matches[0].click_action

    action_for(presentation).target_slide = presentation.slides[target_index - 1]
    with TemporaryDirectory(prefix=".pptx-navigation-", dir=output.parent) as staging:
        candidate = Path(staging) / output.name
        presentation.save(candidate)
        reopened = Presentation(candidate)
        target = action_for(reopened).target_slide
        if target is None or target.slide_id != reopened.slides[target_index - 1].slide_id:
            raise ToolError("The internal link could not be read back")
        candidate.rename(output)
    return {"file_path": str(output), "slide_index": source_index, "shape_name": shape_name,
            "target_slide_index": target_index}
