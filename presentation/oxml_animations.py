# SPDX-License-Identifier: MIT
"""Compile event-relative animation trees and edit persisted PresentationML."""

from copy import deepcopy
from pathlib import Path
from typing import Literal
from zipfile import ZipFile

from lxml import etree
from pydantic import BaseModel, ConfigDict, Field

from core._package import read_xml
from core.package_edit import rewrite_opc, xml_bytes
from wps_saved_presentation import (
    NS, add_conditions, append_interactive, effects, element, leading_id,
    named_shape, q, sub, timing_children,
)
from ._package import A, SlideRelationships, deck_slides, saved_slide, shape_element, shape_tree


MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
PRESETS = {
    "fade": (10, "entr", 0), "fly_in": (2, "entr", 4), "wipe": (22, "entr", 1),
    "zoom": (23, "entr", 16), "emphasis_pulse": (26, "emph", 0), "exit_fade": (10, "exit", 0),
}
START_TYPES = {"onClick": "clickEffect", "withPrevious": "withEffect", "afterPrevious": "afterEffect"}


class AnimationStep(BaseModel):
    model_config = ConfigDict(extra="forbid")

    id: str = Field(min_length=1, max_length=128)
    shape_name: str = Field(min_length=1)
    preset: Literal["fade", "fly_in", "wipe", "zoom", "emphasis_pulse", "exit_fade"] = "fade"
    start: Literal["onClick", "withPrevious", "afterPrevious"] = "onClick"
    trigger: str | None = None
    depends_on: list[str] = Field(default_factory=list)
    delay_ms: int = Field(0, ge=0, le=600_000)
    duration_ms: int = Field(500, ge=1, le=600_000)
    repeat_count: int = Field(1, ge=1, le=1000)


class Morph(BaseModel):
    model_config = ConfigDict(extra="forbid")

    option: Literal["byObject", "byWord", "byChar"] = "byObject"
    duration_ms: int = Field(1000, ge=1, le=60_000)
    advance_after_ms: int | None = Field(None, ge=0, le=3_600_000)


def _schedule(root, steps):
    if len(steps) > 500:
        raise ValueError("One animation edit supports up to 500 effects")
    order = {step.id: index for index, step in enumerate(steps)}
    if len(order) != len(steps):
        raise ValueError("Animation effect IDs must be unique")
    by_id = {step.id: step for step in steps}
    planned, visiting = {}, set()

    def resolve(step):
        if step.id in planned:
            return planned[step.id]
        if step.id in visiting:
            raise ValueError(f"Animation dependency cycle at {step.id!r}")
        visiting.add(step.id)
        if step.start == "onClick":
            if step.depends_on:
                raise ValueError("An onClick event starts its own group")
            event = step.id
            trigger = named_shape(root, step.trigger) if step.trigger else None
            start = step.delay_ms
        else:
            if step.trigger is not None:
                raise ValueError("Specify the trigger on the group's onClick effect")
            refs = step.depends_on
            if not refs and order[step.id] > 0:
                refs = [steps[order[step.id] - 1].id]
            if not refs or any(ref not in by_id for ref in refs):
                raise ValueError(f"Missing or unknown animation dependency for {step.id!r}")
            before = [resolve(by_id[ref]) for ref in refs]
            event, trigger = before[0]["event"], before[0]["trigger_shape_id"]
            if any(item["event"] != event for item in before):
                raise ValueError("An animation dependency must stay inside one click group")
            key = "start_ms" if step.start == "withPrevious" else "finish_ms"
            start = max(item[key] for item in before) + step.delay_ms
        target = named_shape(root, step.shape_name)
        if target == trigger:
            raise ValueError("The trigger and animated shape must differ")
        finish = start + step.duration_ms * step.repeat_count
        if finish > 600_000:
            raise ValueError("A click group must finish within ten minutes")
        planned[step.id] = {"id": step.id, "event": event, "trigger_shape_id": trigger,
                            "shape_id": target, "shape_name": step.shape_name, "preset": step.preset,
                            "start": step.start, "start_ms": start, "finish_ms": finish,
                            "repeat_count": step.repeat_count}
        visiting.remove(step.id)
        return planned[step.id]

    for step in steps:
        resolve(step)
    return planned


def _behavior(parent, ids, target, duration, *, attribute=None, delay=None, fill=None):
    block = sub(parent, "cBhvr")
    time = sub(block, "cTn", id=next(ids), dur=duration)
    if fill:
        time.set("fill", fill)
    if delay is not None:
        add_conditions(time, "stCondLst", delay=delay)
    sub(sub(block, "tgtEl"), "spTgt", spid=target)
    if attribute:
        sub(sub(block, "attrNameLst"), "attrName").text = attribute


def _visibility(children, ids, target, visible, delay=0):
    action = sub(children, "set")
    _behavior(action, ids, target, 1, attribute="style.visibility", delay=delay, fill="hold")
    sub(sub(action, "to"), "strVal", val="visible" if visible else "hidden")


def _effect(step, plan, ids):
    identifier = next(ids)
    preset, group, subtype = PRESETS[step.preset]
    target, duration = plan["shape_id"], step.duration_ms
    row = element("cTn", id=identifier, presetID=preset, presetClass=group, presetSubtype=subtype,
                  dur=duration, fill="hold", grpId=0, nodeType=START_TYPES[step.start])
    if step.repeat_count > 1:
        row.set("repeatCount", str(step.repeat_count * 1000))
    add_conditions(row, "stCondLst", delay=plan["start_ms"])
    children = sub(row, "childTnLst")
    if group == "entr":
        _visibility(children, ids, target, True)
    if step.preset in ("fade", "wipe", "exit_fade"):
        effect = sub(children, "animEffect", transition="out" if group == "exit" else "in",
                     filter="wipe(right)" if step.preset == "wipe" else "fade")
        _behavior(effect, ids, target, duration, fill="hold")
        if group == "exit":
            _visibility(children, ids, target, False, duration - 1)
    elif step.preset == "fly_in":
        fly = sub(children, "anim", calcmode="lin", valueType="num")
        _behavior(fly, ids, target, duration, attribute="ppt_y")
        points = sub(fly, "tavLst")
        for tick, value in ((0, "1+#ppt_h/2"), (100000, "#ppt_y")):
            sub(sub(sub(points, "tav", tm=tick), "val"), "strVal", val=value)
    else:
        scale = sub(children, "animScale", zoomContents=1)
        _behavior(scale, ids, target, duration)
        if step.preset == "zoom":
            sub(scale, "from", x=1000, y=1000)
            sub(scale, "to", x=100000, y=100000)
        else:
            scale.find("p:cBhvr/p:cTn", NS).set("autoRev", "1")
            scale.find("p:cBhvr/p:cTn", NS).set("dur", str(max(1, duration // 2)))
            sub(scale, "from", x=100000, y=100000)
            sub(scale, "to", x=110000, y=110000)
    return row


def _slide_conditions(parent, name, event):
    cond = sub(sub(parent, name), "cond", evt=event, delay=0)
    sub(sub(cond, "tgtEl"), "sldTgt")


def _main_sequence(timeline, ids):
    matches = timeline.xpath("./p:seq/p:cTn[@nodeType='mainSeq']", namespaces=NS)
    if len(matches) > 1:
        raise ValueError("The slide has more than one main animation sequence")
    if matches:
        children = matches[0].find("p:childTnLst", NS)
        if children is None:
            raise ValueError("The main sequence has no timing children")
        return children
    seq = sub(timeline, "seq", concurrent=1, nextAc="seek")
    main = sub(seq, "cTn", id=next(ids), dur="indefinite", nodeType="mainSeq")
    children = sub(main, "childTnLst")
    _slide_conditions(seq, "prevCondLst", "onPrev")
    _slide_conditions(seq, "nextCondLst", "onNext")
    return children


def _click_group(main, ids):
    outer = sub(sub(main, "par"), "cTn", id=next(ids), fill="hold")
    sub(sub(outer, "stCondLst"), "cond", delay="indefinite")
    inner = sub(sub(sub(outer, "childTnLst"), "par"), "cTn", id=next(ids), fill="hold")
    add_conditions(inner, "stCondLst")
    return sub(inner, "childTnLst")


def _animate(root, steps):
    from itertools import count

    plan = _schedule(root, steps)
    events = [step for step in steps if step.start == "onClick"]
    triggers = [plan[step.id]["trigger_shape_id"] for step in events if step.trigger]
    if len(triggers) != len(set(triggers)):
        raise ValueError("Use one onClick group per shape trigger")
    timeline = timing_children(root)
    ids = count(leading_id(root))
    main = _main_sequence(timeline, ids) if any(step.trigger is None for step in events) else None
    for event in events:
        trigger = plan[event.id]["trigger_shape_id"]
        children = None if trigger else _click_group(main, ids)
        if trigger:
            from wps_saved_presentation import interactive_sequences

            if interactive_sequences(timeline, trigger):
                raise ValueError(f"An existing group already uses trigger {event.trigger!r}")
            first = next(ids)
            next(ids)
            next(ids)
        group = [event, *(step for step in steps if step.id != event.id and plan[step.id]["event"] == event.id)]
        for step in group:
            row = _effect(step, plan[step.id], ids)
            if trigger:
                append_interactive(timeline, row, trigger, first)
                row.set("nodeType", START_TYPES[step.start])
            else:
                sub(children, "par").append(row)
            plan[step.id]["timing_node_id"] = row.get("id")
    return [plan[step.id] for step in steps]


def _morph(root, config):
    if root.xpath("./mc:AlternateContent/*/p:transition", namespaces=NS | {"mc": MC}):
        raise ValueError("This slide already has a compatibility-branch transition")
    current = root.find("p:transition", NS)
    if current is not None and current.xpath("./p:extLst | ./p:sndAc", namespaces=NS):
        raise ValueError("A sound or extension transition requires an explicit migration")
    block = etree.Element(f"{{{MC}}}AlternateContent",
                          nsmap={"mc": MC, "p159": P159, "p14": P14})
    choice = etree.SubElement(block, f"{{{MC}}}Choice", Requires="p159")
    fallback = etree.SubElement(block, f"{{{MC}}}Fallback")
    options = {key: value for key, value in (current.attrib.items() if current is not None else [])
               if key in {"spd", "advClick", "advTm"}}
    if config.advance_after_ms is not None:
        options["advTm"] = config.advance_after_ms
    transition = sub(choice, "transition", **options)
    transition.set(f"{{{P14}}}dur", str(config.duration_ms))
    etree.SubElement(transition, f"{{{P159}}}morph", option=config.option)
    sub(sub(fallback, "transition", **options), "fade")
    if current is not None:
        root.replace(current, block)
    else:
        after = next((item for item in root if item.tag in {q("timing"), q("extLst")}
                      or item.xpath("./*/p:timing", namespaces=NS)), None)
        if after is None:
            root.append(block)
        else:
            after.addprevious(block)


def _same_format(source, output):
    if Path(source).suffix.lower() != Path(output).suffix.lower():
        raise ValueError("The edited deck must keep its file extension")


def apply_animations(source, output, slide, *, steps=(), morph=None):
    _same_format(source, output)
    if not steps and morph is None:
        raise ValueError("Supply animation steps or Morph")
    with ZipFile(source) as archive:
        part, root = saved_slide(archive, slide)
        schedule = _animate(root, steps) if steps else []
        if morph is not None:
            _morph(root, morph)
        after = effects(root)
    changes = rewrite_opc(source, output, changed={part: xml_bytes(root)})
    return {"source": "saved_ooxml", "slide": slide, "schedule": schedule, "effects": after,
            "morph": morph.model_dump() if morph else None, "changed_parts": sorted(changes.changed)}


def inspect_animations(path, slide):
    with ZipFile(path) as archive:
        _, root = saved_slide(archive, slide)
        morph = root.find(f".//{{{P159}}}morph")
        repeats = {item.get("id"): int(item.get("repeatCount", "1000")) / 1000
                   for item in root.xpath(".//p:cTn[@presetID]", namespaces=NS)
                   if item.get("repeatCount", "1000").isdigit()}
        return {"slide": slide, "source": "saved_ooxml",
                "effects": [item | {"repeat_count": repeats.get(item["timing_node_id"])} for item in effects(root)],
                "morph": dict(morph.attrib) if morph is not None else None}


def _remap_shapes(root, mapping):
    for item in root.iter():
        attribute = None
        if item.get("spid") is not None:
            attribute = "spid"
        elif item.tag in {f"{{{A}}}stCxn", f"{{{A}}}endCxn"}:
            attribute = "id"
        if attribute:
            previous = item.get(attribute)
            if previous not in mapping:
                raise ValueError(f"Missing copy mapping for shape ID {previous}")
            item.set(attribute, mapping[previous])


def copy_slide_objects(source, output, slide, *, copy_source, copy_slide, shapes=(),
                       shape_map=None, slide_map=None, copy_timing=True):
    """Copy named shapes and a self-contained timing tree to a destination slide."""
    _same_format(source, output)
    if not shapes and not copy_timing:
        raise ValueError("Select shapes or a timing tree to copy")
    with ZipFile(copy_source) as donor, ZipFile(source) as deck:
        old_part, old = saved_slide(donor, copy_slide)
        new_part, root = saved_slide(deck, slide)
        _, _, old_slides = deck_slides(donor)
        _, _, new_slides = deck_slides(deck)
        slide_indexes = {copy_slide: slide, **(slide_map or {})}
        if any(not 1 <= a <= len(old_slides) or not 1 <= b <= len(new_slides) for a, b in slide_indexes.items()):
            raise ValueError("A mapped slide index is outside its deck")
        importer = SlideRelationships(donor, deck, old_part, new_part, same_package=Path(copy_source).samefile(source),
                                      slides={old_slides[a - 1]: new_slides[b - 1] for a, b in slide_indexes.items()})
        target_tree = shape_tree(root)
        used_names = {item.get("name") for item in target_tree.iter(q("cNvPr"))}
        next_id = max((int(item.get("id")) for item in target_tree.iter(q("cNvPr"))), default=0) + 1
        mapping, copied = {}, []
        for before, after in (shape_map or {}).items():
            mapping[named_shape(old, before)] = named_shape(root, after)
        if len(set(mapping.values())) != len(mapping):
            raise ValueError("Each mapped source object needs a distinct destination")
        for name in shapes:
            shape = deepcopy(shape_element(old, name))
            for item in shape.iter(q("cNvPr")):
                previous = item.get("id")
                if previous in mapping:
                    raise ValueError(f"The shape {name!r} appears twice in the copy mapping")
                mapping[previous] = str(next_id)
                item.set("id", str(next_id))
                next_id += 1
                label = item.get("name", "Shape")
                candidate, index = label, 1
                while candidate in used_names:
                    index += 1
                    candidate = f"{label} ({index})"
                item.set("name", candidate)
                used_names.add(candidate)
            copied.append(shape)
        ext = target_tree.find("p:extLst", NS)
        for shape in copied:
            _remap_shapes(shape, mapping)
            importer.attributes(shape)
            if ext is None:
                target_tree.append(shape)
            else:
                ext.addprevious(shape)
        if copy_timing:
            original = old.find("p:timing", NS)
            if original is None or root.find("p:timing", NS) is not None or root.xpath(
                "./mc:AlternateContent/*/p:timing", namespaces=NS | {"mc": MC}
            ):
                raise ValueError("Timing copy requires a plain saved source tree and an empty destination timeline")
            timing = deepcopy(original)
            _remap_shapes(timing, mapping)
            importer.attributes(timing)
            ext = root.find("p:extLst", NS)
            if ext is None:
                root.append(timing)
            else:
                ext.addprevious(timing)
        changed, added = importer.updates()
        changed[new_part] = xml_bytes(root)
    delta = rewrite_opc(source, output, changed=changed, added=added)
    return {"slide": slide, "shapes_copied": len(copied), "shape_id_map": mapping,
            "relationship_id_map": importer.id_map, "effects": effects(root),
            "changed_parts": sorted(delta.changed), "added_parts": sorted(delta.added)}
