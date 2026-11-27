# SPDX-License-Identifier: Apache-2.0
"""Presentation notes, SmartArt content and embedded media edits."""

from copy import deepcopy
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile

from lxml import etree
from PIL import Image, ImageDraw

from core.opc_parts import OFFICE, Parts, part_report
from ._package import deck_slides, saved_slide, shape_tree
from .deck_parts import PM, a, build_part, id_list, notes_master, placeholder, plain_shape_tree, ppt_suffix
from .oxml_animations import NS, P14, add_conditions, leading_id, named_shape, q, sub, timing_children


REL_NS = "{" + OFFICE.rstrip("/") + "}"
DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
MEDIA = "http://schemas.microsoft.com/office/2007/relationships/media"
MEDIA_TYPE = {
    ".mp4": ("video", "video/mp4"), ".m4v": ("video", "video/mp4"), ".wmv": ("video", "video/x-ms-wmv"),
    ".wav": ("audio", "audio/wav"), ".mp3": ("audio", "audio/mpeg"), ".m4a": ("audio", "audio/mp4"),
}


def d(name):
    return f"{{{DGM}}}{name}"


def _text_body(body, text):
    before = body.findall(a("p"))
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    for index, line in enumerate(lines):
        sample = before[min(index, len(before) - 1)] if before else None
        new = etree.Element(a("p"))
        if sample is not None and (properties := sample.find(a("pPr"))) is not None:
            new.append(deepcopy(properties))
        run = etree.SubElement(new, a("r"))
        if sample is not None:
            run_props = sample.find(f"{a('r')}/{a('rPr')}")
            if run_props is not None:
                run.append(deepcopy(run_props))
        value = etree.SubElement(run, a("t"))
        value.text = line
        if line.strip() != line:
            value.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        end = sample.find(a("endParaRPr")) if sample is not None else None
        if end is not None:
            new.append(deepcopy(end))
        if index < len(before):
            body.replace(before[index], new)
        else:
            body.append(new)
    for old in before[len(lines):]:
        body.remove(old)


def _body_value(body):
    return "\n".join("".join(item.text or "" for item in p.iter(a("t"))) for p in body.findall(a("p")))


def _note_body(root):
    for shape in root.iter(q("sp")):
        marker = shape.find("p:nvSpPr/p:nvPr/p:ph", NS)
        if marker is not None and marker.get("type") == "body":
            body = shape.find(q("txBody"))
            if body is not None:
                return body
    return None


def list_notes(path, *, offset=0, limit=30, slide=None):
    if offset < 0 or not 1 <= limit <= 200:
        raise ValueError("Use offset >= 0 and a limit of 1–200")
    with ZipFile(path) as archive:
        _, _, slides = deck_slides(archive)
        if slide is not None:
            if not 1 <= slide <= len(slides):
                raise ValueError("The requested slide index is outside the presentation")
            offset, limit = slide - 1, 1
        package = Parts(archive)
        result = []
        for index, target in enumerate(slides[offset:offset + limit], offset + 1):
            part = package.related(target, OFFICE + "notesSlide")
            body = _note_body(package.xml(part)) if part is not None else None
            text = _body_value(body) if body is not None else ""
            result.append({"slide": index, "notes": text[:8000], "characters": len(text)})
    return {"slides": result, "total": len(slides),
            "next_offset": offset + limit if slide is None and len(slides) > offset + limit else None}


def set_notes_batch(source, output, notes):
    ppt_suffix(source, output)
    with ZipFile(source) as archive:
        owner, root, slides = deck_slides(archive)
        indexes = [item.slide for item in notes]
        if len(set(indexes)) != len(indexes) or any(not 1 <= index <= len(slides) for index in indexes):
            raise ValueError("Use distinct, valid slide indexes")
        package = Parts(archive)
        for item in notes:
            slide = slides[item.slide - 1]
            part = package.related(slide, OFFICE + "notesSlide")
            if part is None:
                master = notes_master(package, owner, root, slide)
                notes_root = build_part("notes")
                tree = plain_shape_tree(notes_root)
                placeholder(tree, 2, "sldImg")
                body = placeholder(tree, 3, "body", index=1)
                etree.SubElement(sub(notes_root, "clrMapOvr"), a("masterClrMapping"))
                part = package.allocate("ppt/notesSlides/notesSlide{}.xml")
                package.add(part, notes_root, PM + "notesSlide+xml")
                package.relate(slide, part, OFFICE + "notesSlide")
                package.relate(part, slide, OFFICE + "slide")
                package.relate(part, master, OFFICE + "notesMaster")
            else:
                notes_root = package.xml(part)
                body = _note_body(notes_root)
                if body is None:
                    tree = shape_tree(notes_root)
                    shape_id = 1 + max(int(item.get("id")) for item in tree.iter(q("cNvPr")))
                    body = placeholder(tree, shape_id, "body", index=1)
            _text_body(body, item.text)
            package.set(part, notes_root)
        if root.find(q("notesSz")) is None:
            id_list(root, "notesSz").attrib.update({"cx": "6858000", "cy": "9144000"})
        package.set(owner, root)
        delta = package.commit(source, output)
    return {"slides": indexes, **part_report(delta)}


def _diagrams(package, owner, root, shape_name):
    from .deck_parts import relation_by_id

    for frame in root.iter(q("graphicFrame")):
        nv = frame.find("p:nvGraphicFramePr/p:cNvPr", NS)
        if nv is None or (shape_name is not None and nv.get("name") != shape_name):
            continue
        relation = next(frame.iter(d("relIds")), None)
        if relation is None:
            continue
        data_id = relation.get(REL_NS + "dm")
        if not data_id:
            raise ValueError("SmartArt has no diagram data relationship")
        part = relation_by_id(package, owner, data_id)
        document = package.xml(part)
        nodes = {item.get("modelId"): item for item in document.iter(d("pt"))
                 if item.get("modelId") and item.get("type", "node") in {"node", "asst"}}
        yield nv.get("name"), part, document, nodes


def list_smartart(path, *, slide=1, shape_name=None, offset=0, limit=30):
    if offset < 0 or not 1 <= limit <= 200:
        raise ValueError("Use offset >= 0 and a limit of 1–200")
    with ZipFile(path) as archive:
        owner, root = saved_slide(archive, slide)
        data, total = [], 0
        for name, part, _, nodes in _diagrams(Parts(archive), owner, root, shape_name):
            for identifier, row in nodes.items():
                if offset <= total < offset + limit:
                    body = row.find(d("t"))
                    data.append({"shape_name": name, "part": part, "node_id": identifier,
                                 "text": _body_value(body)[:2000] if body is not None else ""})
                total += 1
    return {"slide": slide, "nodes": data, "total": total, "next_offset": offset + limit if total > offset + limit else None}


def edit_smartart(source, output, *, slide, shape_name, texts):
    ppt_suffix(source, output)
    with ZipFile(source) as archive:
        owner, root = saved_slide(archive, slide)
        package = Parts(archive)
        matches = list(_diagrams(package, owner, root, shape_name))
        if len(matches) != 1:
            raise ValueError("Identify exactly one SmartArt shape")
        _, part, model, nodes = matches[0]
        if absent := texts.keys() - nodes.keys():
            raise ValueError(f"Unknown SmartArt node IDs: {sorted(absent)}")
        for identifier, value in texts.items():
            target = nodes[identifier]
            body = target.find(d("t"))
            if body is None:
                body = etree.Element(d("t"))
                ext = target.find(d("extLst"))
                if ext is None:
                    target.append(body)
                else:
                    ext.addprevious(body)
                etree.SubElement(body, a("bodyPr"))
                etree.SubElement(body, a("lstStyle"))
            _text_body(body, value)
        package.set(part, model)
        changes = package.commit(source, output)
    return {"slide": slide, "shape_name": shape_name, "node_ids": sorted(texts), **part_report(changes)}


def _icon(poster):
    if poster is not None:
        if poster.stat().st_size > 8 * 1024 * 1024:
            raise ValueError("A media poster may be at most 8 MiB")
        with Image.open(poster) as image:
            if image.format not in {"PNG", "JPEG"}:
                raise ValueError("A media poster must be PNG or JPEG")
            fmt = image.format
            image.verify()
        return poster.read_bytes(), "png" if fmt == "PNG" else "jpeg"
    image = Image.new("RGB", (160, 90), "#28313D")
    ImageDraw.Draw(image).polygon([(66, 26), (66, 64), (101, 45)], fill="#FFFFFF")
    stream = BytesIO()
    image.save(stream, format="PNG")
    return stream.getvalue(), "png"


def _play_condition(time, mode, identifier):
    current = time.find(q("stCondLst"))
    if current is not None:
        time.remove(current)
    listing = etree.Element(q("stCondLst"))
    time.insert(0, listing)
    condition = sub(listing, "cond", delay=0)
    if mode == "on_click":
        condition.set("evt", "onClick")
        sub(sub(condition, "tgtEl"), "spTgt", spid=identifier)


def embed_media(source, output, *, slide, media, shape_name, playback, bounds_emu, poster=None):
    ppt_suffix(source, output)
    suffix = media.suffix.lower()
    if suffix not in MEDIA_TYPE or not 0 < media.stat().st_size <= 128 * 1024 * 1024:
        raise ValueError("Use a supported non-empty media file up to 128 MiB")
    kind, content_type = MEDIA_TYPE[suffix]
    with ZipFile(source) as archive:
        owner, root = saved_slide(archive, slide)
        tree = shape_tree(root)
        names = list(tree.iter(q("cNvPr")))
        if any(item.get("name") == shape_name for item in names):
            raise ValueError("The media shape name already exists on this slide")
        identifier = max((int(item.get("id")) for item in names), default=1) + 1
        package = Parts(archive)
        part = package.allocate(f"ppt/media/{kind}{{}}{suffix}")
        payload = media.read_bytes()
        package.add(part, payload, content_type)
        media_id = package.relate(owner, part, MEDIA)
        kind_id = package.relate(owner, part, OFFICE + kind)
        pixels, fmt = _icon(poster)
        picture_part = package.allocate(f"ppt/media/wpscorePoster{{}}.{fmt}")
        package.add(picture_part, pixels, f"image/{fmt}")
        poster_id = package.relate(owner, picture_part, OFFICE + "image")
        picture = etree.Element(q("pic"))
        ext = tree.find(q("extLst"))
        if ext is None:
            tree.append(picture)
        else:
            ext.addprevious(picture)
        nv = sub(picture, "nvPicPr")
        properties = sub(nv, "cNvPr", id=identifier)
        properties.set("name", shape_name)
        etree.SubElement(properties, a("hlinkClick"), {REL_NS + "id": "", "action": "ppaction://media"})
        etree.SubElement(sub(nv, "cNvPicPr"), a("picLocks"), noChangeAspect="1")
        media_properties = sub(nv, "nvPr")
        etree.SubElement(media_properties, a(kind + "File"), {REL_NS + "link": kind_id})
        extension = sub(sub(media_properties, "extLst"), "ext", uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}")
        etree.SubElement(extension, f"{{{P14}}}media", {REL_NS + "embed": media_id}, nsmap={"p14": P14})
        fill = sub(picture, "blipFill")
        etree.SubElement(fill, a("blip"), {REL_NS + "embed": poster_id})
        etree.SubElement(etree.SubElement(fill, a("stretch")), a("fillRect"))
        geometry = sub(picture, "spPr")
        transform = etree.SubElement(geometry, a("xfrm"))
        x, y, width, height = bounds_emu
        etree.SubElement(transform, a("off"), x=str(x), y=str(y))
        etree.SubElement(transform, a("ext"), cx=str(width), cy=str(height))
        etree.SubElement(etree.SubElement(geometry, a("prstGeom"), prst="rect"), a("avLst"))
        timeline = timing_children(root)
        media_node = sub(sub(timeline, kind), "cMediaNode", vol=80000)
        time = sub(media_node, "cTn", id=leading_id(root), dur="indefinite", fill="hold", display=0)
        _play_condition(time, playback, identifier)
        sub(sub(media_node, "tgtEl"), "spTgt", spid=identifier)
        package.set(owner, root)
        changes = package.commit(source, output)
    return {"slide": slide, "shape_id": identifier, "media_type": kind, "playback": playback,
            "media_part": part, **part_report(changes)}


def configure_media(source, output, *, slide, shape_name, playback):
    ppt_suffix(source, output)
    with ZipFile(source) as archive:
        owner, root = saved_slide(archive, slide)
        identifier = str(named_shape(root, shape_name))
        times = root.xpath(
            ".//p:cMediaNode[p:tgtEl/p:spTgt[@spid=$spid]]/p:cTn", namespaces=NS, spid=identifier)
        if len(times) != 1:
            raise ValueError("The selected shape needs one media timing node")
        _play_condition(times[0], playback, identifier)
        package = Parts(archive)
        package.set(owner, root)
        changes = package.commit(source, output)
    return {"slide": slide, "shape_id": identifier, "playback": playback, **part_report(changes)}
