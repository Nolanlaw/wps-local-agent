# SPDX-License-Identifier: Apache-2.0
"""Native Word comments, content-control merge, watermark and protection."""

import csv
import json
from math import isfinite
from pathlib import Path
import re
from zipfile import ZipFile

from lxml import etree

from core.opc_parts import OFFICE, RID, Parts, part_report
from core.package_edit import main_part
from .review import SPACE, W, W14, W15, child, node, q, stories, utc_date, word_suffix


COMMENTS_EX = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended"
PARA_ID = f"{{{W14}}}paraId"
MO = "application/vnd.openxmlformats-officedocument.wordprocessingml."
VML = "urn:schemas-microsoft-com:vml"
OFFICE_VML = "urn:schemas-microsoft-com:office:office"
PLACEHOLDER = re.compile(r"\{\{\s*([^{}\s][^{}]*?)\s*\}\}")
STEM = re.compile(r"[A-Za-z0-9][A-Za-z0-9_-]{0,79}\Z")


def _text(element, value):
    element.text = value
    if value != value.strip():
        element.set(SPACE, "preserve")
    else:
        element.attrib.pop(SPACE, None)


def _w15(name):
    return f"{{{W15}}}{name}"


def _part(package, owner, kind, pattern, content_type, make):
    name = package.related(owner, kind)
    if name is None:
        name = package.allocate(pattern)
        root = make()
        package.add(name, root, content_type)
        package.relate(owner, name, kind)
    else:
        root = package.xml(name)
    return name, root


def _word_root(name):
    return etree.Element(q(name), nsmap={"w": W})


def _comments(package, owner):
    part = package.related(owner, OFFICE + "comments")
    extras = package.related(owner, COMMENTS_EX)
    return (
        package.xml(part) if part is not None else _word_root("comments"),
        package.xml(extras) if extras is not None else etree.Element(_w15("commentsEx")),
    )


def _comment_map(comments):
    items = {}
    for element in comments.findall(q("comment")):
        identifier = element.get(q("id"))
        if identifier is None or identifier in items:
            raise ValueError("Missing or duplicated comment ID")
        items[identifier] = element
    return items


def _last_paragraph(comment):
    paragraphs = list(comment.iter(q("p")))
    if not paragraphs:
        raise ValueError("A comment has no paragraph")
    return paragraphs[-1]


def _extension_map(extras):
    items = {}
    for element in extras.findall(_w15("commentEx")):
        identifier = element.get(_w15("paraId"))
        if identifier is None or identifier in items:
            raise ValueError("Missing or duplicated comment paragraph ID")
        items[identifier] = element
    return items


def _anchor_map(root):
    return {
        item.get(q("id")): index
        for index, paragraph in enumerate(root.iter(q("p")), 1)
        for item in paragraph.findall(q("commentRangeStart"))
    }


def list_comments(path, *, offset=0, limit=50):
    if offset < 0 or not 1 <= limit <= 200:
        raise ValueError("Use offset >= 0 and a limit of 1–200")
    with ZipFile(path) as archive:
        package = Parts(archive)
        main = main_part(archive)
        comments, extras = _comments(package, main)
        elements = _comment_map(comments)
        extensions = _extension_map(extras)
        parent_ids = {_last_paragraph(item).get(PARA_ID): key for key, item in elements.items()}
        anchors = _anchor_map(package.xml(main))
        result = []
        for key, item in list(elements.items())[offset:offset + limit]:
            ext = extensions.get(_last_paragraph(item).get(PARA_ID))
            parent = ext.get(_w15("paraIdParent")) if ext is not None else None
            result.append({"id": key, "author": item.get(q("author")), "date": item.get(q("date")),
                           "paragraph": anchors.get(key), "reply_to": parent_ids.get(parent) if parent else None,
                           "resolved": ext is not None and ext.get(_w15("done")) in {"1", "true", "on"},
                           "text": "\n".join("".join(t.text or "" for t in p.iter(q("t")))[:2000]
                                            for p in item.iter(q("p")))[:2000]})
    return {"comments": result, "total": len(elements),
            "next_offset": offset + limit if len(elements) > offset + limit else None}


def _id_paragraph(paragraph, used):
    identifier = paragraph.get(PARA_ID)
    if identifier is None:
        identifier = next(f"{i:08X}" for i in range(1, len(used) + 2) if f"{i:08X}" not in used)
        paragraph.set(PARA_ID, identifier)
        used.add(identifier)
    return identifier


def _comments_parts(package, main):
    part, comments = _part(package, main, OFFICE + "comments", "word/comments{}.xml", MO + "comments+xml",
                           lambda: etree.Element(q("comments"), nsmap={"w": W, "w14": W14}))
    extras_part, extras = _part(
        package, main, COMMENTS_EX, "word/commentsExtended{}.xml", "application/vnd.ms-word.commentsExt+xml",
        lambda: etree.Element(_w15("commentsEx"), nsmap={"w15": W15}),
    )
    return part, comments, extras_part, extras


def add_comment(source, output, *, text, author="WPS Core", paragraph=None, reply_to=None):
    word_suffix(source, output)
    if (paragraph is None) == (reply_to is None):
        raise ValueError("Supply a paragraph number or a parent comment ID")
    with ZipFile(source) as archive:
        package = Parts(archive)
        main = main_part(archive)
        document = package.xml(main)
        part, comments, extras_part, extras = _comments_parts(package, main)
        elements = _comment_map(comments)
        if reply_to is not None and reply_to not in elements:
            raise ValueError(f"Unknown parent comment {reply_to!r}")
        identifier = str(max((int(key) for key in elements if key.lstrip("-").isdigit()), default=-1) + 1)
        used = {item.get(PARA_ID) for item in comments.iter(q("p"),) if item.get(PARA_ID)}
        used.update(item.get(PARA_ID) for item in document.iter(q("p")) if item.get(PARA_ID))
        parent_id = _id_paragraph(_last_paragraph(elements[reply_to]), used) if reply_to is not None else None
        item = child(comments, "comment", id=identifier, author=author, date=utc_date())
        for line in text.split("\n"):
            p = child(item, "p")
            _text(child(child(p, "r"), "t"), line)
        identifier_xml = _id_paragraph(p, used)
        ex = etree.SubElement(extras, _w15("commentEx"), {_w15("paraId"): identifier_xml})
        if parent_id is not None:
            ex.set(_w15("paraIdParent"), parent_id)
            if parent_id not in _extension_map(extras):
                etree.SubElement(extras, _w15("commentEx"), {_w15("paraId"): parent_id})
        if paragraph is not None:
            paragraphs = list(document.iter(q("p")))
            if not 1 <= paragraph <= len(paragraphs):
                raise ValueError("The comment paragraph is outside the document")
            target = paragraphs[paragraph - 1]
            target.insert(int(target.find(q("pPr")) is not None), node("commentRangeStart", id=identifier))
            child(target, "commentRangeEnd", id=identifier)
            child(child(target, "r"), "commentReference", id=identifier)
            package.set(main, document)
        package.set(part, comments)
        package.set(extras_part, extras)
        changes = package.commit(source, output)
    return {"id": identifier, "paragraph": paragraph, "reply_to": reply_to, **part_report(changes)}


def resolve_comment(source, output, *, comment_id, resolved=True):
    word_suffix(source, output)
    with ZipFile(source) as archive:
        package = Parts(archive)
        main = main_part(archive)
        part, comments, extras_part, extras = _comments_parts(package, main)
        if comment_id not in (items := _comment_map(comments)):
            raise ValueError(f"Unknown comment {comment_id!r}")
        p = _last_paragraph(items[comment_id])
        if p.get(PARA_ID) is None:
            _id_paragraph(p, {item.get(PARA_ID) for item in comments.iter(q("p"))})
            package.set(part, comments)
        identifier = p.get(PARA_ID)
        extensions = _extension_map(extras)
        target = extensions.get(identifier)
        if target is None:
            target = etree.SubElement(extras, _w15("commentEx"), {_w15("paraId"): identifier})
        target.set(_w15("done"), "1" if resolved else "0")
        package.set(extras_part, extras)
        changes = package.commit(source, output)
    return {"id": comment_id, "resolved": resolved, **part_report(changes)}


def merge_records(path, *, max_records=5000):
    path = Path(path)
    if path.stat().st_size > 30 * 1024 * 1024:
        raise ValueError("Mail merge data is limited to 30 MiB")
    with path.open(encoding="utf-8-sig", newline="") as stream:
        if path.suffix.casefold() == ".csv":
            reader = csv.DictReader(stream, strict=True)
            fields = reader.fieldnames or []
            if not fields or len(set(fields)) != len(fields) or any(not name.strip() for name in fields):
                raise ValueError("CSV requires unique non-empty field names")
            records = []
            for row in reader:
                if None in row or None in row.values():
                    raise ValueError(f"CSV row {reader.line_num} differs from its header width")
                records.append(row)
                if len(records) > max_records:
                    raise ValueError(f"Mail merge supports up to {max_records} records")
        elif path.suffix.casefold() == ".json":
            records = json.load(stream)
        else:
            raise ValueError("Mail merge data must be CSV or JSON")
    if not isinstance(records, list) or not 1 <= len(records) <= max_records:
        raise ValueError(f"Supply one to {max_records} data records")
    if any(not isinstance(row, dict) or any(not key.strip() or type(value) not in {str, int, float, bool, type(None)}
                                           or (type(value) is float and not isfinite(value))
                                           for key, value in row.items()) for row in records):
        raise ValueError("Each record must be an object of named scalar fields")
    return records


def merge_names(template, prefix, size):
    if not STEM.fullmatch(prefix):
        raise ValueError("Use a simple alphanumeric filename prefix")
    return [f"{prefix}_{index:04d}{Path(template).suffix.lower()}" for index in range(1, size + 1)]


def _replacement(value):
    if value is None:
        return ""
    return str(value) if not isinstance(value, bool) else ("true" if value else "false")


def _merge_paragraph(paragraph, record, strict):
    nodes = [item for item in paragraph.iter(q("t"))
             if next(item.iterancestors(q("p")), None) is paragraph]
    spans, cursor = [], 0
    for item in nodes:
        end = cursor + len(item.text or "")
        spans.append((cursor, end, item))
        cursor = end
    text = "".join(item.text or "" for item in nodes)
    count = 0
    for match in reversed(list(PLACEHOLDER.finditer(text))):
        field = match.group(1)
        if field not in record:
            if strict:
                raise ValueError(f"Missing template field {field!r}")
            continue
        start, end = match.span()
        covered = [(a, b, item) for a, b, item in spans if a < end and b > start]
        for index, (a, b, item) in enumerate(covered):
            value = item.text or ""
            _text(item, value[:max(0, start - a)] + (_replacement(record[field]) if index == 0 else "") +
                  (value[end - a:] if end < b else ""))
        count += 1
    return count


def _merge_controls(root, record):
    count = 0
    for control in reversed(list(root.iter(q("sdt")))):
        props = control.find(q("sdtPr"))
        content = control.find(q("sdtContent"))
        if props is None or content is None:
            continue
        key = props.find(q("tag"))
        if key is None:
            key = props.find(q("alias"))
        field = key.get(q("val")) if key is not None else None
        if field not in record:
            continue
        nodes = list(content.iter(q("t")))
        if any(item is not control for item in content.iter(q("sdt"))):
            raise ValueError(f"Cannot replace a content control that contains another control: {field!r}")
        if not nodes:
            paragraph = next(content.iter(q("p")), None)
            if paragraph is not None:
                nodes = [child(child(paragraph, "r"), "t")]
            elif control.getparent().tag == q("p"):
                nodes = [child(child(content, "r"), "t")]
            else:
                nodes = [child(child(child(content, "p"), "r"), "t")]
        _text(nodes[0], _replacement(record[field]))
        for item in nodes[1:]:
            _text(item, "")
        for item in props.findall(q("showingPlcHdr")) + props.findall(q("dataBinding")):
            props.remove(item)
        count += 1
    return count


def merge_one(source, output, record, *, strict=True):
    word_suffix(source, output)
    fields, controls = 0, 0
    with ZipFile(source) as archive:
        package = Parts(archive)
        for part in stories(archive):
            root = package.xml(part)
            control_count = _merge_controls(root, record)
            field_count = sum(_merge_paragraph(p, record, strict) for p in root.iter(q("p")))
            if control_count or field_count:
                package.set(part, root)
            fields += field_count
            controls += control_count
        changes = package.commit(source, output)
    return {"placeholders": fields, "content_controls": controls, **part_report(changes)}


def _watermark(header, text, color, rotation):
    token = "WpsCoreTextWatermark"
    for shape in header.iter(f"{{{VML}}}shape"):
        if shape.get("id") == token:
            raise ValueError("The header already has a WPS Core watermark")
    paragraph = child(header, "p")
    picture = child(child(paragraph, "r"), "pict")
    type_id = "_x0000_t136"
    if not any(item.get("id") == type_id for item in header.iter(f"{{{VML}}}shapetype")):
        type_element = etree.SubElement(
            picture, f"{{{VML}}}shapetype",
            {"id": type_id, "coordsize": "21600,21600", f"{{{OFFICE_VML}}}spt": "136",
             "path": "m@7,l@8,m@5,21600l@6,21600e"},
            nsmap={"v": VML, "o": OFFICE_VML},
        )
        formulas = etree.SubElement(type_element, f"{{{VML}}}formulas")
        for formula in ("sum #0 0 10800", "prod #0 2 1", "sum 21600 0 @1", "sum 0 0 @2",
                        "sum 21600 0 @3", "if @0 @3 0", "if @0 21600 @1", "if @0 0 @2", "if @0 @4 21600"):
            etree.SubElement(formulas, f"{{{VML}}}f", eqn=formula)
        etree.SubElement(type_element, f"{{{VML}}}path", {f"{{{OFFICE_VML}}}connecttype": "custom",
                                                          "textpathok": "t"})
        etree.SubElement(type_element, f"{{{VML}}}textpath", on="t", fitshape="t")
    shape = etree.SubElement(
        picture, f"{{{VML}}}shape", nsmap={"v": VML, "o": OFFICE_VML},
        id=token, type=f"#{type_id}", fillcolor=f"#{color}", stroked="f",
        style=("position:absolute;width:415pt;height:105pt;z-index:-251654144;"
               f"rotation:{rotation};mso-position-horizontal:center;mso-position-horizontal-relative:page;"
               "mso-position-vertical:center;mso-position-vertical-relative:page"),
    )
    etree.SubElement(shape, f"{{{VML}}}fill", opacity=".3")
    etree.SubElement(shape, f"{{{VML}}}textpath", style="font-family:Arial;font-size:1pt", string=text)


def set_watermark(source, output, *, text, color="A0A0A0", rotation=315):
    word_suffix(source, output)
    with ZipFile(source) as archive:
        package = Parts(archive)
        main = main_part(archive)
        root = package.xml(main)
        sections = list(root.iter(q("sectPr")))
        if not sections:
            sections = [child(root.find(q("body")), "sectPr")]
        first = sections[0]
        settings = package.related(main, OFFICE + "settings")
        kinds = {"default"}
        if settings and package.xml(settings).find(q("evenAndOddHeaders")) is not None:
            kinds.add("even")
        if any(section.find(q("titlePg")) is not None for section in sections):
            kinds.add("first")
        headers = set()
        for kind in sorted(kinds):
            if first.find(f"{q('headerReference')}[@{q('type')}='{kind}']") is not None:
                continue
            name = package.allocate("word/header{}.xml")
            header = _word_root("hdr")
            _watermark(header, text, color, rotation)
            package.add(name, header, MO + "header+xml")
            rel_id = package.relate(main, name, OFFICE + "header")
            reference = node("headerReference", type=kind)
            reference.set(RID, rel_id)
            first.insert(0, reference)
            headers.add(name)
        active = {item.get(RID) for item in root.iter(q("headerReference"))}
        for rel in package.rels(main):
            if rel.get("Id") in active and rel.get("Type") == OFFICE + "header":
                from core.package_edit import internal_target

                name = internal_target(main, rel)
                if name not in headers:
                    header = package.xml(name)
                    _watermark(header, text, color, rotation)
                    package.set(name, header)
                    headers.add(name)
        package.set(main, root)
        changes = package.commit(source, output)
    return {"headers": len(headers), **part_report(changes)}


def set_document_protection(source, output, *, mode, recommend_read_only=False):
    word_suffix(source, output)
    with ZipFile(source) as archive:
        package = Parts(archive)
        main = main_part(archive)
        part, settings = _part(package, main, OFFICE + "settings", "word/settings{}.xml", MO + "settings+xml",
                               lambda: _word_root("settings"))
        protect = settings.find(q("documentProtection"))
        if protect is None and mode != "none":
            protect = node("documentProtection")
            following = {q(name) for name in ("autoFormatOverride", "styleLockTheme", "styleLockQFSet",
                                               "defaultTabStop", "characterSpacingControl", "compat", "rsids")}
            index = next((i for i, element in enumerate(settings) if element.tag in following), len(settings))
            settings.insert(index, protect)
        if protect is not None:
            protect.set(q("edit"), mode)
            protect.set(q("enforcement"), "0" if mode == "none" else "1")
        write = settings.find(q("writeProtection"))
        if write is None and recommend_read_only:
            write = node("writeProtection")
            settings.insert(0, write)
        if write is not None:
            write.set(q("recommended"), "1" if recommend_read_only else "0")
        package.set(part, settings)
        changes = package.commit(source, output)
    return {"mode": mode, "recommend_read_only": recommend_read_only, **part_report(changes)}
