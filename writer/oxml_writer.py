# SPDX-License-Identifier: Apache-2.0
"""Inspect and edit named parts of a saved WordprocessingML package."""

from collections import Counter
from pathlib import Path
import re
from zipfile import ZipFile

from docx.oxml.ns import qn
from docx.shared import Mm
from lxml import etree
from pydantic import Field

from core._package import read_xml
from core.package_edit import internal_target, main_part, relationships, rewrite_opc, xml_bytes
from .official_doc import GB9704Template, MathNode, Model, Name, ThesisTemplate, make_math, node


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
NS = {"w": W, "m": M}
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"
REFERENCE = re.compile(r'^\s*(REF|PAGEREF|NOTEREF)\s+(?:"([^"]+)"|([^\s\\]+))', re.I)
ERROR_FIELD = re.compile(r"Error!\s+(?:Reference source not found|Bookmark not defined)|错误[！!]?\s*(?:未找到引用源|未定义书签)", re.I)
STORIES = {"header", "footer", "footnotes", "endnotes", "comments"}


class WriterEdit(Model):
    paragraph: int | None = Field(None, ge=1)
    table: int | None = Field(None, ge=1)
    text: str | None = None
    style: str | None = None
    math: str | MathNode | None = None
    bookmark: Name | None = None
    header_rows: int | None = Field(None, ge=0)

    def apply(self, body, styles):
        if self.table is not None:
            if self.header_rows is None or any(
                value is not None for value in (self.paragraph, self.text, self.style, self.math, self.bookmark)
            ):
                raise ValueError("A table edit requires only table and header_rows")
            _edit_headers(_at(body, "./w:tbl", self.table), self.header_rows)
            return
        if self.paragraph is None or self.header_rows is not None or all(
            value is None for value in (self.text, self.style, self.math, self.bookmark)
        ):
            raise ValueError("A paragraph edit requires an index and at least one change")
        paragraph = _at(body, "./w:p", self.paragraph)
        if self.text is not None:
            _replace_text(paragraph, self.text)
        if self.style is not None:
            if styles.get(self.style, {}).get("type") != "paragraph":
                raise ValueError(f"Unknown paragraph style ID: {self.style}")
            paragraph.get_or_add_pPr().get_or_add_pStyle().set(qn("w:val"), self.style)
        if self.math is not None:
            paragraph.append(make_math(self.math))
        if self.bookmark is not None:
            _add_bookmark(body, paragraph, self.bookmark)


def _at(root, path, index):
    nodes = root.findall(path, NS)
    if not 1 <= index <= len(nodes):
        raise ValueError(f"Index {index} is outside 1..{len(nodes)} for {path}")
    return nodes[index - 1]


def _replace_text(paragraph, text):
    runs = paragraph.findall("w:r", NS)
    permitted = {qn("w:pPr"), qn("w:r"), qn("w:bookmarkStart"), qn("w:bookmarkEnd"),
                 qn("w:commentRangeStart"), qn("w:commentRangeEnd")}
    if any(child.tag not in permitted for child in paragraph):
        raise ValueError("Replacing the entire text would alter structured content in this paragraph")
    text_nodes = []
    for run in runs:
        for child in run:
            if child.tag == qn("w:t"):
                text_nodes.append(child)
            elif child.tag not in {qn("w:rPr"), qn("w:commentReference")}:
                raise ValueError("Replacing the entire text would alter a field or special run")
    if not text_nodes:
        run, value = node("w:r"), node("w:t")
        run.append(value)
        ends = {qn("w:bookmarkEnd"), qn("w:commentRangeEnd")}
        end = next((child for child in paragraph if child.tag in ends), None)
        if end is None:
            paragraph.append(run)
        else:
            end.addprevious(run)
        text_nodes.append(value)
    # Preserve each run and its formatting, and any surrounding review markers.
    offset = 0
    for index, value in enumerate(text_nodes):
        stop = len(text) if index == len(text_nodes) - 1 else offset + len(value.text or "")
        value.text = text[offset:stop]
        if (value.text or "") != (value.text or "").strip():
            value.set(XML_SPACE, "preserve")
        offset = stop


def _edit_headers(table, count):
    rows = table.findall("w:tr", NS)
    if count > len(rows):
        raise ValueError(f"header_rows exceeds the {len(rows)} table rows")
    for index, row in enumerate(rows):
        props = row.find("w:trPr", NS)
        marker = None if props is None else props.find("w:tblHeader", NS)
        if index < count:
            if props is None:
                props = row.get_or_add_trPr()
            if marker is None:
                marker = node("w:tblHeader")
                props.insert_element_before(marker, "w:tblCellSpacing", "w:jc", "w:hidden",
                                            "w:ins", "w:del", "w:trPrChange")
            marker.set(qn("w:val"), "true")
        elif marker is not None:
            props.remove(marker)


def _add_bookmark(body, paragraph, name):
    starts = list(body.iter(qn("w:bookmarkStart")))
    if any(item.get(qn("w:name")) == name for item in starts):
        raise ValueError(f"Duplicate bookmark: {name}")
    used = (item.get(qn("w:id"), "") for item in (*starts, *body.iter(qn("w:bookmarkEnd"))))
    identifier = max((int(value) for value in used if value.isdecimal()), default=-1) + 1
    properties = paragraph.find("w:pPr", NS)
    paragraph.insert(0 if properties is None else 1, node("w:bookmarkStart", id=identifier, name=name))
    paragraph.append(node("w:bookmarkEnd", id=identifier))


def _parts(archive):
    part = main_part(archive)
    document = read_xml(archive, part)
    stories, styles = {part: document}, None
    for rel in relationships(archive, part):
        kind = rel.get("Type", "").rsplit("/", 1)[-1]
        if kind in STORIES | {"styles"} and rel.get("TargetMode", "Internal") == "Internal":
            target = internal_target(part, rel)
            if kind == "styles":
                styles = read_xml(archive, target)
            else:
                stories[target] = read_xml(archive, target)
    return part, stories, styles


def _styles(root):
    if root is None:
        return {}
    return {
        item.get(qn("w:styleId")): {
            "name": _val(item.find("w:name", NS)), "type": item.get(qn("w:type")),
            "based_on": _val(item.find("w:basedOn", NS)),
            "fonts": sorted(_fonts(item.find("w:rPr", NS))),
        }
        for item in root.findall("w:style", NS)
    }


def _val(item):
    return None if item is None else item.get(qn("w:val"))


def _fonts(root):
    if root is None:
        return set()
    attributes = {qn("w:" + name) for name in ("ascii", "hAnsi", "eastAsia", "cs")}
    return {
        value for item in root.iter(qn("w:rFonts"))
        for key, value in item.attrib.items() if key in attributes and value
    }


def _text(root, *, deleted=False):
    tags = {qn("w:t")}
    if deleted:
        tags.add(qn("w:delText"))
    return "".join(item.text or "" for item in root.iter() if item.tag in tags)


def _fields(root):
    for subtree in root.iter(qn("w:fldSimple")):
        yield subtree.get(qn("w:instr"), "")
    stack = []
    for item in root.iter():
        if item.tag == qn("w:fldChar"):
            kind = item.get(qn("w:fldCharType"))
            if kind == "begin":
                stack.append([])
            elif kind == "end" and stack:
                yield "".join(stack.pop())
        elif item.tag == qn("w:instrText"):
            if stack:
                stack[-1].append(item.text or "")
            else:
                yield item.text or ""


def _headers(table):
    return [
        index for index, row in enumerate(table.findall("w:tr", NS), 1)
        if (item := row.find("w:trPr/w:tblHeader", NS)) is not None
        and _val(item) not in ("false", "off", "0")
    ]


def _document_report(part, stories, style_root, offset, limit):
    body = stories[part].find("w:body", NS)
    if body is None:
        raise ValueError("Expected a WordprocessingML document body")
    paragraphs = body.findall("w:p", NS)
    delimiters = {qn("w:ins"), qn("w:del"), qn("w:moveFrom"), qn("w:moveTo")}
    return {
        "format": "WordprocessingML", "part": part, "offset": offset,
        "paragraph_count": len(paragraphs),
        "next_offset": offset + limit if offset + limit < len(paragraphs) else None,
        "paragraphs": [
            {"index": index, "text": _text(item), "style": _val(item.find("w:pPr/w:pStyle", NS))}
            for index, item in enumerate(paragraphs[offset:offset + limit], offset + 1)
        ],
        "styles": _styles(style_root),
        "tables": [
            {"index": index, "rows": len(table.findall("w:tr", NS)), "header_rows": _headers(table),
             "cells": [[_text(cell) for cell in row.findall("w:tc", NS)]
                       for row in table.findall("w:tr", NS)[:limit]]}
            for index, table in enumerate(list(body.iter(qn("w:tbl")))[:limit], 1)
        ],
        "table_count": sum(1 for _ in body.iter(qn("w:tbl"))),
        "fonts": sorted(_fonts(style_root) | set().union(*(_fonts(root) for root in stories.values()))),
        "math": [
            {"part": name, "text": "".join(item.itertext()), "omml": etree.tostring(
                item, encoding="unicode", with_tail=False)}
            for name, root in stories.items() for item in root.iter(qn("m:oMath"))
        ],
        "bookmarks": [
            {"part": name, "name": item.get(qn("w:name")), "id": item.get(qn("w:id"))}
            for name, root in stories.items() for item in root.iter(qn("w:bookmarkStart"))
        ],
        "comments": [
            {"part": name, "id": item.get(qn("w:id")), "author": item.get(qn("w:author")),
             "date": item.get(qn("w:date")), "text": _text(item)}
            for name, root in stories.items() for item in root.iter(qn("w:comment"))
        ],
        "revisions": [
            {"part": name, "kind": etree.QName(item).localname, "id": item.get(qn("w:id")),
             "author": item.get(qn("w:author")), "date": item.get(qn("w:date")),
             "text": _text(item, deleted=True)}
            for name, root in stories.items() for item in root.iter()
            if item.tag in delimiters or (isinstance(item.tag, str) and item.tag.startswith(f"{{{W}}}")
                                          and etree.QName(item).localname.endswith("PrChange"))
        ],
        "fields": [{"part": name, "instruction": field.strip()}
                   for name, root in stories.items() for field in _fields(root)],
    }


def inspect_writer(path, *, offset=0, limit=30):
    if offset < 0 or not 1 <= limit <= 200:
        raise ValueError("Use offset >= 0 and limit between 1 and 200")
    with ZipFile(path) as archive:
        return _document_report(*_parts(archive), offset, limit)


def edit_writer(source, output, edits):
    if Path(source).suffix.lower() != Path(output).suffix.lower():
        raise ValueError("The edited copy must keep the source file extension")
    if not edits:
        raise ValueError("Supply at least one edit")
    with ZipFile(source) as archive:
        part, stories, styles = _parts(archive)
        root = stories[part]
        # python-docx's element classes implement schema-ordered property setters.
        from docx.oxml import parse_xml

        root = parse_xml(xml_bytes(root))
        body = root.find("w:body", NS)
        if body is None:
            raise ValueError("Expected a WordprocessingML body")
        styles = _styles(styles)
        for edit in edits:
            edit.apply(body, styles)
    changes = rewrite_opc(source, output, changed={part: xml_bytes(root)})
    return {"edits": len(edits), "changed_parts": sorted(changes.changed)}


def writer_drc(path, *, template=None, available_fonts=None, required_table_headers=None):
    """Static structure and style checks. Host font substitution is reported separately."""
    issues = []

    def report(code, **details):
        issues.append({"code": code, **details})

    with ZipFile(path) as archive:
        part, stories, styles_root = _parts(archive)
        data = _document_report(part, stories, styles_root, 0, 1)
        styles = data["styles"]
        body = stories[part].find("w:body", NS)
        direct = body.findall("w:p", NS)
        actual_styles = {_val(item.find("w:pPr/w:pStyle", NS)) for item in direct}
        if template is None:
            if "OfficialLetterhead" in actual_styles:
                template = GB9704Template()
            elif "ThesisTitle" in actual_styles:
                template = ThesisTemplate()
        prefix = "Official" if isinstance(template, GB9704Template) else "Thesis" if template else None
        if prefix:
            expected = ("Letterhead", "Number", "Title", "Recipients", "Signature", "Date") if prefix == "Official" else ("Title", "Heading1", "Body")
            if missing := {prefix + suffix for suffix in expected} - actual_styles:
                report("MISSING_TEMPLATE_STYLES", styles=sorted(missing))
        for index, paragraph in enumerate(body.iter(qn("w:p")), 1):
            style_id = _val(paragraph.find("w:pPr/w:pStyle", NS))
            if style_id and styles.get(style_id, {}).get("type") != "paragraph":
                report("UNDEFINED_PARAGRAPH_STYLE", paragraph=index, style=style_id)
        sections = list(body.iter(qn("w:sectPr")))
        margins = []
        for index, section in enumerate(sections, 1):
            size, margin = section.find("w:pgSz", NS), section.find("w:pgMar", NS)
            values = {}
            for item, names in ((size, ("w", "h")), (margin, ("top", "bottom", "left", "right"))):
                for key in names:
                    raw = None if item is None else item.get(qn(f"w:{key}"))
                    if raw is not None and raw.lstrip("-").isdigit():
                        values[key] = int(raw)
            margins.append({key: round(value * 25.4 / 1440, 2) for key, value in values.items()})
            if len(values) != 6 or values["w"] <= values["left"] + values["right"] or values["h"] <= values["top"] + values["bottom"]:
                report("INVALID_PAGE_AREA", section=index, observed=margins[-1])
            if template:
                expected = {"w": template.page_width_mm, "h": template.page_height_mm,
                            **{key: getattr(template, key + "_mm") for key in ("top", "bottom", "left", "right")}}
                if any(abs(values.get(key, -100000) - Mm(value).twips) > Mm(1).twips for key, value in expected.items()):
                    report("PAGE_MARGINS", section=index, expected_mm=expected, observed_mm=margins[-1])
                grid = section.find("w:docGrid", NS)
                pitch = str(round(Mm(template.height / template.lines).twips))
                spacing = str(round((Mm(template.width / template.characters).pt - template.body_pt) * 4096))
                if grid is None or (grid.get(qn("w:type")), grid.get(qn("w:linePitch")),
                                    grid.get(qn("w:charSpace"))) != ("linesAndChars", pitch, spacing):
                    report("PAGE_GRID", section=index, expected_lines=template.lines, expected_chars=template.characters)
        if template and not sections:
            report("INVALID_PAGE_AREA", section=None)
        if prefix == "Official":
            font_expectations = {"Body": template.body_font, "Title": template.title_font,
                                 "Heading1": template.heading_font, "Heading2": template.subheading_font}
            for role, font in font_expectations.items():
                if font not in styles.get(prefix + role, {}).get("fonts", ()):
                    report("TEMPLATE_STYLE_FONT", style=prefix + role, expected=font)
            if styles_root is None or not styles_root.xpath(
                ".//w:style[@w:styleId='OfficialNumber']/w:pPr/w:pBdr/w:bottom", namespaces=NS
            ):
                report("MISSING_LETTERHEAD_RULE")
        for index, table in enumerate(body.iter(qn("w:tbl")), 1):
            rows = table.findall("w:tr", NS)
            headers = _headers(table)
            check = bool(template) if required_table_headers is None else required_table_headers
            # Generic documents still need repeat rows on tables likely to span a page.
            if rows and (check or len(rows) > 22) and 1 not in headers:
                report("MISSING_REPEAT_HEADER", table=index, rows=len(rows))
            if headers and headers != list(range(1, len(headers) + 1)):
                report("NONCONTIGUOUS_REPEAT_HEADER", table=index, header_rows=headers)
        bookmarks = Counter(item["name"] for item in data["bookmarks"] if item["name"])
        for field in data["fields"]:
            match = REFERENCE.match(field["instruction"])
            if match:
                target = match.group(2) or match.group(3)
                if bookmarks[target] != 1:
                    report("BROKEN_CROSS_REFERENCE", target=target, **field)
        for name, root in stories.items():
            if any(ERROR_FIELD.search(_text(item)) for item in root.iter(qn("w:p"))):
                report("CACHED_BROKEN_CROSS_REFERENCE", part=name)
    fonts = data["fonts"]
    missing_fonts = None if available_fonts is None else sorted(
        set(fonts) - {font for font in fonts if font.casefold() in {item.casefold() for item in available_fonts}}
    )
    warnings = ([{"code": "FONT_MISSING", "fonts": missing_fonts}] if missing_fonts else [])
    return {"ok": not issues, "issues": issues, "warnings": warnings, "sections_mm": margins,
            "fonts": fonts, "missing_fonts": missing_fonts, "font_check": "supplied_inventory" if available_fonts is not None else "host_required"}
