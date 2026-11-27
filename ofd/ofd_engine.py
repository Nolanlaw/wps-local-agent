# SPDX-License-Identifier: Apache-2.0
"""Generate the text-and-page subset of GB/T 33190-2016."""

import hashlib
from itertools import count
from pathlib import Path
import unicodedata
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

from lxml import etree
from PIL import ImageFont
from pydantic import BaseModel, ConfigDict, Field, FiniteFloat, model_validator

from core.package_edit import new_output, xml_bytes
from core.wal import canonical_json
from verify.ofd_inspector import inspect_ofd


OFD = "http://www.ofdspec.org/2016"


class TextObject(BaseModel):
    model_config = ConfigDict(extra="forbid", allow_inf_nan=False)

    text: str = Field(min_length=1)
    x_mm: float = Field(ge=0)
    y_mm: float = Field(ge=0)
    size_mm: float = Field(4.2, gt=0)


class OfdPage(BaseModel):
    model_config = ConfigDict(extra="forbid", allow_inf_nan=False)

    width_mm: float = Field(210, gt=0, le=2000)
    height_mm: float = Field(297, gt=0, le=2000)
    objects: list[TextObject]


class OfdDocument(BaseModel):
    model_config = ConfigDict(extra="forbid")

    title: str = ""
    author: str = ""
    font_name: str = Field("SimSun", min_length=1)
    text: str | None = None
    pages: list[OfdPage] | None = Field(None, min_length=1)
    text_size_mm: FiniteFloat = Field(4.2, ge=1, le=30)
    margin_mm: FiniteFloat = Field(20, ge=0, lt=85)

    @model_validator(mode="after")
    def one_input(self):
        if (self.text is None) == (self.pages is None):
            raise ValueError("Supply either text or structured pages")
        return self


def _root(name, **attrs):
    return etree.Element(f"{{{OFD}}}{name}", attrs, nsmap={"ofd": OFD})


def _sub(parent, name, text=None, **attrs):
    item = etree.SubElement(parent, f"{{{OFD}}}{name}", attrs)
    if text is not None:
        item.text = str(text)
    return item


def _number(value):
    return f"{value:.5f}".rstrip("0").rstrip(".")


def _box(*values):
    return " ".join(_number(value) for value in values)


def _advances(text, size, font):
    if font is not None:
        return [font.getlength(char) * size / font.size for char in text]
    return [0 if unicodedata.combining(char) else size * (
        1 if unicodedata.east_asian_width(char) in ("F", "W") else .58
    ) for char in text]


def _text_pages(spec, font):
    size, margin = spec.text_size_mm, spec.margin_mm
    line_height = size * 1.6
    width = 210 - 2 * margin
    lines_per_page = int((297 - 2 * margin) // line_height)
    lines = []
    for text in spec.text.expandtabs(4).split("\n"):
        text = text.removesuffix("\r")
        start, used = 0, 0
        for index, advance in enumerate(_advances(text, size, font)):
            if used + advance > width and index > start:
                lines.append(text[start:index])
                start, used = index, 0
            used += advance
        lines.append(text[start:])
    return [
        OfdPage(objects=[
            TextObject(text=line, x_mm=margin, y_mm=margin + index * line_height, size_mm=size)
            for index, line in enumerate(lines[start:start + lines_per_page]) if line
        ])
        for start in range(0, len(lines), lines_per_page)
    ]


def _page_content(objects, size, identifiers, font):
    root = _root("Page")
    area = _sub(root, "Area")
    _sub(area, "PhysicalBox", _box(0, 0, *size))
    if objects:
        layer = _sub(_sub(root, "Content"), "Layer", ID=str(next(identifiers)), Type="Body")
        for obj in objects:
            if any(char in obj.text for char in "\r\n\t"):
                raise ValueError("Use separate OFD text objects for different lines")
            advances = _advances(obj.text, obj.size_mm, font)
            width, height = max(.001, sum(advances)), obj.size_mm * 1.25
            if obj.x_mm + width > size[0] + .00001 or obj.y_mm + height > size[1]:
                raise ValueError("An OFD text object's boundary extends outside its page")
            text = _sub(layer, "TextObject", ID=str(next(identifiers)), Font="1", Size=_number(obj.size_mm),
                        Boundary=_box(obj.x_mm, obj.y_mm, width, height))
            attributes = {"X": "0", "Y": _number(obj.size_mm)}
            if len(advances) > 1:
                attributes["DeltaX"] = _box(*advances[:-1])
            _sub(text, "TextCode", obj.text, **attributes)
    return root


def _parts(spec, font_file):
    payloads, font, binary = {}, None, None
    if font_file:
        font_file = Path(font_file)
        if font_file.suffix.lower() not in {".ttf", ".otf"}:
            raise ValueError("Supply a TrueType or OpenType font")
        binary = font_file.read_bytes()
        from io import BytesIO

        font = ImageFont.truetype(BytesIO(binary), 256)
    pages = _text_pages(spec, font) if spec.text is not None else spec.pages
    doc_digest = hashlib.sha256(canonical_json(spec.model_dump(mode="json")).encode("utf-8"))
    if binary:
        doc_digest.update(binary)
    root = _root("OFD", Version="1.0", DocType="OFD")
    body = _sub(root, "DocBody")
    info = _sub(body, "DocInfo")
    _sub(info, "DocID", doc_digest.hexdigest()[:32].upper())
    if spec.title:
        _sub(info, "Title", spec.title)
    if spec.author:
        _sub(info, "Author", spec.author)
    _sub(info, "Creator", "WPS Local Core")
    _sub(body, "DocRoot", "Doc_0/Document.xml")
    payloads["OFD.xml"] = xml_bytes(root)

    doc = _root("Document")
    common = _sub(doc, "CommonData")
    maximum = _sub(common, "MaxUnitID")
    _sub(_sub(common, "PageArea"), "PhysicalBox", _box(0, 0, pages[0].width_mm, pages[0].height_mm))
    _sub(common, "PublicRes", "PublicRes.xml")
    entries = _sub(doc, "Pages")
    identifiers = count(2)
    for index, page in enumerate(pages):
        location = f"Pages/Page_{index}/Content.xml"
        _sub(entries, "Page", ID=str(next(identifiers)), BaseLoc=location)
        page_xml = _page_content(page.objects, (page.width_mm, page.height_mm), identifiers, font)
        payloads[f"Doc_0/{location}"] = xml_bytes(page_xml)
    maximum.text = str(next(identifiers) - 1)
    payloads["Doc_0/Document.xml"] = xml_bytes(doc)

    resources = _root("Res", BaseLoc="Res")
    font_node = _sub(_sub(resources, "Fonts"), "Font", ID="1", FontName=spec.font_name)
    if binary:
        filename = "Font" + font_file.suffix.lower()
        _sub(font_node, "FontFile", filename)
        payloads[f"Doc_0/Res/{filename}"] = binary
    payloads["Doc_0/PublicRes.xml"] = xml_bytes(resources)
    return payloads


def inspect_and_verify_ofd(path):
    report = inspect_ofd(path)
    report["ok"] = report["structural_valid"]
    report["page_count"] = sum(len(item["pages"]) for item in report["documents"])
    return report


def create_ofd(output, spec: OfdDocument, *, font_file=None):
    """Write deterministic UTF-8 XML and fixed ZIP metadata, then independently reopen."""
    payloads = _parts(spec, font_file)
    with new_output(output) as candidate:
        with ZipFile(candidate, "w", allowZip64=True) as archive:
            for name in ("OFD.xml", *sorted(set(payloads) - {"OFD.xml"})):
                item = ZipInfo(name, (1980, 1, 1, 0, 0, 0))
                item.compress_type = ZIP_DEFLATED
                item.create_system = 3
                item.external_attr = 0o100644 << 16
                archive.writestr(item, payloads[name])
        report = inspect_and_verify_ofd(candidate)
        if not report["ok"]:
            raise ValueError(f"OFD readback failed: {report['issues']}")
    report["path"] = str(output)
    return report
