# SPDX-License-Identifier: Apache-2.0
"""Generate editable GB/T 9704-2012 office documents and thesis drafts."""

from __future__ import annotations

from typing import Annotated, Literal

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor
from lxml import etree
from pydantic import BaseModel, ConfigDict, Field, FiniteFloat, StringConstraints, model_validator

from core.package_edit import new_output


Name = Annotated[str, StringConstraints(pattern=r"^[A-Za-z_][A-Za-z_0-9]{0,39}$")]
Title = Annotated[str, StringConstraints(strip_whitespace=True, min_length=1)]
Positive = Annotated[FiniteFloat, Field(gt=0)]


class Model(BaseModel):
    model_config = ConfigDict(extra="forbid")


class PageTemplate(Model):
    page_width_mm: Positive = 210
    page_height_mm: Positive = 297
    top_mm: Positive = 37
    bottom_mm: Positive = 35
    left_mm: Positive = 28
    right_mm: Positive = 26
    body_font: Title = "仿宋"
    body_pt: Positive = 16
    title_font: Title = "方正小标宋简体"
    title_pt: Positive = 22
    heading_font: Title = "黑体"
    subheading_font: Title = "楷体"
    footer_font: Title = "宋体"
    footer_pt: Positive = 14
    lines: int = Field(22, ge=1, le=100)
    characters: int = Field(28, ge=1, le=100)

    @property
    def width(self):
        return self.page_width_mm - self.left_mm - self.right_mm

    @property
    def height(self):
        return self.page_height_mm - self.top_mm - self.bottom_mm

    @model_validator(mode="after")
    def validate_page(self):
        if self.width <= 0 or self.height <= 0:
            raise ValueError("Page margins leave no text area")
        return self


class GB9704Template(PageTemplate):
    letterhead_color: str = Field("C00000", pattern=r"^[0-9A-Fa-f]{6}$")
    letterhead_pt: Positive = 32
    letterhead_top_mm: FiniteFloat = Field(35, ge=0)
    letterhead_suffix: str = "文件"
    rule_gap_mm: Positive = 4
    even_odd_page_numbers: bool = True


class ThesisTemplate(PageTemplate):
    top_mm: Positive = 25.4
    bottom_mm: Positive = 25.4
    left_mm: Positive = 30
    right_mm: Positive = 25.4
    body_font: Title = "宋体"
    body_pt: Positive = 12
    title_font: Title = "黑体"
    footer_pt: Positive = 10.5
    lines: int = Field(32, ge=1, le=100)
    characters: int = Field(40, ge=1, le=100)


class MathNode(Model):
    kind: Literal["row", "fraction", "superscript", "subscript", "subsup", "sqrt", "root"]
    args: list[str | MathNode]

    @model_validator(mode="after")
    def validate_arity(self):
        count = {"fraction": 2, "superscript": 2, "subscript": 2, "subsup": 3, "sqrt": 1, "root": 2}
        if not self.args or (self.kind in count and len(self.args) != count[self.kind]):
            raise ValueError(f"Invalid argument count for {self.kind}")
        return self


class ParagraphBlock(Model):
    kind: Literal["paragraph"] = "paragraph"
    text: str
    level: int = Field(0, ge=0, le=4)
    bookmark: Name | None = None


class TableBlock(Model):
    kind: Literal["table"]
    rows: list[list[str]] = Field(min_length=1)
    header_rows: int = Field(1, ge=1)
    caption: str | None = None
    bookmark: Name | None = None

    @model_validator(mode="after")
    def validate_table(self):
        columns = len(self.rows[0])
        if not columns or any(len(row) != columns for row in self.rows) or self.header_rows > len(self.rows):
            raise ValueError("Supply a rectangular table and valid header row count")
        return self


class MathBlock(Model):
    kind: Literal["math"]
    expression: str | MathNode
    bookmark: Name | None = None


class CaptionBlock(Model):
    kind: Literal["caption"]
    label: Literal["Figure", "Table", "Equation"]
    text: str
    bookmark: Name | None = None


class ReferenceBlock(Model):
    kind: Literal["reference"]
    target: Name
    prefix: str = ""
    suffix: str = ""
    field: Literal["REF", "PAGEREF"] = "REF"


Block = Annotated[
    ParagraphBlock | TableBlock | MathBlock | CaptionBlock | ReferenceBlock,
    Field(discriminator="kind"),
]


class OfficialDocument(Model):
    organization: Title
    document_number: Title
    title: Title
    recipients: Title
    body: list[Block] = Field(min_length=1)
    signatory: Title
    date: Title
    template: GB9704Template = Field(default_factory=GB9704Template)


class ThesisSection(Model):
    title: Title
    body: list[Block]
    odd_header: str | None = None
    even_header: str | None = None


class ThesisDocument(Model):
    title: Title
    author: str = ""
    institution: str = ""
    sections: list[ThesisSection] = Field(min_length=1)
    template: ThesisTemplate = Field(default_factory=ThesisTemplate)


def node(tag, **attributes):
    item = OxmlElement(tag)
    namespace = tag.split(":")[0]
    for key, value in attributes.items():
        item.set(qn(f"{namespace}:{key}"), str(value))
    return item


def append_field(paragraph, instruction, result=""):
    run = paragraph.add_run()
    run._r.append(node("w:fldChar", fldCharType="begin"))
    instruction_node = node("w:instrText")
    instruction_node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    instruction_node.text = f" {instruction} "
    run._r.append(instruction_node)
    run._r.append(node("w:fldChar", fldCharType="separate"))
    if result:
        paragraph.add_run(result)
    paragraph.add_run()._r.append(node("w:fldChar", fldCharType="end"))


def make_math(expression):
    """Make a native OMML tree. Strings are literal math runs."""
    root = node("m:oMath")

    def write(parent, value):
        if isinstance(value, str):
            run = node("m:r")
            text = node("m:t")
            if value[:1].isspace() or value[-1:].isspace():
                text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
            text.text = value
            run.append(text)
            parent.append(run)
            return
        if value.kind == "row":
            for item in value.args:
                write(parent, item)
            return
        tag, parts = {
            "fraction": ("f", ("num", "den")),
            "superscript": ("sSup", ("e", "sup")),
            "subscript": ("sSub", ("e", "sub")),
            "subsup": ("sSubSup", ("e", "sub", "sup")),
            "sqrt": ("rad", ("e",)),
            "root": ("rad", ("deg", "e")),
        }[value.kind]
        structure = node("m:" + tag)
        if value.kind == "sqrt":
            props = node("m:radPr")
            props.append(node("m:degHide", val=1))
            structure.extend((props, node("m:deg")))
        for name, item in zip(parts, value.args):
            child = node("m:" + name)
            write(child, item)
            structure.append(child)
        parent.append(structure)

    write(root, expression)
    return root


def _font(style, name, size, color=None):
    style.font.name = name
    style.font.size = Pt(size)
    style.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), name)
    if color:
        style.font.color.rgb = RGBColor.from_string(color.upper())


def _style(document, name, font, size, *, alignment=None, indent=None, color=None):
    style = document.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
    style.base_style = document.styles["Normal"]
    _font(style, font, size, color)
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(0)
    style.paragraph_format.alignment = alignment
    if indent is not None:
        style.paragraph_format.first_line_indent = Pt(indent)
    return style


def _section(section, template):
    for field, value in (
        ("page_width", template.page_width_mm), ("page_height", template.page_height_mm),
        ("top_margin", template.top_mm), ("bottom_margin", template.bottom_mm),
        ("left_margin", template.left_mm), ("right_margin", template.right_mm),
    ):
        setattr(section, field, Mm(value))
    grid = section._sectPr.find(qn("w:docGrid"))
    if grid is None:
        grid = node("w:docGrid")
        section._sectPr.append(grid)
    grid.set(qn("w:type"), "linesAndChars")
    grid.set(qn("w:linePitch"), str(round(Mm(template.height / template.lines).twips)))
    char_space = round((Mm(template.width / template.characters).pt - template.body_pt) * 4096)
    grid.set(qn("w:charSpace"), str(char_space))


def _base_document(template, prefix):
    document = Document()
    normal = document.styles["Normal"]
    _font(normal, template.body_font, template.body_pt)
    normal.paragraph_format.space_after = Pt(0)
    normal.paragraph_format.line_spacing = 1.0
    properties = document.styles.element.find(qn("w:docDefaults"))
    if properties is not None:
        default_size = properties.find(f"./{qn('w:rPrDefault')}/{qn('w:rPr')}/{qn('w:sz')}")
        if default_size is not None:
            default_size.set(qn("w:val"), str(round(template.body_pt * 2)))
    _section(document.sections[0], template)
    _style(document, prefix + "Body", template.body_font, template.body_pt, indent=2 * template.body_pt)
    title = _style(document, prefix + "Title", template.title_font, template.title_pt, alignment=Align.CENTER)
    title.paragraph_format.keep_with_next = True
    _style(document, prefix + "Caption", template.footer_font, template.footer_pt, alignment=Align.CENTER)
    _style(document, prefix + "Equation", template.body_font, template.body_pt, alignment=Align.CENTER)
    _style(document, prefix + "PageNumber", template.footer_font, template.footer_pt)
    for level in range(1, 5):
        font = {1: template.heading_font, 2: template.subheading_font}.get(level, template.body_font)
        heading = _style(document, f"{prefix}Heading{level}", font, template.body_pt,
                         indent=2 * template.body_pt if prefix == "Official" else 0)
        heading.paragraph_format.keep_with_next = True
        heading.element.get_or_add_pPr().append(node("w:outlineLvl", val=level - 1))
    settings = document.settings.element
    old = settings.find(qn("w:updateFields"))
    if old is None:
        settings.insert_element_before(node("w:updateFields", val="true"), "w:compat", "w:rsids")
    else:
        old.set(qn("w:val"), "true")
    return document


def _numbering(document, template):
    numbering = document.part.numbering_part.element
    existing = numbering.findall(qn("w:abstractNum"))
    abstract_id = max((int(n.get(qn("w:abstractNumId"))) for n in existing), default=-1) + 1
    abstract = node("w:abstractNum", abstractNumId=abstract_id)
    abstract.append(node("w:multiLevelType", val="multilevel"))
    for index, (kind, label) in enumerate(
        (("chineseCounting", "%1、"), ("chineseCounting", "（%2）"), ("decimal", "%3."), ("decimal", "（%4）"))
    ):
        level = node("w:lvl", ilvl=index)
        level.extend((node("w:start", val=1), node("w:numFmt", val=kind),
                      node("w:suff", val="nothing"), node("w:lvlText", val=label), node("w:lvlJc", val="left")))
        indent = node("w:pPr")
        indent.append(node("w:ind", firstLine=round(Pt(2 * template.body_pt).twips)))
        level.append(indent)
        abstract.append(level)
    first_num = numbering.find(qn("w:num"))
    if first_num is None:
        numbering.append(abstract)
    else:
        first_num.addprevious(abstract)
    return numbering.add_num(abstract_id).numId


def _footer(section, template, prefix, *, facing=True, dashed=False):
    for kind in ("footer", "even_page_footer") if facing else ("footer",):
        footer = getattr(section, kind)
        footer.is_linked_to_previous = False
        paragraph = footer.paragraphs[0]
        paragraph.style = prefix + "PageNumber"
        odd = kind == "footer"
        paragraph.alignment = (Align.RIGHT if odd else Align.LEFT) if facing else Align.CENTER
        if facing:
            attr = "right_indent" if odd else "left_indent"
            setattr(paragraph.paragraph_format, attr, Pt(template.footer_pt))
        if dashed:
            paragraph.add_run("— ")
        append_field(paragraph, "PAGE", "1")
        if dashed:
            paragraph.add_run(" —")


def _bookmark(paragraph, name, bookmarks):
    if name in bookmarks:
        raise ValueError(f"Duplicate bookmark {name!r}")
    bookmarks.add(name)
    start = node("w:bookmarkStart", id=len(bookmarks), name=name)
    properties = paragraph._p.pPr
    if properties is None:
        paragraph._p.insert(0, start)
    else:
        properties.addnext(start)
    paragraph._p.append(node("w:bookmarkEnd", id=len(bookmarks)))


def _caption(document, prefix, label, title):
    paragraph = document.add_paragraph(style=prefix + "Caption")
    paragraph.add_run({"Figure": "图 ", "Table": "表 ", "Equation": "式 "}[label])
    append_field(paragraph, f"SEQ {label} \\* ARABIC")
    if title:
        paragraph.add_run(" " + title)
    return paragraph


def _write_blocks(document, blocks, prefix, bookmarks, number_id=None):
    for block in blocks:
        if isinstance(block, ParagraphBlock):
            style = f"Heading{block.level}" if block.level else "Body"
            paragraph = document.add_paragraph(block.text, style=prefix + style)
            if number_id is not None and block.level:
                numbering = paragraph._p.get_or_add_pPr().get_or_add_numPr()
                numbering.get_or_add_ilvl().val = block.level - 1
                numbering.get_or_add_numId().val = number_id
        elif isinstance(block, TableBlock):
            paragraph = _caption(document, prefix, "Table", block.caption or "") if block.caption or block.bookmark else None
            if paragraph is not None:
                paragraph.paragraph_format.keep_with_next = True
            table = document.add_table(rows=len(block.rows), cols=len(block.rows[0]))
            table.style = "Table Grid"
            for index, (row, values) in enumerate(zip(table.rows, block.rows)):
                if index < block.header_rows:
                    row._tr.get_or_add_trPr().append(node("w:tblHeader", val="true"))
                for cell, value in zip(row.cells, values):
                    cell.paragraphs[0].add_run(value)
        elif isinstance(block, MathBlock):
            paragraph = document.add_paragraph(style=prefix + "Equation")
            display = node("m:oMathPara")
            display.append(make_math(block.expression))
            paragraph._p.append(display)
        elif isinstance(block, CaptionBlock):
            paragraph = _caption(document, prefix, block.label, block.text)
        else:
            paragraph = document.add_paragraph(block.prefix, style=prefix + "Body")
            append_field(paragraph, f"{block.field} {block.target} \\h")
            if block.suffix:
                paragraph.add_run(block.suffix)
        if name := getattr(block, "bookmark", None):
            _bookmark(paragraph, name, bookmarks)


def create_official_doc(output, spec: OfficialDocument):
    template = spec.template
    document = _base_document(template, "Official")
    document.settings.odd_and_even_pages_header_footer = template.even_odd_page_numbers
    document.core_properties.title = spec.title
    color = template.letterhead_color
    letterhead = _style(document, "OfficialLetterhead", template.title_font, template.letterhead_pt,
                        alignment=Align.CENTER, color=color)
    letterhead.paragraph_format.space_before = Mm(template.letterhead_top_mm)
    letterhead.paragraph_format.space_after = Mm(12)
    letterhead.paragraph_format.keep_with_next = True
    number = _style(document, "OfficialNumber", template.body_font, template.body_pt, alignment=Align.CENTER)
    number.paragraph_format.space_after = Mm(16)
    number.paragraph_format.keep_with_next = True
    border = node("w:pBdr")
    border.append(node("w:bottom", val="single", color=color.upper(), sz=18,
                       space=min(31, round(Mm(template.rule_gap_mm).pt))))
    number.element.get_or_add_pPr().insert_element_before(border, "w:spacing", "w:ind", "w:jc")
    document.styles["OfficialTitle"].paragraph_format.space_after = Mm(8)
    _style(document, "OfficialRecipients", template.body_font, template.body_pt)
    align = _style(document, "OfficialSignature", template.body_font, template.body_pt, alignment=Align.RIGHT)
    align.paragraph_format.right_indent = Pt(4 * template.body_pt)
    date = _style(document, "OfficialDate", template.body_font, template.body_pt, alignment=Align.RIGHT)
    date.paragraph_format.right_indent = Pt(4 * template.body_pt)
    document.add_paragraph(spec.organization + template.letterhead_suffix, style=letterhead)
    document.add_paragraph(spec.document_number, style=number)
    document.add_paragraph(spec.title, style="OfficialTitle")
    document.add_paragraph(spec.recipients.rstrip("：:") + "：", style="OfficialRecipients")
    _write_blocks(document, spec.body, "Official", set(), _numbering(document, template))
    endorsement = document.add_paragraph(spec.signatory, style=align)
    endorsement.paragraph_format.space_before = Mm(template.height / template.lines)
    endorsement.paragraph_format.keep_with_next = True
    document.add_paragraph(spec.date, style=date)
    section = document.sections[0]
    section.footer_distance = Mm(max(1, template.bottom_mm - 12))
    _footer(section, template, "Official", facing=template.even_odd_page_numbers, dashed=True)
    with new_output(output) as candidate:
        document.save(candidate)
    return {"format": "docx", "template": "GB/T 9704-2012", "title": spec.title}


def create_thesis(output, spec: ThesisDocument):
    template = spec.template
    document = _base_document(template, "Thesis")
    document.core_properties.title = spec.title
    document.core_properties.author = spec.author
    document.settings.odd_and_even_pages_header_footer = True
    _style(document, "ThesisHeader", template.footer_font, template.footer_pt, alignment=Align.CENTER)
    document.add_paragraph(spec.title, style="ThesisTitle")
    for text in (spec.institution, spec.author):
        if text:
            document.add_paragraph(text, style="ThesisCaption")
    toc_title = document.add_paragraph("目次", style="ThesisTitle")
    toc_title.paragraph_format.page_break_before = True
    append_field(document.add_paragraph(style="ThesisBody"), 'TOC \\o "1-4" \\h \\z \\u')
    _footer(document.sections[0], template, "Thesis")
    bookmarks = set()
    for content in spec.sections:
        section = document.add_section()
        _section(section, template)
        for name, text in (("header", content.odd_header), ("even_page_header", content.even_header)):
            header = getattr(section, name)
            header.is_linked_to_previous = False
            paragraph = header.paragraphs[0]
            paragraph.style = "ThesisHeader"
            paragraph.add_run(text if text is not None else (content.title if name == "header" else spec.title))
        _footer(section, template, "Thesis")
        document.add_paragraph(content.title, style="ThesisHeading1")
        _write_blocks(document, content.body, "Thesis", bookmarks)
    with new_output(output) as candidate:
        document.save(candidate)
    return {"format": "docx", "template": "thesis", "title": spec.title, "sections": len(spec.sections)}
