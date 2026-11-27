# SPDX-License-Identifier: Apache-2.0
"""Geometry-based slide diagnostics and slide image contact sheets."""

from functools import lru_cache
from io import BytesIO
from itertools import combinations
import math
from pathlib import Path
import unicodedata

from PIL import Image, ImageDraw, ImageFont, ImageOps
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pydantic import BaseModel, ConfigDict, Field, FiniteFloat

from core.package_edit import new_output
from ._package import A


class LayoutOptions(BaseModel):
    model_config = ConfigDict(extra="forbid")

    font_size_pt: FiniteFloat = Field(18, ge=1, le=200)
    line_height: FiniteFloat = Field(1.15, ge=1, le=3)
    overlap_fraction: FiniteFloat = Field(.15, gt=0, le=1)
    tolerance_pt: FiniteFloat = Field(1, ge=0, le=20)
    ignored_shapes: list[str] = Field(default_factory=list)
    background_shapes: list[str] = Field(default_factory=list)
    allowed_overlaps: list[tuple[str, str]] = Field(default_factory=list)


def _xml_size(elements, level):
    for root in elements:
        if root is None:
            continue
        nodes = root.xpath(f".//a:lstStyle/a:lvl{level + 1}pPr/a:defRPr[@sz]")
        if nodes:
            return int(nodes[0].get("sz")) / 100
    return None


def _inherited_size(shape, slide, level, default):
    elements = [shape._element]
    if shape.is_placeholder:
        index = shape.placeholder_format.idx
        placeholder = slide.slide_layout.placeholders.get(idx=index)
        if placeholder is not None:
            elements.append(placeholder._element)
        size = _xml_size(elements, level)
        if size is not None:
            return size
        role = "titleStyle" if shape.placeholder_format.type.name in ("TITLE", "CENTER_TITLE") else "bodyStyle"
        nodes = slide.slide_layout.slide_master._element.xpath(
            f"./p:txStyles/p:{role}/a:lvl{level + 1}pPr/a:defRPr[@sz]"
        )
        if nodes:
            return int(nodes[0].get("sz")) / 100
    return _xml_size(elements, level) or default


def _glyph_width(char, size):
    category = unicodedata.category(char)
    if category in ("Mn", "Me", "Cf"):
        return 0
    if char == "\t":
        return size * 1.2
    if unicodedata.east_asian_width(char) in ("W", "F"):
        return size
    if char.isspace() or char in "ilI.,'!:|":
        return size * .3
    if char in "mwMW@":
        return size * .85
    return size * (.64 if char.isupper() else .54)


@lru_cache(maxsize=64)
def _font(path, size):
    return ImageFont.truetype(path, max(1, round(size * 4)))


def _measure(shape, slide, options, font_file):
    frame = shape.text_frame
    available_width = max(0, shape.width.pt - frame.margin_left.pt - frame.margin_right.pt)
    available_height = max(0, shape.height.pt - frame.margin_top.pt - frame.margin_bottom.pt)
    height, max_width, lines = 0, 0, 0
    for paragraph in frame.paragraphs:
        default = paragraph.font.size
        default = default.pt if default is not None else _inherited_size(shape, slide, paragraph.level, options.font_size_pt)
        spacing = paragraph.line_spacing
        line_width, max_size = 0, 0

        def end_line():
            nonlocal height, max_width, lines, line_width, max_size
            line_size = max_size or default
            height += spacing.pt if hasattr(spacing, "pt") else line_size * (spacing or options.line_height)
            max_width = max(max_width, line_width)
            lines += 1
            line_width, max_size = 0, 0

        # A soft break is stored as a:br between runs, rather than in a run.
        sizes = iter((run.font.size.pt if run.font.size is not None else default) for run in paragraph.runs)
        for node in paragraph._p:
            tag = node.tag.rsplit("}", 1)[-1]
            if tag == "br":
                end_line()
                continue
            if tag not in {"r", "fld"}:
                continue
            size = next(sizes, default) if tag == "r" else default
            font = _font(str(font_file), size) if font_file else None
            text = "".join(item.text or "" for item in node.findall(f"{{{A}}}t"))
            for char in text:
                width = font.getlength(char) / 4 if font is not None else _glyph_width(char, size)
                if frame.word_wrap is not False and line_width and line_width + width > available_width:
                    end_line()
                max_size = max(max_size, size)
                line_width += width
        end_line()
        for value in (paragraph.space_before, paragraph.space_after):
            if value:
                height += value.pt
    return {"available_pt": [round(available_width, 2), round(available_height, 2)],
            "estimated_pt": [round(max_width, 2), round(height, 2)], "estimated_lines": lines}


def _rect(shape):
    x, y, width, height = (getattr(shape, key).pt for key in ("left", "top", "width", "height"))
    angle = math.radians(shape.rotation or 0)
    wide = width * abs(math.cos(angle)) + height * abs(math.sin(angle))
    high = width * abs(math.sin(angle)) + height * abs(math.cos(angle))
    return x + (width - wide) / 2, y + (height - high) / 2, wide, high


def _intersection(a, b):
    left, top = max(a[0], b[0]), max(a[1], b[1])
    right = min(a[0] + a[2], b[0] + b[2])
    bottom = min(a[1] + a[3], b[1] + b[3])
    return max(0, right - left), max(0, bottom - top)


def _group_text(group):
    for shape in group.shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _group_text(shape)
        elif shape.has_text_frame and shape.text_frame.text.strip() and shape.width is not None and shape.height is not None:
            yield shape


def layout_drc(path, *, options=None, slide=None, font_file=None):
    options = options or LayoutOptions()
    deck = Presentation(path)
    if slide is not None and not 1 <= slide <= len(deck.slides):
        raise ValueError(f"Slide index must be in 1..{len(deck.slides)}")
    canvas = deck.slide_width.pt, deck.slide_height.pt
    cases = [(slide, deck.slides[slide - 1])] if slide else enumerate(deck.slides, 1)
    allowed = {tuple(sorted(pair)) for pair in options.allowed_overlaps}
    findings, inventory = [], []
    tolerance = options.tolerance_pt
    for page, current in cases:
        foreground, count = [], 0
        for index, shape in enumerate(current.shapes):
            name = shape.name
            if name in options.ignored_shapes:
                continue
            has_text = shape.has_text_frame and bool(shape.text_frame.text.strip())
            if shape.is_placeholder and not (has_text or shape.has_chart or shape.has_table or
                                             shape.shape_type == MSO_SHAPE_TYPE.PICTURE):
                props = shape._element.xpath(".//a:blip")
                if not props:
                    continue
            if any(getattr(shape, key) is None for key in ("left", "top", "width", "height")):
                findings.append({"code": "GEOMETRY_UNRESOLVED", "slide": page, "shape": name, "shape_id": shape.shape_id})
                continue
            bounds = _rect(shape)
            x, y, width, height = bounds
            item = {"shape": name, "shape_id": shape.shape_id, "bounds_pt": [round(value, 2) for value in bounds]}
            if x < -tolerance or y < -tolerance or x + width > canvas[0] + tolerance or y + height > canvas[1] + tolerance:
                findings.append({"code": "OFF_CANVAS", "slide": page, **item})
            text_shapes = _group_text(shape) if shape.shape_type == MSO_SHAPE_TYPE.GROUP else [shape] if has_text else []
            for text_shape in text_shapes:
                if text_shape.name in options.ignored_shapes:
                    continue
                measure = _measure(text_shape, current, options, font_file)
                if any(estimate > maximum + tolerance for estimate, maximum in zip(measure["estimated_pt"], measure["available_pt"])):
                    subject = item if text_shape is shape else {
                        "shape": text_shape.name, "shape_id": text_shape.shape_id, "group": name,
                    }
                    findings.append({"code": "TEXT_OVERFLOW", "slide": page, **subject, **measure})
            auto_background = (
                index == 0 and not has_text and shape.shape_type in {MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.PICTURE}
                and width >= canvas[0] * .97 and height >= canvas[1] * .97 and abs(x) < canvas[0] * .03
                and abs(y) < canvas[1] * .03
            )
            if name not in options.background_shapes and not auto_background:
                if shape.shape_type != MSO_SHAPE_TYPE.LINE:
                    foreground.append((bounds, item))
            count += 1
        for (a, lower), (b, upper) in combinations(foreground, 2):
            if tuple(sorted((lower["shape"], upper["shape"]))) in allowed:
                continue
            w, h = _intersection(a, b)
            smaller = min(a[2] * a[3], b[2] * b[3])
            if smaller > 0 and w > tolerance and h > tolerance and w * h / smaller >= options.overlap_fraction:
                findings.append({"code": "FOREGROUND_OVERLAP", "slide": page, "lower": lower, "upper": upper,
                                 "fraction_of_smaller": round(w * h / smaller, 3)})
        inventory.append({"slide": page, "checked_shapes": count})
    return {"ok": not findings, "issues": findings, "slides": inventory, "canvas_pt": list(canvas),
            "text_method": "font_metrics_geometry" if font_file else "estimated_glyph_geometry"}


def contact_sheet(images, *, columns=3, thumb_width=320, start_page=1):
    """Compose already-rendered pages and retain the supplied order and page numbering."""
    if not images or not 1 <= columns <= 8 or not 120 <= thumb_width <= 960 or start_page < 1:
        raise ValueError("Supply page images, 1–8 columns, thumbnail width 120–960, and a positive start page")
    pad, label = 12, 24
    columns = min(columns, len(images))
    thumb_height = math.ceil(thumb_width * .75)
    rows = math.ceil(len(images) / columns)
    size = (columns * (thumb_width + pad) + pad, rows * (thumb_height + pad + label) + pad)
    if math.prod(size) > 40_000_000:
        raise ValueError("The contact sheet exceeds 40 million pixels")
    result = Image.new("RGB", size, "#f2f4f7")
    draw = ImageDraw.Draw(result)
    for index, filename in enumerate(images):
        column, row = index % columns, index // columns
        x, y = pad + column * (thumb_width + pad), pad + row * (thumb_height + label + pad)
        draw.rectangle((x, y, x + thumb_width - 1, y + thumb_height - 1), fill="white")
        with Image.open(filename) as frame:
            if frame.format != "PNG":
                raise ValueError(f"Expected a rendered PNG: {filename}")
            image = ImageOps.contain(frame.convert("RGBA"), (thumb_width, thumb_height), Image.Resampling.LANCZOS)
            result.paste(image, (x + (thumb_width - image.width) // 2, y + (thumb_height - image.height) // 2), image)
        draw.text((x + 2, y + thumb_height + 6), f"Slide {start_page + index}", fill="#182539",
                  font=ImageFont.load_default())
    return result


def contact_sheet_png(images, **options):
    memory = BytesIO()
    contact_sheet(images, **options).save(memory, format="PNG")
    return memory.getvalue()


def save_contact_sheet(output, images, **options):
    if Path(output).suffix.lower() != ".png":
        raise ValueError("A contact sheet must use .png")
    sheet = contact_sheet(images, **options)
    with new_output(output) as stage:
        sheet.save(stage, format="PNG")
        with Image.open(stage) as image:
            image.verify()
    return {"pages": len(images), "pixels": list(sheet.size)}
