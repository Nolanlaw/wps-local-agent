# SPDX-License-Identifier: Apache-2.0
"""Typed parameters for the saved-file operation catalog."""

from pathlib import Path
from typing import Annotated, Literal

from pydantic import Field, StringConstraints, model_validator

from spreadsheet.extended import Color, Model, SheetOptions
from spreadsheet.oxml_et import RangeWrite
from spreadsheet.tabular import Condition, WorkbookSheet


Index = Annotated[int, Field(ge=1)]
Text = Annotated[str, StringConstraints(min_length=1, max_length=200)]
Author = Annotated[str, StringConstraints(min_length=1, max_length=255)]
Id = Annotated[str, StringConstraints(pattern=r"^-?[0-9]{1,12}$")]
Prefer = Literal["auto", "com", "opc"]
Playback = Literal["automatic", "on_click"]
Emu = Annotated[int, Field(ge=0, le=50_000_000)]
Dimension = Annotated[int, Field(ge=1, le=50_000_000)]
Bounds = tuple[Emu, Emu, Dimension, Dimension]


class Inspect(Model):
    path: Path
    offset: int = Field(0, ge=0)
    limit: int = Field(30, ge=1, le=200)


class InspectSheet(Inspect):
    sheet: Text | None = None


class InspectSlide(Inspect):
    slide: Index | None = None


class InspectSmartArt(Inspect):
    slide: Index = 1
    shape_name: Text | None = None


class InspectAnimation(Model):
    path: Path
    slide: Index = 1


class InspectMasters(Model):
    path: Path
    slide: Index | None = None


class InspectChart(Model):
    path: Path
    slide: Index = 1
    shape_name: Text


class Compare(Model):
    original: Path
    revised: Path
    output: Path
    author: Author = "WPS Core"


class Edit(Model):
    source: Path
    output: Path


class Review(Edit):
    action: Literal["accept", "reject"]
    ids: list[Id] | None = Field(None, min_length=1, max_length=2000)


class AddComment(Edit):
    text: str = Field(min_length=1, max_length=8000)
    author: Author = "WPS Core"
    paragraph: Index | None = None
    reply_to: Id | None = None

    @model_validator(mode="after")
    def require_anchor(self):
        if (self.paragraph is None) == (self.reply_to is None):
            raise ValueError("Supply one of paragraph or reply_to")
        return self


class ResolveComment(Edit):
    comment_id: Id
    resolved: bool = True


class MailMerge(Model):
    source: Path
    data: Path
    output_dir: Path
    prefix: str = Field("merged", pattern=r"^[A-Za-z0-9][A-Za-z0-9_-]{0,79}$")
    strict: bool = True
    max_records: int = Field(5000, ge=1, le=5000)


class Watermark(Edit):
    text: Text
    color: Color = "A0A0A0"
    rotation: int = Field(315, ge=0, le=359)


class DocumentProtection(Edit):
    mode: Literal["none", "readOnly", "comments", "trackedChanges", "forms"]
    recommend_read_only: bool = False


class ConfigureSheet(Edit):
    sheet: Text
    options: SheetOptions
    prefer: Prefer = "auto"


class RoutedWrite(Edit):
    writes: list[RangeWrite] = Field(min_length=1, max_length=256)
    prefer: Prefer = "auto"
    block_rows: int = Field(2000, ge=1, le=10000)


class RoutedExport(Edit):
    sheet: Text | None = None
    prefer: Literal["auto", "com"] = "auto"


class RouteQuery(Model):
    source: Path | None = None
    feature: Literal["create", "layout", "recalculate", "print"]
    prefer: Prefer = "auto"
    extra_cells: int = Field(0, ge=0)
    data: list[Path] = Field(default_factory=list, max_length=32)
    require_native: bool = False


class ConditionalMerge(Model):
    sources: list[WorkbookSheet] = Field(min_length=1, max_length=256)
    output: Path
    output_sheet: str = Field("Consolidated", min_length=1, max_length=31)
    conditions: list[Condition] = Field(default_factory=list, max_length=128)
    match: Literal["all", "any"] = "all"


class SplitColumn(Model):
    source: Path
    sheet: Text
    column: Text
    outputs: dict[str, Path] = Field(min_length=1, max_length=128)
    require_all: bool = True


class Notes(Model):
    slide: Index
    text: str = Field(max_length=50000)


class NotesBatch(Edit):
    notes: list[Notes] = Field(min_length=1, max_length=200)


class SmartArt(Edit):
    slide: Index
    shape_name: Text
    texts: dict[Text, Annotated[str, StringConstraints(max_length=20000)]] = Field(min_length=1, max_length=1000)


class MediaSettings(Edit):
    slide: Index
    shape_name: Text
    playback: Playback = "on_click"


class EmbedMedia(MediaSettings):
    media: Path
    poster: Path | None = None
    bounds_emu: Bounds = (914400, 914400, 3048000, 1714500)


class CopySlide(Edit):
    copy_source: Path
    copy_slide: Index
    position: Index | None = None
    slide_map: dict[Annotated[str, StringConstraints(pattern=r"^[1-9][0-9]{0,5}$")], Index] = Field(
        default_factory=dict, max_length=1000)


class Master(Edit):
    name: Text
    base_master: Index = 1


class Placeholder(Model):
    kind: Literal["title", "ctrTitle", "subTitle", "body", "obj", "pic", "chart", "tbl", "dgm", "media"]
    bounds_emu: Bounds


class Layout(Edit):
    name: Text
    master: Index = 1
    placeholders: list[Placeholder] = Field(default_factory=list, max_length=64)
