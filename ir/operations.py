# SPDX-License-Identifier: Apache-2.0
"""The Phase 1 operation catalog and its exact parameter models."""

from dataclasses import dataclass
from pathlib import Path
from typing import Callable

from pydantic import BaseModel, ConfigDict, Field

from ofd.ofd_engine import OfdDocument, create_ofd
from presentation.layout_drc import save_contact_sheet
from presentation.oxml_animations import AnimationStep, Morph, apply_animations, copy_slide_objects
from presentation.oxml_charts_masters import ComboChart, SlideLink, add_combo_chart, set_navigation
from spreadsheet.com_et import export_et, refresh_workbook
from spreadsheet.oxml_et import RangeWrite, SheetSpec, consolidate_workbooks, create_workbook, edit_workbook, split_workbook
from writer.com_writer import refresh_writer
from writer.official_doc import OfficialDocument, ThesisDocument, create_official_doc, create_thesis
from writer.oxml_writer import WriterEdit, edit_writer


class Params(BaseModel):
    model_config = ConfigDict(extra="forbid")


class Destination(Params):
    output: Path


class SavedCopy(Destination):
    source: Path


class Official(Destination):
    spec: OfficialDocument


class Thesis(Destination):
    spec: ThesisDocument


class EditWriter(SavedCopy):
    edits: list[WriterEdit] = Field(min_length=1)


class ExportWriter(SavedCopy):
    timeout: float = Field(30, gt=0, le=300)
    fallback_ofd: bool = False


class NewEt(Destination):
    sheets: list[SheetSpec] = Field(min_length=1)


class EditEt(SavedCopy):
    writes: list[RangeWrite] = Field(min_length=1)


class RefreshEt(SavedCopy):
    writes: list[RangeWrite] = Field(default_factory=list)
    block_rows: int = Field(2000, ge=1, le=10_000)
    refresh_pivots: bool = False


class ExportEt(SavedCopy):
    sheet: str | None = None
    chart: str | int | None = None


class WorkbookSheet(Params):
    source: Path
    sheet: str


class Consolidate(Destination):
    sources: list[WorkbookSheet] = Field(min_length=1)
    output_sheet: str = "Consolidated"
    common_header: bool = True


class Split(Params):
    source: Path
    outputs: dict[str, Path] = Field(min_length=1)


class SlideEdit(SavedCopy):
    slide: int = Field(ge=1)


class Animate(SlideEdit):
    steps: list[AnimationStep] = Field(default_factory=list, max_length=500)
    morph: Morph | None = None


class CopySlide(SlideEdit):
    copy_source: Path
    copy_slide: int = Field(ge=1)
    shapes: list[str] = Field(default_factory=list)
    shape_map: dict[str, str] = Field(default_factory=dict)
    slide_map: dict[int, int] = Field(default_factory=dict)
    copy_timing: bool = True


class Chart(SlideEdit):
    spec: ComboChart


class Navigation(SavedCopy):
    links: list[SlideLink] = Field(min_length=1)


class ContactSheet(Destination):
    images: list[Path] = Field(min_length=1)
    columns: int = Field(3, ge=1, le=8)
    thumb_width: int = Field(320, ge=120, le=960)
    start_page: int = Field(1, ge=1)


class Ofd(Destination):
    spec: OfdDocument
    font_file: Path | None = None


def _docx(output, create, spec):
    if output.suffix.lower() != ".docx":
        raise ValueError("New Writer documents must use .docx")
    return create(output, spec)


def _ofd(params):
    if params.output.suffix.lower() != ".ofd":
        raise ValueError("An OFD document must use .ofd")
    result = create_ofd(params.output, params.spec, font_file=params.font_file)
    return {"format": "ofd", "ok": result["ok"], "page_count": result["page_count"],
            "signature_presence": result["signatures"]["presence"]}


@dataclass(frozen=True)
class Route:
    schema: type[Params]
    description: str
    description_zh: str
    perform: Callable[[Params], dict]
    native: bool = False


ROUTES = {
    "writer.create_official": Route(Official, "Create an editable GB/T 9704-2012 official document.",
                                    "按 GB/T 9704-2012 生成红头公文",
                                    lambda p: _docx(p.output, create_official_doc, p.spec)),
    "writer.create_thesis": Route(Thesis, "Create a thesis with TOC, captions, references, and OMML.",
                                  "生成带目录、题注、交叉引用与原生公式的论文",
                                  lambda p: _docx(p.output, create_thesis, p.spec)),
    "writer.edit": Route(EditWriter, "Edit paragraphs, styles, bookmarks, equations or repeat headers.",
                         "局部精编段落、样式、书签、公式和跨页表头",
                         lambda p: edit_writer(p.source, p.output, p.edits)),
    "writer.refresh_export": Route(ExportWriter, "Refresh local fields and export a paginated DOCX, PDF or OFD.",
                                   "原生更新目录与域，等待排版收敛并导出",
                                   lambda p: refresh_writer(p.source, p.output, timeout=p.timeout,
                                                            fallback_ofd=p.fallback_ofd), True),
    "et.create": Route(NewEt, "Stream rows from inline data, CSV or JSON into a new report.",
                       "批量建表，支持 CSV/JSON、前导零、日期、条件格式与图表",
                       lambda p: create_workbook(p.output, p.sheets)),
    "et.edit": Route(EditEt, "Write ranges in a saved workbook and retain surrounding OPC parts.",
                     "局部批写既有工作簿并保留未知部件",
                     lambda p: edit_workbook(p.source, p.output, p.writes)),
    "et.consolidate": Route(Consolidate, "Append saved values from multiple workbooks.",
                            "多工作簿按表头汇总已保存的值",
                            lambda p: consolidate_workbooks([(x.source, x.sheet) for x in p.sources], p.output,
                                                            output_sheet=p.output_sheet, common_header=p.common_header)),
    "et.split": Route(Split, "Save selected worksheets' values to separate XLSX files.",
                      "拆分工作表并分别导出已保存的值",
                      lambda p: split_workbook(p.source, p.outputs)),
    "et.recalculate": Route(RefreshEt, "Write native SAFEARRAY blocks, recalculate, and optionally refresh pivots.",
                             "原生分块二维读写、全量重算和透视缓存刷新",
                             lambda p: refresh_workbook(p.source, p.output, writes=p.writes,
                                                        block_rows=p.block_rows, refresh_pivots=p.refresh_pivots), True),
    "et.export": Route(ExportEt, "Export ET Markdown or a chart PNG using the native host.",
                        "原生导出表格 Markdown 或图表 PNG",
                        lambda p: export_et(p.source, p.output, sheet=p.sheet, chart=p.chart), True),
    "wpp.animate": Route(Animate, "Compile saved event animations, shape triggers, and Morph.",
                          "编译点击/并行/依次动画、触发器与平滑切换",
                          lambda p: apply_animations(p.source, p.output, p.slide, steps=p.steps, morph=p.morph)),
    "wpp.copy_objects": Route(CopySlide, "Copy shapes, timing, and relationships across slides or decks.",
                                "跨页和跨稿复制对象、动画及其关系",
                                lambda p: copy_slide_objects(p.source, p.output, p.slide, copy_source=p.copy_source,
                                                             copy_slide=p.copy_slide, shapes=p.shapes, shape_map=p.shape_map,
                                                             slide_map=p.slide_map, copy_timing=p.copy_timing)),
    "wpp.combo_chart": Route(Chart, "Add an editable dual-axis column/line chart with its embedded workbook.",
                              "插入同步内嵌工作簿的双轴柱线图",
                              lambda p: add_combo_chart(p.source, p.output, p.slide, p.spec)),
    "wpp.navigation": Route(Navigation, "Link slide shapes to destination and return slides.",
                             "建立跨幻灯片跳转与返回导航",
                             lambda p: set_navigation(p.source, p.output, p.links)),
    "wpp.contact_sheet": Route(ContactSheet, "Assemble rendered page PNGs into a labeled contact sheet.",
                                "将已渲染的幻灯片 PNG 拼成带页码的接触表",
                                lambda p: save_contact_sheet(p.output, p.images, columns=p.columns,
                                                             thumb_width=p.thumb_width, start_page=p.start_page)),
    "ofd.create": Route(Ofd, "Generate a deterministic GB/T 33190-2016 text or structured OFD.",
                         "生成确定性的国标 OFD 纯文本或结构化页面", _ofd),
}


def discover(*, query="", component=None, operation=None, offset=0, limit=12, language="zh"):
    def summary(name, route):
        return {"op": name, "component": name.split(".")[0], "native_host": route.native,
                "description": route.description_zh if language == "zh" else route.description}

    if operation:
        if operation not in ROUTES:
            raise ValueError(f"Unknown operation: {operation}")
        route = ROUTES[operation]
        return summary(operation, route) | {"params_schema": route.schema.model_json_schema()}
    if component is not None and component not in {name.split(".")[0] for name in ROUTES}:
        raise ValueError("Choose writer, et, wpp or ofd")
    if not 1 <= limit <= 50 or offset < 0:
        raise ValueError("Use offset >= 0 and limit between 1 and 50")
    tokens = query.casefold().split()
    found = [summary(name, route) for name, route in ROUTES.items()
             if (component is None or name.startswith(component + "."))
             and all(word in f"{name} {route.description} {route.description_zh}".casefold() for word in tokens)]
    return {"operations": found[offset:offset + limit], "total": len(found),
            "next_offset": offset + limit if offset + limit < len(found) else None}
