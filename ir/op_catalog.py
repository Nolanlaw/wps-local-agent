# SPDX-License-Identifier: Apache-2.0
"""Bilingual saved-file operations and the migration map for legacy commands."""

from dataclasses import dataclass
from functools import lru_cache
import json
from pathlib import Path
from typing import Callable

from pydantic import BaseModel

from core.native_host import HostFailure
from ofd.ofd_engine import inspect_and_verify_ofd
from presentation import deck_parts, document_features
from presentation.oxml_animations import inspect_animations
from presentation.oxml_charts_masters import inspect_combo_chart, inspect_masters
from spreadsheet import extended, tabular
from spreadsheet.com_et import refresh_workbook
from spreadsheet.native_layout import configure_print_native, export_print_pdf
from spreadsheet.oxml_et import edit_workbook, inspect_workbook
from writer import collaboration, review
from writer.oxml_writer import inspect_writer

from . import op_models as model
from .operations import ROUTES as PHASE_ONE, discover as discover_phase_one
from .router import WorkbookFacts, choose_et, workbook_facts, write_facts


@dataclass(frozen=True)
class Operation:
    schema: type[BaseModel]
    perform: Callable
    zh: str
    en: str
    read_only: bool = False
    native_host: bool = False
    context: bool = False


def _member(feature, params, context, *, facts=None, extra_cells=0, size=0,
            native_equivalent=True, require_native=False):
    build, profile = context.et_profile()
    return choose_et(feature, facts=facts or workbook_facts(params.source), build=build, profile=profile,
                     extra_cells=extra_cells, external_bytes=size, prefer=params.prefer,
                     native_equivalent=native_equivalent, require_native=require_native)


def _require_route(route):
    if route["plane"] is None:
        raise HostFailure("ET_ROUTE_UNAVAILABLE", "The requested native ET operation has no eligible route", route=route)
    return route


def _configure(p, context):
    layout_only = p.options.print_layout is not None and not any(
        getattr(p.options, name) for name in ("validations", "clear_validations", "conditional_formats",
                                               "outlines", "protection"))
    layout_only &= all(not (value or "").startswith("&") for value in
                       (p.options.print_layout.header, p.options.print_layout.footer)) if layout_only else False
    route = _require_route(_member("layout", p, context, native_equivalent=layout_only))
    report = (configure_print_native(p.source, p.output, p.sheet, p.options.print_layout) if route["plane"] == "A"
              else extended.configure_workbook(p.source, p.output, p.sheet, p.options))
    return {**report, "route": route}


def _write(p, context):
    cells, size = write_facts(p.writes)
    route = _require_route(_member("recalculate", p, context, extra_cells=cells, size=size))
    report = (refresh_workbook(p.source, p.output, writes=p.writes, block_rows=p.block_rows) if route["plane"] == "A"
              else edit_workbook(p.source, p.output, p.writes))
    return {**report, "route": route}


def _export(p, context):
    route = _require_route(_member("print", p, context, require_native=True))
    return {**export_print_pdf(p.source, p.output, sheet=p.sheet), "route": route}


def _route_query(p, context):
    if p.feature != "create" and p.source is None:
        raise ValueError("Supply the source workbook for this route")
    if any(path.suffix.lower() not in {".csv", ".json"} for path in p.data):
        raise ValueError("An external data file must be CSV or JSON")
    facts = WorkbookFacts() if p.source is None else workbook_facts(p.source)
    return _member(p.feature, p, context, facts=facts, extra_cells=p.extra_cells,
                   size=sum(path.stat().st_size for path in p.data), require_native=p.require_native)


def _mail(p, context):
    results, skipped = [], 0
    for index, (record, filename) in enumerate(zip(context.records, context.destinations), 1):
        context.check_cancel()
        artifact = context.resolve_output(filename)
        prior = context.checkpoint_read(index, artifact)
        if prior is not None:
            report = prior
            skipped += 1
        else:
            report = collaboration.merge_one(p.source, artifact, record, strict=p.strict)
            context.checkpoint_save(index, artifact, report)
        results.append(report)
    return {"records": len(results), "resumed": skipped,
            "placeholders": sum(item["placeholders"] for item in results),
            "content_controls": sum(item["content_controls"] for item in results)}


def ofd_page(data, *, offset=0, limit=30):
    index, documents = 0, []
    for document in data["documents"]:
        pages = []
        for page in document["pages"]:
            if offset <= index < offset + limit:
                text = page["text"]
                pages.append({**page, "text": text[:2000], "text_chars": len(text), "index": index + 1})
            index += 1
        documents.append({**document, "pages": pages, "page_count": len(document["pages"]),
                          "templates": [{**item, "text": item["text"][:500]} for item in document["templates"]]})
    return {**data, "documents": documents, "text": data["text"][:2000], "text_chars": len(data["text"]),
            "next_offset": offset + limit if index > offset + limit else None}


def ofd_window(path, *, offset=0, limit=30):
    return ofd_page(inspect_and_verify_ofd(path), offset=offset, limit=limit)


def _call(function, **rename):
    def invoke(params):
        values = {rename.get(key, key): value for key, value in params}
        return function(**values)
    return invoke


def _read(schema, function, zh, en):
    return Operation(schema, _call(function), zh, en, read_only=True)


def _creation(p):
    report = PHASE_ONE["et.create"].perform(p)
    return {**report, "route": choose_et("create", extra_cells=report["cells"])}


def _phase_one():
    values = {}
    for lang in ("zh", "en"):
        values[lang] = {row["op"]: row for row in discover_phase_one(limit=48, language=lang)["operations"]}
    return {
        name: Operation(route.schema, _creation if name == "et.create" else route.perform,
                        values["zh"][name]["description"], values["en"][name]["description"],
                        native_host=values["en"][name]["native_host"])
        for name, route in PHASE_ONE.items()
    }


ROUTES = _phase_one() | {
    "writer.inspect": _read(model.Inspect, inspect_writer, "读取文字段落", "Inspect saved document paragraphs"),
    "writer.compare_documents": Operation(model.Compare, _call(review.compare_documents),
        "比较段落、表格、样式和公式，生成原生修订", "Compare paragraphs, tables, styles and formulas with native revisions"),
    "writer.list_revisions": _read(model.Inspect, review.list_revisions, "读取修订留痕", "List tracked revisions"),
    "writer.accept_or_reject_revisions": Operation(model.Review, _call(review.accept_or_reject_revisions),
        "接受或拒绝修订", "Accept or reject tracked revisions"),
    "writer.list_comments": _read(model.Inspect, collaboration.list_comments, "读取批注和回复线程", "List comments and threads"),
    "writer.add_comment": Operation(model.AddComment, _call(collaboration.add_comment),
        "添加批注或回复", "Add an anchored comment or reply"),
    "writer.resolve_comment": Operation(model.ResolveComment, _call(collaboration.resolve_comment),
        "标记批注解决或重新打开", "Resolve or reopen a comment"),
    "writer.mail_merge_batch": Operation(model.MailMerge, _mail,
        "读取 CSV/JSON 批量回填文本和内容控件", "Merge CSV/JSON rows into styled templates and content controls",
        context=True),
    "writer.set_watermark": Operation(model.Watermark, _call(collaboration.set_watermark),
        "添加原生文字水印", "Add a native text watermark"),
    "writer.set_protection": Operation(model.DocumentProtection, _call(collaboration.set_document_protection),
        "设置只读建议和编辑保护", "Set recommended read-only and editing protection"),
    "et.inspect": _read(model.InspectSheet, inspect_workbook, "读取工作表与单元格", "Inspect worksheets and cell values"),
    "et.inspect_features": _read(model.InspectSheet, extended.inspect_sheet_features,
        "读取数据验证、条件格式、大纲、保护和打印设置", "Inspect validation, formatting, outlines, protection and print settings"),
    "et.configure": Operation(model.ConfigureSheet, _configure,
        "设置数据验证、条件格式、分类汇总、锁定和打印版式",
        "Configure validation, conditional formats, outline subtotals, cell locks and print layout",
        native_host=True, context=True),
    "et.write_routed": Operation(model.RoutedWrite, _write,
        "按工作簿复杂度和规模分流，写入或原生重算", "Route range writes to local OPC or native recalculation",
        native_host=True, context=True),
    "et.export_routed": Operation(model.RoutedExport, _export,
        "在已验证的 ET 构建中按打印设置导出 PDF", "Export a printed PDF with an attested ET build",
        native_host=True, context=True),
    "et.route": Operation(model.RouteQuery, _route_query,
        "诊断 COM 与 OPC 路由", "Explain dynamic COM and OPC routing", read_only=True, context=True),
    "et.merge_by_condition": Operation(model.ConditionalMerge,
        lambda p, c: tabular.merge_workbooks_by_condition(**dict(p), check_cancel=c.check_cancel),
        "按列条件合并多簿", "Merge multiple workbooks by column predicates", context=True),
    "et.split_workbook_by_column": Operation(model.SplitColumn,
        lambda p, c: tabular.split_workbook_by_column(**dict(p), check_cancel=c.check_cancel),
        "按列分组拆分工作簿", "Split a workbook by group column", context=True),
    "et.audit_pivots": _read(model.Inspect, extended.audit_pivots, "审计透视表及缓存元数据", "Audit pivot tables and saved caches"),
    "wpp.inspect_animations": _read(model.InspectAnimation, inspect_animations, "读取动画和触发组", "Inspect saved animations"),
    "wpp.inspect_masters": _read(model.InspectMasters, inspect_masters, "读取母版和版式", "Inspect slide masters and layouts"),
    "wpp.inspect_chart": _read(model.InspectChart, inspect_combo_chart, "读取原生图表", "Inspect a saved combo chart"),
    "wpp.list_smartart": _read(model.InspectSmartArt, document_features.list_smartart, "读取 SmartArt 节点", "List SmartArt nodes"),
    "wpp.edit_smartart": Operation(model.SmartArt, _call(document_features.edit_smartart),
        "修改 SmartArt 节点文本", "Edit SmartArt node text in the diagram data"),
    "wpp.embed_media": Operation(model.EmbedMedia, _call(document_features.embed_media),
        "嵌入音视频并设置播放方式", "Embed audio or video and configure playback"),
    "wpp.configure_media": Operation(model.MediaSettings, _call(document_features.configure_media),
        "设置音视频自动或点击播放", "Set media to automatic or clicked playback"),
    "wpp.create_master": Operation(model.Master, _call(deck_parts.create_master),
        "从现有模板创建独立母版", "Create an independent slide master from a template"),
    "wpp.create_layout": Operation(model.Layout, _call(deck_parts.create_layout),
        "创建含占位符的自定义版式", "Create a custom slide layout with placeholders"),
    "wpp.copy_slide": Operation(model.CopySlide,
        lambda p: deck_parts.copy_slide(**(dict(p) | {"slide_map": {int(key): value for key, value in p.slide_map.items()}})),
        "跨稿复制整页幻灯片及源版式关系", "Copy a whole slide across decks with its source layout and relationships"),
    "wpp.list_notes": _read(model.InspectSlide, document_features.list_notes, "读取演讲者备注", "List speaker notes"),
    "wpp.set_notes_batch": Operation(model.NotesBatch, _call(document_features.set_notes_batch),
        "批量设置演讲者备注", "Set speaker notes for multiple slides"),
    "ofd.inspect": _read(model.Inspect, ofd_window, "读取 OFD 页、资源和签名覆盖", "Inspect OFD pages, resources and signature coverage"),
}


LEGACY_TARGETS = {
    "wps_writer_text.read": "writer.inspect",
    "wps_writer_text.paragraphs": "writer.inspect",
    "wps_writer_styles.apply": "writer.edit",
    "wps_writer_revisions.list": "writer.list_revisions",
    "wps_writer_revisions.accept": "writer.accept_or_reject_revisions",
    "wps_writer_revisions.reject": "writer.accept_or_reject_revisions",
    "wps_writer_comments.list": "writer.list_comments",
    "wps_writer_comments.add": "writer.add_comment",
    "wps_writer_mail_merge.execute": "writer.mail_merge_batch",
    "wps_et_validation.read": "et.inspect_features",
    "wps_et_validation.set": "et.configure",
    "wps_et_validation.clear": "et.configure",
    "wps_et_conditional_formats.list": "et.inspect_features",
    "wps_et_conditional_formats.add": "et.configure",
    "wps_et_pivot_tables.list": "et.audit_pivots",
    "wps_et_pivot_tables.read": "et.audit_pivots",
    "wps_et_ranges.read": "et.inspect",
    "wps_et_ranges.write_values": "et.write_routed",
    "wps_et_ranges.write_formulas": "et.write_routed",
    "wps_et_sheets.list": "et.inspect",
    "wps_et_sheets.recalculate": "et.recalculate",
    "wps_et_charts.export_png": "et.export",
    "wps_ppt_animation.add": "wpp.animate",
    "wps_ppt_animation.list": "wpp.inspect_animations",
    "wps_ppt_animation.copy": "wpp.copy_objects",
    "wps_ppt_animation.transition": "wpp.animate",
    "wps_ppt_saved_animation_info.inspect": "wpp.inspect_animations",
    "wps_ppt_saved_animation.add_triggered_fade": "wpp.animate",
    "wps_ppt_saved_animation.add_triggered_sequence": "wpp.animate",
    "wps_ppt_saved_animation.copy_trigger_group": "wpp.copy_objects",
    "wps_ppt_saved_animation.copy_triggered": "wpp.copy_objects",
    "wps_ppt_saved_navigation.set_link": "wpp.navigation",
    "wps_ppt_placeholders.designs": "wpp.inspect_masters",
    "wps_ppt_placeholders.layouts": "wpp.inspect_masters",
    "wps_ppt_placeholders.master": "wpp.inspect_masters",
    "wps_ppt_media.add": "wpp.embed_media",
    "wps_ppt_media.configure": "wpp.configure_media",
    "wps_ppt_smartart.modify": "wpp.edit_smartart",
    "wps_ppt_slides.copy": "wpp.copy_slide",
    "wps_ppt_slides.duplicate": "wpp.copy_slide",
    "wps_ppt_slides.set_notes": "wpp.set_notes_batch",
    "wps_ppt_slides.notes": "wpp.list_notes",
}
ARCHIVE_ALIASES = {name.rsplit(".", 1)[1]: name for name in ROUTES if "." in name and name.rsplit(".", 1)[1]
                   in {"compare_documents", "list_revisions", "accept_or_reject_revisions", "list_comments",
                       "add_comment", "resolve_comment", "mail_merge_batch", "split_workbook_by_column"}}
ALIASES = LEGACY_TARGETS | ARCHIVE_ALIASES
_BOUND_ACTIONS = {"wps_writer_revisions.accept": "accept", "wps_writer_revisions.reject": "reject"}


@lru_cache(maxsize=1)
def legacy_operations():
    groups = json.loads(Path(__file__).with_name("legacy_contract.json").read_text(encoding="utf-8"))["groups"]
    return tuple(f"{tool}.{name}" for tool, operations in groups.items() for name in operations)


def bind(name, params):
    canonical = ALIASES.get(name, name)
    if canonical not in ROUTES:
        raise ValueError(f"Legacy operation has no saved-file equivalent: {name}" if name in legacy_operations()
                         else f"Unknown operation: {name}")
    if name in _BOUND_ACTIONS:
        action = _BOUND_ACTIONS[name]
        if "action" in params and params["action"] != action:
            raise ValueError(f"{name} requires action={action!r}")
        params = {**params, "action": action}
    route = ROUTES[canonical]
    typed = route.schema.model_validate_json(json.dumps(params, ensure_ascii=False, allow_nan=False))
    return canonical, route, typed


def _entry(name, language):
    route = ROUTES[name]
    return {"op": name, "component": name.split(".")[0], "read_only": route.read_only,
            "native_host": route.native_host, "description": getattr(route, language),
            "aliases": [alias for alias, canonical in ALIASES.items() if canonical == name]}


def _legacy_entry(name):
    component = ("writer" if name.startswith("wps_writer_") else "et" if name.startswith("wps_et_")
                 else "wpp" if name.startswith("wps_ppt_") else "host")
    return {"legacy_op": name, "component": component, "op": LEGACY_TARGETS.get(name),
            "mapping": "saved_file_parameters" if name in LEGACY_TARGETS else "no_saved_file_equivalent"}


def discover(*, query="", component=None, operation=None, offset=0, limit=12, language="zh", compatibility=False):
    if not 0 <= offset or not 1 <= limit <= 100 or language not in {"zh", "en"}:
        raise ValueError("Use offset >= 0 and limit between 1 and 100")
    if operation is not None:
        if operation in legacy_operations() and operation not in ALIASES:
            return _legacy_entry(operation)
        name = ALIASES.get(operation, operation)
        if name not in ROUTES:
            raise ValueError(f"Unknown operation: {operation}")
        schema = ROUTES[name].schema.model_json_schema()
        if action := _BOUND_ACTIONS.get(operation):
            schema["required"] = [key for key in schema["required"] if key != "action"]
            schema["properties"]["action"] = {"type": "string", "const": action, "default": action}
        entry = _entry(name, language) | {"params_schema": schema}
        return entry | _legacy_entry(operation) if operation in LEGACY_TARGETS else entry

    items = []
    names = legacy_operations() if compatibility else ROUTES
    tokens = query.casefold().split()
    for name in names:
        entry = _legacy_entry(name) if compatibility else _entry(name, language)
        if component is not None and entry["component"] != component:
            continue
        terms = name if compatibility else " ".join([name, ROUTES[name].zh, ROUTES[name].en, *entry["aliases"]])
        if all(token in terms.casefold() for token in tokens):
            items.append(entry)
    return {"operations": items[offset:offset + limit], "total": len(items),
            "next_offset": offset + limit if offset + limit < len(items) else None}
