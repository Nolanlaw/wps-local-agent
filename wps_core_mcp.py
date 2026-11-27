# SPDX-License-Identifier: Apache-2.0
"""Standalone, local WPS stdio MCP server for saved-file office workflows."""

import argparse
from base64 import b64encode
from functools import partial
import json
from pathlib import Path
from typing import Literal
from zipfile import BadZipFile

from anyio import to_thread
from lxml.etree import LxmlError
from mcp.server import MCPServer
from mcp.server.mcpserver.exceptions import ToolError
from mcp.server.mcpserver.tools import Tool
from mcp.types import CallToolResult, ImageContent, TextContent
from pydantic import ConfigDict, ValidationError, create_model

from core.handoff import Handoff, PlanFailure
from core.native_host import ATTESTED_BUILD, HostFailure, installed_wps
from core.session import SessionConflict, disk_token
from core.wal import LedgerConflict
from ir.op_catalog import ALIASES, ROUTES, discover, ofd_page, ofd_window
from ir.plan_schema import OperationKey, WpsOperation, WpsOpPlan
from presentation.document_features import list_notes, list_smartart
from presentation.layout_drc import contact_sheet_png
from presentation.oxml_animations import inspect_animations
from presentation.oxml_charts_masters import inspect_combo_chart, inspect_masters
from spreadsheet.extended import audit_pivots, inspect_sheet_features
from spreadsheet.oxml_et import inspect_workbook
from verify.office_drc import component_for, verify_office
from writer.collaboration import list_comments
from writer.oxml_writer import inspect_writer
from writer.review import list_revisions


READ = {"readOnlyHint": True, "openWorldHint": False}
WRITE = {"readOnlyHint": False, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False}


def _result(payload, *, error=False, png=None):
    blocks = [TextContent(type="text", text=json.dumps(payload, ensure_ascii=False, allow_nan=False, default=str))]
    if png:
        blocks.append(ImageContent(type="image", data=b64encode(png).decode("ascii"), mime_type="image/png"))
    return CallToolResult(content=blocks, structured_content=payload, is_error=error)


def _protected(function, *args, **kwargs):
    try:
        result = function(*args, **kwargs)
        return result if isinstance(result, CallToolResult) else _result(result)
    except (HostFailure, PlanFailure) as error:
        return _result(error.report(), error=True)
    except (LedgerConflict, SessionConflict) as error:
        return _result({"ok": False, "code": "REVISION_CONFLICT", "message": str(error)}, error=True)
    except ValidationError as error:
        issues = [{"loc": list(item["loc"]), "message": item["msg"], "type": item["type"]}
                  for item in error.errors(include_input=False, include_url=False, include_context=False)]
        return _result({"ok": False, "code": "INVALID_PARAMETERS", "issues": issues}, error=True)
    except (ValueError, OSError, BadZipFile, LxmlError, KeyError, ToolError) as error:
        return _result({"ok": False, "code": "OPERATION_FAILED", "message": str(error)}, error=True)


async def _thread(function, *args, **kwargs):
    return await to_thread.run_sync(partial(_protected, function, *args, **kwargs))


def build_server(root):
    service = Handoff(root)
    scope = service.scope
    tools = []

    def register(annotations):
        def decorate(function):
            tool = Tool.from_function(function, annotations=annotations)
            # Use the same closed model for dispatch and for the advertised schema.
            base = tool.fn_metadata.arg_model
            arguments = create_model(base.__name__, __base__=base, __config__=ConfigDict(extra="forbid"))
            tool.fn_metadata.arg_model = arguments
            tool.parameters = arguments.model_json_schema(by_alias=True)
            tools.append(tool)
            return function
        return decorate

    @register(READ)
    def wps_status() -> CallToolResult:
        """Report the local root, operation counts and installed native build evidence."""
        native = {}
        for kind in ("writer", "et"):
            found = installed_wps(kind)
            native[kind] = {"registered": found is not None, "build": found[1] if found else None,
                            "p0_profile_matches": bool(found and found[1] == ATTESTED_BUILD)}
        reads = sum(route.read_only for route in ROUTES.values())
        return _result({"service": "wps-core", "plan_version": 1, "root": str(scope.root),
                "components": ["writer", "et", "wpp", "ofd"], "tool_groups": 7,
                "registered_tools": 8, "write_operations": len(ROUTES) - reads, "read_operations": reads, "native": native,
                "animation_authority": "saved_ooxml",
                "native_export_policy": {"et_ofd": "disabled", "wpp_locked": "disabled",
                                         "writer_ofd_save_format": 25, "writer_pdf_export_format": 17}})

    @register(READ)
    async def wps_discover_ops(query: str = "", component: Literal["writer", "et", "wpp", "ofd"] | None = None,
                               operation: str | None = None, offset: int = 0, limit: int = 12,
                               language: Literal["zh", "en"] = "zh", compatibility: bool = False) -> CallToolResult:
        """Search read/write operation contracts or discover legacy command mappings."""
        return await _thread(discover, query=query, component=component, operation=operation,
                             offset=offset, limit=limit, language=language, compatibility=compatibility)

    @register(READ)
    async def wps_inspect(path: str, view: Literal["default", "animations", "masters", "combo_chart",
                                                  "revisions", "comments", "features", "pivots",
                                                  "smartart", "notes"] = "default",
                          slide: int | None = None, sheet: str | None = None, shape_name: str | None = None,
                          offset: int = 0, limit: int = 30) -> CallToolResult:
        """Inspect the saved file with a revision hash and a bounded paragraph, row, or page window."""
        def inspect():
            if offset < 0 or not 1 <= limit <= 200:
                raise ValueError("Use offset >= 0 and limit between 1 and 200")
            local = scope.path(path)
            component = component_for(local)
            allowed = {"writer": {"default", "revisions", "comments"}, "et": {"default", "features", "pivots"},
                       "wpp": {"default", "animations", "masters", "combo_chart", "smartart", "notes"},
                       "ofd": {"default"}}
            if view not in allowed[component]:
                raise ValueError(f"The selected view is unavailable for {component}")
            before = disk_token(local)
            paging = {"offset": offset, "limit": limit}
            if component == "writer":
                handler = {"default": inspect_writer, "revisions": list_revisions, "comments": list_comments}[view]
                data = handler(local, **paging)
            elif component == "et":
                if view == "pivots":
                    data = audit_pivots(local, **paging)
                else:
                    handler = inspect_sheet_features if view == "features" else inspect_workbook
                    data = handler(local, sheet=sheet, **paging)
            elif component == "ofd":
                data = ofd_window(local, **paging)
            elif view == "smartart":
                data = list_smartart(local, slide=1 if slide is None else slide, shape_name=shape_name, **paging)
            elif view == "notes":
                data = list_notes(local, slide=slide, **paging)
            elif view == "animations":
                data = inspect_animations(local, 1 if slide is None else slide)
            elif view == "combo_chart":
                if not shape_name:
                    raise ValueError("Supply the chart's shape_name")
                data = inspect_combo_chart(local, 1 if slide is None else slide, shape_name)
            else:
                data = inspect_masters(local, slide=slide)
            if disk_token(local) != before:
                raise SessionConflict("The document changed during inspection")
            return {**data, "component": component, "revision_sha256": before.sha256}

        return await _thread(inspect)

    @register(WRITE)
    async def wps_execute_op(operation: WpsOperation, operation_key: OperationKey | None = None,
                             expected_revision: int | None = None) -> CallToolResult:
        """Read one scoped saved file or run a write with a stable operation key."""
        route = ROUTES.get(ALIASES.get(operation.op, operation.op))
        if route is not None and route.read_only:
            return await _thread(service.read, operation)
        return await _thread(lambda: service.apply(WpsOpPlan(
            operation_key=operation_key, operations=[operation], expected_revision=expected_revision)))

    @register(WRITE)
    async def wps_apply_plan(plan: WpsOpPlan) -> CallToolResult:
        """Stage ordered operations, optionally resume checkpoints, and publish verified files with a WAL receipt."""
        return await _thread(service.apply, plan)

    @register(READ)
    async def wps_verify_and_preview(path: str, baseline: str | None = None, options: dict | None = None,
                                     font_file: str | None = None, page_images: list[str] | None = None,
                                     columns: int = 3, start_page: int = 1) -> CallToolResult:
        """Run component DRC and optionally return a WPP contact sheet from previously rendered page PNGs."""
        def verify():
            local = scope.path(path)
            before = disk_token(local)
            report = verify_office(local, baseline=scope.path(baseline) if baseline else None, options=options,
                                   font_file=scope.path(font_file) if font_file else None)
            if report["component"] == "ofd":
                report = ofd_page(report, limit=12)
            png = None
            if page_images:
                if report["component"] != "wpp" or len(page_images) > 30:
                    raise ValueError("Preview up to 30 WPP page images per request")
                png = contact_sheet_png([scope.path(name) for name in page_images],
                                        columns=columns, start_page=start_page)
                report["preview"] = {"format": "image/png", "pages": len(page_images), "start_page": start_page}
            if disk_token(local) != before:
                raise SessionConflict("The document changed during verification")
            return _result({**report, "revision_sha256": before.sha256}, png=png)

        return await _thread(verify)

    @register(READ)
    async def wps_job_status(operation_key: OperationKey, offset: int = 0, limit: int = 50,
                             artifact_offset: int = 0, artifact_limit: int = 100) -> CallToolResult:
        """Read job state and page through the journal or published artifacts."""
        return await _thread(service.status, operation_key, offset=offset, limit=limit,
                             artifact_offset=artifact_offset, artifact_limit=artifact_limit)

    @register({**WRITE, "destructiveHint": True})
    async def wps_job_cancel(operation_key: OperationKey) -> CallToolResult:
        """Cancel an accepted job or request cancellation at the next safe stage boundary."""
        return await _thread(service.cancel, operation_key)

    return MCPServer(
        "wps-core",
        version="2.3.0",
        tools=tools,
        instructions=(
            "Discover operations by Chinese or English terms. Request one operation schema by its exact name. "
            "Paths refer to the local root reported by wps_status. Use new output filenames. "
            "Every write has a stable operation_key. One plan can use outputs of earlier operations. "
            "Reference local CSV or JSON in the operation parameters for large datasets. "
            "expected_revision refers to the WAL job revision (0 for a new key). "
            "Use wps_inspect and wps_verify_and_preview to reopen and check the saved artifact."
        ),
    )


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path.cwd(), help="local directory containing saved inputs and outputs")
    arguments = parser.parse_args()
    build_server(arguments.root).run(transport="stdio")
