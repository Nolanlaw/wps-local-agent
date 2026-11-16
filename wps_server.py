"""Pinned WPS MCP with local chart export and saved animation inspection."""

import sys
import tempfile
from dataclasses import replace
from functools import wraps
from pathlib import Path
from typing import Literal

from mcp.server.mcpserver.exceptions import ToolError
from PIL import Image
from pydantic import BaseModel, ConfigDict, Field, FiniteFloat, model_validator
from wps_mcp.common.paths import local_path
from wps_mcp.models import JsonObject
from wps_mcp.native.runtime import get_session
from wps_mcp.protocol.catalog import inline_schema
from wps_mcp.protocol.definitions import DEFINITIONS, tool
from wps_mcp.protocol.server import build_server
from wps_mcp.presentation import animations
from wps_mcp.spreadsheet.access import get_sheet
from wps_mcp.spreadsheet.charts import ChartInput, get_chart
from wps_mcp.documents import service

from wps_saved_presentation import (
    add_editable_chart, add_fade, add_triggered_sequence, clone_trigger_group, clone_triggered_rows,
    edit_timing, inspect_saved, named_shape, path_for, set_slide_navigation,
)
original_close = service.close_document


@wraps(original_close)
def close_with_server_release_check(params):
    """Recognize WPP releasing its COM server after closing the last document."""
    if sys.platform != "win32" or params.component != "wpp":
        return original_close(params)
    session = service.get_session("wpp")
    document = session.get_document(params.document)
    identity = str(document.FullName)
    last_document = len(session.get_documents()) == 1
    try:
        return original_close(params)
    except Exception as error:
        if not last_document or getattr(error, "hresult", None) != -2147417851:
            raise
        import pythoncom
        import win32com.client

        try:
            win32com.client.GetActiveObject("KWPP.Application")
        except pythoncom.com_error as state_error:
            if state_error.hresult == -2147221021:  # MK_E_UNAVAILABLE
                session.application = None
                session.target_name = None
                return {"closed": identity, "application_released": True}
        raise


class ExportChartImageInput(ChartInput):
    file_path: str = Field(min_length=1, description="New absolute local .png path")


@tool("wps_et_charts", operation="export_png", component="et")
def export_chart_png(params: ExportChartImageInput) -> JsonObject:
    """Export one native worksheet chart by name or index for reuse in a slide."""
    output = local_path(params.file_path)
    if output.suffix.lower() != ".png":
        raise ValueError("Use an absolute .png output path")
    if output.exists():
        raise ValueError("Output already exists; choose a new PNG path: " + str(output))
    sheet = get_sheet(get_session("et").get_document(params.document), params.sheet)
    chart = get_chart(sheet, params.chart)
    name = str(chart.Name)
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".wps-chart-", dir=output.parent) as directory:
        candidate = Path(directory) / "chart.png"
        native_result = chart.Chart.Export(str(candidate), "PNG")
        # WPS ET can return False even when it wrote a complete PNG.
        try:
            with Image.open(candidate, formats=["PNG"]) as image:
                width, height = image.size
                image.verify()
        except (OSError, SyntaxError, Image.DecompressionBombError) as error:
            raise ValueError(f"WPS did not write a readable chart PNG (Chart.Export returned {native_result!r})") from error
        try:
            candidate.rename(output)
        except FileExistsError as error:
            raise ValueError("Output already exists: " + str(output)) from error
    return {"sheet": str(sheet.Name), "chart": name, "file_path": str(output), "width_px": width, "height_px": height}


@wraps(animations.add_animation)
def add_animation_with_trigger_boundary(params):
    if params.trigger_shape is not None:
        raise ValueError("WPS COM cannot author a shape trigger reliably. Save the PPTX and use wps_ppt_saved_animation/add_triggered_fade.")
    return animations.add_animation(params)


service.close_document = close_with_server_release_check
# WPS can leave a plain click effect after failing to write TriggerShape.
# Refuse that known partial-write path before the upstream code calls AddEffect.
animation_add = DEFINITIONS["wps_ppt_animation/add"]
DEFINITIONS[animation_add.identity] = replace(animation_add, function=add_animation_with_trigger_boundary)
server = build_server()


class SavedSlideInput(BaseModel):
    model_config = ConfigDict(extra="forbid")
    file_path: str
    slide_index: int = Field(default=1, ge=1, strict=True)


class SavedAnimationInput(SavedSlideInput):
    operation: Literal["inspect"]


class SetTriggerInput(SavedSlideInput):
    operation: Literal["add_triggered_fade"]
    output_path: str
    shape_name: str
    trigger_shape: str
    duration_ms: int = Field(default=500, ge=1, le=60_000)
    delay_ms: int = Field(default=0, ge=0, le=60_000)


class CopyTriggerInput(SavedSlideInput):
    operation: Literal["copy_triggered"]
    output_path: str
    source_shape: str
    target_shape: str
    trigger_shape: str | None = None


class SequenceStep(BaseModel):
    model_config = ConfigDict(extra="forbid")
    id: str = Field(min_length=1, max_length=80)
    shape_name: str = Field(min_length=1, max_length=255)
    duration_ms: int = Field(default=500, ge=1, le=60_000)
    delay_ms: int = Field(default=0, ge=0, le=60_000)
    after: list[str] = Field(default_factory=list, max_length=50)


class SequenceInput(SavedSlideInput):
    operation: Literal["add_triggered_sequence"]
    output_path: str
    trigger_shape: str
    steps: list[SequenceStep] = Field(min_length=1, max_length=50)


class CloneTriggerGroupInput(SavedSlideInput):
    operation: Literal["copy_trigger_group"]
    output_path: str
    source_trigger_shape: str
    trigger_shape: str
    target_map: dict[str, str] = Field(min_length=1, max_length=50)


@server.tool(annotations={"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False})
def wps_ppt_saved_animation_info(params: SavedAnimationInput) -> dict:
    """Inspect saved PPTX effects with target, duration, delay and trigger shape."""
    return inspect_saved(path_for(params.file_path, True), params.slide_index)


@server.tool(annotations={"readOnlyHint": False, "destructiveHint": False, "openWorldHint": False})
def wps_ppt_saved_animation(params: SetTriggerInput | CopyTriggerInput | SequenceInput | CloneTriggerGroupInput) -> dict:
    """Add a fade or a dependency-based reveal sequence, or copy interactive timing.

    The sequence compiles parallel branches and dependencies into editable delays.
    Copy a complete trigger group to keep nested timing nodes and internal references.
    Each operation writes a new PPTX that can be edited and played in WPS.
    """
    source, output = path_for(params.file_path, True), path_for(params.output_path, False)
    schedule = []

    def apply(root):
        if isinstance(params, SequenceInput):
            count, planned = add_triggered_sequence(root, params.trigger_shape, params.steps)
            schedule.extend(planned)
            return count
        if isinstance(params, CloneTriggerGroupInput):
            return clone_trigger_group(root, params.source_trigger_shape, params.trigger_shape, params.target_map)
        if isinstance(params, CopyTriggerInput):
            start = named_shape(root, params.source_shape)
            target = named_shape(root, params.target_shape)
            if start == target:
                raise ToolError("Copy source and destination must be different shapes")
            trigger = named_shape(root, params.trigger_shape) if params.trigger_shape else None
            return clone_triggered_rows(root, start, target, trigger)
        shape = named_shape(root, params.shape_name)
        trigger = named_shape(root, params.trigger_shape)
        if shape == trigger:
            raise ToolError("The trigger and animated shapes must differ")
        add_fade(root, shape, trigger, params.duration_ms, params.delay_ms)
        return 1

    result = edit_timing(source, output, params.slide_index, apply)
    if schedule:
        result["schedule"] = schedule
    return result


class SavedChartSeries(BaseModel):
    model_config = ConfigDict(extra="forbid")
    name: str
    values: list[FiniteFloat] = Field(min_length=1, max_length=1000)


class SavedChartInput(BaseModel):
    model_config = ConfigDict(extra="forbid")
    operation: Literal["add_editable"]
    file_path: str
    output_path: str
    slide_index: int = Field(default=1, ge=1, strict=True)
    chart_type: Literal["column", "bar", "line", "pie"] = "column"
    categories: list[str] = Field(min_length=1, max_length=1000)
    series: list[SavedChartSeries] = Field(min_length=1, max_length=32)
    left: FiniteFloat = Field(ge=0)
    top: FiniteFloat = Field(ge=0)
    width: FiniteFloat = Field(gt=0)
    height: FiniteFloat = Field(gt=0)
    title: str | None = None

    @model_validator(mode="after")
    def matching_data(self):
        if any(len(item.values) != len(self.categories) for item in self.series):
            raise ValueError("Each series must contain one numeric value per category")
        return self


@server.tool(annotations={"readOnlyHint": False, "destructiveHint": False, "openWorldHint": False})
def wps_ppt_saved_chart(params: SavedChartInput) -> dict:
    """Add a native editable chart with its own workbook to a new saved PPTX.

    Supply categories and numeric series directly, e.g. from an ET range or
    pivot. Reopen in WPS to edit chart settings or use Edit Data.
    """
    return add_editable_chart(path_for(params.file_path, True), path_for(params.output_path, False),
                              params.slide_index, params.chart_type, params.categories, params.series,
                              (params.left, params.top, params.width, params.height), params.title)


class SavedNavigationInput(SavedSlideInput):
    operation: Literal["set_link"]
    output_path: str
    shape_name: str
    target_slide_index: int = Field(ge=1, strict=True)


@server.tool(annotations={"readOnlyHint": False, "destructiveHint": False, "openWorldHint": False})
def wps_ppt_saved_navigation(params: SavedNavigationInput) -> dict:
    """Link a named button to a numbered slide within the same editable PPTX."""
    return set_slide_navigation(path_for(params.file_path, True), path_for(params.output_path, False),
                                params.slide_index, params.shape_name, params.target_slide_index)


for name in ("wps_ppt_saved_animation_info", "wps_ppt_saved_animation", "wps_ppt_saved_chart",
             "wps_ppt_saved_navigation"):
    registered = server._tool_manager.get_tool(name)
    if registered is not None:
        registered.parameters = inline_schema(registered.parameters)
        registered.parameters["additionalProperties"] = False


if __name__ == "__main__":
    server.run(transport="stdio")
