"""Expose WPS's existing tool groups on demand instead of a 740 KB catalog."""

from contextlib import asynccontextmanager

from mcp import Client
from mcp.server import MCPServer
from mcp.server.mcpserver.exceptions import ToolError
from mcp.types import CallToolResult

from wps_server import server as native_server

client = None
catalog = {}
READ = {"readOnlyHint": True, "destructiveHint": False, "idempotentHint": True, "openWorldHint": False}
SEARCH_TERMS = {
    "wps_documents": "文档 工作簿 演示文稿 模板 套模板 打开 保存 导出",
    "wps_writer_comments": "批注 评论 审阅",
    "wps_writer_revisions": "修订 审阅 修订留痕",
    "wps_writer_mail_merge": "邮件合并 套模板 批量填表 合并域",
    "wps_writer_toc": "目录 自动目录",
    "wps_et_charts": "图表 导出图表 图表导出 导出 PNG",
    "wps_et_pivot_tables": "透视表 数据透视表 刷新",
    "wps_et_ranges": "单元格 区域 公式 数据",
    "wps_ppt_animation": "动画 淡入 切换 动画复制",
    "wps_ppt_saved_animation": "动画 触发器 触发动画 点击 淡入 复制动画 依赖 触发组 并行 依次",
    "wps_ppt_saved_chart": "可编辑图表 原生图表 图表 演示 数据",
    "wps_ppt_saved_animation_info": "动画 动画核查 动画时长",
    "wps_ppt_saved_navigation": "页内跳转 页间跳转 超链接 分支 放映 导航 按钮",
    "wps_ppt_pictures": "图片 插图 插入图片",
    "wps_ppt_export": "幻灯片 导出 出图",
    "wps_ppt_text": "幻灯片 文本 占位符 替换",
}


def branches(tool):
    schema = tool.input_schema["properties"]["params"]
    return schema.get("anyOf", schema.get("oneOf", [schema]))


@asynccontextmanager
async def lifespan(server):
    global client, catalog
    async with Client(native_server) as connection:
        client = connection
        page = await connection.list_tools()
        catalog = {tool.name: tool for tool in page.tools}
        while page.next_cursor:
            page = await connection.list_tools(cursor=page.next_cursor)
            catalog.update({tool.name: tool for tool in page.tools})
        try:
            yield {}
        finally:
            client, catalog = None, {}


mcp = MCPServer(
    "wps-native",
    lifespan=lifespan,
    instructions=(
        "Use local WPS Office as tools for a task or subtask. "
        "Start with wps_get_capabilities. Search only the needed tools, "
        "describe the selected operation, then execute it with the returned params schema. "
        "All original WPS groups remain available through wps_execute_tool. "
        "Use the create/open/save full_name as params.document on every subsequent call. "
        "Indices start at 1; Writer positions are UTF-16 offsets from 0; geometry is points. "
        "Save early and inspect previews. Save may change document identity. "
        "Do not replay a failed write before inspecting its native result. "
        "On WPS 12.1.0.29690, animation Timing getters may fail; after saving, "
        "use wps_ppt_saved_animation_info/inspect for persisted effects and durations. "
        "Use wps_ppt_saved_animation for shape-click effects and wps_ppt_saved_chart for an editable chart in a new PPTX. "
    "Closing the last WPP document may release its COM server; this integration checks that state."
    ),
)


@mcp.tool(annotations=READ)
async def wps_get_capabilities() -> dict:
    """Detect installed WPS components and summarize task-callable native capabilities."""
    detected = await client.call_tool("wps_components", {"params": {"operation": "detect"}})
    if detected.is_error:
        raise ToolError(str(detected.content))
    return {"tool_groups": len(catalog), "operation_count": sum(len(branches(tool)) for tool in catalog.values()), "components": ["writer", "et", "wpp"], "workflow": "search -> describe selected operation -> execute", "detection": detected.structured_content or [block.text for block in detected.content if block.type == "text"], "known_local_limit": "Use the saved-PPTX audit for animation timing getters on WPS 12.1.0.29690"}


@mcp.tool(annotations=READ)
def wps_search_tools(query: str = "", component: str = "all", offset: int = 0, limit: int = 12) -> dict:
    """Find WPS groups by English or common Chinese terms such as 图表, 动画 or 批注.

    component: all, writer, et, or wpp. Results list supported operations.
    Call wps_describe_tool for the chosen name and operation before execution.
    """
    if component not in ("all", "writer", "et", "wpp") or offset < 0 or not 1 <= limit <= 48:
        raise ToolError("Use component all/writer/et/wpp, offset >= 0 and limit 1..48")
    found = []
    for name, tool in sorted(catalog.items()):
        group = "writer" if "_writer_" in name else "et" if "_et_" in name else "wpp" if "_ppt_" in name else "all"
        operations = [branch["properties"]["operation"]["const"] for branch in branches(tool)]
        haystack = " ".join((name, *operations, tool.description or "", SEARCH_TERMS.get(name, ""))).lower()
        if component not in ("all", group) and group != "all":
            continue
        if any(token not in haystack for token in query.lower().split()):
            continue
        found.append({"name": name, "component": group, "operations": operations})
    selected = found[offset:offset + limit]
    return {"total": len(found), "tools": selected, "next_offset": offset + len(selected) if offset + len(selected) < len(found) else None}


@mcp.tool(annotations=READ)
def wps_describe_tool(name: str, operation: str) -> dict:
    """Return the exact params schema for one WPS operation, without loading other schemas."""
    tool = catalog.get(name)
    if tool is None:
        raise ToolError("Unknown WPS tool; use wps_search_tools")
    selected = next((branch for branch in branches(tool) if branch["properties"]["operation"]["const"] == operation), None)
    if selected is None:
        raise ToolError("Unknown operation; use an operation returned by wps_search_tools")
    return {"name": name, "operation": operation, "params_schema": selected, "call": "wps_execute_tool(name, params)", "annotations": tool.annotations.model_dump(mode="json") if tool.annotations else None}


@mcp.tool(annotations={"readOnlyHint": False, "destructiveHint": True, "idempotentHint": False, "openWorldHint": True})
async def wps_execute_tool(name: str, params: dict) -> CallToolResult:
    """Execute one discovered WPS operation with its exact described params.

    The original strict WPS validator and native COM implementation execute it;
    failures remain isError, including partial writes. Check the document before retrying.
    """
    if name not in catalog:
        raise ToolError("Unknown WPS tool; discover and describe it first")
    return await client.call_tool(name, {"params": params})


if __name__ == "__main__":
    mcp.run(transport="stdio")
