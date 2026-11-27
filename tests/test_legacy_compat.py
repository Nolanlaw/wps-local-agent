"""Read the original four-tool MCP surface through its real server lifespan."""

from importlib.util import find_spec
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import AsyncMock, patch

from tests.fixtures import HAS_MCP_2, MCP_SKIP


@unittest.skipUnless(HAS_MCP_2, MCP_SKIP)
@unittest.skipUnless(find_spec("wps_mcp") is not None, "requires the legacy-compat wps-mcp distribution")
class LegacyCompatibilityTests(unittest.IsolatedAsyncioTestCase):
    def _payload(self, result):
        self.assertFalse(result.is_error, result.content)
        if result.structured_content is not None:
            return result.structured_content
        blocks = [block.text for block in result.content if block.type == "text"]
        self.assertEqual(len(blocks), 1, result.content)
        return json.loads(blocks[0])

    async def test_registered_tools_lifespan_and_saved_execution(self):
        from mcp import Client
        from mcp.types import CallToolResult
        import wps_compact_mcp as compact
        from tests.p0_probes.wpp import _make_ooxml, make_seed

        with TemporaryDirectory() as directory:
            source, output = (Path(directory) / name for name in ("original.pptx", "timed.pptx"))
            make_seed(source)
            _make_ooxml(source, output)
            async with Client(compact.mcp) as client:
                catalog = await client.list_tools()
                self.assertEqual({tool.name for tool in catalog.tools}, {
                    "wps_get_capabilities", "wps_search_tools", "wps_describe_tool", "wps_execute_tool",
                })
                # Keep this offline. Dispatch only the components detection reply.
                native_call = compact.client.call_tool

                async def detect_or_forward(name, arguments, **kwargs):
                    if name == "wps_components":
                        self.assertEqual(arguments, {"params": {"operation": "detect"}})
                        return CallToolResult(content=[], structuredContent={"fixture": "component detection"})
                    return await native_call(name, arguments, **kwargs)

                with patch.object(compact.client, "call_tool", AsyncMock(side_effect=detect_or_forward)):
                    result = self._payload(await client.call_tool("wps_get_capabilities", {}))
                self.assertGreaterEqual(result["tool_groups"], 49)
                self.assertEqual(result["components"], ["writer", "et", "wpp"])
                found = self._payload(await client.call_tool("wps_search_tools", {
                    "query": "触发动画", "component": "wpp",
                }))
                self.assertIn(
                    "wps_ppt_saved_animation", {item["name"] for item in found["tools"]},
                )
                described = self._payload(await client.call_tool("wps_describe_tool", {
                    "name": "wps_ppt_saved_animation_info", "operation": "inspect",
                }))
                schema = described["params_schema"]
                self.assertEqual(schema["properties"]["operation"]["const"], "inspect")
                inspected = self._payload(await client.call_tool("wps_execute_tool", {
                    "name": "wps_ppt_saved_animation_info",
                    "params": {"operation": "inspect", "file_path": str(output), "slide_index": 1},
                }))
                self.assertEqual(inspected["effect_count"], 2)
                self.assertFalse(inspected["includes_unsaved_changes"])
