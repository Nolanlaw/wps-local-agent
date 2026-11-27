import ast
import asyncio
import importlib.util
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest


ROOT = Path(__file__).resolve().parents[1]
BASE_MODULES = ("core", "ir", "writer", "spreadsheet", "presentation", "ofd", "verify", "experimental", "tests/p0_probes")
PROTECTED = ("wps_compact_mcp.py", "wps_server.py", "wps_saved_presentation.py", "requirements.txt")
CORE_READY = all(importlib.util.find_spec(name) for name in ("xlsxwriter", "mcp", "docx", "packaging"))


def _legacy_package(name):
    return name.split(".")[0] == "wps_mcp"


class ComplianceTests(unittest.TestCase):
    def test_ast_no_legacy_imports_across_clean_room(self):
        paths = [ROOT / name for name in ("wps_core_mcp.py", "wps_saved_presentation.py")]
        paths.extend(path for name in BASE_MODULES for path in (ROOT / name).rglob("*.py"))
        offenses = []
        for path in paths:
            for node in ast.walk(ast.parse(path.read_text(encoding="utf-8-sig"), filename=str(path))):
                if isinstance(node, ast.Import):
                    names = [item.name for item in node.names]
                elif isinstance(node, ast.ImportFrom):
                    names = [node.module] if node.module else []
                elif (isinstance(node, ast.Call) and node.args and isinstance(node.args[0], ast.Constant)
                      and isinstance(node.args[0].value, str)
                      and (getattr(node.func, "id", "") == "__import__"
                           or getattr(node.func, "attr", "") == "import_module")):
                    names = [node.args[0].value]
                else:
                    continue
                offenses.extend(f"{path.relative_to(ROOT)}:{node.lineno}" for name in names if _legacy_package(name))
        self.assertEqual(offenses, [])

    def test_experimental_files_are_valid_and_probe_is_read_only(self):
        directory = ROOT / "experimental" / "wps_jsapi_addin"
        before = {file.relative_to(directory): file.read_bytes() for file in directory.rglob("*") if file.is_file()}
        result = subprocess.run([sys.executable, "-B", str(directory / "probe_publish_addin.py")],
                                capture_output=True, check=True, text=True, encoding="utf-8", timeout=15)
        report = json.loads(result.stdout)
        self.assertTrue(report["template_valid"])
        self.assertEqual(set(report["components"]), {"wps", "et", "wpp"})
        self.assertEqual(report["installation"], "manual_opt_in")
        self.assertEqual(report["host_probe"], "not_run")
        self.assertEqual(before, {file.relative_to(directory): file.read_bytes()
                                  for file in directory.rglob("*") if file.is_file()})

    def test_protected_legacy_files_match_git_head(self):
        result = subprocess.run(["git", "-c", f"safe.directory={ROOT.as_posix()}",
                                 "diff", "--name-only", "HEAD", "--", *PROTECTED],
                                cwd=ROOT, capture_output=True, check=True, text=True, timeout=15)
        self.assertEqual(result.stdout, "")

    @unittest.skipUnless(CORE_READY, "SPDX runtime check requires requirements-core.txt")
    def test_committed_spdx_covers_full_clean_environment_dependency_closure(self):
        from core.sbom import MANIFEST, make_sbom

        artifact = json.loads(MANIFEST.read_text(encoding="utf-8"))
        self.assertEqual(artifact, make_sbom(created=artifact["creationInfo"]["created"]))
        self.assertEqual(artifact["packages"][0]["licenseDeclared"], "Apache-2.0")
        self.assertGreaterEqual(len(artifact["packages"]), 30)
        self.assertFalse(any("AGPL" in package["licenseDeclared"].upper() for package in artifact["packages"]))
        self.assertNotIn("wps-mcp", {package["name"].casefold() for package in artifact["packages"]})


@unittest.skipUnless(CORE_READY, "Phase 2–3 MCP tests require requirements-core.txt")
class CatalogTests(unittest.IsolatedAsyncioTestCase):
    def test_all_mapped_aliases_have_a_checked_target_schema(self):
        from ir.op_catalog import LEGACY_TARGETS, ROUTES, discover, legacy_operations

        self.assertEqual(set(LEGACY_TARGETS) - set(legacy_operations()), set())
        self.assertEqual(set(LEGACY_TARGETS.values()) - set(ROUTES), set())
        self.assertEqual(discover(query="修订", component="writer")["total"], 3)
        self.assertEqual(discover(operation="wps_writer_revisions.reject")["params_schema"]["properties"]["action"]["const"], "reject")
        self.assertEqual(discover(operation="wps_ppt_slideshow.start")["mapping"], "no_saved_file_equivalent")
        for name in ROUTES:
            self.assertFalse(discover(operation=name)["params_schema"].get("additionalProperties", True), name)

    async def test_stdio_discovery_write_read_rollback_and_cancel_with_legacy_import_blocked(self):
        from docx import Document
        from mcp import ClientSession, StdioServerParameters
        from mcp.client.stdio import stdio_client

        masked = """
import importlib.abc
import runpy
import sys

class RejectLegacy(importlib.abc.MetaPathFinder):
    def find_spec(self, fullname, path=None, target=None):
        if fullname.split('.')[0] == 'wps_mcp':
            raise SystemExit('unexpected legacy import in clean runtime: ' + fullname)

sys.meta_path.insert(0, RejectLegacy())
script = sys.argv.pop(1)
sys.argv[0] = script
runpy.run_path(script, run_name='__main__')
"""
        with TemporaryDirectory() as working:
            root = Path(working)
            document = Document()
            document.add_paragraph("Hello {{name}}")
            document.save(root / "template.docx")
            (root / "records.csv").write_text("name\n" + "\n".join(f"Record {i}" for i in range(250)) + "\n",
                                              encoding="utf-8")
            params = StdioServerParameters(command=sys.executable,
                                           args=["-B", "-c", masked, str(ROOT / "wps_core_mcp.py"), "--root", working],
                                           cwd=str(ROOT))
            async with stdio_client(params) as (read, write):
                async with ClientSession(read, write) as client:
                    await client.initialize()
                    tools = {tool.name for tool in (await client.list_tools()).tools}
                    self.assertEqual(len(tools), 8)
                    self.assertTrue({"wps_discover_ops", "wps_execute_op", "wps_apply_plan",
                                     "wps_verify_and_preview", "wps_job_cancel", "wps_job_status"} <= tools)

                    async def call(name, arguments, *, error=False):
                        reply = await client.call_tool(name, arguments)
                        self.assertIs(reply.is_error, error, str(reply.content)[:1000])
                        return reply.structured_content or json.loads(reply.content[0].text)

                    discover = await call("wps_discover_ops", {"limit": 4, "language": "en"})
                    known = []
                    while True:
                        known.extend(item["op"] for item in discover["operations"])
                        offset = discover["next_offset"]
                        if offset is None:
                            break
                        discover = await call("wps_discover_ops", {"limit": 16, "offset": offset, "language": "en"})
                    self.assertEqual(len(known), len(set(known)))
                    self.assertGreaterEqual(len(known), 40)
                    alias = await call("wps_discover_ops", {"operation": "wps_writer_comments.list"})
                    self.assertTrue(alias["read_only"])
                    self.assertEqual(alias["op"], "writer.list_comments")

                    add = {"op": "writer.add_comment", "params": {
                        "source": "template.docx", "output": "annotated.docx", "text": "Check", "paragraph": 1}}
                    plan = {"operation_key": "stdio-plan", "checkpoints": True,
                            "handoff_manifest": "handoff.manifest.v1.json",
                            "operations": [add, {"op": "writer.list_comments", "params": {"path": "annotated.docx"}}]}
                    receipt = await call("wps_apply_plan", {"plan": plan})
                    self.assertTrue(receipt["ok"])
                    self.assertEqual(receipt["operations"][1]["result"]["comments"][0]["text"], "Check")
                    result = await call("wps_execute_op", {"operation": {
                        "op": "wps_writer_comments.list", "params": {"path": "annotated.docx"}}})
                    self.assertEqual(result["total"], 1)
                    verified = await call("wps_verify_and_preview", {"path": "annotated.docx"})
                    self.assertTrue(verified["opc"]["valid"])
                    self.assertEqual((await call("wps_job_cancel", {"operation_key": "stdio-plan"}))["result"], "too_late")
                    self.assertTrue((await call("wps_apply_plan", {"plan": plan}))["idempotent_replay"])

                    invalid = await call("wps_execute_op", {"operation": {
                        "op": "writer.list_comments", "params": {"path": "annotated.docx", "offset": "0"}}}, error=True)
                    self.assertEqual(invalid["code"], "INVALID_PARAMETERS")

                    cancelled_plan = {"operation_key": "stdio-cancel", "operations": [{
                        "op": "writer.mail_merge_batch", "params": {"source": "template.docx", "data": "records.csv",
                                                                    "output_dir": ".", "prefix": "abort"}}]}
                    running = asyncio.create_task(call("wps_apply_plan", {"plan": cancelled_plan}))
                    async with asyncio.timeout(18):
                        while True:
                            reply = await client.call_tool("wps_job_status", {"operation_key": "stdio-cancel"})
                            status = reply.structured_content or json.loads(reply.content[0].text)
                            if status.get("state") == "applying":
                                break
                            self.assertFalse(running.done())
                            await asyncio.sleep(0.02)
                    response = await call("wps_job_cancel", {"operation_key": "stdio-cancel"})
                    self.assertEqual(response["result"], "requested")
                    result = await running
                    self.assertEqual(result["state"], "cancelled")
                    self.assertEqual(list(root.glob("abort_*.docx")), [])
