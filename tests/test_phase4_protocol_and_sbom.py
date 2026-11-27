# SPDX-License-Identifier: Apache-2.0
"""Observe the real MCP wire contract and the two installed release profiles."""

import asyncio
from collections import Counter
from contextlib import asynccontextmanager
from importlib import metadata
from importlib.util import find_spec
import json
from pathlib import Path
import re
import subprocess
import sys
from tempfile import TemporaryDirectory
import tomllib
import unittest

from jsonschema import Draft202012Validator
from packaging.requirements import Requirement
from packaging.utils import canonicalize_name


ROOT = Path(__file__).resolve().parents[1]
ENTRY = ROOT / "wps_core_mcp.py"
CLEAN_CONFIG = ("-X", "utf8", "-B")
CLIENTS = {"Claude Code", "Codex", "Antigravity", "Cursor"}
TOOLS = {"wps_status", "wps_discover_ops", "wps_inspect", "wps_execute_op", "wps_apply_plan",
         "wps_verify_and_preview", "wps_job_status", "wps_job_cancel"}
MODERN = "2026-07-28"
HANDSHAKE = "2025-11-25"
TASKS = "io.modelcontextprotocol/tasks"
VERSION_KEY = "io.modelcontextprotocol/protocolVersion"
CAPABILITY_KEY = "io.modelcontextprotocol/clientCapabilities"
CORE_READY = all(find_spec(name) is not None for name in ("docx", "openpyxl", "xlsxwriter", "mcp"))
HAS_LEGACY = find_spec("wps_mcp") is not None


class Wire:
    def __init__(self, process):
        self.process = process
        self.index = 0

    async def send(self, message):
        self.process.stdin.write((json.dumps({"jsonrpc": "2.0", **message}) + "\n").encode("utf-8"))
        await self.process.stdin.drain()

    async def request(self, method, params=None, *, modern=True, version=MODERN, capabilities=None):
        self.index += 1
        arguments = dict(params or {})
        if modern:
            arguments["_meta"] = {VERSION_KEY: version, CAPABILITY_KEY: capabilities or {}}
        await self.send({"id": self.index, "method": method, "params": arguments})
        line = await asyncio.wait_for(self.process.stdout.readline(), timeout=20)
        if not line:
            raise AssertionError(f"MCP server exited without a response to {method}")
        result = json.loads(line)
        if result.get("id") != self.index:
            raise AssertionError(f"Unexpected MCP message for {method}: {result}")
        return result

    async def call(self, name, arguments=None, **settings):
        return (await self.request("tools/call", {"name": name, "arguments": arguments or {}}, **settings))["result"]


@asynccontextmanager
async def open_stdio(command, args, cwd):
    process = await asyncio.create_subprocess_exec(
        str(command), *args, cwd=cwd, stdin=asyncio.subprocess.PIPE, stdout=asyncio.subprocess.PIPE,
        stderr=asyncio.subprocess.DEVNULL, limit=1024 * 1024,
    )
    try:
        yield Wire(process)
    finally:
        process.stdin.close()
        try:
            await asyncio.wait_for(process.wait(), timeout=10)
        except asyncio.TimeoutError:
            process.kill()
            await process.wait()
            raise
    if process.returncode != 0:
        raise AssertionError(f"MCP subprocess exited with {process.returncode}")


def offload(path, text):
    return {"op": "ofd.create", "params": {"output": path, "spec": {"text": text}}}


@unittest.skipUnless(CORE_READY, "Phase 4 wire checks require requirements-core.txt")
class ProtocolTests(unittest.IsolatedAsyncioTestCase):
    async def test_modern_wire_rejects_extra_arguments_before_any_write(self):
        from ir.op_catalog import ROUTES

        with TemporaryDirectory(prefix="wps-phase4-wire-") as working:
            root = Path(working)
            entry = [*CLEAN_CONFIG, str(ENTRY), "--root", working]
            async with open_stdio(sys.executable, entry, root) as wire:
                discovery = (await wire.request("server/discover"))["result"]
                self.assertIn(MODERN, discovery["supportedVersions"])
                self.assertEqual(discovery["resultType"], "complete")
                self.assertIn("tools", discovery["capabilities"])
                self.assertNotIn(TASKS, discovery["capabilities"].get("extensions", {}))
                unsupported = await wire.request("server/discover", version="1900-01-01")
                self.assertEqual(unsupported["error"]["code"], -32022)
                self.assertIn(MODERN, unsupported["error"]["data"]["supported"])

                tools = {tool["name"]: tool["inputSchema"] for tool in (await wire.request("tools/list"))["result"]["tools"]}
                self.assertEqual(set(tools), TOOLS)
                for name, schema in tools.items():
                    with self.subTest(tool=name):
                        Draft202012Validator.check_schema(schema)
                        self.assertEqual(schema["type"], "object")
                        self.assertIs(schema.get("additionalProperties"), False)

                actions = [
                    {"op": "et.create", "params": {"output": "probe.xlsx", "sheets": [
                        {"name": "Ledger", "rows": [["ID"], ["0007"]]},
                    ]}},
                    offload("check.ofd", "档案编号 0007\nArchive record"),
                ]
                valid_plan = {"operation_key": "phase4-schema-smoke", "expected_revision": 0, "operations": actions}
                calls = {
                    "wps_status": {},
                    "wps_discover_ops": {"query": "台账"},
                    "wps_inspect": {"path": "probe.xlsx"},
                    "wps_execute_op": {"operation": offload("unexpected.ofd", "Forbidden"), "operation_key": "rejected"},
                    "wps_apply_plan": {"plan": valid_plan},
                    "wps_verify_and_preview": {"path": "probe.xlsx"},
                    "wps_job_status": {"operation_key": "phase4-schema-smoke"},
                    "wps_job_cancel": {"operation_key": "phase4-schema-smoke"},
                }
                before = list(root.iterdir())
                for name, fields in calls.items():
                    with self.subTest(unexpected_in=name):
                        reply = await wire.call(name, {**fields, "unexpected": True})
                        self.assertIs(reply["isError"], True, reply)
                        self.assertIn("unexpected", reply["content"][0]["text"])
                        self.assertIn("extra_forbidden", reply["content"][0]["text"])
                self.assertEqual(list(root.iterdir()), before, "A rejected request changed the workspace or WAL")
                self.assertFalse((root / "probe.xlsx").exists())

                nested = await wire.call("wps_apply_plan", {"plan": {**valid_plan, "checkpoints": "false"}})
                self.assertTrue(nested["isError"])
                self.assertIn("bool_type", nested["content"][0]["text"])
                bad_op = await wire.call("wps_execute_op", {"operation": {"op": "et.route", "params": {
                    "feature": "layout", "extra_cells": "1", "unexpected": True,
                }}})
                self.assertTrue(bad_op["isError"])
                failure = bad_op["structuredContent"]
                self.assertEqual(failure["code"], "INVALID_PARAMETERS")
                self.assertIn("extra_forbidden", {item["type"] for item in failure["issues"]})

                async def good(name, arguments=None, **settings):
                    result = await wire.call(name, arguments, **settings)
                    self.assertFalse(result["isError"], result)
                    self.assertEqual(result["resultType"], "complete")
                    return result["structuredContent"]

                status = await good("wps_status", capabilities={"extensions": {TASKS: {}}})
                self.assertEqual(status["components"], ["writer", "et", "wpp", "ofd"])
                self.assertEqual(Path(status["root"]), root.resolve())
                self.assertEqual(status["registered_tools"], len(TOOLS))
                catalog = await good("wps_discover_ops", {"limit": 100, "language": "en"})
                self.assertEqual(catalog["total"], len(ROUTES))
                self.assertEqual({item["op"] for item in catalog["operations"]}, set(ROUTES))
                for name in sorted(ROUTES):
                    details = await good("wps_discover_ops", {"operation": name, "language": "en"})
                    schema = details["params_schema"]
                    Draft202012Validator.check_schema(schema)
                    self.assertIs(schema.get("additionalProperties"), False, name)

                executed = await good("wps_execute_op", {"operation": offload("single.ofd", "单件登记"),
                                                         "operation_key": "single"})
                self.assertEqual(executed["state"], "published")
                published = await good("wps_apply_plan", {"plan": valid_plan})
                self.assertEqual(published["state"], "published")
                self.assertTrue((root / "probe.xlsx").is_file())
                checked = await good("wps_verify_and_preview", {"path": "probe.xlsx"})
                self.assertTrue(checked["ok"] and checked["opc"]["valid"])
                viewed = await good("wps_inspect", {"path": "check.ofd"})
                self.assertEqual(viewed["text"], "档案编号 0007\nArchive record")
                self.assertRegex(viewed["revision_sha256"], r"^[a-f0-9]{64}$")
                job = await good("wps_job_status", {"operation_key": "phase4-schema-smoke"})
                self.assertEqual(job["state"], "published")
                self.assertEqual(job["revision"], published["revision"])
                cancelled = await good("wps_job_cancel", {"operation_key": "phase4-schema-smoke"})
                self.assertEqual(cancelled["result"], "too_late")

    async def test_legacy_clients_can_use_stdio_handshake(self):
        with TemporaryDirectory(prefix="wps-phase4-handshake-") as working:
            async with open_stdio(sys.executable, [*CLEAN_CONFIG, str(ENTRY), "--root", working], working) as wire:
                init = await wire.request("initialize", {"protocolVersion": HANDSHAKE, "capabilities": {},
                                                        "clientInfo": {"name": "phase4", "version": "1"}}, modern=False)
                self.assertEqual(init["result"]["protocolVersion"], HANDSHAKE)
                await wire.send({"method": "notifications/initialized"})
                catalog = (await wire.request("tools/list", modern=False))["result"]
                self.assertEqual({item["name"] for item in catalog["tools"]}, TOOLS)
                reply = await wire.call("wps_status", modern=False)
                self.assertEqual(reply["structuredContent"]["service"], "wps-core")

    async def test_real_stdio_write_with_legacy_imports_blocked(self):
        from benchmarks.reliability_cases import BLOCK_LEGACY_IMPORT

        with TemporaryDirectory(prefix="wps-phase4-mask-") as working:
            bootstrap = BLOCK_LEGACY_IMPORT + """
import runpy
entry = sys.argv.pop(1)
sys.argv[0] = entry
runpy.run_path(entry, run_name="__main__")
if any(name.split('.')[0] == 'wps_mcp' for name in sys.modules):
    raise SystemExit("Legacy module loaded")
"""
            command = [*CLEAN_CONFIG, "-c", bootstrap, str(ENTRY), "--root", working]
            async with open_stdio(sys.executable, command, ROOT) as wire:
                result = await wire.call("wps_execute_op", {"operation": offload("isolated.ofd", "Clean 0007"),
                                                            "operation_key": "isolated"})
                self.assertEqual(result["structuredContent"]["state"], "published")
                checked = await wire.call("wps_verify_and_preview", {"path": "isolated.ofd"})
                self.assertEqual(checked["structuredContent"]["text"], "Clean 0007")

    async def test_four_documented_launch_commands_over_stdio(self):
        guide = (ROOT / "docs" / "MCP_CLIENTS.md").read_text(encoding="utf-8")
        templates = re.findall(r"^## (Claude Code|Codex|Antigravity|Cursor)\n.*?^\x60{3}(json|toml)\n(.*?)^\x60{3}",
                               guide, flags=re.MULTILINE | re.DOTALL)
        self.assertEqual(Counter(host for host, _, _ in templates), Counter(CLIENTS))
        entries = {}
        for host, language, body in templates:
            config = tomllib.loads(body) if language == "toml" else json.loads(body)
            block = config["mcp_servers" if language == "toml" else "mcpServers"]["wps-core"]
            self.assertEqual(block["command"], "C:/WPSCore/.venv/Scripts/python.exe")
            self.assertEqual(block["args"], [*CLEAN_CONFIG, "C:/WPSCore/wps_core_mcp.py", "--root", "C:/WPSWork"])
            entries[host] = block

        for host, block in entries.items():
            with self.subTest(template=host), TemporaryDirectory(prefix="wps-phase4-client-") as working:
                paths = {"C:/WPSCore/wps_core_mcp.py": str(ENTRY), "C:/WPSWork": working,
                         "C:/WPSCore/.venv/Scripts/python.exe": sys.executable}
                args = [paths.get(value, value) for value in block["args"]]
                async with open_stdio(paths[block["command"]], args, working) as wire:
                    catalog = (await wire.request("tools/list"))["result"]
                    self.assertEqual({item["name"] for item in catalog["tools"]}, TOOLS)
                    status = await wire.call("wps_status")
                    self.assertEqual(status["structuredContent"]["registered_tools"], 8)


class SbomTests(unittest.TestCase):
    def test_spdx_license_policy_and_legacy_requirements_are_explicit(self):
        from scripts.generate_sbom import PERMISSIVE

        document = json.loads((ROOT / "SBOM-core.json").read_text(encoding="utf-8"))
        self.assertEqual(document["spdxVersion"], "SPDX-2.3")
        self.assertEqual(document["dataLicense"], "CC0-1.0")
        self.assertEqual(document["documentDescribes"], ["SPDXRef-WPSCore"])
        names = {canonicalize_name(package["name"]) for package in document["packages"]}
        self.assertNotIn("wps-mcp", names)
        self.assertEqual(len(names), len(document["packages"]))
        for package in document["packages"]:
            license_ids = set(re.findall(r"[A-Za-z0-9.+-]+", package["licenseDeclared"])) - {"AND", "OR"}
            self.assertTrue(license_ids and license_ids <= PERMISSIVE, package["name"])
        archived = [Requirement(line) for line in (ROOT / "requirements.txt").read_text(encoding="utf-8").splitlines()
                    if line and not line.startswith("#")]
        self.assertIn(Requirement("wps-mcp==2026.10.30"), archived)

    @unittest.skipUnless(CORE_READY and not HAS_LEGACY, "regenerate the SPDX snapshot in the standalone core")
    def test_sbom_regenerates_and_verifies_actual_core_versions(self):
        from core.sbom import inventory

        installed, edges, direct = inventory()
        document = json.loads((ROOT / "SBOM-core.json").read_text(encoding="utf-8"))
        packages = {canonicalize_name(package["name"]): package for package in document["packages"][1:]}
        self.assertEqual(set(packages), set(installed))
        identifiers = {name: package["SPDXID"] for name, package in packages.items()}
        expected = {(identifiers[name], identifiers[dependency]) for name, dependencies in edges.items()
                    for dependency in dependencies} | {("SPDXRef-WPSCore", identifiers[name]) for name in direct}
        observed = {(item["spdxElementId"], item["relatedSpdxElement"]) for item in document["relationships"]
                    if item["relationshipType"] == "DEPENDS_ON"}
        self.assertEqual(observed, expected)
        for name, package in packages.items():
            self.assertEqual(package["versionInfo"], metadata.version(name), name)
        with TemporaryDirectory(prefix="wps-phase4-sbom-") as working:
            output = Path(working) / "reproduced.json"
            command = [sys.executable, "-B", str(ROOT / "scripts" / "generate_sbom.py"), "--output", str(output)]
            result = subprocess.run(command, check=True, capture_output=True, text=True, encoding="utf-8", timeout=15)
            self.assertIn("0 AGPL declarations", result.stdout)
            self.assertEqual(output.read_bytes(), (ROOT / "SBOM-core.json").read_bytes())
            subprocess.run([*command, "--check"], check=True, capture_output=True, timeout=15)

    @unittest.skipUnless(HAS_LEGACY, "legacy distribution is verified in the frozen compatibility interpreter")
    def test_legacy_distribution_is_the_separate_agpl_package(self):
        legacy = metadata.distribution("wps-mcp")
        self.assertEqual(legacy.version, "2026.10.30")
        self.assertEqual(legacy.metadata["License-Expression"], "AGPL-3.0-only")
        result = subprocess.run([sys.executable, "-B", str(ROOT / "scripts" / "generate_sbom.py"), "--check"],
                                capture_output=True, text=True, encoding="utf-8", timeout=15)
        self.assertEqual(result.returncode, 1)
        self.assertIn("must be absent", result.stderr)


if __name__ == "__main__":
    unittest.main()
