"""Portable P0 contracts and an opt-in installed typelib read."""

import ast
from concurrent.futures import ThreadPoolExecutor
from contextlib import closing
from dataclasses import replace
from importlib.util import find_spec
import json
from pathlib import Path
import sqlite3
import subprocess
import sys
from tempfile import TemporaryDirectory
from threading import Barrier
from types import SimpleNamespace
import unittest

from core.capability_profile import (
    CapabilityProfile, InterfaceGate, ProfileStore, Status, TRIGGER_DISPID, TRIGGER_PARAMETERS, TriggerGate,
)
from core.com_ex import IIDS, com_error, load_comtypes_typelib, temporary_open_options, typed_interface
from core.session import HostToken, SessionConflict, SessionGuard, disk_token
from core.wal import CancelResult, InvalidTransition, Ledger, LedgerConflict, State, request_digest
from tests.fixtures import HAS_MCP_2, MCP_SKIP, ROOT, ofd_parts, write_zip
from verify.ofd_inspector import inspect_ofd


class TemporaryFiles(unittest.TestCase):
    def setUp(self):
        self.path = Path(self.enterContext(TemporaryDirectory()))


class CleanRoomTests(unittest.TestCase):
    def test_no_legacy_imports_or_distribution_requirement(self):
        files = [ROOT / "wps_saved_presentation.py", ROOT / "wps_core_mcp.py"]
        for directory in ("core", "ir", "writer", "spreadsheet", "presentation", "ofd", "verify", "tests/p0_probes"):
            files.extend((ROOT / directory).rglob("*.py"))
        violations = []
        for path in files:
            for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"), filename=str(path))):
                if isinstance(node, ast.Import):
                    names = [alias.name for alias in node.names]
                elif isinstance(node, ast.ImportFrom):
                    names = [node.module or ""]
                else:
                    continue
                if any(name.split(".")[0] == "wps_mcp" for name in names):
                    violations.append(f"{path.relative_to(ROOT)}:{node.lineno}")
        self.assertEqual(violations, [])
        direct = [
            line.split("==")[0] for line in (ROOT / "requirements-core.txt").read_text(encoding="utf-8").splitlines()
            if line and not line.startswith("#")
        ]
        self.assertCountEqual(direct, [
            "lxml", "mcp", "pillow", "pydantic", "python-pptx", "pywin32", "comtypes",
            "python-docx", "openpyxl", "xlsxwriter",
        ])

    def _isolated(self, script):
        result = subprocess.run(
            [sys.executable, "-B", "-c", "import sys\nsys.modules['wps_mcp'] = None\n" + script],
            cwd=ROOT, capture_output=True, text=True, timeout=30, encoding="utf-8", errors="replace",
        )
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)
        self.assertIn("clean-room execution passed", result.stdout)

    def test_core_and_verify_execute_with_legacy_package_masked(self):
        self._isolated("""
from importlib import import_module
from pathlib import Path
from pkgutil import walk_packages
from tempfile import TemporaryDirectory
import core
import verify
from core.capability_profile import ProfileStore
from core.session import HostToken, SessionGuard
from core.wal import Ledger
from tests.fixtures import ofd_parts, write_zip
from verify.ofd_inspector import inspect_ofd

for namespace in (core, verify):
    for item in walk_packages(namespace.__path__, namespace.__name__ + "."):
        import_module(item.name)
with TemporaryDirectory() as directory:
    path = Path(directory)
    assert Ledger(path / "ledger.sqlite").accept("x", {"task": 1}).state == "accepted"
    assert ProfileStore(path).load("12.1.0.29690").trigger_path("12.1.0.29690") == "saved_ooxml"
    assert SessionGuard(lambda: HostToken("file", 1, False)).capture(path / "new.docx").disk is None
    write_zip(path / "test.ofd", ofd_parts())
    assert inspect_ofd(path / "test.ofd")["structural_valid"]
assert sys.modules["wps_mcp"] is None
print("clean-room execution passed")
""")

    @unittest.skipUnless(HAS_MCP_2, MCP_SKIP)
    def test_saved_presentation_executes_with_legacy_package_masked(self):
        self._isolated("""
from pathlib import Path
from tempfile import TemporaryDirectory
from tests.p0_probes.wpp import make_seed, _make_ooxml
from wps_saved_presentation import inspect_saved

with TemporaryDirectory() as directory:
    source, output = (Path(directory) / name for name in ("src.pptx", "dst.pptx"))
    make_seed(source)
    assert _make_ooxml(source, output)["changed_parts"] == ["ppt/slides/slide1.xml"]
    assert inspect_saved(output, 1)["effect_count"] == 2
assert sys.modules["wps_mcp"] is None
print("clean-room execution passed")
""")


class LedgerTests(TemporaryFiles):
    def setUp(self):
        super().setUp()
        self.db = self.path / "transactions.sqlite"
        self.ledger = Ledger(self.db)

    def _state(self, key, state):
        operation = self.ledger.accept(key, {"action": "edit", "slide": 1})
        for target in (State.APPLYING, State.STAGED, State.VERIFIED):
            if operation.state == state:
                break
            operation = self.ledger.advance(operation, target)
        return operation

    def test_normal_journal_and_same_key_conflict(self):
        operation = self.ledger.accept("job", {"b": ["测试", 7], "a": True})
        self.assertEqual(operation, self.ledger.accept("job", {"a": True, "b": ["测试", 7]}))
        self.assertEqual(len(bytes.fromhex(operation.request_sha256)), 32)
        with self.assertRaises(LedgerConflict):
            self.ledger.accept("job", {"a": True, "b": ["测试", 8]})
        with self.assertRaises(ValueError):
            request_digest({"input": float("nan")})
        with self.assertRaises(TypeError):
            request_digest({"input": {1: "invalid JSON key"}})
        with self.assertRaises(InvalidTransition):
            self.ledger.advance(operation, State.STAGED)
        applying = self.ledger.advance(operation, State.APPLYING)
        with self.assertRaises(LedgerConflict):
            self.ledger.advance(operation, State.APPLYING)
        staged = self.ledger.advance(applying, State.STAGED, evidence={"artifact": "stage.pptx"})
        verified = self.ledger.advance(staged, State.VERIFIED)
        output = self.path / "written"
        published = self.ledger.publish(verified, lambda: output.write_bytes(b"verified"), evidence={"size": 8})
        self.assertEqual(output.read_bytes(), b"verified")
        self.assertEqual(Ledger(self.db).get("job"), published)
        self.assertEqual(self.ledger.cancel("job"), CancelResult.TOO_LATE)
        history = self.ledger.history("job")
        self.assertEqual([entry["state"] for entry in history], [
            "accepted", "applying", "staged", "verified", "verified", "published",
        ])
        self.assertEqual(history[2]["evidence"], {"artifact": "stage.pptx"})
        with closing(sqlite3.connect(self.db)) as connection:
            self.assertEqual(connection.execute("PRAGMA journal_mode").fetchone()[0], "wal")

    def test_four_cancel_outcomes_block_future_writes(self):
        self._state("new", State.ACCEPTED)
        self.assertEqual(self.ledger.cancel("new"), CancelResult.CANCELLED)
        self.assertEqual(self.ledger.cancel("new"), CancelResult.CANCELLED)
        applying = self._state("active", State.APPLYING)
        self.assertEqual(self.ledger.cancel("active"), CancelResult.REQUESTED)
        self.assertEqual(self.ledger.cancel("active"), CancelResult.REQUESTED)
        with self.assertRaises(LedgerConflict):
            self.ledger.advance(applying, State.STAGED)
        requested = self.ledger.get("active")
        self.assertTrue(requested.cancel_requested)
        with self.assertRaises(InvalidTransition):
            self.ledger.advance(requested, State.STAGED)
        cancelled = self.ledger.reconcile(requested, State.CANCELLED, evidence={"cleanup": "no staged file"})
        self.assertEqual(cancelled.state, State.CANCELLED)
        for state in (State.STAGED, State.VERIFIED):
            operation = self._state(state.value, state)
            self.assertEqual(self.ledger.cancel(operation.operation_key), CancelResult.RECONCILE_REQUIRED)
            current = self.ledger.get(operation.operation_key)
            self.assertEqual(current.state, State.NEEDS_RECONCILE)
            with self.assertRaises(InvalidTransition):
                self.ledger.reconcile(current, State.VERIFIED, evidence={"cleanup": True})
            self.assertEqual(self.ledger.reconcile(
                current, State.CANCELLED, evidence={"cleanup": True},
            ).state, State.CANCELLED)
        published = self.ledger.publish(self._state("done", State.VERIFIED), lambda: None)
        self.assertEqual(self.ledger.cancel(published.operation_key), CancelResult.TOO_LATE)

    def test_unknown_and_interrupted_commits_require_reconciliation(self):
        applying = self._state("native", State.APPLYING)
        uncertain = self.ledger.advance(applying, State.NEEDS_RECONCILE, evidence={"transport": "lost"})
        with self.assertRaises(ValueError):
            self.ledger.reconcile(uncertain, State.ACCEPTED, evidence={})
        with self.assertRaises(InvalidTransition):
            self.ledger.advance(uncertain, State.APPLYING)
        self.assertEqual(self.ledger.reconcile(
            uncertain, State.STAGED, evidence={"artifact_sha256_checked": True},
        ).state, State.STAGED)
        verified = self._state("failure", State.VERIFIED)

        def fail():
            raise OSError("filesystem outcome unknown")

        with self.assertRaisesRegex(OSError, "outcome unknown"):
            self.ledger.publish(verified, fail)
        self.assertEqual(self.ledger.get("failure").state, State.NEEDS_RECONCILE)
        self.assertEqual(self.ledger.history("failure")[-1]["action"], "publish_error")

        class Interrupted(BaseException):
            pass

        token = self._state("crash", State.VERIFIED)
        output = self.path / "already-published.pptx"

        def crash():
            output.write_bytes(b"published")
            raise Interrupted

        with self.assertRaises(Interrupted):
            self.ledger.publish(token, crash)
        restarted = Ledger(self.db)
        pending = restarted.get("crash")
        self.assertTrue(pending.publish_pending)
        with self.assertRaises(InvalidTransition):
            restarted.publish(pending, lambda: self.fail("replayed unknown write"))
        self.assertEqual(output.read_bytes(), b"published")
        self.assertEqual(restarted.reconcile(
            pending, State.PUBLISHED, evidence={"readback_sha256": disk_token(output).sha256},
        ).state, State.PUBLISHED)

    def test_concurrent_claim_has_one_winner(self):
        operation = self._state("claim", State.ACCEPTED)
        start = Barrier(2)

        def claim():
            start.wait(5)
            try:
                return self.ledger.advance(operation, State.APPLYING).state
            except LedgerConflict:
                return "conflict"

        with ThreadPoolExecutor(2) as pool:
            attempts = [pool.submit(claim) for _ in range(2)]
            self.assertCountEqual([job.result(10) for job in attempts], ["applying", "conflict"])


class SessionTests(TemporaryFiles):
    def setUp(self):
        super().setUp()
        self.host = HostToken("document-1", 8, False)
        self.guard = SessionGuard(lambda: self.host)
        self.doc = self.path / "asset.pptx"
        self.stage = self.path / "stage.pptx"
        self.stage.write_bytes(b"verified stage")

    def test_host_identity_generation_dirty_and_disk_conflicts(self):
        self.doc.write_bytes(b"original")
        token = self.guard.capture(self.doc)
        for update in ({"document_id": "other"}, {"generation": 9}, {"dirty": True}):
            with self.subTest(update=update):
                self.host = replace(token.host, **update)
                with self.assertRaises(SessionConflict):
                    self.guard.publish(disk_token(self.stage), token)
        with self.assertRaisesRegex(SessionConflict, "unsaved"):
            self.guard.capture(self.doc)
        self.host = token.host
        identical = self.path / "replaced"
        identical.write_bytes(b"original")
        identical.replace(self.doc)
        with self.assertRaisesRegex(SessionConflict, "saved file"):
            self.guard.check(token)
        self.assertEqual(self.doc.read_bytes(), b"original")

    def test_same_volume_publish_replace_and_no_clobber(self):
        token = self.guard.capture(self.doc)
        staged = disk_token(self.stage)
        self.guard.publish(staged, token)
        self.assertEqual(self.doc.read_bytes(), b"verified stage")
        self.assertFalse(self.stage.exists())
        self.stage.write_bytes(b"next")
        with self.assertRaises(SessionConflict):
            self.guard.publish(disk_token(self.stage), token)
        token = self.guard.capture(self.doc)
        staged = disk_token(self.stage)
        with self.assertRaisesRegex(SessionConflict, "same volume"):
            self.guard.publish(replace(staged, identity=(staged.identity[0] + 1, *staged.identity[1:])), token)
        self.stage.write_bytes(b"altered")
        with self.assertRaisesRegex(SessionConflict, "staged file changed"):
            self.guard.publish(staged, token)
        self.assertEqual(self.doc.read_bytes(), b"verified stage")
        self.guard.publish(disk_token(self.stage), token)
        self.assertEqual(self.doc.read_bytes(), b"altered")

    def test_cooperating_publishers_serialize(self):
        self.doc.write_bytes(b"original")
        target = self.guard.capture(self.doc)
        second = self.path / "second.pptx"
        second.write_bytes(b"second")
        staged = [disk_token(path) for path in (self.stage, second)]
        start = Barrier(2)

        def publish(candidate):
            start.wait(5)
            try:
                self.guard.publish(candidate, target)
                return "published"
            except SessionConflict:
                return "conflict"

        with ThreadPoolExecutor(2) as pool:
            self.assertCountEqual(list(pool.map(publish, staged)), ["published", "conflict"])
        self.assertIn(self.doc.read_bytes(), (b"verified stage", b"second"))


class ProfileTests(TemporaryFiles):
    def test_exact_build_and_all_required_checks(self):
        build = "12.1.0.29690"
        next_build = "12.1.0.29691"
        store = ProfileStore(self.path)
        self.assertEqual(store.load(build).trigger_path(build), "saved_ooxml")
        interface = InterfaceGate(
            qi=Status.PASSED, comtypes=Status.PASSED, comtypes_semantics=Status.PASSED, build_attested=True,
        )
        trigger = TriggerGate(
            status=Status.PASSED, dispid=TRIGGER_DISPID, parameters=TRIGGER_PARAMETERS, reference_matches=True,
            saved_reopen=True, duplicate_slide=True, repeat_clicks=True, last_document_reconnect=True,
            backend="pywin32",
        )
        profile = CapabilityProfile(build, {"_DocumentEx": interface}, trigger, Status.PASSED)
        path = store.save(profile)
        self.assertEqual(store.load(build), profile)
        self.assertTrue(profile.allows_interface(build, "_DocumentEx", "comtypes"))
        self.assertFalse(profile.allows_interface(next_build, "_DocumentEx", "comtypes"))
        self.assertFalse(profile.allows_interface(build, "_DocumentEx", "pywin32"))
        self.assertFalse(InterfaceGate(
            qi=Status.PASSED, comtypes=Status.PASSED, pywin32_semantics=Status.PASSED, build_attested=True,
        ).allows("comtypes"))
        self.assertFalse(replace(interface, build_attested=False).allows("comtypes"))
        self.assertEqual(profile.trigger_path(build), "com")
        self.assertEqual(profile.trigger_path(next_build), "saved_ooxml")
        for name in ("reference_matches", "saved_reopen", "duplicate_slide", "repeat_clicks", "last_document_reconnect"):
            self.assertFalse(replace(trigger, **{name: False}).allows_com)
        self.assertFalse(replace(trigger, parameters=TRIGGER_PARAMETERS[:-1]).allows_com)
        self.assertFalse(replace(trigger, status=Status.BLOCKED).allows_com)
        blob = json.loads(path.read_text(encoding="utf-8"))
        blob["build"] = next_build
        path.write_text(json.dumps(blob), encoding="utf-8")
        self.assertEqual(store.load(build).trigger_path(build), "saved_ooxml")
        path.write_text("{", encoding="utf-8")
        self.assertFalse(store.load(build).allows_interface(build, "_DocumentEx", "comtypes"))
        with self.assertRaises(ValueError):
            store.load("../profile")


class ComContractTests(unittest.TestCase):
    def test_open_options_restore_after_exception_and_on_shared_instance(self):
        app = SimpleNamespace(DisplayAlerts=3)
        extension = SimpleNamespace(SilentOpenMode=False)
        with self.assertRaisesRegex(RuntimeError, "probe failed"):
            with temporary_open_options(app, extension, silent=True, display_alerts=0, allow_changes=True) as log:
                self.assertEqual((app.DisplayAlerts, extension.SilentOpenMode), (0, True))
                raise RuntimeError("probe failed")
        self.assertEqual((app.DisplayAlerts, extension.SilentOpenMode), (3, False))
        self.assertTrue(log["DisplayAlerts"]["restored"])
        self.assertTrue(log["SilentOpenMode"]["restored"])
        with temporary_open_options(app, extension, silent=True, display_alerts=0) as shared:
            self.assertEqual(shared["DisplayAlerts"]["set"]["status"], "not_run")
            self.assertFalse(extension.SilentOpenMode)

    def test_hresult_capture_includes_dispatch_server_result(self):
        error = RuntimeError("RPC call")
        error.hresult = -2147352567
        error.excepinfo = (0, None, None, None, 0, -2147417851)
        detail = com_error(error)
        self.assertEqual(detail["hresult"], "0x80020009")
        self.assertEqual(detail["server_hresult"], "0x80010105")

    @unittest.skipUnless(sys.platform == "win32" and find_spec("comtypes") is not None, "requires Windows comtypes")
    def test_installed_apiex_typelib_binds_all_six_iids_in_memory(self):
        from tests.p0_probes.native import COMPONENTS, find_install

        try:
            registration = find_install(COMPONENTS["writer"])
        except FileNotFoundError:
            self.skipTest("WPS local-server registration is absent")
        path = Path(registration["executable"]).with_name("wpsapiex.dll")
        if not path.is_file():
            self.skipTest("installed wpsapiex.dll is absent")
        module = load_comtypes_typelib(path)
        for name, iid in IIDS.items():
            with self.subTest(interface=name):
                interface = typed_interface(module, name, iid)
                self.assertEqual(str(interface._iid_).upper(), iid)


class OfdTests(TemporaryFiles):
    def _inspect(self, parts):
        path = self.path / "report.ofd"
        write_zip(path, parts)
        return inspect_ofd(path)

    def test_signed_package_resources_text_and_declared_coverage(self):
        result = self._inspect(ofd_parts())
        self.assertTrue(result["structural_valid"], result["issues"])
        self.assertEqual(result["text"], "表格一\n表格二")
        document = result["documents"][0]
        self.assertEqual(document["resource_parts"], ["Doc_0/PublicRes.xml", "Doc_0/DocumentRes.xml"])
        self.assertEqual(document["pages"][0]["resource_parts"], ["Doc_0/Pages/P0/PageRes.xml"])
        signatures = result["signatures"]
        self.assertEqual(signatures["presence"], "declared")
        self.assertEqual(signatures["cryptographic_verification"], "not_performed")
        entry = signatures["declarations"][0]["entries"][0]
        self.assertEqual(entry["document_and_pages_not_declared"], ["Doc_0/Pages/P1/Content.xml"])
        self.assertTrue(all(item["exists"] for item in entry["coverage"]))

    def test_absent_unreferenced_and_missing_signature_declaration(self):
        self.assertEqual(self._inspect(ofd_parts(signed=False))["signatures"]["presence"], "absent")
        signed = ofd_parts()
        signed["OFD.xml"] = ofd_parts(signed=False)["OFD.xml"]
        self.assertEqual(self._inspect(signed)["signatures"]["presence"], "present_unreferenced")
        broken = ofd_parts()
        del broken["Doc_0/Signs/Signatures.xml"]
        result = self._inspect(broken)
        self.assertFalse(result["structural_valid"])
        self.assertEqual(result["signatures"]["presence"], "declared_missing")

    def test_missing_media_unknown_resource_and_escaping_docroot(self):
        broken = ofd_parts()
        del broken["Doc_0/Res/sample.png"]
        page = "Doc_0/Pages/P0/Content.xml"
        broken[page] = broken[page].replace('Font="5"', 'Font="99"')
        issues = self._inspect(broken)["issues"]
        self.assertTrue(any("missing package part: Doc_0/Res/sample.png" in issue["message"] for issue in issues))
        self.assertTrue(any("unknown resource ID: '99'" in issue["message"] for issue in issues))
        broken["OFD.xml"] = broken["OFD.xml"].replace("Doc_0/Document.xml", "../Document.xml")
        self.assertTrue(any("escapes root" in i["message"] for i in self._inspect(broken)["issues"]))

    def test_rejects_doctype_and_malformed_zip(self):
        parts = ofd_parts(signed=False)
        parts["OFD.xml"] = '<!DOCTYPE OFD [<!ENTITY x SYSTEM "file:///does-not-exist">]>' + parts["OFD.xml"]
        self.assertIn("DOCTYPE", self._inspect(parts)["issues"][0]["message"])
        path = self.path / "invalid.ofd"
        path.write_bytes(b"invalid")
        self.assertFalse(inspect_ofd(path)["structural_valid"])
