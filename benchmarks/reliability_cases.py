# SPDX-License-Identifier: Apache-2.0
"""Exercise routing decisions, interrupted publication and runtime isolation."""

from concurrent.futures import ThreadPoolExecutor
from dataclasses import replace
from pathlib import Path
from threading import Barrier
import os
import subprocess
import sys

from core.capability_profile import (
    CapabilityProfile, InterfaceGate, ProfileStore, Status, TRIGGER_DISPID, TRIGGER_PARAMETERS, TriggerGate,
)
from core.handoff import Handoff
from core.session import HostToken, SessionConflict, SessionGuard, disk_token
from ir.plan_schema import WpsOperation, WpsOpPlan
from ir.router import choose_et, workbook_facts
from scripts.generate_sbom import core_sbom

from .checks import require
from .fixtures import add_opaque_parts, apply, csv_seed, operation as op, sheet_values
from .writer_et_cases import sheet


ROOT = Path(__file__).resolve().parents[1]
ATTESTED_FIXTURE = "12.1.0.29690"
CRASH_EXIT = 73

BLOCK_LEGACY_IMPORT = """
import importlib.abc
import sys

class RejectLegacy(importlib.abc.MetaPathFinder):
    def find_spec(self, fullname, path=None, target=None):
        if fullname.split('.')[0] == 'wps_mcp':
            raise SystemExit('Legacy import attempted: ' + fullname)

sys.meta_path.insert(0, RejectLegacy())
"""


def dual_plane(root, _audit):
    apply(root, "et-route-seed", op("et.create", output="small.xlsx", sheets=[sheet("Summary", [["Site"], ["North"]])]))
    normal = root / "small.xlsx"
    extension = add_opaque_parts(normal, root / "vendor.xlsx")
    profile = CapabilityProfile(ATTESTED_FIXTURE, et_native={"layout": Status.PASSED})
    standard = choose_et("layout", facts=workbook_facts(normal), build=ATTESTED_FIXTURE, profile=profile)
    vendor = choose_et("layout", facts=workbook_facts(extension), build=ATTESTED_FIXTURE, profile=profile)
    forced = choose_et("layout", facts=workbook_facts(extension), build=ATTESTED_FIXTURE, profile=profile, prefer="com")
    require((standard["plane"], standard["backend"]) == ("A", "clean_com"), f"Small supported route differs: {standard}")
    require(vendor["plane"] == "B" and "unknown_opc_parts" in vendor["reasons"]
            and len(vendor["workbook"]["unknown_parts"]) == 2, f"Unknown parts did not force Plane B: {vendor}")
    require(forced["plane"] is None, "Mandatory native route should be declined when unknown parts are present")
    public = Handoff(root).read(WpsOperation(op="et.route", params={
        "source": extension.name, "feature": "layout",
    }))
    require(public["plane"] == "B" and "unknown_opc_parts" in public["reasons"], f"Public route differs: {public}")
    return {"eligible": "A", "opaque_package": "B", "forced_com": None, "capability_input": "synthetic_attestation"}


def large_external_csv(root, _audit):
    row_count = 40_000
    source = csv_seed(root / "measurements.csv",
                      ((index, f"{index:06}", "=SUM(1,2)", "归档") for index in range(row_count)))
    operations = [
        op("et.create", output="stream.xlsx", sheets=[{"name": "Stream", "data": {"path": source.name}}]),
        op("et.write_routed", source="stream.xlsx", output="review.xlsx",
           writes=[{"sheet": "Stream", "rows": [["Reviewed"]]}]),
    ]
    plan = WpsOpPlan(operation_key="et-streaming-plan", operations=operations)
    require(len(plan.model_dump_json().encode("utf-8")) < 1000 and source.stat().st_size > 500_000,
            "The large table must remain external to the plan")
    result = Handoff(root).apply(plan)
    route = result["operations"][1]["result"]["route"]
    require(result["state"] == "published" and result["operations"][0]["result"]["cells"] == 160_000
            and route["plane"] == "B" and "large_workload" in route["reasons"], f"External streaming route differs: {route}")
    first, last, count = None, None, 0
    for count, row in enumerate(sheet_values(root / "review.xlsx", "Stream"), 1):
        if count == 1:
            first = row
        last = row
    require(count == row_count and first == ("Reviewed", "000000", "=SUM(1,2)", "归档")
            and last == ("39999", "039999", "=SUM(1,2)", "归档"), "File-backed streaming rows did not survive")
    return {"rows": count, "input_bytes": source.stat().st_size, "plane": route["plane"]}


def _crash_plan():
    return WpsOpPlan(operation_key="journal-recover", operations=[
        op("et.create", output=f"part-{name}.xlsx", sheets=[sheet("Data", [["ID"], [f"000{name}"]])])
        for name in (1, 2)
    ], handoff_manifest="handoff.manifest.v1.json")


def _crash_after_first_publication(root):
    publish = SessionGuard.publish

    def interrupt(guard, staged, expected):
        publish(guard, staged, expected)
        os._exit(CRASH_EXIT)

    SessionGuard.publish = interrupt
    Handoff(root).apply(_crash_plan())


def wal_crash(root, _audit):
    child = subprocess.run([
        sys.executable, "-X", "utf8", "-B", "-c",
        "from pathlib import Path; import sys; "
        "from benchmarks.reliability_cases import _crash_after_first_publication; "
        "_crash_after_first_publication(Path(sys.argv[1]))", str(root),
    ], cwd=ROOT, capture_output=True, text=True, encoding="utf-8", timeout=30)
    require(child.returncode == CRASH_EXIT, f"Child missed the durable publication fault: {child.stderr}")
    job = Handoff(root)
    before = job.status("journal-recover")
    first, second = root / "part-1.xlsx", root / "part-2.xlsx"
    require(before["publish_pending"] and before["history"][-1]["action"] == "begin_publish"
            and first.is_file() and not second.exists(), "A partial publication was not durable across process exit")
    existing = disk_token(first)
    result = job.apply(_crash_plan())
    after = job.status("journal-recover")
    require(result["idempotent_replay"] and result["state"] == after["state"] == "published"
            and not after["publish_pending"] and disk_token(first) == existing and second.is_file(),
            "Recovery failed or altered an already published artifact")
    require(any(event["action"] == "reconcile" for event in after["history"])
            and list(sheet_values(first)) == [("ID",), ("0001",)]
            and list(sheet_values(second)) == [("ID",), ("0002",)], "Recovery journal or output rows differ")
    return {"interrupted_child_exit": child.returncode, "published_before_restart": 1, "published_after_restart": 3}


def dual_tokens(root, _audit):
    target = root / "target.bin"
    target.write_bytes(b"working copy")
    host = HostToken("scope-document", 1, False)
    guard = SessionGuard(lambda: host)
    earlier = guard.capture(target)
    stale = root / "stale.bin"
    stale.write_bytes(b"stale candidate")
    host = replace(host, generation=2)
    try:
        guard.publish(disk_token(stale), earlier)
    except SessionConflict as error:
        require("host" in str(error), str(error))
    else:
        raise ValueError("A stale host token was accepted")
    require(target.read_bytes() == b"working copy", "Stale host changed the destination")

    external_token = guard.capture(target)
    target.write_bytes(b"external edit")
    try:
        guard.publish(disk_token(stale), external_token)
    except SessionConflict as error:
        require("saved file" in str(error), str(error))
    else:
        raise ValueError("A stale disk token was accepted")
    require(target.read_bytes() == b"external edit", "Stale disk version was overwritten")

    snapshot = guard.capture(target)
    contenders = [root / name for name in ("one.bin", "two.bin")]
    barrier = Barrier(2)
    for contender in contenders:
        contender.write_bytes(contender.name.encode("ascii"))

    def compete(contender):
        token = disk_token(contender)
        barrier.wait(timeout=10)
        try:
            guard.publish(token, snapshot)
        except SessionConflict:
            return None
        return contender.name

    with ThreadPoolExecutor(max_workers=2) as pool:
        winners = [name for name in pool.map(compete, contenders) if name is not None]
    require(len(winners) == 1 and target.read_bytes() == winners[0].encode("ascii"),
            f"Cooperating writers did not serialize: {winners}")
    return {"host_conflicts": 1, "disk_conflicts": 1, "competing_publishers": 2, "winners": len(winners)}


def capability_downgrade(root, _audit):
    build = ATTESTED_FIXTURE
    trigger = TriggerGate(status=Status.PASSED, dispid=TRIGGER_DISPID, parameters=TRIGGER_PARAMETERS,
                          reference_matches=True, saved_reopen=True, duplicate_slide=True, repeat_clicks=True,
                          last_document_reconnect=True, backend="pywin32")
    interface = InterfaceGate(qi=Status.PASSED, pywin32=Status.PASSED, pywin32_semantics=Status.PASSED,
                              build_attested=True)
    profile = CapabilityProfile(build, {"_EtApplicationEx": interface}, trigger, et_native={"layout": Status.PASSED})
    store = ProfileStore(root)
    store.save(profile)
    matched = store.load(build)
    require(matched.allows_interface(build, "_EtApplicationEx", "pywin32") and matched.trigger_path(build) == "com",
            "Exact passing capability profile did not admit the modeled route")
    other = "12.1.0.29691"
    mismatched = store.load(other)
    require(not matched.allows_interface(other, "_EtApplicationEx", "pywin32")
            and choose_et("layout", build=other, profile=mismatched)["plane"] == "B"
            and mismatched.trigger_path(other) == "saved_ooxml", "Build mismatch promoted unattested evidence")
    store.save(replace(profile, trigger=replace(trigger, saved_reopen=False)))
    failed = store.load(build)
    require(failed.trigger_path(build) == "saved_ooxml", "A failed save/reopen check permitted native triggering")
    (root / f"{build}.json").write_text("{broken evidence", encoding="utf-8")
    corrupt = store.load(build)
    require(not corrupt.allows_interface(build, "_EtApplicationEx", "pywin32")
            and choose_et("layout", build=build, profile=corrupt)["plane"] == "B", "Corrupt evidence was trusted")
    return {"exact_profile_trigger": "com", "build_mismatch_trigger": "saved_ooxml",
            "failed_reopen_trigger": "saved_ooxml", "corrupt_layout": "B", "capability_input": "synthetic_attestation"}


def clean_room(root, _audit):
    snapshot = core_sbom()
    child = subprocess.run([
        sys.executable, "-X", "utf8", "-B", "-c", BLOCK_LEGACY_IMPORT + """
from pathlib import Path
from benchmarks.fixtures import apply, operation
from verify.office_drc import verify_office
from wps_core_mcp import build_server

root = Path(sys.argv[1])
build_server(root)
data = apply(root, "isolated-ofd", operation("ofd.create", output="sealed.ofd", spec={"text": "Archive 0007"}))
if data["state"] != "published" or verify_office(root / "sealed.ofd")["text"] != "Archive 0007":
    raise SystemExit("Clean-room artifact mismatch")
if any(name.split('.')[0] == 'wps_mcp' for name in sys.modules):
    raise SystemExit("Legacy module loaded")
""", str(root),
    ], cwd=ROOT, capture_output=True, text=True, encoding="utf-8", timeout=30)
    require(child.returncode == 0 and (root / "sealed.ofd").is_file(), f"Clean-room process failed: {child.stderr}")
    return {"runtime_distributions": len(snapshot["packages"]) - 1, "agpl_declared_packages": 0,
            "legacy_imports_loaded": 0}
