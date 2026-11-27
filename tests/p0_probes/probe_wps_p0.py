# SPDX-License-Identifier: Apache-2.0
"""Run the three WPS P0 experiments on this Windows host."""

import argparse
from dataclasses import asdict
from datetime import datetime, timezone
from importlib.metadata import PackageNotFoundError, version
import json
import os
from pathlib import Path
import sys
from tempfile import TemporaryDirectory

if __package__ in (None, ""):
    sys.path.insert(0, str(Path(__file__).resolve().parents[2]))

from core.capability_profile import CapabilityProfile, InterfaceGate, ProfileStore, Status, TriggerGate
from core.com_ex import com_error, observe, outcome
from tests.p0_probes.native import COMPONENTS, find_install, probe_apiex
from tests.p0_probes.wpp import probe_trigger


_PROBES = ("wpsapiex", "wpp_trigger", "publish_xml")
_POLICY_KEYS = (
    r"Software\Policies\Kingsoft\Office\6.0\common",
    r"Software\Policies\Kingsoft\Office\6.0\common\jsaddons",
    r"Software\Kingsoft\Office\6.0\common\jsaddons",
    r"Software\Kingsoft\Office\6.0\common\JsApi",
)
_POLICY_VALUES = ("JsApiPlugin", "JsApiShowWebDebugger", "DisableJsAddons", "DisableWpsAddon")


def _registry_policy():
    import winreg

    report = []
    for name, hive in (("HKCU", winreg.HKEY_CURRENT_USER), ("HKLM", winreg.HKEY_LOCAL_MACHINE)):
        for view, mask in ((64, winreg.KEY_WOW64_64KEY), (32, winreg.KEY_WOW64_32KEY)):
            for subkey in _POLICY_KEYS:
                entry = {"key": f"{name}\\{subkey}", "view": view}
                report.append(entry)
                try:
                    with winreg.OpenKey(hive, subkey, 0, winreg.KEY_READ | mask) as key:
                        entry["present"] = True
                        for value in _POLICY_VALUES:
                            try:
                                value_data, kind = winreg.QueryValueEx(key, value)
                            except FileNotFoundError:
                                continue
                            result = {"type": kind}
                            if kind in (winreg.REG_DWORD, winreg.REG_QWORD):
                                result["numeric_value"] = value_data
                            entry.setdefault("policy_values", {})[value] = result
                except FileNotFoundError:
                    entry["present"] = False
                except OSError as error:
                    entry["error"] = com_error(error)
    return report


def _path_state(path):
    try:
        info = path.stat()
    except FileNotFoundError:
        return {"path": str(path), "present": False}
    except OSError as error:
        return {"path": str(path), "error": com_error(error)}
    if path.is_dir():
        return {"path": str(path), "present": True, "kind": "directory"}
    return {"path": str(path), "present": True, "kind": "file", "size": info.st_size}


def probe_publish_xml(installs):
    report = {"status": "tested", "mode": "read_only", "paths": [], "runtime_load_tested": False}
    builds = {}
    for record in installs.values():
        if record["status"] == "passed":
            location = record["value"]
            parent = Path(location["executable"]).parent
            builds.setdefault(location["build"], set()).add(parent)
    common = []
    for folder in ("APPDATA", "LOCALAPPDATA"):
        if base := os.environ.get(folder):
            addons = Path(base) / "Kingsoft" / "wps" / "jsaddons"
            common.extend(addons / name for name in ("publish.xml", "jsplugins.xml"))
            common.append(addons)
    report["paths"] = [_path_state(path) for path in dict.fromkeys(common)]
    report["per_build"] = {}
    user_config = [
        path for path in report["paths"] if Path(path["path"]).name.casefold() == "publish.xml"
    ]
    for build, parents in builds.items():
        paths = [
            _path_state(parent / name)
            for parent in sorted(parents) for name in (
                "jsaddons", "jsaddons/publish.xml", "jsaddons/jsplugins.xml",
                "cfgs/oem.ini", "cfgs/publish.xml", "cfgs/jsplugins.xml",
            )
        ]
        configs = [path for path in paths if Path(path["path"]).name.casefold() == "publish.xml"] + user_config
        present = any(path.get("kind") == "file" for path in configs)
        report["per_build"][build] = {
            "paths": paths, "publish_xml_presence": present,
            "availability": "present_on_disk" if present else "not_found_in_checked_locations",
        }
    report["registry_policy"] = _registry_policy()
    return report


def _profiles(report):
    builds = {
        record["value"]["build"] for record in report["installations"].values() if record["status"] == "passed"
    }
    results = {}
    probes = report["probes"]
    for build in sorted(builds):
        interfaces = {}
        apiex = probes.get("wpsapiex", {})
        for name, gate in apiex.get("interfaces", {}).items():
            if gate["registered_build"] != build:
                continue
            backend_stage = gate["layer2_wrapper"]
            semantic_stage = gate["layer3_semantics"]
            interfaces[name] = InterfaceGate(
                qi=Status(gate["layer1_qi"]["status"]),
                comtypes=Status(backend_stage["comtypes"]["status"]),
                pywin32=Status(backend_stage["pywin32"]["status"]),
                comtypes_semantics=Status(semantic_stage["comtypes"]["status"]),
                pywin32_semantics=Status(semantic_stage["pywin32"]["status"]),
                build_attested=gate["runtime_build"] == build,
            )
        trigger_data = probes.get("wpp_trigger", {})
        if trigger_data.get("build") == build and "gate" in trigger_data:
            raw = trigger_data["gate"]
            trigger = TriggerGate(**{**raw, "status": Status(raw["status"]), "parameters": tuple(raw["parameters"])})
        else:
            trigger = TriggerGate(
                status=Status.BLOCKED if trigger_data.get("status") == "blocked" else Status.NOT_RUN,
            )
        publish = probes.get("publish_xml", {}).get("per_build", {}).get(build)
        publish_status = Status.NOT_RUN
        if publish is not None:
            publish_status = Status.PASSED if publish["publish_xml_presence"] else Status.FAILED
        results[build] = CapabilityProfile(build, interfaces, trigger, publish_status)
    return results


def _dependency_versions():
    found = {}
    for name in ("pywin32", "comtypes", "mcp"):
        try:
            found[name] = version(name)
        except PackageNotFoundError:
            module = sys.modules.get(name)
            found[name] = getattr(module, "__version__", None)
    return found


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", required=True, type=Path, help="JSON report path")
    parser.add_argument("--only", choices=("all", *_PROBES), default="all")
    parser.add_argument("--profile-dir", type=Path, help="Optional directory for observed build profiles")
    args = parser.parse_args(argv)
    report = {
        "schema": 1, "recorded_utc": datetime.now(timezone.utc).isoformat(),
        "python": sys.version.split()[0], "installations": {}, "probes": {},
    }
    selected = _PROBES if args.only == "all" else (args.only,)
    if sys.platform != "win32":
        report["probes"] = {key: outcome("blocked", reason="Windows WPS required") for key in selected}
    else:
        installations = report["installations"] = {
            key: observe(lambda component=component: find_install(component)) for key, component in COMPONENTS.items()
        }
        for key in selected:
            try:
                if key == "publish_xml":
                    report["probes"][key] = probe_publish_xml(installations)
                    continue
                with TemporaryDirectory(prefix=f"wps-p0-{key}-") as directory:
                    path = Path(directory)
                    probe = probe_apiex if key == "wpsapiex" else probe_trigger
                    report["probes"][key] = probe(installations, path)
            except Exception as error:
                report["probes"][key] = outcome("error", error=com_error(error))
    report["dependencies"] = _dependency_versions()
    profiles = _profiles(report)
    report["capability_profiles"] = {build: asdict(profile) for build, profile in profiles.items()}
    if args.profile_dir is not None:
        store = ProfileStore(args.profile_dir)
        report["profile_paths"] = [str(store.save(profile)) for profile in profiles.values()]
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(report, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    statuses = {key: value["status"] for key, value in report["probes"].items()}
    print(json.dumps({"output": str(args.output.resolve()), "probes": statuses}))
    if "error" in statuses.values():
        return 1
    return 2 if "blocked" in statuses.values() else 0


if __name__ == "__main__":
    raise SystemExit(main())
