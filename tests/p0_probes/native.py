# SPDX-License-Identifier: Apache-2.0
"""Local Windows installation discovery and temporary native documents."""

from contextlib import contextmanager
from dataclasses import dataclass
from importlib.util import find_spec
import os
from pathlib import Path
import re
from time import monotonic, sleep

from core.com_ex import (
    IIDS, com_error, load_comtypes_typelib, observe, outcome, probe_interface, temporary_open_options,
)
from verify.ofd_inspector import inspect_ofd


@dataclass(frozen=True)
class Component:
    progid: str
    collection: str
    app_interface: str
    doc_interface: str
    suffix: str
    format_id: int
    alerts_off: int


COMPONENTS = {
    "writer": Component("KWPS.Application", "Documents", "_WpsApplicationEx", "_DocumentEx", "docx", 12, 0),
    "et": Component("KET.Application", "Workbooks", "_EtApplicationEx", "_WorkbookEx", "xlsx", 51, False),
    "wpp": Component("KWPP.Application", "Presentations", "_WppApplicationEx", "_PresentationEx", "pptx", 24, 1),
}


def _version(executable):
    import win32api

    info = win32api.GetFileVersionInfo(str(executable), "\\")
    most, least = info["FileVersionMS"], info["FileVersionLS"]
    return f"{most >> 16}.{most & 65535}.{least >> 16}.{least & 65535}"


def find_install(component):
    """Locate the registered local server without invoking a COM class factory."""
    import winreg

    for view, mode in ((64, winreg.KEY_WOW64_64KEY), (32, winreg.KEY_WOW64_32KEY)):
        read = winreg.KEY_READ | mode
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, component.progid + r"\CLSID", 0, read) as key:
                clsid = winreg.QueryValueEx(key, "")[0]
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, rf"CLSID\{clsid}\LocalServer32", 0, read) as key:
                command = winreg.QueryValueEx(key, "")[0]
        except FileNotFoundError:
            continue
        match = re.match(r'^\s*(?:"([^"]+)"|(.+?\.exe))(?:\s|$)', os.path.expandvars(command), re.I)
        if match is None:
            raise ValueError(f"Invalid local server command for {component.progid}")
        executable = Path(next(group for group in match.groups() if group)).resolve(strict=True)
        return {
            "clsid": clsid, "progid": component.progid, "registry_view": view,
            "executable": str(executable), "build": _version(executable),
        }
    raise FileNotFoundError(f"No LocalServer32 registration for {component.progid}")


def _normalize_bool(value):
    if type(value) not in (bool, int) or value not in (-1, 0, 1):
        raise ValueError(f"Expected a COM boolean, received {value!r}")
    return bool(value)


def _method(wrapper, method):
    from win32com.client import dynamic

    if isinstance(wrapper, dynamic.CDispatch):
        wrapper._FlagAsMethod(method)
    return getattr(wrapper, method)


@dataclass
class NativeApplication:
    application: object
    component: Component
    registration: dict
    evidence: dict
    allow_settings: bool

    @property
    def documents(self):
        return getattr(self.application, self.component.collection)


def start_application(component, registration, *, typed_source=False):
    import pythoncom
    from pywintypes import IID
    from win32com.client import dynamic

    clsid = IID(registration["clsid"])
    running = observe(lambda: pythoncom.GetActiveObject(clsid) is not None)
    factory = "pywin32"
    if typed_source and find_spec("comtypes") is not None:
        from comtypes import client
        from comtypes.automation import IDispatch
        from comtypes.client import dynamic as dynamic_comtypes

        source = client.CreateObject(str(clsid), clsctx=pythoncom.CLSCTX_LOCAL_SERVER, interface=IDispatch)
        application = dynamic_comtypes.Dispatch(source)
        factory = "comtypes"
    else:
        source = pythoncom.CoCreateInstance(clsid, None, pythoncom.CLSCTX_LOCAL_SERVER, pythoncom.IID_IDispatch)
        application = dynamic.Dispatch(source)
    count = observe(lambda: int(getattr(application, component.collection).Count))
    runtime_version = observe(lambda: str(application.Version))
    runtime_path = observe(lambda: str(application.Path))
    runtime_revision = observe(lambda: str(application.Build))
    build = registration["build"]
    registered_directory = Path(registration["executable"]).parent
    path_matches = (
        "value" in runtime_path and Path(runtime_path["value"]).resolve() == registered_directory
    )
    runtime_build = build if (
        path_matches or runtime_version.get("value") == build
    ) else None
    evidence = {
        "factory": factory, "active_object_before": running, "initial_document_count": count,
        "application_version": runtime_version, "application_path": runtime_path,
        "application_build_property": runtime_revision, "registered_build": build, "runtime_build": runtime_build,
    }
    return NativeApplication(application, component, registration, evidence, count.get("value") == 0)


def _close_owned(session, document):
    import pythoncom
    from pywintypes import IID

    before = observe(lambda: int(session.documents.Count))
    if session.component.suffix == "pptx":
        document.Saved = True
        closed = observe(lambda: _method(document, "Close")())
    else:
        closed = observe(lambda: _method(document, "Close")(False))
    closed["document_count_before"] = before
    if closed["status"] == "passed":
        return closed
    if closed.get("error", {}).get("hresult") not in {"0x80010105", "0x80010108", "0x800706BA"}:
        return closed
    active = observe(lambda: pythoncom.GetActiveObject(IID(session.registration["clsid"])) is not None)
    closed["active_object_after_error"] = active
    if before.get("value") == 1 and active.get("error", {}).get("hresult") == "0x800401E3":
        closed["status"] = "passed"
        closed["application_released"] = True
    return closed


@contextmanager
def owned_document(session, path: Path, evidence: dict, *, create=False, with_window=False):
    """Close only the object returned for this probe-owned path."""
    document = None
    try:
        if create:
            if session.component.suffix == "pptx":
                document = _method(session.documents, "Add")(0)
                _method(document.Slides, "Add")(1, 12)
            else:
                document = _method(session.documents, "Add")()
            evidence["save_fixture"] = outcome("passed", value=save_as(session, document, path))
        else:
            document = _method(session.documents, "Open")(str(path), 0, 0, -1 if with_window else 0)
        actual = Path(str(document.FullName)).resolve()
        if actual != path.resolve():
            if not create:
                document = None
            raise ValueError("Native document identity did not match the probe-owned path")
        yield document
    finally:
        if document is not None:
            try:
                evidence["close"] = _close_owned(session, document)
            except Exception as error:
                evidence["close"] = outcome("failed", error=com_error(error))


def save_as(session, document, path: Path):
    if path.exists():
        raise FileExistsError(path)
    if session.component.suffix == "docx":
        _method(document, "SaveAs")(str(path), session.component.format_id, False, "", False)
    else:
        _method(document, "SaveAs")(str(path), session.component.format_id)
    return path.stat().st_size


def _app_semantics(session, extension, evidence):
    silent = _normalize_bool(extension.SilentOpenMode)
    font_miss = _normalize_bool(extension.IsFontMiss)
    isolated = session.allow_settings and int(session.documents.Count) == 1
    with temporary_open_options(
        session.application, extension, silent=not silent, display_alerts=session.component.alerts_off,
        allow_changes=isolated,
    ) as settings:
        evidence.update({"IsFontMiss": font_miss, "only_probe_document": isolated, "settings": settings})
        current = _normalize_bool(extension.SilentOpenMode)
        evidence["SilentOpenMode_during"] = current
    if isolated:
        if current == silent or any(
            setting.get("restored") is False or (
                setting.get("set", {}).get("status") not in ("passed", "not_run")
            ) for setting in settings.values()
        ):
            raise ValueError("An instance option did not change and restore as requested")
    return evidence


def _typography(document, extension, evidence):
    import pythoncom

    read = lambda: _normalize_bool(extension.IsTypographyFinished)
    evidence["before_edit"] = read()
    document.Content.InsertAfter("WPS P0 typography\r" * 8)
    evidence["after_paragraph"] = read()
    field = document.Fields.Add(document.Range(0, 0), 33)
    evidence["field_update_result"] = document.Fields.Update()
    evidence["field_result_has_text"] = bool(str(field.Result.Text))
    evidence["after_update"] = read()
    start = monotonic()
    samples = []
    for _ in range(10):
        pythoncom.PumpWaitingMessages()
        samples.append({"elapsed_ms": round((monotonic() - start) * 1000), "finished": read()})
        if samples[-1]["finished"]:
            break
        sleep(0.05)
    evidence["settle_samples"] = samples
    if not samples[-1]["finished"] or not evidence["field_result_has_text"]:
        raise ValueError("Typography or field update did not settle on the probe document")
    return evidence


def _export_workbook(document, extension, directory, evidence):
    marker = "WPS P0 worksheet"
    cell = document.Worksheets.Item(1).Range("A1")
    cell.Value2 = marker
    document.Save()
    if cell.Value2 != marker:
        raise ValueError("Probe worksheet payload was not saved")
    ofd_dir = directory / "ofd"
    md_dir = directory / "markdown"
    ofd_dir.mkdir()
    md_dir.mkdir()
    evidence["ExportOfd"] = observe(lambda: _method(extension, "ExportOfd")(str(ofd_dir / "probe.ofd")))
    evidence["ConvertToMarkdown"] = observe(
        lambda: _method(extension, "ConvertToMarkdown")(str(md_dir / "probe.md")),
    )
    ofd_reports = [inspect_ofd(path) for path in sorted(directory.rglob("*.ofd"))]
    markdown = [
        {"file": path.name, "size": path.stat().st_size,
         "contains_marker": marker.encode("utf-8") in path.read_bytes()}
        for path in sorted(directory.rglob("*.md"))
    ]
    evidence.update({"ofd_artifacts": ofd_reports, "markdown_artifacts": markdown})
    if not (
        evidence["ExportOfd"]["status"] == evidence["ConvertToMarkdown"]["status"] == "passed"
        and any(report["structural_valid"] and marker in report["text"] for report in ofd_reports)
        and any(file["contains_marker"] for file in markdown)
    ):
        raise ValueError("ET export did not return both readable artifacts with the worksheet payload")
    return evidence


def probe_apiex(installs, directory):
    evidence = {"components": {}, "interfaces": {}}
    for key, component in COMPONENTS.items():
        state = evidence["components"][key] = {}
        record = installs[key]
        if record["status"] != "passed":
            state["activation"] = record
            continue
        install = record["value"]
        library = Path(install["executable"]).with_name("wpsapiex.dll")
        state["typelib_path"] = str(library)
        state["comtypes_typelib"] = observe(lambda: load_comtypes_typelib(library))
        module = state["comtypes_typelib"].pop("value", None)
        if module is not None:
            state["comtypes_typelib"]["module"] = module.__name__
        try:
            session = start_application(component, install, typed_source=True)
        except Exception as error:
            state["activation"] = outcome("blocked", error=com_error(error))
            continue
        state["activation"] = outcome("passed", **session.evidence)
        state["member_evidence"] = {}
        details = state["member_evidence"]
        case = directory / key
        case.mkdir()
        try:
            with owned_document(session, case / f"probe.{component.suffix}", state, create=True) as document:
                def app_semantics(extension, backend):
                    return _app_semantics(session, extension, details.setdefault(f"application_{backend}", {}))

                def doc_semantics(extension, backend):
                    report = details.setdefault(f"document_{backend}", {})
                    if key == "writer":
                        return _typography(document, extension, report)
                    if key == "et":
                        target = case / backend
                        target.mkdir()
                        return _export_workbook(document, extension, target, report)
                    report["SecurityDocSaveAsEnable"] = observe(lambda: _normalize_bool(extension.SecurityDocSaveAsEnable))
                    report["Locked"] = observe(lambda: _normalize_bool(extension.Locked))
                    if report["Locked"]["status"] != "passed":
                        raise ValueError("The PresentationEx Locked property did not read back")
                    return report

                for source, name, check in (
                    (session.application, component.app_interface, app_semantics),
                    (document, component.doc_interface, doc_semantics),
                ):
                    evidence["interfaces"][name] = probe_interface(
                        source, name, typelib_path=library, typed_module=module, semantics=check,
                    ) | {"registered_build": install["build"], "runtime_build": session.evidence["runtime_build"]}
        except Exception as error:
            state["document"] = outcome("failed", error=com_error(error))
    for key, component in COMPONENTS.items():
        state = evidence["components"][key]
        for name in (component.app_interface, component.doc_interface):
            if name not in evidence["interfaces"]:
                evidence["interfaces"][name] = {
                    "iid": IIDS[name], "layer1_qi": outcome("blocked", reason="native object unavailable"),
                    "layer2_wrapper": {backend: outcome("not_run") for backend in ("comtypes", "pywin32")},
                    "layer3_semantics": {backend: outcome("not_run") for backend in ("comtypes", "pywin32")},
                    "registered_build": state.get("activation", {}).get("registered_build"),
                    "runtime_build": None,
                }
    evidence["status"] = (
        "tested" if all(section["layer1_qi"]["status"] != "blocked" for section in evidence["interfaces"].values())
        else "blocked"
    )
    return evidence
