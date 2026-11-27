# SPDX-License-Identifier: Apache-2.0
"""Open a disposable copy in a separately owned WPS COM application."""

from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
import re
import shutil
import sys
from tempfile import TemporaryDirectory
from threading import Lock

from .capability_profile import CapabilityProfile, InterfaceGate, Status
from .com_ex import IIDS, _pywin32_source, _wrap_pywin32, com_error, observe, temporary_open_options


ATTESTED_BUILD = "12.1.0.29690"
PROGIDS = {"writer": ("KWPS.Application", "Documents", "_WpsApplicationEx"),
           "et": ("KET.Application", "Workbooks", "_EtApplicationEx")}
_PASS = Status.PASSED
P0_PROFILE = CapabilityProfile(ATTESTED_BUILD, {
    name: InterfaceGate(qi=_PASS, pywin32=_PASS, pywin32_semantics=_PASS, build_attested=True)
    for name in ("_WpsApplicationEx", "_DocumentEx", "_EtApplicationEx", "_WorkbookEx", "_WppApplicationEx")
})
_HOST_LOCK = Lock()


class HostFailure(RuntimeError):
    def __init__(self, code, message, **detail):
        super().__init__(message)
        self.code, self.detail = code, detail

    def report(self):
        return {"ok": False, "code": self.code, "message": str(self), **self.detail}


def installed_wps(component):
    """Identify the registered automation server using the executable file version."""
    if sys.platform != "win32":
        return None
    import winreg
    import win32api

    progid, _, _ = PROGIDS[component]
    try:
        class_id = winreg.QueryValue(winreg.HKEY_CLASSES_ROOT, progid + r"\CLSID")
    except OSError:
        return None
    for view in (winreg.KEY_WOW64_64KEY, winreg.KEY_WOW64_32KEY):
        try:
            with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, f"CLSID\\{class_id}\\LocalServer32",
                                0, winreg.KEY_READ | view) as key:
                command = winreg.QueryValueEx(key, None)[0]
            match = re.match(r'\s*(?:"([^"]+)"|(.+?\.exe)(?:\s|$))', command, re.I)
            if match is None:
                continue
            executable = Path(match.group(1) or match.group(2))
            if not executable.is_file():
                continue
            version = win32api.GetFileVersionInfo(str(executable), "\\")
            ms, ls = version["FileVersionMS"], version["FileVersionLS"]
            build = f"{ms >> 16}.{ms & 65535}.{ls >> 16}.{ls & 65535}"
            return executable, build
        except (OSError, KeyError, TypeError):
            continue
    return None


@dataclass
class NativeDocument:
    application: object
    document: object
    build: str
    typelib: Path
    application_ex: object | None
    options: dict

    def extension(self, name, *, required=False):
        return _extension(self.document, name, self.build, self.typelib, required)

    def font_status(self):
        return observe(lambda: bool(self.application_ex.IsFontMiss)) if self.application_ex else {"status": "not_run"}


def _extension(item, name, build, typelib, required=False):
    if P0_PROFILE.allows_interface(build, name, "pywin32"):
        try:
            return _wrap_pywin32(_pywin32_source(item), name, IIDS[name], typelib)[0]
        except Exception as error:
            if required:
                raise HostFailure("APIEX_UNAVAILABLE", f"Cannot query WPS {name}", native=com_error(error)) from error
    if required:
        raise HostFailure("APIEX_UNATTESTED_BUILD", f"No verified {name} contract for WPS {build}")
    return None


def _owned_instance(app, before, probe=None):
    import win32process

    handles = (lambda: app.Hwnd, lambda: app.ActiveWindow.Hwnd)
    if probe is not None:
        handles = (lambda: probe.ActiveWindow.Hwnd, lambda: probe.Windows.Item(1).Hwnd, *handles)
    for read in handles:
        observed = observe(read)
        if observed["status"] != "passed" or not observed["value"]:
            continue
        try:
            _, pid = win32process.GetWindowThreadProcessId(int(observed["value"]))
        except Exception:
            continue
        return bool(pid and pid not in before)
    return False


def _check_live_build(app, executable, build):
    from win32api import GetFileVersionInfo

    reported = str(app.Version)
    if re.fullmatch(r"\d+(?:\.\d+){3}", reported):
        return reported
    # WPS also reports a major/minor version. Require agreement between the COM
    # installation path and the registered, versioned executable before gating.
    try:
        directory = Path(app.Path).resolve()
        live = directory / executable.name
        if live.samefile(executable) and GetFileVersionInfo(str(live), "\\"):
            return build
    except (OSError, AttributeError, TypeError, ValueError):
        pass
    return reported


@contextmanager
def open_working_copy(source, component, *, read_only=False):
    """Change settings only inside an app whose window belongs to a new process."""
    if sys.platform != "win32":
        raise HostFailure("HOST_UNAVAILABLE", "WPS COM requires Windows")
    try:
        import pythoncom
        import win32process
        from win32com.client import DispatchEx
    except ImportError as error:
        raise HostFailure("HOST_UNAVAILABLE", "WPS COM requires pywin32") from error
    source = Path(source)
    allowed = ".docx" if component == "writer" else ".xlsx"
    if source.suffix.lower() != allowed:
        raise ValueError(f"Native operations require a saved {allowed} file")
    registration = installed_wps(component)
    if registration is None:
        raise HostFailure("HOST_UNAVAILABLE", "No registered WPS automation executable was found")
    executable, installed_build = registration
    progid, collection_name, interface = PROGIDS[component]
    with _HOST_LOCK, TemporaryDirectory(prefix=".wps-native-", dir=source.parent) as directory:
        working = Path(directory) / source.name
        shutil.copy2(source, working)
        try:
            pythoncom.CoInitializeEx(pythoncom.COINIT_APARTMENTTHREADED)
        except pythoncom.com_error as error:
            raise HostFailure("HOST_UNAVAILABLE", "WPS automation requires an STA thread", native=com_error(error)) from error
        app = collection = probe = None
        owns = False
        try:
            before = set(win32process.EnumProcesses())
            try:
                app = DispatchEx(progid)
                collection = getattr(app, collection_name)
            except Exception as error:
                raise HostFailure("HOST_UNAVAILABLE", f"Cannot create {progid}", native=com_error(error)) from error
            if collection.Count:
                raise HostFailure("HOST_BUSY", "WPS did not provide a new empty application for the working copy")
            owns = _owned_instance(app, before)
            if not owns and component == "writer":
                # Writer exposes HWND on Window, not Application. A blank hidden
                # document in an empty app provides an ownership witness.
                try:
                    probe = collection.Add(pythoncom.Missing, False, 0, False)
                    owns = _owned_instance(app, before, probe)
                except Exception as error:
                    raise HostFailure("HOST_ISOLATION_UNVERIFIED", "Cannot identify Writer's hidden window",
                                      native=com_error(error)) from error
            if not owns:
                raise HostFailure("HOST_BUSY", "WPS did not provide a separately owned process for the working copy")
            build = _check_live_build(app, executable, installed_build)
            typelib = executable.with_name("wpsapiex.dll")
            extension = _extension(app, interface, build, typelib)
            options = {}
            security = observe(lambda: app.AutomationSecurity)
            update_links = observe(lambda: app.Options.UpdateLinksAtOpen) if component == "writer" else {"status": "not_run"}
            try:
                if security["status"] == "passed":
                    app.AutomationSecurity = 3
                if update_links["status"] == "passed":
                    app.Options.UpdateLinksAtOpen = False
                with temporary_open_options(app, extension, silent=True, display_alerts=0 if component == "writer" else False,
                                            allow_changes=extension is not None) as options:
                    document = None
                    try:
                        if component == "writer":
                            missing = pythoncom.Missing
                            document = collection.Open(str(working), False, read_only, False,
                                                       missing, missing, False, missing, missing, missing, missing, False)
                        else:
                            document = collection.Open(str(working), 0, read_only)
                        if probe is not None:
                            probe.Close(False)
                            probe = None
                        if collection.Count != 1 or not Path(document.FullName).samefile(working):
                            raise HostFailure("HOST_BUSY", "WPS did not open an isolated working copy")
                        yield NativeDocument(app, document, build, typelib, extension, options)
                    finally:
                        if document is not None:
                            document.Close(False)
            finally:
                if update_links["status"] == "passed":
                    app.Options.UpdateLinksAtOpen = update_links["value"]
                if security["status"] == "passed":
                    app.AutomationSecurity = security["value"]
            if any(item.get("restored") is False for item in options.values()):
                raise HostFailure("HOST_SETTINGS_RESTORE_FAILED", "WPS settings could not be restored", options=options)
        finally:
            try:
                try:
                    if probe is not None:
                        probe.Close(False)
                finally:
                    if owns and collection is not None and collection.Count == 0:
                        app.Quit()
            finally:
                collection = app = None
                pythoncom.CoUninitialize()
