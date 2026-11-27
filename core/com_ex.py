# SPDX-License-Identifier: Apache-2.0
"""Separate native QI, Python wrapping and member semantics for WPS ApiEx."""

from contextlib import contextmanager
from pathlib import Path


IIDS = {
    "_WpsApplicationEx": "{7CCE8E1F-0043-4118-81EC-66DED46FE832}",
    "_DocumentEx": "{C8C9D844-72C0-41F5-B6FF-9DA99BE2A812}",
    "_EtApplicationEx": "{8260F274-8256-4707-B65E-7408312ECD81}",
    "_WorkbookEx": "{5FBD9F1F-ECAC-4A34-94A3-7E496854DE84}",
    "_WppApplicationEx": "{4632C068-CEAB-4371-A498-06E2437D3589}",
    "_PresentationEx": "{7759D313-9C91-46E3-BF38-3B6E68E0B1C9}",
}


def hresult_hex(value):
    return f"0x{value & 0xffffffff:08X}" if isinstance(value, int) else None


def com_error(error):
    detail = {
        "type": type(error).__name__,
        "message": str(getattr(error, "strerror", None) or str(error)),
    }
    code = getattr(error, "hresult", None)
    if code is None and error.args:
        code = error.args[0]
    if hresult := hresult_hex(code):
        detail["hresult"] = hresult
    exception_info = getattr(error, "excepinfo", None)
    if exception_info and len(exception_info) > 5:
        detail["server_hresult"] = hresult_hex(exception_info[5])
    return detail


def outcome(status, **detail):
    return {"status": status, **detail}


def observe(function):
    try:
        return outcome("passed", value=function())
    except (ImportError, PermissionError) as error:
        return outcome("blocked", error=com_error(error))
    except Exception as error:
        return outcome("failed", error=com_error(error))


def load_comtypes_typelib(path: Path | str):
    """Read an installed type library, generating wrappers in memory."""
    from comtypes import client, typeinfo

    library = typeinfo.LoadTypeLibEx(str(Path(path).resolve(strict=True)), typeinfo.REGKIND_NONE)
    previous = client.gen_dir
    try:
        client.gen_dir = None
        return client.GetModule(library)
    finally:
        client.gen_dir = previous


def typed_interface(module, name: str, iid: str):
    from comtypes import GUID
    from comtypes.automation import IDispatch

    interface = getattr(module, name)
    if not issubclass(interface, IDispatch) or interface._iid_ != GUID(iid):
        raise ValueError(f"Type library did not expose {name} as the expected IDispatch-derived IID")
    return interface


def _pywin32_source(source):
    """Acquire an owned pywin32 IUnknown from the same live COM apartment."""
    import pythoncom

    if isinstance(source, pythoncom.TypeIIDs[pythoncom.IID_IUnknown]):
        return source
    fields = getattr(source, "__dict__", {})
    if "_oleobj_" in fields:
        return fields["_oleobj_"]
    # A pywin32 makepy coclass holds an underlying dispatch wrapper. Its
    # forwarding _oleobj_ property does not appear in the coclass dictionary.
    if "_dispobj_" in fields:
        dispatch = getattr(fields["_dispobj_"], "_oleobj_", None)
        if isinstance(dispatch, pythoncom.TypeIIDs[pythoncom.IID_IDispatch]):
            return dispatch

    from ctypes import cast, c_void_p
    from comtypes import IUnknown

    pointer = fields.get("_comobj", source)
    if not isinstance(pointer, IUnknown):
        raise TypeError("Expected a live comtypes or pywin32 COM interface")
    address = cast(pointer, c_void_p).value
    if not address:
        raise ValueError("Cannot wrap a null COM pointer")
    return pythoncom.ObjectFromAddress(address, pythoncom.IID_IUnknown)


def _wrap_pywin32(raw, name, iid, typelib_path):
    import pythoncom
    from pywintypes import IID
    from win32com.client import dynamic

    try:
        candidate = raw.QueryInterface(IID(iid))
    except (TypeError, ValueError, pythoncom.com_error) as native_error:
        # pywin32 may lack a wrapper even after native QI succeeds. Its useIID
        # fallback is safe only when the installed typelib confirms IDispatch.
        if typelib_path is None:
            raise
        library = pythoncom.LoadTypeLib(str(Path(typelib_path).resolve(strict=True)))
        info = library.GetTypeInfoOfGuid(IID(iid))
        attr = info.GetTypeAttr()
        if (info.GetDocumentation(-1)[0] != name or attr.typekind != pythoncom.TKIND_DISPATCH
                or not attr.wTypeFlags & pythoncom.TYPEFLAG_FDUAL):
            raise ValueError(f"Cannot use an IDispatch fallback for {name}") from native_error
        candidate = raw.QueryInterface(IID(iid), pythoncom.IID_IDispatch)
        return dynamic.Dispatch(candidate), {
            "mode": "checked_idispatch_fallback", "native_wrapper_error": com_error(native_error),
        }
    return dynamic.Dispatch(candidate), {"mode": "registered"}


def probe_interface(source, name: str, *, typelib_path, typed_module, semantics):
    """Probe the actual source, using one COM identity for both Python wrappers."""
    iid = IIDS[name]
    evidence = {
        "iid": iid,
        "layer1_qi": outcome("not_run"),
        "layer2_wrapper": {backend: outcome("not_run") for backend in ("comtypes", "pywin32")},
        "layer3_semantics": {backend: outcome("not_run") for backend in ("comtypes", "pywin32")},
    }
    fields = getattr(source, "__dict__", {})
    native_comtypes = "_comobj" in fields or hasattr(type(source), "_iid_")
    try:
        if native_comtypes:
            from comtypes import GUID, IUnknown

            pointer = fields.get("_comobj", source)
            pointer.QueryInterface(IUnknown, GUID(iid))
        else:
            import pythoncom
            from pywintypes import IID

            # The second IID selects only the Python representation of the native result.
            _pywin32_source(source).QueryInterface(IID(iid), pythoncom.IID_IUnknown)
    except Exception as error:
        evidence["layer1_qi"] = outcome("blocked" if isinstance(error, ImportError) else "failed",
                                        error=com_error(error))
        return evidence
    evidence["layer1_qi"] = outcome(
        "passed", method="QueryInterface(exact IID, IUnknown wrapper)",
        backend="comtypes" if native_comtypes else "pywin32",
    )

    def comtypes_wrapper():
        if not native_comtypes:
            raise ImportError("This native object was acquired through pywin32 only")
        if typed_module is None:
            raise ImportError("Installed ApiEx type library was not bound by comtypes")
        interface = typed_interface(typed_module, name, iid)
        return pointer.QueryInterface(interface), {"mode": "typelib_early_binding"}

    def pywin32_wrapper():
        return _wrap_pywin32(_pywin32_source(source), name, iid, typelib_path)

    for backend, wrap in (("comtypes", comtypes_wrapper), ("pywin32", pywin32_wrapper)):
        try:
            wrapper, detail = wrap()
        except Exception as error:
            evidence["layer2_wrapper"][backend] = outcome(
                "blocked" if isinstance(error, (ImportError, PermissionError)) else "failed",
                error=com_error(error),
            )
            continue
        evidence["layer2_wrapper"][backend] = outcome("passed", **detail)
        evidence["layer3_semantics"][backend] = observe(lambda: semantics(wrapper, backend))
    return evidence


@contextmanager
def temporary_open_options(application, extension=None, *, silent=None, display_alerts=None, allow_changes=False):
    """Record and restore instance settings. WPS can still display dialogs."""
    restores, evidence = [], {}
    options = (
        (application, "DisplayAlerts", display_alerts),
        (extension, "SilentOpenMode", silent),
    )
    try:
        for obj, name, requested in options:
            setting = evidence[name] = {"requested": requested}
            if obj is None:
                setting["read"] = outcome("not_run")
                continue
            observed = setting["read"] = observe(lambda: getattr(obj, name))
            if observed["status"] != "passed":
                continue
            previous = observed["value"]
            if not allow_changes or requested is None or previous == requested:
                setting["set"] = outcome("not_run", reason="unchanged")
                continue
            # A failed setter can have applied a partial change.
            restores.append((obj, name, previous, setting))
            setting["set"] = observe(lambda: setattr(obj, name, requested))
            setting["during"] = observe(lambda: getattr(obj, name))
        yield evidence
    finally:
        for obj, name, previous, setting in reversed(restores):
            setting["restore"] = observe(lambda: setattr(obj, name, previous))
            setting["after"] = observe(lambda: getattr(obj, name))
            setting["restored"] = setting["after"]["status"] == "passed" and setting["after"]["value"] == previous
