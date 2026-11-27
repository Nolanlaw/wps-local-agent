# SPDX-License-Identifier: Apache-2.0
"""WPP dual-button test with independent saved-OOXML and COM branches."""

from hashlib import file_digest
from pathlib import Path
from time import monotonic, sleep
from zipfile import ZipFile

from core.capability_profile import TRIGGER_DISPID, TRIGGER_PARAMETERS
from core.com_ex import com_error, observe, outcome
from core.opc_guard import assert_local_edit
from tests.p0_probes.native import COMPONENTS, owned_document, save_as, start_application


PAIRS = (("ButtonA", "BoxA"), ("ButtonB", "BoxB"))
COLORS = {
    "ButtonA": (18, 102, 198), "ButtonB": (167, 75, 172),
    "BoxA": (229, 46, 45), "BoxB": (32, 165, 63),
}
_SEQUENCE_IID = "{914934DE-5A91-11CF-8700-00AA0060263B}"


def make_seed(path, *, extra_shapes=(), slides=1):
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Inches

    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    names = list(COLORS) + list(extra_shapes)
    for i, name in enumerate(names):
        left = (1.3, 6.0)[i % 2]
        top = 1.1 + 2.6 * (i // 2)
        shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(2.6), Inches(1.1))
        shape.name = name
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor(*COLORS.get(name, (70, 80, 90)))
        shape.line.fill.background()
        shape.text = name
    for _ in range(slides - 1):
        deck.slides.add_slide(deck.slide_layouts[6])
    deck.save(path)


def trigger_signature(info):
    names = info.GetNames(TRIGGER_DISPID)
    method = next(
        info.GetFuncDesc(index) for index in range(info.GetTypeAttr().cFuncs)
        if info.GetFuncDesc(index).memid == TRIGGER_DISPID
    )
    return {
        "interface": info.GetDocumentation(-1)[0], "iid": str(info.GetTypeAttr().iid),
        "method": names[0], "dispid": method.memid, "parameters": list(names[1:]),
        "parameter_count": len(method.args), "bookmark_vt": method.args[4][0] if len(method.args) > 4 else None,
        "bookmark_default": method.args[4][2] if len(method.args) > 4 else None,
    }


def _signature_matches(signature):
    return (
        signature["iid"].upper() == _SEQUENCE_IID and signature["method"] == "AddTriggerEffect"
        and signature["dispid"] == TRIGGER_DISPID and signature["parameter_count"] == 6
        and tuple(signature["parameters"]) == TRIGGER_PARAMETERS
        and signature["bookmark_vt"] == 8 and signature["bookmark_default"] == ""
    )


def _installed_signature(install):
    import pythoncom
    from pywintypes import IID

    path = Path(install["executable"]).with_name("wppapi.dll")
    info = pythoncom.LoadTypeLib(str(path)).GetTypeInfoOfGuid(IID(_SEQUENCE_IID))
    return {"path": str(path), **trigger_signature(info)}


def _read_timing(path, slide=1):
    from wps_saved_presentation import NS, inspect_saved, named_shape, saved_slide

    with ZipFile(path) as archive:
        part, root = saved_slide(archive, slide)
    result = inspect_saved(path, slide)
    timing = root.find("p:timing", NS)
    if timing is None:
        fallback = root.xpath(
            "./*[local-name()='AlternateContent']/*[local-name()='Choice']/p:timing", namespaces=NS,
        )
        timing = fallback[0] if fallback else None
    shape_ids = {name: named_shape(root, name) for name in COLORS}
    timing_ids = [] if timing is None else [node.get("id") for node in timing.findall(".//p:cTn", NS)]
    shape_targets = [] if timing is None else [
        node.get("spid") for node in timing.findall(".//p:spTgt", NS)
    ]
    references = [] if timing is None else [node.get("val") for node in timing.findall(".//p:tn", NS)]
    exact = (
        timing is not None and len(result["effects"]) == len(PAIRS)
        and all(effect["filters"] == ["fade"] for effect in result["effects"])
        and all(any(
            effect["shape_ids"] == [shape_ids[target]]
            and effect["trigger_shape_ids"] == [shape_ids[button]]
            for effect in result["effects"]
        ) for button, target in PAIRS)
        and len(timing_ids) == len(set(timing_ids)) and None not in timing_ids
        and set(references) <= set(timing_ids) and set(shape_targets) <= set(shape_ids.values())
    )
    with path.open("rb") as file:
        digest = file_digest(file, "sha256").hexdigest()
    return {
        "part": part, "p_timing": timing is not None, "shape_ids": shape_ids, "timing_ids": timing_ids,
        "effect_count": result["effect_count"], "effects": result["effects"], "sha256": digest,
        "dual_button_fade_matches": exact,
    }


def _make_ooxml(seed, destination):
    from wps_saved_presentation import add_fade, edit_timing, named_shape

    def add(root):
        for button, target in PAIRS:
            add_fade(root, named_shape(root, target), named_shape(root, button), 500, 0)
        return len(PAIRS)

    edit_timing(seed, destination, 1, add)
    timing = _read_timing(destination)
    changes = assert_local_edit(seed, destination, allow_changed={timing["part"]})
    return {**timing, "changed_parts": sorted(changes.changed)}


def _invoke_com(document, evidence):
    import pythoncom
    from win32com.client import dynamic

    slide = document.Slides.Item(1)
    # One interactive sequence per click target. Each call is made once, even on partial failure.
    invocations = evidence["invocations"] = []
    for button_name, target_name in PAIRS:
        record = {"button": button_name, "target": target_name, "effectId": 10,
                  "trigger": 4, "bookmark": "", "Level": 0, "dispid": TRIGGER_DISPID}
        invocations.append(record)

        def invoke():
            sequence = slide.TimeLine.InteractiveSequences.Add()
            ole = sequence._oleobj_
            live = trigger_signature(ole.GetTypeInfo())
            record["live_signature"] = live
            if not _signature_matches(live) or ole.GetIDsOfNames("AddTriggerEffect") != TRIGGER_DISPID:
                raise ValueError("The live sequence does not expose the approved six-argument contract")
            target = slide.Shapes.Item(target_name)
            button = slide.Shapes.Item(button_name)
            record["target_id"], record["button_id"] = int(target.Id), int(button.Id)
            record["invoke_started"] = True
            result = ole.Invoke(
                TRIGGER_DISPID, 0, pythoncom.DISPATCH_METHOD, True,
                target._oleobj_, 10, 4, button._oleobj_, "", 0,
            )
            record["invoke_returned"] = True
            if result is None:
                raise ValueError("AddTriggerEffect returned an empty result")
            effect = dynamic.Dispatch(result)
            return {"effect_id": int(effect.EffectType), "shape_id": int(effect.Shape.Id)}

        record["result"] = observe(invoke)
        error = record["result"].get("error", {})
        record["server_fault_0x80010105"] = "0x80010105" in (
            error.get("hresult"), error.get("server_hresult"),
        )
        if record["result"]["status"] != "passed":
            break


def _find_colors(image):
    image.thumbnail((360, 270))
    pixels = image.convert("RGB").getdata()
    counts = {name: 0 for name in COLORS}
    centers = {name: [0, 0] for name in COLORS}
    palette = {color: name for name, color in COLORS.items()}
    for i, pixel in enumerate(pixels):
        name = palette.get(pixel)
        if name is not None:
            counts[name] += 1
            centers[name][0] += i % image.width
            centers[name][1] += i // image.width
    return counts, {
        name: (x / counts[name] / image.width, y / counts[name] / image.height)
        for name, (x, y) in centers.items() if counts[name] >= 25
    }


def _owned_show(application, document, returned, prior_count):
    """WPP may return no object when Run creates the window asynchronously."""
    deadline = monotonic() + 2
    while monotonic() < deadline:
        if returned is None:
            direct = observe(lambda: document.SlideShowWindow).get("value")
            if direct is not None:
                returned = direct
            elif int(application.SlideShowWindows.Count) == prior_count + 1:
                returned = application.SlideShowWindows.Item(prior_count + 1)
        if returned is not None:
            if returned.Presentation._oleobj_ != document._oleobj_:
                raise ValueError("The slideshow belongs to another presentation")
            return returned
        sleep(0.08)
    raise ValueError("WPP did not return an owned slideshow window")


def _playback(application, document, report):
    runs = report["runs"] = []
    report["application_visible"] = observe(lambda: application.Visible)
    report["activate_probe_window"] = observe(
        lambda: document.Windows.Item(1).Activate(),
    )
    settings = document.SlideShowSettings
    original_show_type = settings.ShowType
    report["show_type"] = observe(lambda: setattr(settings, "ShowType", 2))  # ppShowTypeWindow
    if report["show_type"]["status"] != "passed":
        raise ValueError("WPP rejected the windowed slideshow setting")
    try:
        for order in (PAIRS, PAIRS[::-1]):
            prior_count = int(application.SlideShowWindows.Count)
            trace = {"order": [button for button, _ in order], "frames": []}
            runs.append(trace)
            started = observe(lambda: settings.Run())
            returned = started.pop("value", None)
            trace["run"] = started | {"returned_window": returned is not None}
            if started["status"] != "passed":
                raise ValueError("Native SlideShowSettings.Run failed")
            window = _owned_show(application, document, returned, prior_count)
            try:
                _play_order(window, order, trace)
            finally:
                trace["end_show"] = observe(lambda: window.View.Exit())
            if trace["end_show"]["status"] != "passed":
                raise ValueError("Native end-show did not return successfully")
    finally:
        report["restore_show_type"] = observe(lambda: setattr(settings, "ShowType", original_show_type))
    return {"orders_verified": len(runs)}


def _numeric_member(obj, name):
    import pythoncom

    dispatch = obj._oleobj_
    dispid = dispatch.GetIDsOfNames(name)
    return int(dispatch.Invoke(dispid, 0, pythoncom.DISPATCH_PROPERTYGET, True))


def _play_order(window, order, trace):
    import pythoncom
    import win32con
    import win32gui
    from PIL import ImageGrab

    hwnd = _numeric_member(window, "HWND")
    if not win32gui.IsWindow(hwnd):
        raise ValueError("WPP did not expose an owned slideshow window")
    trace["window_available"] = True

    def frame(expected):
        start = monotonic()
        while True:
            pythoncom.PumpWaitingMessages()
            counts, centers = _find_colors(ImageGrab.grab(window=hwnd))
            visible = {name for name in centers if name.startswith("Box")}
            buttons = {"ButtonA", "ButtonB"} <= centers.keys()
            if buttons and visible == expected and _numeric_member(window.View, "CurrentShowPosition") == 1:
                trace["frames"].append({"visible": sorted(visible), "color_pixels": counts})
                return centers
            if monotonic() - start > 2.0:
                trace["frames"].append({"expected": sorted(expected), "color_pixels": counts})
                raise ValueError("Slideshow pixel readback did not match the expected targets")
            sleep(0.08)

    visible = set()
    for button, target in order:
        centers = frame(visible)
        left, top, right, bottom = win32gui.GetWindowRect(hwnd)
        x, y = centers[button]
        screen = (left + round(x * (right - left)), top + round(y * (bottom - top)))
        receiver = win32gui.WindowFromPoint(screen)
        if receiver != hwnd and not win32gui.IsChild(hwnd, receiver):
            raise ValueError("The click point is not on the owned slideshow window")
        cx, cy = win32gui.ScreenToClient(receiver, screen)
        point = (cy << 16) | (cx & 0xffff)
        win32gui.PostMessage(receiver, win32con.WM_LBUTTONDOWN, win32con.MK_LBUTTON, point)
        win32gui.PostMessage(receiver, win32con.WM_LBUTTONUP, 0, point)
        visible.add(target)
        frame(visible)


def _native_roundtrip(install, source, directory, *, use_com):
    component = COMPONENTS["wpp"]
    report = {"first_open": {}, "reopen": {}, "post_duplicate_open": {}}
    first, reopened, duplicate = (directory / name for name in ("first-save.pptx", "reopened.pptx", "duplicate.pptx"))
    try:
        session = start_application(component, install)
    except Exception as error:
        report["activation"] = outcome("blocked", error=com_error(error))
        return report
    report["activation"] = outcome("passed", **session.evidence)
    try:
        with owned_document(session, source, report["first_open"]) as document:
            if use_com:
                _invoke_com(document, report)
            report["save"] = outcome("passed", bytes=save_as(session, document, first))
        report["first_save_timing"] = _read_timing(first)
        # Reacquire a native application after closing the probe document.
        del document, session
        reconnect = start_application(component, install)
        report["reconnect"] = outcome("passed", **reconnect.evidence)
        with owned_document(reconnect, first, report["reopen"], with_window=True) as document:
            report["reopen"]["slides"] = int(document.Slides.Count)
            if report["first_save_timing"]["dual_button_fade_matches"]:
                frame_log = report["playback_frames"] = {}
                report["playback"] = observe(lambda: _playback(reconnect.application, document, frame_log))
            else:
                report["playback"] = outcome("not_run", reason="Saved p:timing did not match both trigger effects")
            report["reopen_save"] = outcome("passed", bytes=save_as(reconnect, document, reopened))
            document.Slides.Item(1).Duplicate()
            report["duplicate_save"] = outcome(
                "passed", slides=int(document.Slides.Count), bytes=save_as(reconnect, document, duplicate),
            )
        report["reopened_timing"] = _read_timing(reopened)
        third = start_application(component, install)
        with owned_document(third, duplicate, report["post_duplicate_open"]) as document:
            report["post_duplicate_open"]["slides"] = int(document.Slides.Count)
        report["duplicated_timing"] = [_read_timing(duplicate, slide) for slide in (1, 2)]
    except Exception as error:
        report["roundtrip_error"] = com_error(error)
    return report


def _positive(record):
    return record.get("status") == "passed"


def _gate(reference, candidate, signature, build):
    from core.capability_profile import Status, TriggerGate

    def valid_timing(report, key):
        return report.get(key, {}).get("dual_button_fade_matches") is True

    def close_passed(report, leg):
        return _positive(report.get(leg, {}).get("close", {}))

    def same_build(report):
        versions = [report.get(name, {}).get("runtime_build") for name in ("activation", "reconnect")]
        return all(version == build for version in versions)

    invocations = candidate.get("invocations", [])
    args_passed = len(invocations) == len(PAIRS) and all(
        invocation["result"].get("value") == {
            "effect_id": 10, "shape_id": invocation.get("target_id"),
        } for invocation in invocations
    )
    duplicate = candidate.get("duplicated_timing", [])
    first_close = candidate.get("first_open", {}).get("close", {})
    checks = dict(
        reference_matches=(
            valid_timing(reference, "first_save_timing") and valid_timing(reference, "reopened_timing")
            and reference.get("playback", {}).get("value") == {"orders_verified": 2}
            and close_passed(reference, "reopen")
        ),
        saved_reopen=(
            valid_timing(candidate, "first_save_timing") and valid_timing(candidate, "reopened_timing")
            and close_passed(candidate, "reopen")
        ),
        duplicate_slide=(
            len(duplicate) == 2 and all(item["dual_button_fade_matches"] for item in duplicate)
            and candidate.get("post_duplicate_open", {}).get("slides") == 2
            and close_passed(candidate, "post_duplicate_open")
        ),
        repeat_clicks=candidate.get("playback", {}).get("value") == {"orders_verified": 2},
        last_document_reconnect=(
            first_close.get("document_count_before", {}).get("value") == 1 and _positive(first_close)
            and candidate.get("reopen", {}).get("slides") == 1
        ),
    )
    passed = args_passed and same_build(reference) and same_build(candidate) and all(checks.values())
    return TriggerGate(
        status=Status.PASSED if passed else Status.FAILED,
        dispid=signature.get("dispid"),
        parameters=tuple(signature.get("parameters", ())),
        backend="pywin32", **checks,
    )


def probe_trigger(installs, directory):
    from dataclasses import asdict

    record = installs["wpp"]
    seed, ooxml = directory / "seed.pptx", directory / "ooxml.pptx"
    if record["status"] == "passed":
        signature = observe(lambda: _installed_signature(record["value"]))
    else:
        signature = record
    report = {"status": "blocked", "installed_signature": signature}
    try:
        make_seed(seed)
        report["a_local_ooxml"] = outcome("passed", **_make_ooxml(seed, ooxml))
    except (ImportError, PermissionError) as error:
        report["a_local_ooxml"] = outcome("blocked", error=com_error(error))
        return report
    if record["status"] != "passed":
        return report
    install = record["value"]
    reference_dir, candidate_dir = directory / "reference", directory / "candidate"
    reference_dir.mkdir()
    candidate_dir.mkdir()
    reference = report["a_native_ooxml"] = _native_roundtrip(install, ooxml, reference_dir, use_com=False)
    if not _positive(reference["activation"]):
        return report
    installed = signature.get("value", {})
    if not installed or not _signature_matches(installed):
        report["b_native_com"] = outcome("blocked", reason="Local typelib signature does not match the probe contract")
        return report
    candidate = report["b_native_com"] = _native_roundtrip(install, seed, candidate_dir, use_com=True)
    gate = _gate(reference, candidate, installed, install["build"])
    report["gate"] = asdict(gate)
    report["com_fast_path"] = gate.allows_com
    report["build"] = install["build"]
    report["status"] = "tested" if any(item.get("invoke_started") for item in candidate.get("invocations", [])) else "blocked"
    return report
