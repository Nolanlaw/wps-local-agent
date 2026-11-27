# SPDX-License-Identifier: Apache-2.0
"""Attest ET layout, recalculation and PDF export on private fixture workbooks."""

import argparse
from dataclasses import replace
import json
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook

from core.capability_profile import CapabilityProfile, ProfileStore, Status
from core.handoff import Handoff, _redirected
from core.native_host import HostFailure, installed_wps
from .com_et import refresh_workbook
from .extended import PrintLayout
from .native_layout import configure_print_native, export_print_pdf
from .oxml_et import Formula, SheetSpec, create_workbook


def _layout(source, output, build):
    data = configure_print_native(source, output, "Probe", PrintLayout(
        area="A1:A3", repeat_rows=(1, 1), header="WPS Core Probe", fit_to_one_page=True))
    book = load_workbook(output)
    try:
        sheet = book["Probe"]
        if (data["build"] != build or "$A$1:$A$3" not in sheet.print_area or sheet.print_title_rows != "$1:$1"
                or sheet.oddHeader.center.text != "WPS Core Probe" or not sheet.sheet_properties.pageSetUpPr.fitToPage):
            raise ValueError("ET page setup readback differed from the fixture")
        return {"print_area": sheet.print_area, "title_rows": sheet.print_title_rows,
                "header": sheet.oddHeader.center.text, "fit_to_one_page": True}
    finally:
        book.close()


def _recalculate(source, output, build):
    refresh_workbook(source, output)
    if (installed_wps("et") or (None, None))[1] != build:
        raise ValueError("The selected ET build changed during the probe")
    book = load_workbook(output, data_only=True)
    try:
        value = book["Probe"]["A3"].value
        if value != 3:
            raise ValueError("ET saved a different formula cache value")
        return {"formula_cached_value": value}
    finally:
        book.close()


def _pdf(source, output, build):
    data = export_print_pdf(source, output, sheet="Probe")
    if data["build"] != build or not output.read_bytes().rstrip().endswith(b"%%EOF"):
        raise ValueError("The ET PDF result differs from the probe contract")
    return {"bytes": data["bytes"], "signature": "%PDF-"}


def run(*, root=None):
    installed = installed_wps("et")
    if installed is None:
        return {"build": None, "status": "blocked", "reason": "ET is not registered"}
    _, build = installed
    features = {}
    stages = (("layout", _layout, "layout.xlsx"), ("recalculate", _recalculate, "calculated.xlsx"),
              ("print", _pdf, "printed.pdf"))
    with TemporaryDirectory(prefix="wps-core-et-probe-") as sandbox:
        directory = Path(sandbox)
        source = directory / "probe.xlsx"
        rows = [["Value"], [1], [Formula(kind="formula", expression="=A2+2")]]
        create_workbook(source, [SheetSpec(name="Probe", rows=rows)])
        for name, function, output in stages:
            try:
                features[name] = {"status": Status.PASSED, **function(source, directory / output, build)}
            except HostFailure as error:
                features[name] = {"status": Status.BLOCKED, "details": error.report()}
            except Exception as error:
                features[name] = {"status": Status.FAILED, "details": str(error), "type": type(error).__name__}
    report = {"build": build, "features": features,
              "status": "passed" if all(row["status"] == Status.PASSED for row in features.values()) else "partial"}
    if root is not None:
        service = Handoff(root)
        directory = service.state / "profiles"
        path = directory / f"{build}.json"
        if any(_redirected(item) for item in (service.state, directory, path)):
            raise ValueError("The capability profile path is redirected")
        store = ProfileStore(directory)
        existing = store.load(build) if path.is_file() else CapabilityProfile(build)
        status = {name: details["status"] for name, details in features.items()}
        store.save(replace(existing, et_native=existing.et_native | status))
        report["profile"] = f".wps-core-state/profiles/{build}.json"
    return report


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, help="also save the observations under this WPS Core job root")
    args = parser.parse_args()
    result = run(root=args.root)
    print(json.dumps(result, ensure_ascii=True))
    raise SystemExit(0 if result["status"] == "passed" else 1)


if __name__ == "__main__":
    main()
