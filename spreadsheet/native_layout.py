# SPDX-License-Identifier: Apache-2.0
"""Apply page setup through ET to the host's private working copy."""

from openpyxl.utils.cell import absolute_coordinate

from core.native_host import open_working_copy
from core.package_edit import new_output
from .oxml_et import area


def configure_print_native(source, output, sheet, layout):
    if source.suffix.lower() != ".xlsx" or output.suffix.lower() != ".xlsx":
        raise ValueError("The native page-setup route only accepts XLSX")
    if layout.area:
        area(layout.area)
    with new_output(output) as staged:
        with open_working_copy(source, "et") as host:
            setup = host.document.Worksheets.Item(sheet).PageSetup
            if layout.area is not None:
                setup.PrintArea = absolute_coordinate(layout.area)
            if layout.repeat_rows is not None:
                first, last = layout.repeat_rows
                setup.PrintTitleRows = f"${first}:${last}"
            if layout.header is not None:
                setup.CenterHeader = layout.header
            if layout.footer is not None:
                setup.CenterFooter = layout.footer
            if layout.orientation is not None:
                setup.Orientation = 2 if layout.orientation == "landscape" else 1
            if layout.fit_to_one_page:
                setup.Zoom = False
                setup.FitToPagesWide = 1
                setup.FitToPagesTall = 1
            elif layout.scale is not None or layout.fit_to_one_page is False:
                setup.Zoom = layout.scale or 100
            host.document.SaveAs(str(staged), 51)
            build = host.build
    return {"sheet": sheet, "build": build}


def export_print_pdf(source, output, *, sheet=None):
    if output.suffix.lower() != ".pdf":
        raise ValueError("The ET print export requires a PDF destination")
    with new_output(output) as staged:
        with open_working_copy(source, "et", read_only=True) as host:
            target = host.document if sheet is None else host.document.Worksheets.Item(sheet)
            target.ExportAsFixedFormat(0, str(staged))
            build = host.build
        with staged.open("rb") as stream:
            if stream.read(5) != b"%PDF-":
                raise ValueError("ET did not create a PDF")
        size = staged.stat().st_size
    return {"format": "pdf", "sheet": sheet, "build": build, "bytes": size}
