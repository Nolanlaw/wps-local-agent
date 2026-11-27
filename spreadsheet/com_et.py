# SPDX-License-Identifier: Apache-2.0
"""Native ET block I/O, recalculation, pivot and export adapters."""

from itertools import islice
from pathlib import Path
from zipfile import ZipFile

from openpyxl.utils.datetime import MAC_EPOCH, WINDOWS_EPOCH, to_excel
from openpyxl.utils.cell import get_column_letter
from PIL import Image

from core.com_ex import com_error
from core.native_host import HostFailure, open_working_copy
from core.package_edit import new_output
from .oxml_et import DateValue, ErrorValue, Formula, _check_span, address, area, rows_from, workbook_parts


class BlockFailure(HostFailure):
    def __init__(self, sheet, coordinate, rows_completed, error):
        super().__init__("ET_BLOCK_FAILED", f"ET could not write or verify {sheet}!{coordinate}",
                         sheet=sheet, area=coordinate, rows_completed=rows_completed, native=com_error(error))


def _matrix(value, rows, columns):
    if rows == columns == 1 and not isinstance(value, (tuple, list)):
        return ((value,),)
    if (not isinstance(value, (tuple, list)) or len(value) != rows
            or any(not isinstance(row, (tuple, list)) or len(row) != columns for row in value)):
        raise ValueError("ET returned an unexpected SAFEARRAY shape")
    return tuple(tuple(row) for row in value)


def _coordinate(x1, y1, x2, y2):
    return f"{get_column_letter(x1)}{y1}:{get_column_letter(x2)}{y2}"


def _blocks(block_rows):
    if not 1 <= block_rows <= 10_000:
        raise ValueError("block_rows must be between 1 and 10,000")


def read_blocks(worksheet, reference, *, block_rows=2000):
    """Yield row offsets and rectangular Value2 snapshots, using one COM read per block."""
    _blocks(block_rows)
    left, top, right, bottom = area(reference)
    for start in range(top, bottom + 1, block_rows):
        stop = min(bottom, start + block_rows - 1)
        coordinate = _coordinate(left, start, right, stop)
        try:
            result = worksheet.Range(coordinate).Value2
            yield start, _matrix(result, stop - start + 1, right - left + 1)
        except Exception as error:
            raise HostFailure("ET_BLOCK_READ_FAILED", f"ET could not read {coordinate}",
                              area=coordinate, rows_completed=start - top, native=com_error(error)) from error


def _to_com(cell, epoch):
    if isinstance(cell, str):
        return "'" + cell
    if isinstance(cell, DateValue):
        return to_excel(cell.value, epoch)
    if isinstance(cell, Formula):
        return cell.expression
    if isinstance(cell, ErrorValue):
        return "=NA()" if cell.value == "#N/A" else "=" + cell.value
    return cell


def _variant(rows):
    import pythoncom
    from win32com.client import VARIANT

    return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_VARIANT, rows)


def write_blocks(worksheet, start_cell, rows, *, block_rows=2000, epoch=WINDOWS_EPOCH, variant=_variant):
    """Bulk-set rectangular SAFEARRAYs and read back text IDs and formulas per block."""
    _blocks(block_rows)
    top, left = address(start_cell)
    cursor, columns, blocks = 0, None, 0
    iterator = iter(rows)
    for batch in iter(lambda: list(islice(iterator, block_rows)), []):
        if columns is None:
            columns = len(batch[0])
        coordinate = _coordinate(left, top + cursor, min(16_384, left + max(0, columns - 1)),
                                 top + cursor + len(batch) - 1)
        try:
            if not columns or any(len(row) != columns for row in batch):
                raise ValueError("Native ET writes require rectangular input")
            _check_span(top + cursor + len(batch) - 1, left, columns)
            payload = tuple(tuple(_to_com(cell, epoch) for cell in row) for row in batch)
            target = worksheet.Range(coordinate)
            has_formula = any(isinstance(cell, (Formula, ErrorValue)) for row in batch for cell in row)
            if has_formula:
                target.Formula = variant(payload)
                formulas = _matrix(target.Formula, len(batch), columns)
            else:
                target.Value2 = variant(payload)
                formulas = ()
            observed = _matrix(target.Value2, len(batch), columns)
            for i, row in enumerate(batch):
                date_start = None
                for j, cell in enumerate([*row, None]):
                    if isinstance(cell, str) and observed[i][j] != cell:
                        raise ValueError(f"ET changed a literal string at row {top + cursor + i}, column {left + j}")
                    if isinstance(cell, Formula):
                        actual = formulas[i][j]
                        if not isinstance(actual, str) or not actual.startswith("="):
                            raise ValueError(f"ET did not retain a native formula at row {top + cursor + i}, column {left + j}")
                    if isinstance(cell, DateValue):
                        date_start = j if date_start is None else date_start
                    elif date_start is not None:
                        y = top + cursor + i
                        worksheet.Range(_coordinate(left + date_start, y, left + j - 1, y)).NumberFormat = "yyyy-mm-dd hh:mm:ss"
                        date_start = None
        except Exception as error:
            raise BlockFailure(worksheet.Name, coordinate, cursor, error) from error
        cursor += len(batch)
        blocks += 1
    if not cursor:
        raise ValueError("No cells were supplied")
    return {"rows": cursor, "columns": columns, "blocks": blocks, "cells": cursor * columns}


def _pivots(workbook):
    caches = workbook.PivotCaches()
    for index in range(1, caches.Count + 1):
        caches.Item(index).Refresh()
    return caches.Count


def _native_failure(error, message):
    if isinstance(error, (ValueError, FileExistsError, HostFailure)):
        return error
    return HostFailure("HOST_ET_FAILED", message, native=com_error(error))


def refresh_workbook(source, output, *, writes=(), block_rows=2000, refresh_pivots=False):
    output = Path(output)
    if output.suffix.lower() != ".xlsx":
        raise ValueError("Native ET workbook output must use .xlsx")
    try:
        with new_output(output) as stage:
            with open_working_copy(source, "et") as native:
                workbook = native.document
                epoch = MAC_EPOCH if workbook.Date1904 else WINDOWS_EPOCH
                report = []
                for write in writes:
                    sheet = workbook.Worksheets.Item(write.sheet)
                    result = write_blocks(sheet, write.start_cell, rows_from(write.rows, write.data),
                                          block_rows=block_rows, epoch=epoch)
                    report.append({"sheet": write.sheet, **result})
                pivots = _pivots(workbook) if refresh_pivots else 0
                if native.application.Workbooks.Count != 1:
                    raise HostFailure("HOST_BUSY", "Full ET recalculation requires one isolated workbook")
                native.application.CalculateFull()
                font = native.font_status()
                workbook.SaveAs(str(stage), 51)
                with ZipFile(stage) as archive:
                    _, _, sheets = workbook_parts(archive)
            return {"ok": True, "build": native.build, "mode": "CalculateFull", "writes": report,
                    "pivot_caches_refreshed": pivots, "sheets": list(sheets),
                    "font_missing": font, "host_options": native.options}
    except Exception as error:
        failure = _native_failure(error, "WPS ET could not save the refreshed working copy")
        if failure is error:
            raise
        raise failure from error


def export_et(source, output, *, sheet=None, chart=None):
    output = Path(output)
    kind = output.suffix.lower()
    if kind not in {".md", ".png"} or (kind == ".png" and (sheet is None or chart is None)):
        raise ValueError("Use .md, or .png with a worksheet and chart name/index")
    try:
        with new_output(output) as stage:
            with open_working_copy(source, "et", read_only=True) as native:
                workbook = native.document
                if kind == ".md":
                    native.extension("_WorkbookEx", required=True).ConvertToMarkdown(str(stage))
                    if not stage.is_file():
                        raise ValueError("WPS ET produced no Markdown file")
                    try:
                        text = stage.read_text(encoding="utf-8-sig")
                    except UnicodeError:
                        text = stage.read_text(encoding="utf-16")
                    result = {"format": "markdown", "characters": len(text)}
                else:
                    target = workbook.Worksheets.Item(sheet).ChartObjects(chart).Chart
                    native_result = target.Export(str(stage), "PNG")
                    try:
                        with Image.open(stage, formats=["PNG"]) as image:
                            image.verify()
                    except (OSError, SyntaxError, Image.DecompressionBombError) as error:
                        raise HostFailure("ET_CHART_PNG_INVALID", "ET did not produce a readable chart PNG",
                                          export_returned=native_result, native=com_error(error)) from error
                    with Image.open(stage) as image:
                        image.load()
                        result = {"format": "png", "pixels": [image.width, image.height],
                                  "export_returned": native_result}
            return {"ok": True, "build": native.build, **result}
    except Exception as error:
        failure = _native_failure(error, "WPS ET could not export the working copy")
        if failure is error:
            raise
        raise failure from error
