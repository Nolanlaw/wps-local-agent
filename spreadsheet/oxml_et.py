# SPDX-License-Identifier: Apache-2.0
"""Stream new ET reports and edit existing workbooks at worksheet-part level."""

from contextlib import ExitStack
import csv
from datetime import date, datetime
import json
from pathlib import Path
import re
from typing import Annotated, Literal
from zipfile import ZipFile

from lxml import etree
from openpyxl import load_workbook
from openpyxl.cell.cell import Cell, ILLEGAL_CHARACTERS_RE, ERROR_CODES
from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter, range_boundaries
from openpyxl.utils.datetime import to_excel
from pydantic import BaseModel, ConfigDict, Field, FiniteFloat, TypeAdapter, model_validator
import xlsxwriter

from core._package import read_xml
from core.package_edit import internal_target, main_part, new_output, relationships, rewrite_opc, xml_bytes


S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MAX_ROWS, MAX_COLUMNS = 1_048_576, 16_384
MAX_DATA_BYTES = 100 * 1024 * 1024
ADDRESS = re.compile(r"^\$?[A-Za-z]{1,3}\$?[1-9][0-9]*$")
SHEET_BAD = re.compile(r"[\[\]:*?/\\]")
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"


def q(name):
    return f"{{{S}}}{name}"


class Model(BaseModel):
    model_config = ConfigDict(extra="forbid", allow_inf_nan=False)


class Formula(Model):
    kind: Literal["formula"]
    expression: str = Field(pattern=r"^=.+")
    cached: str | FiniteFloat | bool | None = None


class DateValue(Model):
    kind: Literal["date"]
    value: date | datetime

    @model_validator(mode="after")
    def local_date(self):
        if isinstance(self.value, datetime) and self.value.tzinfo is not None:
            raise ValueError("Spreadsheet datetimes must be timezone-free")
        return self


class ErrorValue(Model):
    kind: Literal["error"]
    value: Literal["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A"]


CellValue = str | bool | int | FiniteFloat | Annotated[Formula | DateValue | ErrorValue, Field(discriminator="kind")] | None
_ROW = TypeAdapter(list[CellValue])


class DataFile(Model):
    path: Path
    format: Literal["csv", "json"] | None = None


class ConditionalFormat(Model):
    area: str
    operator: Literal[">", ">=", "<", "<=", "==", "!="] = ">"
    value: FiniteFloat
    fill: str = Field("FFC7CE", pattern=r"^[0-9A-Fa-f]{6}$")


class SheetChartSeries(Model):
    name: str = Field(min_length=1)
    categories: str
    values: str
    secondary: bool = False


class SheetChart(Model):
    kind: Literal["column", "line", "combo"]
    anchor: str
    title: str | None = None
    series: list[SheetChartSeries] = Field(min_length=1)

    @model_validator(mode="after")
    def check_axes(self):
        axes = {item.secondary for item in self.series}
        if self.kind == "combo" and axes != {False, True}:
            raise ValueError("A combo chart needs primary and secondary series")
        if self.kind != "combo" and True in axes:
            raise ValueError("Secondary series are available for combo charts")
        return self


class SheetSpec(Model):
    name: str = Field(min_length=1, max_length=31)
    rows: list[list[CellValue]] | None = None
    data: DataFile | None = None
    start_cell: str = "A1"
    date_format: str = "yyyy-mm-dd hh:mm:ss"
    freeze_panes: str | None = None
    print_area: str | None = None
    fit_to_page: bool = False
    conditional_formats: list[ConditionalFormat] = Field(default_factory=list)
    charts: list[SheetChart] = Field(default_factory=list)

    @model_validator(mode="after")
    def check_sheet(self):
        if SHEET_BAD.search(self.name) or self.name.startswith("'") or self.name.endswith("'"):
            raise ValueError(f"Invalid worksheet name: {self.name!r}")
        if self.rows is not None and self.data is not None:
            raise ValueError("Supply rows or data for a worksheet")
        return self


class RangeWrite(Model):
    sheet: str = Field(min_length=1)
    start_cell: str = "A1"
    rows: list[list[CellValue]] | None = None
    data: DataFile | None = None

    @model_validator(mode="after")
    def check_rows(self):
        if (self.rows is None) == (self.data is None):
            raise ValueError("Supply exactly one of rows or data")
        return self


def address(value):
    if not ADDRESS.fullmatch(value):
        raise ValueError(f"Expected a cell address: {value!r}")
    row, column = coordinate_to_tuple(value.replace("$", "").upper())
    if row > MAX_ROWS or column > MAX_COLUMNS:
        raise ValueError(f"Cell address outside worksheet: {value}")
    return row, column


def area(value):
    addresses = value.split(":")
    if len(addresses) not in {1, 2}:
        raise ValueError(f"Expected a cell rectangle: {value!r}")
    for item in addresses:
        address(item)
    left, top, right, bottom = range_boundaries(value.upper())
    if left > right or top > bottom:
        raise ValueError(f"Reversed cell rectangle: {value!r}")
    return left, top, right, bottom


def rows_from(rows, data):
    """CSV cells are literal text. JSON rows have the same schema as inline rows."""
    if data is None:
        yield from rows or ()
        return
    path = Path(data.path)
    kind = data.format or path.suffix.lower().removeprefix(".")
    if kind not in {"csv", "json"} or path.suffix.lower() != "." + kind:
        raise ValueError("A data file must be .csv or .json")
    with path.open(encoding="utf-8-sig", newline="") as handle:
        if path.stat().st_size > MAX_DATA_BYTES:
            raise ValueError("One data file may be at most 100 MiB")
        if kind == "csv":
            yield from csv.reader(handle, strict=True)
        else:
            payload = json.load(handle)
            if not isinstance(payload, list):
                raise ValueError("JSON data must be an array of rows")
            for row in payload:
                yield _ROW.validate_python(row)


def _check_text(value):
    if len(value.encode("utf-16-le")) // 2 > 32767 or ILLEGAL_CHARACTERS_RE.search(value):
        raise ValueError("Spreadsheet string contains invalid characters or exceeds 32767 UTF-16 units")


def _write_cell(sheet, row, col, value, date_format):
    if value is None:
        return False
    if isinstance(value, Formula):
        cached = "" if value.cached is None else value.cached
        result = sheet.write_formula(row, col, value.expression, None, cached)
    elif isinstance(value, ErrorValue):
        # XlsxWriter has no public write_error API. A constant error expression
        # preserves the cell type and the source's cached error on a new report.
        expression = "=NA()" if value.value == "#N/A" else "=" + value.value
        result = sheet.write_formula(row, col, expression, None, value.value)
    elif isinstance(value, (DateValue, date)):
        actual = value.value if isinstance(value, DateValue) else value
        result = sheet.write_datetime(row, col, actual, date_format)
    elif isinstance(value, str):
        _check_text(value)
        result = sheet.write_string(row, col, value)
    else:
        result = sheet.write(row, col, value)
    if result != 0:
        raise ValueError(f"Could not write row {row + 1}, column {col + 1}: {result}")
    return True


def _chart_cells(sheets_charts):
    positions = {}
    for chart in sheets_charts:
        for series in chart.series:
            for reference in (series.categories, series.values):
                left, top, right, bottom = area(reference)
                if left != right and top != bottom:
                    raise ValueError("Chart series ranges must be one-dimensional")
                for row in range(top, bottom + 1):
                    for column in range(left, right + 1):
                        positions[row, column] = None
    return positions


def _cached_chart_value(value):
    if isinstance(value, Formula):
        return value.cached if value.cached not in ERROR_CODES else None
    if isinstance(value, ErrorValue):
        return None
    if isinstance(value, DateValue):
        return to_excel(value.value)
    return to_excel(value) if isinstance(value, date) else value


def _chart(workbook, sheet, spec, retained):
    chart = workbook.add_chart({"type": "column" if spec.kind == "combo" else spec.kind})
    line = workbook.add_chart({"type": "line"}) if spec.kind == "combo" else None
    for item in spec.series:
        def extent(reference):
            c1, r1, c2, r2 = area(reference)
            data = [retained[row, col] for row in range(r1, r2 + 1) for col in range(c1, c2 + 1)]
            return [sheet.name, r1 - 1, c1 - 1, r2 - 1, c2 - 1], data

        categories, labels = extent(item.categories)
        values, cache = extent(item.values)
        if len(labels) != len(cache):
            raise ValueError("Chart categories and values must have equal lengths")
        target = line if item.secondary else chart
        target.add_series({"name": item.name, "categories": categories, "values": values, "y2_axis": item.secondary,
                           "categories_data": labels, "values_data": cache})
    if line is not None:
        chart.combine(line)
    if spec.title:
        chart.set_title({"name": spec.title})
    row, col = address(spec.anchor)
    sheet.insert_chart(row - 1, col - 1, chart)


def _create(output, specs_and_rows):
    if Path(output).suffix.lower() != ".xlsx":
        raise ValueError("New reports must use .xlsx")
    totals = []
    with new_output(output) as candidate:
        options = {"constant_memory": True, "strings_to_numbers": False,
                   "strings_to_urls": False, "strings_to_formulas": False,
                   "use_zip64": True, "tmpdir": str(candidate.parent)}
        with xlsxwriter.Workbook(candidate, options) as workbook:
            for spec, values in specs_and_rows:
                sheet = workbook.add_worksheet(spec.name)
                start_row, start_col = address(spec.start_cell)
                fmt = workbook.add_format({"num_format": spec.date_format})
                retained = _chart_cells(spec.charts)
                count = rows = 0
                for row_index, row in enumerate(values, start_row):
                    _check_span(row_index, start_col, len(row))
                    for col_index, value in enumerate(row, start_col):
                        count += _write_cell(sheet, row_index - 1, col_index - 1, value, fmt)
                        if (row_index, col_index) in retained:
                            retained[row_index, col_index] = _cached_chart_value(value)
                    rows += 1
                if spec.freeze_panes:
                    row, col = address(spec.freeze_panes)
                    sheet.freeze_panes(row - 1, col - 1)
                if spec.print_area:
                    left, top, right, bottom = area(spec.print_area)
                    sheet.print_area(top - 1, left - 1, bottom - 1, right - 1)
                if spec.fit_to_page:
                    sheet.fit_to_pages(1, 1)
                for item in spec.conditional_formats:
                    left, top, right, bottom = area(item.area)
                    result = sheet.conditional_format(top - 1, left - 1, bottom - 1, right - 1, {
                        "type": "cell", "criteria": item.operator, "value": item.value,
                        "format": workbook.add_format({"bg_color": "#" + item.fill}),
                    })
                    if result != 0:
                        raise ValueError(f"Invalid conditional format for {item.area}")
                for chart in spec.charts:
                    _chart(workbook, sheet, chart, retained)
                totals.append({"sheet": spec.name, "rows": rows, "cells": count})
    return {"sheets": totals, "cells": sum(item["cells"] for item in totals)}


def _check_span(row, column, width):
    if row > MAX_ROWS or column + width - 1 > MAX_COLUMNS:
        raise ValueError(f"Data block exceeds worksheet bounds at row {row}, first column {column}")


def create_workbook(output, sheets):
    if not sheets or len({sheet.name.casefold() for sheet in sheets}) != len(sheets):
        raise ValueError("Supply one or more distinctly named worksheets")
    return _create(output, ((spec, rows_from(spec.rows, spec.data)) for spec in sheets))


def workbook_parts(archive):
    part = main_part(archive)
    root = read_xml(archive, part)
    rels = {rel.get("Id"): rel for rel in relationships(archive, part)}
    result = {}
    for item in root.findall(f"{q('sheets')}/{q('sheet')}"):
        rel = rels[item.get(f"{{{R}}}id")]
        if rel.get("Type", "").endswith("/worksheet"):
            result[item.get("name")] = internal_target(part, rel)
    return part, root, result


def _validate_cell(value):
    # Use openpyxl's cell type binding for existing-file writes. OOXML splicing
    # below keeps all dimensions, links, VBA and non-target worksheet features.
    if isinstance(value, Formula):
        _check_text(value.expression)
        return "f", value.expression[1:]
    if isinstance(value, DateValue):
        return "d", value.value.isoformat()
    if isinstance(value, ErrorValue):
        return "e", value.value
    if isinstance(value, str):
        _check_text(value)
        return "inlineStr", value
    if value is None:
        return None, None
    cell = Cell(None, value=value)
    return cell.data_type, (str(int(value)) if cell.data_type == "b" else str(value))


def _set_cell(cell, value):
    if any(key in cell.attrib for key in ("cm", "vm")):
        raise ValueError(f"Cell {cell.get('r')} has attached value metadata")
    node_type, payload = _validate_cell(value)
    for child in list(cell):
        if child.tag in {q("f"), q("v"), q("is")}:
            cell.remove(child)
    cell.attrib.pop("t", None)
    if node_type is None:
        return
    if node_type == "f":
        cell.insert(0, etree.Element(q("f")))
        cell[0].text = payload
    elif node_type == "inlineStr":
        cell.set("t", node_type)
        text = etree.Element(q("is"))
        cell.insert(0, text)
        run = etree.SubElement(text, q("t"))
        run.text = payload
        if payload.strip() != payload:
            run.set(XML_SPACE, "preserve")
    else:
        cell.set("t", node_type)
        cell.insert(0, etree.Element(q("v")))
        cell[0].text = payload


class _SheetEdit:
    def __init__(self, root):
        self.root = root
        self.data = root.find(q("sheetData"))
        if self.data is None:
            raise ValueError("Worksheet has no sheetData")
        self.rows = {int(row.get("r", "0")): row for row in self.data.findall(q("row"))}
        if 0 in self.rows:
            raise ValueError("Explicit row numbers are required for a local edit")
        self.cells = {}
        self.covered = [
            (area(item.get("ref")), "merged", True)
            for item in root.findall(f"{q('mergeCells')}/{q('mergeCell')}")
        ]
        self.bounds = None
        for row in self.rows.values():
            cells = {}
            for cell in row.findall(q("c")):
                coord = cell.get("r")
                if not coord:
                    raise ValueError("Explicit cell addresses are required for a local edit")
                y, x = address(coord)
                self._expand(x, y)
                cells[x] = cell
                f = cell.find(q("f"))
                if f is not None and f.get("t") in {"shared", "array", "dataTable"}:
                    self.covered.append((area(f.get("ref") or coord), f.get("t"), False))
            self.cells[int(row.get("r"))] = cells
        self.inserted_rows = set()
        self.inserted_cells = set()

    def _expand(self, x, y):
        if self.bounds is None:
            self.bounds = (x, y, x, y)
            return
        l, t, r, b = self.bounds
        self.bounds = (min(l, x), min(t, y), max(r, x), max(b, y))

    def write(self, block):
        y1, x1 = address(block.start_cell)
        cells_written = 0
        for y, values in enumerate(rows_from(block.rows, block.data), y1):
            _check_span(y, x1, len(values))
            if not values:
                continue
            row = self.rows.get(y)
            if row is None:
                row = etree.SubElement(self.data, q("row"), r=str(y))
                self.rows[y], self.cells[y] = row, {}
                self.inserted_rows.add(y)
            cells = self.cells[y]
            for x, value in enumerate(values, x1):
                for (left, top, right, bottom), kind, allow_corner in self.covered:
                    if left <= x <= right and top <= y <= bottom and not (allow_corner and (x, y) == (left, top)):
                        raise ValueError(f"Cell {get_column_letter(x)}{y} belongs to a {kind} range")
                if x not in cells:
                    cell = etree.Element(q("c"), r=f"{get_column_letter(x)}{y}")
                    stop = next((child for child in row if child.tag != q("c")), None)
                    if stop is None:
                        row.append(cell)
                    else:
                        stop.addprevious(cell)
                    cells[x] = cell
                    self.inserted_cells.add(y)
                _set_cell(cells[x], value)
                self._expand(x, y)
                cells_written += 1
        return cells_written

    def finish(self):
        if self.inserted_rows:
            for row in sorted(self.rows):
                self.data.append(self.rows[row])
        for key in self.inserted_cells:
            row = self.rows[key]
            cells = self.cells[key]
            trailing = [child for child in row if child.tag != q("c")]
            row[:] = [cells[column] for column in sorted(cells)] + trailing
            row.attrib.pop("spans", None)
        dimension = self.root.find(q("dimension"))
        if dimension is not None and self.bounds:
            left, top, right, bottom = self.bounds
            start, end = f"{get_column_letter(left)}{top}", f"{get_column_letter(right)}{bottom}"
            dimension.set("ref", start if start == end else start + ":" + end)
        return xml_bytes(self.root)


def edit_workbook(source, output, writes):
    if Path(source).suffix.lower() != Path(output).suffix.lower():
        raise ValueError("The edited copy must keep the source file extension")
    if not writes:
        raise ValueError("Supply at least one write block")
    with ZipFile(source) as archive:
        part, workbook, sheets = workbook_parts(archive)
        edits = {}
        count = 0
        for write in writes:
            if write.sheet not in sheets:
                raise ValueError(f"Unknown worksheet {write.sheet!r}")
            sheet_part = sheets[write.sheet]
            if sheet_part not in edits:
                edits[sheet_part] = _SheetEdit(read_xml(archive, sheet_part))
            count += edits[sheet_part].write(write)
        if not count:
            raise ValueError("No cells were supplied")
        calc = workbook.find(q("calcPr"))
        if calc is None:
            calc = etree.Element(q("calcPr"))
            following = {q(k) for k in ("oleSize", "customWorkbookViews", "pivotCaches",
                                         "smartTagPr", "smartTagTypes", "webPublishing",
                                         "fileRecoveryPr", "webPublishObjects", "extLst")}
            stop = next((child for child in workbook if child.tag in following), None)
            if stop is None:
                workbook.append(calc)
            else:
                stop.addprevious(calc)
        calc.set("fullCalcOnLoad", "1")
        calc.set("forceFullCalc", "1")
        changed = {name: sheet.finish() for name, sheet in edits.items()}
        changed[part] = xml_bytes(workbook)
    changes = rewrite_opc(source, output, changed=changed)
    return {"cells_written": count, "changed_parts": sorted(changes.changed), "recalculation": "on_open"}


def _values(sheet):
    for row in sheet.iter_rows():
        values = []
        for cell in row:
            if cell.data_type == "e" and cell.value in ERROR_CODES:
                values.append(ErrorValue(kind="error", value=cell.value))
            elif isinstance(cell.value, (date, datetime)):
                values.append(cell.value)
            else:
                values.append(cell.value)
        yield values


def _sheet_values(path, name, stack):
    workbook = load_workbook(path, read_only=True, data_only=True, keep_links=False)
    stack.callback(workbook.close)
    if name not in workbook.sheetnames:
        raise ValueError(f"Unknown worksheet {name!r} in {path}")
    with ZipFile(path) as archive:
        _, _, sheets = workbook_parts(archive)
        if name not in sheets:
            raise ValueError(f"{name!r} is not a worksheet")
        root = read_xml(archive, sheets[name])
        for cell in root.iter(q("c")):
            if cell.find(q("f")) is not None and (
                (value := cell.find(q("v"))) is None or (value.text is None and cell.get("t") != "str")
            ):
                raise ValueError(f"Recalculate {name}!{cell.get('r')} before exporting cached values")
    return _values(workbook[name])


def consolidate_workbooks(sources, output, *, output_sheet="Consolidated", common_header=True):
    """Append the supplied worksheets in order using saved values."""
    if not sources:
        raise ValueError("Consolidation requires at least one source worksheet")

    def merged_rows():
        header = None
        for path, name in sources:
            with ExitStack() as stack:
                rows = iter(_sheet_values(path, name, stack))
                if common_header:
                    current = next(rows, None)
                    if current is None:
                        continue
                    while current and current[-1] is None:
                        current.pop()
                    if header is None:
                        header = current
                        yield header
                    elif current != header:
                        raise ValueError(f"Header differs in {path} worksheet {name!r}")
                yield from rows

    return _create(output, [(SheetSpec(name=output_sheet), merged_rows())])


def split_workbook(source, outputs):
    """Create one saved-values workbook per requested worksheet."""
    if not outputs:
        raise ValueError("Supply worksheets and destinations for the split")
    destinations = [Path(output).resolve() for output in outputs.values()]
    if len(set(destinations)) != len(destinations) or any(path.exists() for path in destinations):
        raise FileExistsError("Split destinations must be distinct new files")
    result = []
    with ExitStack() as stack:
        worksheets = [(name, output, _sheet_values(source, name, stack)) for name, output in outputs.items()]
        for name, output, values in worksheets:
            readback = _create(output, [(SheetSpec(name=name), values)])
            result.extend(readback["sheets"])
    return {"sheets": result}


def inspect_workbook(path, *, sheet=None, offset=0, limit=25):
    if offset < 0 or not 1 <= limit <= 200:
        raise ValueError("Use offset >= 0 and limit between 1 and 200")
    workbook = load_workbook(path, read_only=True, keep_links=False)
    try:
        pages = [{"name": ws.title, "max_row": ws.max_row, "max_column": ws.max_column} for ws in workbook.worksheets]
        if sheet is not None and sheet not in {item["name"] for item in pages}:
            raise ValueError(f"Unknown worksheet {sheet!r}")
        selected = None
        if pages:
            ws = workbook[sheet or pages[0]["name"]]
            rows = list(ws.iter_rows(min_row=offset + 1, max_row=min(ws.max_row or offset + limit, offset + limit),
                                     max_col=min(ws.max_column or 50, 50), values_only=True))
            selected = {"name": ws.title, "rows": [[
                value.isoformat() if isinstance(value, (date, datetime))
                else getattr(value, "text", None) or str(value) if not isinstance(value, (str, int, float, bool, type(None)))
                else value for value in row
            ] for row in rows], "offset": offset,
                "next_offset": offset + len(rows) if ws.max_row and ws.max_row > offset + limit else None,
                "columns_shown": min(ws.max_column or 50, 50), "has_more_columns": bool(ws.max_column and ws.max_column > 50)}
        return {"format": "SpreadsheetML", "sheets": pages, "selected": selected}
    finally:
        workbook.close()
