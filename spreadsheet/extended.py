# SPDX-License-Identifier: Apache-2.0
"""Local worksheet edits for validation, formatting, outlines, protection and print."""

from copy import deepcopy
from pathlib import Path
from typing import Annotated, Literal
from zipfile import ZipFile

from lxml import etree
from openpyxl.utils.cell import absolute_coordinate, column_index_from_string, get_column_letter, quote_sheetname
from pydantic import BaseModel, ConfigDict, Field, FiniteFloat, StringConstraints, model_validator

from core.opc_parts import OFFICE, RID, Parts, part_report, rel_part
from core.package_edit import internal_target
from .oxml_et import MAX_COLUMNS, MAX_ROWS, Formula, RangeWrite, _SheetEdit, area, q, workbook_parts


class Model(BaseModel):
    model_config = ConfigDict(extra="forbid", strict=True, allow_inf_nan=False)


Color = Annotated[str, StringConstraints(pattern=r"^[0-9a-fA-F]{6}$")]
Row = Annotated[int, Field(ge=1, le=MAX_ROWS)]
Column = Annotated[str, StringConstraints(pattern=r"^[A-Za-z]{1,3}$")]


class ListValidation(Model):
    kind: Literal["list"]
    area: str
    choices: list[str] | None = Field(None, min_length=1, max_length=255)
    source_formula: str | None = Field(None, min_length=1)
    allow_blank: bool = True

    @model_validator(mode="after")
    def check_options(self):
        if (self.choices is None) == (self.source_formula is None):
            raise ValueError("Supply inline choices or a list formula")
        if self.choices and (any(not item or any(ch in item for ch in ',"\r\n') for item in self.choices)
                             or len(",".join(self.choices)) > 255):
            raise ValueError("Use a list formula for long choices or choices containing punctuation or line breaks")
        return self


class NumberValidation(Model):
    kind: Literal["whole", "decimal"]
    area: str
    minimum: FiniteFloat
    maximum: FiniteFloat
    allow_blank: bool = True

    @model_validator(mode="after")
    def check_interval(self):
        if self.minimum > self.maximum:
            raise ValueError("minimum must be <= maximum")
        if self.kind == "whole" and not (self.minimum.is_integer() and self.maximum.is_integer()):
            raise ValueError("Whole-number validation requires integer bounds")
        return self


class ColorScale(Model):
    kind: Literal["color_scale"]
    area: str
    colors: list[Color] = Field(min_length=2, max_length=3)


class DataBar(Model):
    kind: Literal["data_bar"]
    area: str
    color: Color = "638EC6"
    show_value: bool = True


class FormulaRule(Model):
    kind: Literal["formula"]
    area: str
    formula: str = Field(min_length=1, max_length=8192)
    fill: Color = "FFC7CE"
    stop_if_true: bool = False


class Subtotal(Model):
    column: Column
    function: Literal["SUM", "AVERAGE", "COUNT", "COUNTA", "MAX", "MIN", "PRODUCT", "STDEV", "VAR"] = "SUM"


class Outline(Model):
    first_row: Row
    last_row: Row
    level: int = Field(1, ge=1, le=7)
    collapsed: bool = False
    summary_row: Row | None = None
    subtotals: list[Subtotal] = Field(default_factory=list, max_length=200)

    @model_validator(mode="after")
    def check_group(self):
        if self.first_row > self.last_row:
            raise ValueError("Outline ranges must be ascending")
        if self.summary_row is not None and self.summary_row != self.last_row + 1:
            raise ValueError("Use the row immediately below the outline for a summary")
        if (self.subtotals or self.collapsed) and self.summary_row is None:
            raise ValueError("Collapsed rows and subtotal formulas require a summary row")
        return self


class CellLock(Model):
    area: str
    locked: bool
    hidden_formula: bool = False


class Protection(Model):
    enabled: bool = True
    locks: list[CellLock] = Field(default_factory=list, max_length=100)
    allow_select_locked: bool = True
    allow_select_unlocked: bool = True
    allow_autofilter: bool = False


class PrintLayout(Model):
    area: str | None = None
    repeat_rows: tuple[Row, Row] | None = None
    header: str | None = Field(None, max_length=255)
    footer: str | None = Field(None, max_length=255)
    orientation: Literal["portrait", "landscape"] | None = None
    fit_to_one_page: bool | None = None
    scale: int | None = Field(None, ge=10, le=400)

    @model_validator(mode="after")
    def check_print(self):
        if self.repeat_rows and self.repeat_rows[0] > self.repeat_rows[1]:
            raise ValueError("Repeat rows must be ascending")
        if self.scale is not None and self.fit_to_one_page:
            raise ValueError("Choose a fixed scale or fit-to-page")
        return self


class SheetOptions(Model):
    validations: list[Annotated[ListValidation | NumberValidation, Field(discriminator="kind")]] = Field(
        default_factory=list, max_length=128)
    clear_validations: list[str] = Field(default_factory=list, max_length=128)
    conditional_formats: list[Annotated[ColorScale | DataBar | FormulaRule, Field(discriminator="kind")]] = Field(
        default_factory=list, max_length=128)
    outlines: list[Outline] = Field(default_factory=list, max_length=1024)
    protection: Protection | None = None
    print_layout: PrintLayout | None = None

    @model_validator(mode="after")
    def check_options(self):
        if not any(getattr(self, key) for key in type(self).model_fields):
            raise ValueError("Supply at least one worksheet setting")
        return self


_SHEET_ORDER = """sheetPr dimension sheetViews sheetFormatPr cols sheetData sheetCalcPr sheetProtection
protectedRanges scenarios autoFilter sortState dataConsolidate customSheetViews mergeCells phoneticPr
conditionalFormatting dataValidations hyperlinks printOptions pageMargins pageSetup headerFooter
rowBreaks colBreaks customProperties cellWatches ignoredErrors smartTags drawing legacyDrawing
legacyDrawingHF picture oleObjects controls webPublishItems tableParts extLst""".split()
_BOOK_ORDER = """fileVersion fileSharing workbookPr workbookProtection bookViews sheets functionGroups
externalReferences definedNames calcPr oleSize customWorkbookViews pivotCaches smartTagPr smartTagTypes
webPublishing fileRecoveryPr webPublishObjects extLst""".split()
_STYLE_ORDER = """numFmts fonts fills borders cellStyleXfs cellXfs cellStyles dxfs tableStyles colors extLst""".split()
_PR_ORDER = ["tabColor", "outlinePr", "pageSetUpPr"]
_SUBTOTALS = {"AVERAGE": 1, "COUNT": 2, "COUNTA": 3, "MAX": 4, "MIN": 5, "PRODUCT": 6,
              "STDEV": 7, "SUM": 9, "VAR": 10}


def _element(parent, name, order, *, duplicate=False, **attributes):
    existing = None if duplicate else parent.find(q(name))
    if existing is None:
        positions = {q(tag): index for index, tag in enumerate(order)}
        rank = positions[q(name)]
        index = next((i for i, item in enumerate(parent) if positions.get(item.tag, -1) > rank), len(parent))
        existing = etree.Element(q(name))
        parent.insert(index, existing)
    existing.attrib.update(attributes)
    return existing


def _bool(value):
    return "1" if value else "0"


def _range(value):
    area(value)
    return value.replace("$", "").upper()


def _validations(root, options):
    rules = _element(root, "dataValidations", _SHEET_ORDER)
    removals = {_range(value) for value in options.clear_validations}
    removals.update(_range(item.area) for item in options.validations)
    for existing in list(rules.findall(q("dataValidation"))):
        refs = existing.get("sqref", "").split()
        remaining = [ref for ref in refs if ref.upper() not in removals]
        if remaining != refs:
            if remaining:
                existing.set("sqref", " ".join(remaining))
            else:
                rules.remove(existing)
    for validation in options.validations:
        rule = etree.SubElement(rules, q("dataValidation"), type=validation.kind, sqref=_range(validation.area),
                                allowBlank=_bool(validation.allow_blank), showErrorMessage="1")
        if validation.kind == "list":
            expression = '"' + ",".join(validation.choices) + '"' if validation.choices else (
                validation.source_formula.removeprefix("="))
            etree.SubElement(rule, q("formula1")).text = expression
        else:
            rule.set("operator", "between")
            etree.SubElement(rule, q("formula1")).text = str(validation.minimum)
            etree.SubElement(rule, q("formula2")).text = str(validation.maximum)
    count = len(rules.findall(q("dataValidation")))
    if count:
        rules.set("count", str(count))
    elif not len(rules):
        root.remove(rules)


def _style_part(package, owner):
    name = package.related(owner, OFFICE + "styles")
    if name is None:
        raise ValueError("The workbook has no styles part")
    return name, package.xml(name)


def _argb(color):
    return "FF" + color.upper()


def _conditional(root, package, owner, formats):
    priority = max((int(rule.get("priority", "0")) for rule in root.iter(q("cfRule"))), default=0)
    for item in formats:
        container = _element(root, "conditionalFormatting", _SHEET_ORDER, duplicate=True, sqref=_range(item.area))
        priority += 1
        if item.kind == "color_scale":
            rule = etree.SubElement(container, q("cfRule"), type="colorScale", priority=str(priority))
            scale = etree.SubElement(rule, q("colorScale"))
            etree.SubElement(scale, q("cfvo"), type="min")
            if len(item.colors) == 3:
                etree.SubElement(scale, q("cfvo"), type="percentile", val="50")
            etree.SubElement(scale, q("cfvo"), type="max")
            for color in item.colors:
                etree.SubElement(scale, q("color"), rgb=_argb(color))
        elif item.kind == "data_bar":
            rule = etree.SubElement(container, q("cfRule"), type="dataBar", priority=str(priority))
            bar = etree.SubElement(rule, q("dataBar"), showValue=_bool(item.show_value))
            etree.SubElement(bar, q("cfvo"), type="min")
            etree.SubElement(bar, q("cfvo"), type="max")
            etree.SubElement(bar, q("color"), rgb=_argb(item.color))
        else:
            name, styles = _style_part(package, owner)
            dxfs = _element(styles, "dxfs", _STYLE_ORDER)
            index = len(dxfs.findall(q("dxf")))
            dxf = etree.SubElement(dxfs, q("dxf"))
            fill = etree.SubElement(etree.SubElement(dxf, q("fill")), q("patternFill"), patternType="solid")
            etree.SubElement(fill, q("fgColor"), rgb=_argb(item.fill))
            etree.SubElement(fill, q("bgColor"), rgb=_argb(item.fill))
            dxfs.set("count", str(index + 1))
            package.set(name, styles)
            rule = etree.SubElement(container, q("cfRule"), type="expression", priority=str(priority),
                                    dxfId=str(index), stopIfTrue=_bool(item.stop_if_true))
            etree.SubElement(rule, q("formula")).text = item.formula.removeprefix("=")


def _outlines(root, sheet, edit, outlines):
    props = _element(root, "sheetPr", _SHEET_ORDER)
    _element(props, "outlinePr", _PR_ORDER, summaryBelow="1", showOutlineSymbols="1")
    if sum(group.last_row - group.first_row + 1 for group in outlines) > 100_000:
        raise ValueError("One local configuration may group up to 100,000 rows")
    for group in outlines:
        for index in range(group.first_row, group.last_row + 1):
            if index not in edit.rows:
                row = etree.SubElement(edit.data, q("row"), r=str(index))
                edit.rows[index], edit.cells[index] = row, {}
                edit.inserted_rows.add(index)
            row = edit.rows[index]
            row.set("outlineLevel", str(max(int(row.get("outlineLevel", "0")), group.level)))
            if group.collapsed:
                row.set("hidden", "1")
        if group.summary_row is not None and group.summary_row not in edit.rows:
            row = etree.SubElement(edit.data, q("row"), r=str(group.summary_row))
            edit.rows[group.summary_row], edit.cells[group.summary_row] = row, {}
            edit.inserted_rows.add(group.summary_row)
        if group.collapsed:
            edit.rows[group.summary_row].set("collapsed", "1")
        for subtotal in group.subtotals:
            col, at = subtotal.column.upper(), group.summary_row
            index = column_index_from_string(col)
            cell = edit.cells[at].get(index)
            if cell is not None and any(cell.find(q(kind)) is not None for kind in ("f", "v", "is")):
                raise ValueError(f"Subtotal destination {col}{at} is occupied")
            expression = f"=SUBTOTAL({_SUBTOTALS[subtotal.function]},{col}{group.first_row}:{col}{group.last_row})"
            edit.write(RangeWrite(sheet=sheet, start_cell=f"{col}{at}", rows=[[Formula(kind="formula", expression=expression)]]))
    fmt = root.find(q("sheetFormatPr"))
    if fmt is not None:
        levels = [int(row.get("outlineLevel", "0")) for row in edit.rows.values()]
        fmt.set("outlineLevelRow", str(max(levels, default=0)))


def _protect(root, package, owner, sheet, edit, protection):
    _element(root, "sheetProtection", _SHEET_ORDER, sheet=_bool(protection.enabled),
             selectLockedCells=_bool(not protection.allow_select_locked),
             selectUnlockedCells=_bool(not protection.allow_select_unlocked), autoFilter=_bool(not protection.allow_autofilter))
    targets = [(area(lock.area), lock) for lock in protection.locks]
    if not targets:
        return
    if sum((right - left + 1) * (bottom - top + 1) for (left, top, right, bottom), _ in targets) > 100_000:
        raise ValueError("One local configuration may set protection on up to 100,000 cells")
    name, styles = _style_part(package, owner)
    xfs = styles.find(q("cellXfs"))
    by_style = {}
    for (left, top, right, bottom), lock in targets:
        for y in range(top, bottom + 1):
            for x in range(left, right + 1):
                ref = f"{get_column_letter(x)}{y}"
                if x not in edit.cells.get(y, {}):
                    edit.write(RangeWrite(sheet=sheet, start_cell=ref, rows=[[None]]))
                cell = edit.cells[y][x]
                key = (int(cell.get("s", "0")), lock.locked, lock.hidden_formula)
                if key not in by_style:
                    original = xfs.findall(q("xf"))
                    style = deepcopy(original[key[0]])
                    style.set("applyProtection", "1")
                    _element(style, "protection", ["alignment", "protection", "extLst"],
                             locked=_bool(lock.locked), hidden=_bool(lock.hidden_formula))
                    by_style[key] = str(len(original))
                    ext = xfs.find(q("extLst"))
                    if ext is None:
                        xfs.append(style)
                    else:
                        ext.addprevious(style)
                cell.set("s", by_style[key])
    xfs.set("count", str(len(xfs.findall(q("xf")))))
    package.set(name, styles)


def _print(root, workbook, sheet, print_layout):
    if print_layout.area or print_layout.repeat_rows:
        order = [item.get("name") for item in workbook.find(q("sheets"))]
        index = str(order.index(sheet))
        names = _element(workbook, "definedNames", _BOOK_ORDER)
        sheetname = quote_sheetname(sheet)
        ranges = {}
        if print_layout.area:
            area(print_layout.area)
            ranges["_xlnm.Print_Area"] = f"{sheetname}!{absolute_coordinate(print_layout.area.upper())}"
        if print_layout.repeat_rows:
            a, b = print_layout.repeat_rows
            ranges["_xlnm.Print_Titles"] = f"{sheetname}!${a}:${b}"
        for name, formula in ranges.items():
            item = next((item for item in names if item.get("name") == name and item.get("localSheetId") == index), None)
            if item is None:
                item = etree.SubElement(names, q("definedName"), name=name, localSheetId=index)
            item.text = formula
    if print_layout.header is not None or print_layout.footer is not None:
        hf = _element(root, "headerFooter", _SHEET_ORDER)
        order = ["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"]
        for tag, value in (("oddHeader", print_layout.header), ("oddFooter", print_layout.footer)):
            if value is not None:
                _element(hf, tag, order).text = value if value.startswith("&") or not value else "&C" + value
    if print_layout.orientation or print_layout.fit_to_one_page is not None or print_layout.scale is not None:
        setup = _element(root, "pageSetup", _SHEET_ORDER)
        if print_layout.orientation:
            setup.set("orientation", print_layout.orientation)
        if print_layout.fit_to_one_page is not None or print_layout.scale is not None:
            props = _element(root, "sheetPr", _SHEET_ORDER)
            _element(props, "pageSetUpPr", _PR_ORDER, fitToPage=_bool(bool(print_layout.fit_to_one_page)))
            if print_layout.fit_to_one_page:
                setup.attrib.pop("scale", None)
                setup.attrib.update({"fitToWidth": "1", "fitToHeight": "1"})
            else:
                for key in ("fitToWidth", "fitToHeight"):
                    setup.attrib.pop(key, None)
                if print_layout.scale is not None:
                    setup.set("scale", str(print_layout.scale))


def configure_workbook(source, output, sheet, options):
    if Path(source).suffix.lower() != Path(output).suffix.lower():
        raise ValueError("Keep the spreadsheet file extension")
    with ZipFile(source) as archive:
        owner, workbook, sheets = workbook_parts(archive)
        if sheet not in sheets:
            raise ValueError(f"Unknown worksheet {sheet!r}")
        package = Parts(archive)
        root = package.xml(sheets[sheet])
        if options.validations or options.clear_validations:
            _validations(root, options)
        if options.conditional_formats:
            _conditional(root, package, owner, options.conditional_formats)
        if options.outlines or options.protection:
            edit = _SheetEdit(root)
            if options.outlines:
                _outlines(root, sheet, edit, options.outlines)
            if options.protection:
                _protect(root, package, owner, sheet, edit, options.protection)
            edit.finish()
        if options.print_layout:
            _print(root, workbook, sheet, options.print_layout)
        if options.outlines:
            _element(workbook, "calcPr", _BOOK_ORDER, fullCalcOnLoad="1")
        if options.print_layout or options.outlines:
            package.set(owner, workbook)
        package.set(sheets[sheet], root)
        changes = package.commit(source, output)
    return {"sheet": sheet, **part_report(changes)}


def inspect_sheet_features(path, *, sheet=None, offset=0, limit=30):
    if offset < 0 or not 1 <= limit <= 200:
        raise ValueError("Use offset >= 0 and a limit of 1–200")
    with ZipFile(path) as archive:
        owner, workbook, sheets = workbook_parts(archive)
        if not sheets or (sheet is not None and sheet not in sheets):
            raise ValueError(f"Unknown worksheet {sheet!r}")
        sheet = sheet or next(iter(sheets))
        package = Parts(archive)
        root = package.xml(sheets[sheet])
        settings = {name: [dict(item.attrib) for item in root.iter(q(name))]
                    for name in ("dataValidation", "cfRule", "sheetProtection", "pageSetup")}
        index = [item.get("name") for item in workbook.find(q("sheets"))].index(sheet)
        names = {item.get("name"): item.text for item in workbook.iter(q("definedName"))
                 if item.get("localSheetId") == str(index) and item.get("name", "").startswith("_xlnm.Print_")}
        outline_rows = [dict(item.attrib) for item in root.iter(q("row")) if item.get("outlineLevel")]
        settings["outline_rows"] = outline_rows
        paging = {}
        for key, values in settings.items():
            paging[key] = {"items": values[offset:offset + limit], "total": len(values),
                           "next_offset": offset + limit if len(values) > offset + limit else None}
    return {"sheet": sheet, "settings": paging, "print_names": names}


def audit_pivots(path, *, offset=0, limit=30):
    if offset < 0 or not 1 <= limit <= 200:
        raise ValueError("Use offset >= 0 and a limit of 1–200")
    caches, pivots = {}, []
    with ZipFile(path) as archive:
        owner, workbook, sheets = workbook_parts(archive)
        package = Parts(archive)
        rels = {rel.get("Id"): rel for rel in package.rels(owner)}
        for cache in workbook.iter(q("pivotCache")):
            identifier = cache.get("cacheId")
            relation = rels.get(cache.get(RID))
            if relation is None:
                caches[identifier] = {"status": "missing_definition_relationship"}
                continue
            part = internal_target(owner, relation)
            definition = package.xml(part)
            records_part = package.related(part, OFFICE + "pivotCacheRecords")
            records = package.xml(records_part) if records_part is not None else None
            stored = int(records.get("count", "0")) if records is not None else None
            observed = len(records.findall(q("r"))) if records is not None else None
            declared = int(definition.get("recordCount")) if definition.get("recordCount") is not None else None
            entries = {name: dict(item.attrib) for name in ("cacheSource", "worksheetSource")
                       if (item := next(definition.iter(q(name)), None)) is not None}
            fields = [item.get("name") for item in definition.iter(q("cacheField"))]
            status = ("no_saved_records" if records is None else "consistent" if stored == observed and
                      declared in {None, observed} else "record_count_mismatch")
            caches[identifier] = {"definition_part": part, "records_part": records_part, "declared_records": declared,
                                  "stored_records": stored, "observed_records": observed, "fields": fields[:200],
                                  "field_count": len(fields), "source": entries, "status": status}
        for sheet, part in sheets.items():
            if not package.contains(rel_part(part)):
                continue
            for rel in package.rels(part):
                if rel.get("Type") == OFFICE + "pivotTable":
                    target = internal_target(part, rel)
                    definition = package.xml(target)
                    key = definition.get("cacheId")
                    pivots.append({"name": definition.get("name"), "sheet": sheet, "part": target, "cache_id": key,
                                   "cache": caches.get(key, {"status": "missing_workbook_cache"})})
    return {"pivots": pivots[offset:offset + limit], "total": len(pivots), "cache_count": len(caches),
            "next_offset": offset + limit if len(pivots) > offset + limit else None}
