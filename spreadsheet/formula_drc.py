# SPDX-License-Identifier: Apache-2.0
"""Diff saved formula errors, statically decidable expressions and dependencies."""

from bisect import bisect_left, bisect_right
from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import math
import operator
import re
from zipfile import ZipFile

from openpyxl.formula import Tokenizer
from openpyxl.formula.tokenizer import TokenizerError
from openpyxl.formula.translate import Translator, TranslatorError
from openpyxl.utils import FORMULAE, get_column_letter, range_boundaries
from openpyxl.workbook.defined_name import DefinedName

from core._package import read_xml
from core.package_edit import internal_target, relationships
from .oxml_et import MAX_COLUMNS, MAX_ROWS, address, q, workbook_parts


ERRORS = {"#NULL!", "#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#NUM!", "#N/A"}
PADDED_ID = re.compile(r"0[0-9]+\Z")
RANGE = re.compile(
    r"(?:\$?[A-Za-z]{1,3}\$?[1-9][0-9]*(?::\$?[A-Za-z]{1,3}\$?[1-9][0-9]*)?"
    r"|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?[1-9][0-9]*:\$?[1-9][0-9]*)\Z"
)
UNKNOWN = object()
MODERN_FUNCTIONS = frozenset(("XLOOKUP", "XMATCH", "LET", "LAMBDA", "SORT", "SORTBY",
                              "UNIQUE", "FILTER", "SEQUENCE", "RANDARRAY", "IFS",
                              "TEXTJOIN", "CONCAT", "SWITCH", "VSTACK", "HSTACK"))


@dataclass(frozen=True)
class Error:
    value: str


@dataclass(frozen=True)
class RangeRef:
    sheet: str
    left: int
    top: int
    right: int
    bottom: int


def _coordinate(key):
    sheet, row, column = key
    return {"sheet": sheet, "cell": f"{get_column_letter(column)}{row}"}


def _range(sheet, text):
    if not RANGE.fullmatch(text):
        return None
    left, top, right, bottom = range_boundaries(text.upper())
    left, top, right, bottom = left or 1, top or 1, right or MAX_COLUMNS, bottom or MAX_ROWS
    if not 1 <= left <= right <= MAX_COLUMNS or not 1 <= top <= bottom <= MAX_ROWS:
        return Error("#REF!")
    return RangeRef(sheet, left, top, right, bottom)


def _stored_value(cell, strings):
    kind = cell.get("t", "n")
    raw = cell.findtext(q("v"))
    if kind == "inlineStr":
        inline = cell.find(q("is"))
        return "" if inline is None else _rich_text(inline)
    if kind == "str":
        return raw if raw is not None else ""
    if raw in (None, ""):
        return UNKNOWN if cell.find(q("f")) is not None else None
    if kind == "s":
        return strings[int(raw)]
    if kind == "e":
        return Error(raw)
    if kind == "b":
        return raw == "1"
    if kind == "n":
        try:
            return float(raw)
        except ValueError:
            return UNKNOWN
    return raw


def _rich_text(node):
    return "".join(
        text.text or "" for text in (*node.findall(q("t")), *node.findall(f"{q('r')}/{q('t')}"))
    )


class _Index:
    def __init__(self, keys):
        self.columns = defaultdict(lambda: defaultdict(list))
        for sheet, row, column in keys:
            self.columns[sheet][row].append(column)
        self.rows = {sheet: sorted(rows) for sheet, rows in self.columns.items()}
        for rows in self.columns.values():
            for columns in rows.values():
                columns.sort()

    def keys(self, ref):
        rows = self.rows.get(ref.sheet, [])
        for row in rows[bisect_left(rows, ref.top):bisect_right(rows, ref.bottom)]:
            columns = self.columns[ref.sheet][row]
            for col in columns[bisect_left(columns, ref.left):bisect_right(columns, ref.right)]:
                yield ref.sheet, row, col


class _Book:
    def __init__(self, path):
        self.values, self.formulas, self.names = {}, {}, {}
        self.print_areas, self.dimensions = [], {}
        with ZipFile(path) as archive:
            part, root, sheets = workbook_parts(archive)
            self.sheet_names = {name.casefold(): name for name in sheets}
            workbook_order = [item.get("name") for item in root.findall(f"{q('sheets')}/{q('sheet')}")]
            for node in root.findall(f"{q('definedNames')}/{q('definedName')}"):
                sheet_id = node.get("localSheetId")
                sheet = workbook_order[int(sheet_id)] if sheet_id is not None else None
                name, formula = node.get("name"), node.text or ""
                if name == "_xlnm.Print_Area":
                    self.print_areas.append((sheet, formula))
                elif name:
                    self.names[(sheet, name.casefold())] = formula
            strings = []
            for rel in relationships(archive, part):
                if rel.get("Type", "").endswith("/sharedStrings"):
                    strings = [_rich_text(item) for item in read_xml(archive, internal_target(part, rel)).iter(q("si"))]
                    break
            self.has_vba = any(rel.get("Type", "").endswith("/vbaProject") for rel in relationships(archive, part))
            for name, member in sheets.items():
                self._sheet(name, read_xml(archive, member), strings)
        self.formula_index = _Index(self.formulas)
        self.value_index = _Index(self.values)

    def _sheet(self, name, root, strings):
        shared, followers = {}, []
        used_row = used_col = 0
        rows = root.findall(f"{q('sheetData')}/{q('row')}")
        last_row = 0
        for row in rows:
            last_row = int(row.get("r", last_row + 1))
            last_col = 0
            for cell in row.findall(q("c")):
                if coord := cell.get("r"):
                    y, last_col = address(coord)
                else:
                    y, last_col = last_row, last_col + 1
                    coord = f"{get_column_letter(last_col)}{y}"
                key = name, y, last_col
                value = _stored_value(cell, strings)
                if value is not None:
                    self.values[key] = value
                f = cell.find(q("f"))
                if value is not None or f is not None:
                    used_row, used_col = max(used_row, y), max(used_col, last_col)
                if f is None:
                    continue
                formula = ("=" + f.text) if f.text else None
                if f.get("t") == "shared":
                    group = f.get("si")
                    if formula:
                        shared[group] = (coord, formula)
                    else:
                        followers.append((key, coord, group))
                self.formulas[key] = formula
        for key, coord, group in followers:
            if group in shared:
                origin, formula = shared[group]
                try:
                    self.formulas[key] = Translator(formula, origin=origin).translate_formula(coord)
                except (TranslatorError, TokenizerError, ValueError):
                    pass
        self.dimensions[name] = (used_row, used_col)

    def resolve(self, sheet, operand, seen=frozenset()):
        owner, delimiter, target = operand.rpartition("!")
        if delimiter:
            owner = owner.removeprefix("'").removesuffix("'").replace("''", "'")
            if "[" in owner or ":" in owner:
                return UNKNOWN
            sheet = self.sheet_names.get(owner.casefold())
            if sheet is None:
                return Error("#REF!")
        else:
            target = operand
        if target == "#REF!":
            return Error("#REF!")
        if "[" in target or "#" in target or target.startswith("@"):
            return UNKNOWN
        if (ref := _range(sheet, target)) is not None:
            return ref
        name = target.casefold()
        key = (sheet, name) if (sheet, name) in self.names else (None, name)
        if key in seen:
            return UNKNOWN
        if key in self.names:
            defined = self.names[key]
            if defined.startswith('"') and defined.endswith('"'):
                return defined[1:-1].replace('""', '"')
            try:
                return float(defined)
            except ValueError:
                # Computed names need the host. Direct reference names stay useful.
                if not any(char in defined for char in "()=,+*/"):
                    return self.resolve(sheet, defined, seen | {key})
                return UNKNOWN
        return UNKNOWN if self.has_vba else Error("#NAME?")


_PRECEDENCE = {"=": 0, "<>": 0, "<": 0, ">": 0, "<=": 0, ">=": 0,
               "&": 1, "+": 2, "-": 2, "*": 3, "/": 3, "^": 4}


def _matches(token, kind, subtype):
    return (token.type, token.subtype) == (kind, subtype)


class _Expression:
    def __init__(self, tokens, resolve):
        self.tokens = tokens
        self.resolve = resolve
        self.cursor = 0

    def take(self):
        if self.cursor == len(self.tokens):
            raise ValueError("Unexpected end of expression")
        token = self.tokens[self.cursor]
        self.cursor += 1
        return token

    def parse(self, precedence=0):
        token = self.take()
        if token.type == "OPERAND":
            kind, text = token.subtype, token.value
            if kind == "RANGE":
                item = ("value", self.resolve(text))
            elif kind == "ERROR":
                item = ("value", Error(text))
            elif kind == "TEXT":
                item = ("value", text[1:-1].replace('""', '"'))
            elif kind == "LOGICAL":
                item = ("value", text.upper() == "TRUE")
            else:
                item = ("value", float(text))
        elif token.type == "OPERATOR-PREFIX":
            item = ("unary", token.value, self.parse(5))
        elif _matches(token, "PAREN", "OPEN"):
            item = self.parse()
            if not _matches(self.take(), "PAREN", "CLOSE"):
                raise ValueError("Unclosed parentheses")
        elif _matches(token, "FUNC", "OPEN"):
            args = []
            if not _matches(self.tokens[self.cursor], "FUNC", "CLOSE"):
                while True:
                    args.append(self.parse())
                    sep = self.take()
                    if _matches(sep, "FUNC", "CLOSE"):
                        break
                    if not _matches(sep, "SEP", "ARG"):
                        raise ValueError("Unsupported argument separator")
            else:
                self.take()
            item = ("function", token.value[:-1].upper(), args)
        else:
            raise ValueError("Unsupported formula expression")
        while self.cursor < len(self.tokens):
            token = self.tokens[self.cursor]
            if token.type == "OPERATOR-POSTFIX" and token.value == "%":
                self.take()
                item = ("unary", "%", item)
            elif token.type == "OPERATOR-INFIX" and _PRECEDENCE.get(token.value, -1) >= precedence:
                self.take()
                item = ("binary", token.value, item, self.parse(_PRECEDENCE[token.value] + 1))
            else:
                break
        return item


def _first_unknown(values):
    for value in values:
        if isinstance(value, Error):
            return value
    return UNKNOWN if any(value is UNKNOWN for value in values) else None


def _number(value):
    try:
        number = 0.0 if value is None else float(value)
    except (ValueError, TypeError, OverflowError):
        return Error("#VALUE!")
    return number if math.isfinite(number) else Error("#NUM!")


def _scalar(value):
    if isinstance(value, list):
        return value[0] if len(value) == 1 else UNKNOWN
    return value


_BINARY = {"^": operator.pow, "*": operator.mul, "/": operator.truediv,
           "+": operator.add, "-": operator.sub}
_COMPARISONS = {"=": operator.eq, "<>": operator.ne, "<": operator.lt, ">": operator.gt,
                "<=": operator.le, ">=": operator.ge}


def _binary(op, left, right):
    if (problem := _first_unknown([left, right])) is not None:
        return problem
    if op in _COMPARISONS:
        if left is None:
            left = "" if isinstance(right, str) else 0
        if right is None:
            right = "" if isinstance(left, str) else 0
        def comparable(value):
            return (2, value) if isinstance(value, bool) else (1, value.casefold()) if isinstance(value, str) else (0, value)
        return _COMPARISONS[op](comparable(left), comparable(right))
    if op == "&":
        def string(value):
            if value is None:
                return ""
            return f"{value:g}" if isinstance(value, float) else str(value)
        return string(left) + string(right)
    left, right = _number(left), _number(right)
    if (problem := _first_unknown([left, right])) is not None:
        return problem
    try:
        result = _BINARY[op](left, right)
        return result if isinstance(result, (int, float)) and math.isfinite(result) else Error("#NUM!")
    except ZeroDivisionError:
        return Error("#DIV/0!")
    except (OverflowError, ValueError):
        return Error("#NUM!")


def _call(name, args, evaluate, has_vba):
    if name == "NA" and not args:
        return Error("#N/A")
    if name in {"IF", "IFERROR", "IFNA"} and len(args) in ({2, 3} if name == "IF" else {2}):
        first = _scalar(evaluate(args[0]))
        if name == "IF":
            if _first_unknown([first]) is not None:
                return first
            return evaluate(args[1]) if first else (evaluate(args[2]) if len(args) == 3 else False)
        if isinstance(first, Error) and (name == "IFERROR" or first.value == "#N/A"):
            return evaluate(args[1])
        return first
    if name in {"SUM", "COUNT", "MIN", "MAX", "AVERAGE"}:
        values = [evaluate(arg) for arg in args]
        flattened = [item for value in values for item in (value if isinstance(value, list) else [value])]
        if (problem := _first_unknown(flattened)) is not None:
            return problem
        numbers = [value for value in flattened if type(value) in {int, float}]
        if name == "SUM":
            return sum(numbers)
        if name == "COUNT":
            return len(numbers)
        if name == "AVERAGE":
            return sum(numbers) / len(numbers) if numbers else Error("#DIV/0!")
        return (min if name == "MIN" else max)(numbers, default=0)
    if (len(args) == 1 and name in {"ABS", "SQRT"}) or (len(args) == 2 and name in {"MOD", "ROUND"}):
        values = [_scalar(evaluate(arg)) for arg in args]
        if (problem := _first_unknown(values)) is not None:
            return problem
        numbers = [_number(value) for value in values]
        if (problem := _first_unknown(numbers)) is not None:
            return problem
        try:
            if name == "MOD":
                return numbers[0] % numbers[1]
            if name == "ROUND":
                places = int(numbers[1])
                return float(Decimal(str(numbers[0])).quantize(Decimal(1).scaleb(-places), rounding=ROUND_HALF_UP))
            return (abs if name == "ABS" else math.sqrt)(numbers[0])
        except ZeroDivisionError:
            return Error("#DIV/0!")
        except (InvalidOperation, ValueError, OverflowError):
            return Error("#NUM!")
    if name in FORMULAE or name in MODERN_FUNCTIONS or name.startswith(("_XLFN.", "_XLWS.", "_XLUDF.")) or has_vba:
        return UNKNOWN
    return Error("#NAME?")


def _evaluate(tree, book, values):
    def get(key):
        return values.get(key, book.values.get(key, None))

    def eval_node(node):
        kind, item, *rest = node
        if kind == "value":
            if isinstance(item, RangeRef):
                if item.left == item.right and item.top == item.bottom:
                    return get((item.sheet, item.top, item.left))
                keys = set(book.value_index.keys(item)) | set(book.formula_index.keys(item))
                return [get(key) for key in sorted(keys)]
            return item
        if kind == "unary":
            value = _scalar(eval_node(rest[0]))
            if _first_unknown([value]) is not None:
                return value
            numeric = _number(value)
            if isinstance(numeric, Error):
                return numeric
            return numeric / 100 if item == "%" else -numeric if item == "-" else numeric
        if kind == "binary":
            return _binary(item, _scalar(eval_node(rest[0])), _scalar(eval_node(rest[1])))
        return _call(item, rest[0], eval_node, book.has_vba)

    return _scalar(eval_node(tree))


def _order_and_cycles(graph):
    """Iterative dependency order and strongly connected components."""
    visited, ordered, reverse = set(), [], defaultdict(set)
    for cell, targets in graph.items():
        for target in targets:
            reverse[target].add(cell)
    for start in graph:
        if start in visited:
            continue
        visited.add(start)
        stack = [(start, iter(sorted(graph[start])))]
        while stack:
            node, edges = stack[-1]
            following = next(edges, None)
            if following is None:
                ordered.append(node)
                stack.pop()
            elif following not in visited:
                visited.add(following)
                stack.append((following, iter(sorted(graph[following]))))
    assigned, loops = set(), []
    for start in reversed(ordered):
        if start in assigned:
            continue
        component, stack = {start}, [start]
        assigned.add(start)
        while stack:
            for node in reverse[stack.pop()] - assigned:
                assigned.add(node)
                component.add(node)
                stack.append(node)
        if len(component) > 1 or start in graph[start]:
            loops.append(tuple(sorted(component)))
    return ordered, sorted(loops)


def _print_findings(book):
    errors, warnings = [], []
    for sheet, formula in book.print_areas:
        try:
            name = DefinedName("_xlnm.Print_Area", attr_text=formula)
            areas = list(name.destinations)
        except (AttributeError, ValueError, TokenizerError):
            areas = []
        if not areas:
            errors.append({"code": "INVALID_PRINT_AREA", "sheet": sheet, "area": formula})
        for owner, area in areas:
            owner = book.sheet_names.get(owner.casefold())
            ref = _range(owner, area)
            if owner is None or (sheet is not None and owner != sheet) or not isinstance(ref, RangeRef):
                errors.append({"code": "INVALID_PRINT_AREA", "sheet": sheet, "area": formula})
                continue
            row, col = book.dimensions[owner]
            if row and (ref.bottom > row or ref.right > col) and ref.bottom < MAX_ROWS and ref.right < MAX_COLUMNS:
                warnings.append({"code": "PRINT_AREA_OUTSIDE_DATA", "sheet": owner, "area": area,
                                 "last_used_cell": f"{get_column_letter(col)}{row}"})
    return errors, warnings


def _analyze(book, use_caches):
    trees, graph = {}, {}
    for key, formula in book.formulas.items():
        graph[key] = set()
        if formula is None:
            continue
        try:
            tokens = Tokenizer(formula).items
        except (TokenizerError, ValueError):
            continue
        resolve = lambda text: book.resolve(key[0], text)
        for token in tokens:
            if _matches(token, "OPERAND", "RANGE") and isinstance(ref := resolve(token.value), RangeRef):
                graph[key].update(book.formula_index.keys(ref))
        # Spaces can express an intersection. Keep them if the grammar cannot
        # unambiguously treat them as formatting.
        parser = _Expression([token for token in tokens if token.type != "WHITE-SPACE"], resolve)
        try:
            tree = parser.parse()
            if parser.cursor == len(parser.tokens):
                trees[key] = tree
        except (ValueError, IndexError, RecursionError, OverflowError):
            pass
    ordered, loops = _order_and_cycles(graph)
    cyclic = {key for group in loops for key in group}
    resolved, errors, pending = {}, {}, []
    for key in ordered:
        value = UNKNOWN
        if key in trees and key not in cyclic:
            try:
                value = _evaluate(trees[key], book, resolved)
            except (ValueError, TypeError, RecursionError, OverflowError):
                pass
        source = "static"
        if value is UNKNOWN:
            cached = book.values.get(key, UNKNOWN)
            if use_caches and cached != "":
                value, source = cached, "saved_cache"
            if value is UNKNOWN or not isinstance(value, Error):
                pending.append(key)
        resolved[key] = value
        if isinstance(value, Error):
            errors[key] = (value.value, source)
    for key, value in book.values.items():
        if key not in book.formulas and isinstance(value, Error):
            errors[key] = (value.value, "error_cell")
    return errors, loops, pending


def formula_drc(path, *, baseline=None, expected_ids=None, use_caches=True):
    """Compare equivalent sheet/cell/error/formula identities against a baseline."""
    book = _Book(path)
    previous = _Book(baseline) if baseline else None
    errors, loops, pending = _analyze(book, use_caches)
    prior_errors, prior_cycles, _ = _analyze(previous, True) if previous else ({}, [], [])
    findings, warnings = _print_findings(book)
    existing = []
    for key, (error, source) in sorted(errors.items()):
        item = {"code": "FORMULA_ERROR", **_coordinate(key), "error": error, "source": source,
                "formula": book.formulas.get(key)}
        if previous and key in prior_errors and prior_errors[key][0] == error and previous.formulas.get(key) == book.formulas.get(key):
            existing.append(item)
        else:
            findings.append(item)
    for group in loops:
        item = {"code": "CIRCULAR_REFERENCE", "cells": [_coordinate(key) for key in group]}
        (existing if group in prior_cycles else findings).append(item)
    checks = {}
    if previous:
        for key, value in previous.values.items():
            if isinstance(value, str) and PADDED_ID.fullmatch(value):
                got = book.values.get(key)
                if isinstance(got, (str, float, int)) and not isinstance(got, bool):
                    try:
                        if got != value and Decimal(str(got)) == Decimal(value):
                            checks[key] = value
                    except InvalidOperation:
                        pass
    for sheet, cells in (expected_ids or {}).items():
        if sheet not in book.sheet_names.values():
            raise ValueError(f"Unknown worksheet in expected IDs: {sheet}")
        for coord, expected in cells.items():
            checks[(sheet, *address(coord))] = expected
    for key, value in sorted(checks.items()):
        got = book.values.get(key)
        if got != value:
            findings.append({"code": "LEADING_ZERO_LOST" if PADDED_ID.fullmatch(value) else "TEXT_ID_CHANGED",
                             **_coordinate(key), "expected": value,
                             "observed": got.value if isinstance(got, Error) else None if got is UNKNOWN else got})
    return {"ok": not findings, "issues": findings, "existing": existing, "warnings": warnings,
            "formula_count": len(book.formulas), "needs_native_recalculation": len(pending),
            "recalculation_samples": [_coordinate(key) for key in pending[:20]]}
