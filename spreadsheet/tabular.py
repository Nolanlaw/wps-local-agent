# SPDX-License-Identifier: Apache-2.0
"""Extract saved values into new workbooks without round-tripping source packages."""

from contextlib import ExitStack
from datetime import date, datetime
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Literal

from pydantic import Field, FiniteFloat, model_validator

from .extended import Model
from .oxml_et import DateValue, ErrorValue, SheetSpec, _ROW, _create, _sheet_values


Scalar = str | int | FiniteFloat | bool | None


class WorkbookSheet(Model):
    path: Path
    sheet: str = Field(min_length=1, max_length=31)


class Condition(Model):
    column: str = Field(min_length=1)
    operator: Literal["eq", "ne", "lt", "le", "gt", "ge", "contains", "starts_with"] = "eq"
    value: Scalar

    @model_validator(mode="after")
    def check_operand(self):
        if self.operator in {"lt", "le", "gt", "ge"} and type(self.value) not in {int, float}:
            raise ValueError("Ordered filters require a numeric value")
        if self.operator in {"contains", "starts_with"} and not isinstance(self.value, str):
            raise ValueError("Text filters require a text value")
        return self


def _header(rows, label):
    raw = next(rows, None)
    if raw is None:
        raise ValueError(f"There is no header in {label}")
    while raw and raw[-1] is None:
        raw.pop()
    if not raw or any(not isinstance(name, str) or not name.strip() for name in raw) or len(set(raw)) != len(raw):
        raise ValueError(f"The header in {label} needs distinct non-empty text labels")
    return raw


def _matches(cell, condition):
    value = condition.value
    op = condition.operator
    numeric = type(cell) in {int, float} and type(value) in {int, float}
    if op in {"eq", "ne"}:
        same = (numeric or type(cell) is type(value)) and cell == value
        return same if op == "eq" else not same
    if op in {"contains", "starts_with"}:
        return isinstance(cell, str) and (value in cell if op == "contains" else cell.startswith(value))
    return numeric and {"lt": lambda: cell < value, "le": lambda: cell <= value,
                        "gt": lambda: cell > value, "ge": lambda: cell >= value}[op]()


def _width(row, width):
    if any(value is not None for value in row[width:]):
        raise ValueError("A data row has values outside its header")
    return row[:width] + [None] * max(0, width - len(row))


def merge_workbooks_by_condition(sources, output, *, conditions, output_sheet="Consolidated", match="all",
                                 check_cancel=lambda: None):
    if not sources:
        raise ValueError("Supply at least one worksheet")
    row_count = 0

    def records():
        nonlocal row_count
        header = None
        for source in sources:
            with ExitStack() as stack:
                rows = iter(_sheet_values(source.path, source.sheet, stack))
                labels = _header(rows, source.sheet)
                if header is None:
                    header = labels
                    yield header
                if set(labels) != set(header):
                    raise ValueError(f"Source {source.sheet!r} has different column labels")
                if unknown := {item.column for item in conditions} - set(labels):
                    raise ValueError(f"Unknown filter columns: {sorted(unknown)}")
                indexes = {name: labels.index(name) for name in labels}
                order = [indexes[key] for key in header]
                for index, raw in enumerate(rows):
                    if index % 1024 == 0:
                        check_cancel()
                    row = _width(raw, len(header))
                    if not conditions or (all if match == "all" else any)(
                            _matches(row[indexes[item.column]], item) for item in conditions):
                        row_count += 1
                        yield [row[position] for position in order]

    report = _create(output, [(SheetSpec(name=output_sheet), records())])
    return {**report, "matching_rows": row_count, "inputs": len(sources), "formulas": "saved_values"}


def _key(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, (date, datetime)):
        return value.isoformat()
    if isinstance(value, ErrorValue):
        raise ValueError("The split column contains a saved error")
    return str(value)


def _json_cell(value):
    if isinstance(value, (date, datetime)):
        return DateValue(kind="date", value=value).model_dump(mode="json")
    if isinstance(value, ErrorValue):
        return value.model_dump(mode="json")
    return value


def split_workbook_by_column(source, outputs, *, sheet, column, require_all=True, check_cancel=lambda: None):
    if not outputs:
        raise ValueError("Supply output paths keyed by group value")
    destinations = [Path(path).resolve() for path in outputs.values()]
    if len(set(destinations)) != len(destinations) or any(path.exists() for path in destinations):
        raise FileExistsError("Use distinct, new workbook paths")
    counts, ignored = dict.fromkeys(outputs, 0), 0
    with TemporaryDirectory(prefix=".et-split-", dir=destinations[0].parent) as temp:
        spool = {key: Path(temp) / f"{i}.jsonl" for i, key in enumerate(outputs)}
        with ExitStack() as stack:
            streams = {key: stack.enter_context(path.open("w", encoding="utf-8")) for key, path in spool.items()}
            rows = iter(_sheet_values(source, sheet, stack))
            header = _header(rows, sheet)
            if column not in header:
                raise ValueError(f"Unknown split column {column!r}")
            key_index = header.index(column)
            for index, raw in enumerate(rows):
                if index % 1024 == 0:
                    check_cancel()
                row = _width(raw, len(header))
                key = _key(row[key_index])
                if key not in streams:
                    if require_all:
                        raise ValueError(f"Group {key[:100]!r} has no output destination")
                    ignored += 1
                    continue
                print(json.dumps(row, default=_json_cell, ensure_ascii=False, allow_nan=False), file=streams[key])
                counts[key] += 1

        def records(path):
            yield header
            with path.open(encoding="utf-8") as stream:
                for line in stream:
                    yield _ROW.validate_json(line)

        for key, output in outputs.items():
            check_cancel()
            _create(output, [(SheetSpec(name=sheet), records(spool[key]))])
    return {"groups": [{"value": key, "rows": count} for key, count in counts.items()],
            "ignored_rows": ignored, "formulas": "saved_values"}
