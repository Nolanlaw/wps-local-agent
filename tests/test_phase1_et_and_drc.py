# SPDX-License-Identifier: Apache-2.0

from importlib.util import find_spec
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from lxml import etree

if find_spec("openpyxl") is None or find_spec("xlsxwriter") is None:
    raise unittest.SkipTest("Phase 1 ET tests require requirements-core.txt")

from openpyxl import load_workbook

from core._package import read_xml
from core.package_edit import rewrite_opc, xml_bytes
from spreadsheet.com_et import BlockFailure, read_blocks, write_blocks
from spreadsheet.formula_drc import formula_drc
from spreadsheet.oxml_et import (
    Formula, RangeWrite, SheetSpec, consolidate_workbooks, create_workbook, edit_workbook,
    inspect_workbook, q, split_workbook, workbook_parts,
)


class EtTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)

    def test_stream_50000_cells_csv_and_native_workbook_features(self):
        csv = self.root / "rows.csv"
        with csv.open("w", encoding="utf-8", newline="") as handle:
            for row in range(5000):
                handle.write(",".join([f"{912 + row:06}", *(str(row + index) for index in range(9))]) + "\n")
        output = self.root / "large.xlsx"
        report = create_workbook(output, [
            SheetSpec(name="Large", data={"path": csv}, print_area="A1:J5000", freeze_panes="B2", fit_to_page=True),
            SheetSpec(name="Dates", rows=[
                ["Month", "Amount", "Grade"], ["Q1", 2, .2], ["Q2", 3, .4],
                [{"kind": "date", "value": "2026-11-26"}, "00123", "=2+3"],
            ], date_format="yyyy-mm-dd", conditional_formats=[{"area": "B2:B3", "value": 2}],
                charts=[{"kind": "combo", "anchor": "E2", "series": [
                    {"name": "Amount", "categories": "A2:A3", "values": "B2:B3"},
                    {"name": "Grade", "categories": "A2:A3", "values": "C2:C3", "secondary": True},
                ]}]),
        ])
        self.assertEqual(report["sheets"][0], {"sheet": "Large", "rows": 5000, "cells": 50000})
        book = load_workbook(output)
        self.addCleanup(book.close)
        large, dates = book["Large"], book["Dates"]
        self.assertEqual((large.max_row, large.max_column), (5000, 10))
        self.assertEqual((large["A1"].value, large["A1"].data_type), ("000912", "s"))
        self.assertEqual(large.freeze_panes, "B2")
        self.assertIn("$A$1:$J$5000", large.print_area)
        self.assertTrue(large.sheet_properties.pageSetUpPr.fitToPage)
        # Missing fitToWidth/fitToHeight denote the SpreadsheetML default of one.
        self.assertEqual(tuple(1 if item is None else item for item in
                               (large.page_setup.fitToWidth, large.page_setup.fitToHeight)), (1, 1))
        self.assertEqual(dates["A4"].value.date().isoformat(), "2026-11-26")
        self.assertEqual(dates["C4"].data_type, "s")
        self.assertEqual(len(dates.conditional_formatting), 1)
        self.assertEqual(len(dates._charts[0]._charts), 2)
        plots = dates._charts[0]._charts
        self.assertEqual([[point.v for point in plot.series[0].val.numRef.numCache.pt] for plot in plots],
                         [[2.0, 3.0], [.2, .4]])
        self.assertEqual(inspect_workbook(output, sheet="Large", offset=4999)["selected"]["rows"][0][0], "005911")
        self.assertEqual(formula_drc(output)["issues"], [])

    def test_diff_fault_injection_and_part_preservation(self):
        source, tagged, output = [self.root / name for name in ("source.xlsx", "tagged.xlsx", "after.xlsx")]
        create_workbook(source, [
            SheetSpec(name="Data", rows=[["000912", {"kind": "formula", "expression": "=NA()", "cached": "#N/A"}],
                                         [1, 4]], print_area="A1:B2"),
            SheetSpec(name="More Data", rows=[[5]]),
        ])
        with ZipFile(source) as archive:
            _, _, sheets = workbook_parts(archive)
            sheet_part = sheets["Data"]
            root = read_xml(archive, sheet_part)
        extension = etree.SubElement(etree.SubElement(root, q("extLst")), q("ext"), uri="urn:tests:et")
        etree.SubElement(extension, "{urn:tests:et}payload").text = "retain"
        rewrite_opc(source, tagged, changed={sheet_part: xml_bytes(root)})
        data = self.root / "input.json"
        data.write_text('[[{"kind":"formula","expression":"=#REF!"},{"kind":"formula","expression":"=4/(A2-1)"},'
                        '{"kind":"formula","expression":"=SQRT(-1)"},{"kind":"formula","expression":"=BadFunction(1)"}],'
                        '[{"kind":"formula","expression":"=NA()"},{"kind":"formula","expression":"=IFERROR(1/0,5)"},'
                        '{"kind":"formula","expression":"=\\"text\\"+1"}]]', encoding="utf-8")
        result = edit_workbook(tagged, output, [
            RangeWrite(sheet="Data", start_cell="A1", rows=[[912]]),
            RangeWrite(sheet="Data", start_cell="A3", data={"path": data}),
            RangeWrite(sheet="Data", start_cell="A5", rows=[[Formula(kind="formula", expression="='More Data'!A1")]]),
            RangeWrite(sheet="More Data", start_cell="A1", rows=[[Formula(kind="formula", expression="=Data!A5")]]),
        ])
        self.assertEqual(result["cells_written"], 10)
        report = formula_drc(output, baseline=tagged)
        self.assertEqual([(item["cell"], item["error"]) for item in report["existing"]], [("B1", "#N/A")])
        errors = {item["cell"]: item["error"] for item in report["issues"] if item["code"] == "FORMULA_ERROR"}
        self.assertEqual(errors, {"A3": "#REF!", "B3": "#DIV/0!", "C3": "#NUM!", "D3": "#NAME?",
                                  "A4": "#N/A", "C4": "#VALUE!"})
        self.assertEqual(next(item["cells"] for item in report["issues"] if item["code"] == "CIRCULAR_REFERENCE"),
                         [{"sheet": "Data", "cell": "A5"}, {"sheet": "More Data", "cell": "A1"}])
        self.assertTrue(any(item["code"] == "LEADING_ZERO_LOST" and item["cell"] == "A1" for item in report["issues"]))
        with ZipFile(tagged) as before, ZipFile(output) as after:
            self.assertEqual(set(before.namelist()), set(after.namelist()))
            for part in set(before.namelist()) - set(result["changed_parts"]):
                self.assertEqual(before.read(part), after.read(part), part)
            self.assertEqual(next(read_xml(after, sheet_part).iter("{urn:tests:et}payload")).text, "retain")
        bad_print = self.root / "bad_print.xlsx"
        with ZipFile(output) as archive:
            part, book, _ = workbook_parts(archive)
        next(book.iter(q("definedName"))).text = "Data!$A$1:$XFE$1048577"
        rewrite_opc(output, bad_print, changed={part: xml_bytes(book)})
        self.assertIn("INVALID_PRINT_AREA", {item["code"] for item in formula_drc(bad_print)["issues"]})

    def test_consolidate_and_split_cached_data(self):
        one, two, output = (self.root / name for name in ("one.xlsx", "two.xlsx", "combined.xlsx"))
        create_workbook(one, [SheetSpec(name="Source", rows=[["ID", "Amount"], ["000912", 2]])])
        create_workbook(two, [SheetSpec(name="Other", rows=[["ID", "Amount"], ["000913", 3]]),
                              SheetSpec(name="Q4", rows=[["004212"]])])
        consolidate_workbooks([(one, "Source"), (two, "Other")], output)
        with output.open("rb") as handle:
            book = load_workbook(handle, read_only=True)
            try:
                self.assertEqual(list(book.active.values), [("ID", "Amount"), ("000912", 2), ("000913", 3)])
            finally:
                book.close()
        paths = {name: self.root / f"{name}.xlsx" for name in ("Other", "Q4")}
        split_workbook(two, paths)
        for name, path in paths.items():
            self.assertEqual([item["name"] for item in inspect_workbook(path)["sheets"]], [name])
        self.assertEqual(inspect_workbook(paths["Q4"])["selected"]["rows"], [["004212"]])

    def test_native_safe_array_block_counts_and_mid_write_fault(self):
        class Range:
            def __init__(self):
                self.value = None

            @property
            def Value2(self):
                return tuple(tuple(cell[1:] if isinstance(cell, str) and cell.startswith("'") else cell for cell in row)
                             for row in self.value)

            @Value2.setter
            def Value2(self, value):
                self.value = value

        class Sheet:
            Name = "Data"

            def __init__(self):
                self.ranges = {}
                self.broken = False

            def Range(self, ref):
                if ref == "A3:B4" and self.broken:
                    raise ValueError("fault between SAFEARRAY blocks")
                return self.ranges.setdefault(ref, Range())

        fake = Sheet()
        values = [["000912", 3], ["000913", 8], ["000914", 9], ["000915", 10], ["000916", 11]]
        result = write_blocks(fake, "A1", iter(values), block_rows=2, variant=lambda rows: rows)
        self.assertEqual(result, {"rows": 5, "columns": 2, "blocks": 3, "cells": 10})
        self.assertEqual(list(fake.ranges), ["A1:B2", "A3:B4", "A5:B5"])
        self.assertEqual(list(read_blocks(fake, "A1:B5", block_rows=2))[0][1][0], ("000912", 3))
        fake.broken = True
        with self.assertRaises(BlockFailure) as capture:
            write_blocks(fake, "A1", values, block_rows=2, variant=lambda rows: rows)
        self.assertEqual(capture.exception.report()["rows_completed"], 2)
        self.assertEqual(capture.exception.report()["area"], "A3:B4")
