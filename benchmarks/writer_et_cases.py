# SPDX-License-Identifier: Apache-2.0
"""Writer and ET scenarios graded against reopened document properties."""

from collections import Counter
from datetime import datetime
from itertools import zip_longest
from zipfile import ZipFile

from docx import Document
from docx.oxml.ns import qn
from openpyxl import load_workbook

from core._package import read_xml
from verify.office_drc import verify_office
from writer.collaboration import list_comments
from writer.oxml_writer import inspect_writer
from writer.review import list_revisions

from .checks import require
from .fixtures import apply, csv_seed, official_spec, operation as op, sheet_values, writer_seed


def official(root, _audit):
    path = root / "notice.docx"
    apply(root, "writer-official", op("writer.create_official", output=path.name, spec=official_spec()))
    verified = verify_office(path, options={"profile": "official", "required_table_headers": True})
    require(verified["ok"] and verified["opc"]["valid"], verified["issues"])
    expected = {"w": 210, "h": 297, "top": 37, "bottom": 35, "left": 28, "right": 26}
    require(all(abs(verified["sections_mm"][0][key] - value) < .03 for key, value in expected.items()),
            "Saved section geometry differs from the requested GB/T 9704 template")
    reopened = Document(path)
    letterhead = reopened.paragraphs[0]
    require(letterhead.text == "青岚档案研究中心文件" and str(letterhead.style.font.color.rgb) == "C00000",
            "Editable red letterhead style or organization name differs")
    require(reopened.settings.odd_and_even_pages_header_footer, "Alternating footers are absent")
    report = inspect_writer(path)
    require(report["tables"][0]["header_rows"] == [1]
            and any(field["instruction"] == "REF TransferScope \\h" for field in report["fields"]),
            "Repeat header or bookmark reference is absent")
    return {"page_margins_mm": verified["sections_mm"][0], "table_rows": len(reopened.tables[0].rows)}


def thesis(root, _audit):
    spec = {
        "title": "水位涨落与边坡位移 / Water level and slope displacement",
        "author": "Field Methods Group",
        "institution": "青岚学院",
        "sections": [
            {"title": "方法", "odd_header": "第一章 方法", "even_header": "学位论文", "body": [
                {"kind": "math", "bookmark": "NormalizedRate",
                 "expression": {"kind": "fraction", "args": [
                     {"kind": "superscript", "args": ["x", "2"]}, {"kind": "sqrt", "args": ["t"]},
                 ]}},
                {"kind": "caption", "label": "Figure", "text": "监测断面", "bookmark": "CrossSection"},
                {"kind": "reference", "target": "NormalizedRate", "prefix": "按公式"},
                {"kind": "reference", "target": "CrossSection", "field": "PAGEREF"},
            ]},
            {"title": "结果", "body": [{"kind": "paragraph", "text": "Recorded displacement by station."}]},
        ],
    }
    path = root / "thesis.docx"
    apply(root, "writer-thesis", op("writer.create_thesis", output=path.name, spec=spec))
    report = verify_office(path, options={"profile": "thesis"})
    require(report["ok"] and report["opc"]["valid"], report["issues"])
    with ZipFile(path) as saved:
        body = read_xml(saved, "word/document.xml")
    for name in ("oMath", "f", "sSup", "rad"):
        require(next(body.iter(qn(f"m:{name}")), None) is not None, f"Missing editable OMML element: {name}")
    fields = {field["instruction"].split()[0] for field in inspect_writer(path)["fields"]}
    require({"TOC", "REF", "PAGEREF", "SEQ", "PAGE"} <= fields, f"Incomplete editable fields: {sorted(fields)}")
    reopened = Document(path)
    require(reopened.sections[1].header.paragraphs[0].text == "第一章 方法", "Section header differs")
    return {"omath": 1, "field_kinds": sorted(fields)}


def _review(root, *follow_up):
    writer_seed(root / "old.docx", "交付期限为 10 天。")
    writer_seed(root / "new.docx", "交付期限为 15 天。")
    return apply(root, "writer-review",
                 op("writer.compare_documents", original="old.docx", revised="new.docx",
                    output="review.docx", author="Contracts Team"), *follow_up)


def comparison(root, _audit):
    _review(root)
    path = root / "review.docx"
    with ZipFile(path) as saved:
        body = read_xml(saved, "word/document.xml")
    for wrapper, leaf, term in (("ins", "t", "15"), ("del", "delText", "10")):
        items = list(body.iter(qn(f"w:{wrapper}")))
        require(items and all(node.get(qn("w:author")) == "Contracts Team" for node in items),
                f"Missing attributed native {wrapper} revision")
        require(term in "".join(node.text or "" for item in items for node in item.iter(qn(f"w:{leaf}"))),
                f"Missing native revision text {term}")
    require(verify_office(path)["ok"], "Comparison damaged the saved document")
    return {"native_revisions": list_revisions(path)["total"]}


def review_disposition(root, _audit):
    _review(root, *[op("writer.accept_or_reject_revisions", source="review.docx",
                       output=f"{action}.docx", action=action) for action in ("accept", "reject")])
    for action, days in (("accept", 15), ("reject", 10)):
        path = root / f"{action}.docx"
        require([item.text for item in Document(path).paragraphs] == [f"交付期限为 {days} 天。"],
                f"Unexpected clause after {action}")
        require(list_revisions(path)["total"] == 0 and verify_office(path)["ok"],
                f"Tracked changes remained after {action}")
    return {"accepted_days": 15, "rejected_days": 10}


def comments(root, _audit):
    path = writer_seed(root / "clause.docx", "检查原始测点坐标。")
    receipt = apply(root, "writer-comment", op("writer.add_comment", source=path.name, output="anchor.docx",
                                              text="请补充坐标系", author="质量组", paragraph=1))
    identifier = receipt["operations"][0]["result"]["id"]
    apply(root, "writer-thread",
          op("writer.add_comment", source="anchor.docx", output="thread.docx", text="已核对 EPSG 编号",
             author="测绘组", reply_to=identifier),
          op("writer.resolve_comment", source="thread.docx", output="resolved.docx", comment_id=identifier))
    final = root / "resolved.docx"
    data = list_comments(final)["comments"]
    require([(item["paragraph"], item["reply_to"], item["resolved"], item["text"]) for item in data] == [
        (1, None, True, "请补充坐标系"), (None, identifier, False, "已核对 EPSG 编号"),
    ], f"Unexpected saved comment thread: {data}")
    require(Document(final).paragraphs[0].text == Document(path).paragraphs[0].text, "The anchor text changed")
    return {"comments": len(data), "resolved": 1}


def mail_merge(root, _audit):
    document = Document()
    paragraph = document.add_paragraph(style="Title")
    paragraph.add_run("移交通知 {{sta").bold = True
    paragraph.add_run("tion}}").italic = True
    document.add_paragraph("档案编号 {{record_id}}")
    document.save(root / "template.docx")
    rows = [(f"巡检组 {i}", f"{i:04d}") for i in range(1, 13)]
    data = csv_seed(root / "records.csv", [("station", "record_id"), *rows])
    receipt = apply(root, "writer-mail-merge", op("writer.mail_merge_batch", source="template.docx",
                                                  data=data.name, output_dir=".", prefix="notice"), checkpoints=True)
    outputs = sorted(root.glob("notice_*.docx"))
    require(len(outputs) == len(receipt["artifacts"]) == len(rows), "Incorrect output count")
    for output, (station, identifier) in zip(outputs, rows, strict=True):
        actual = Document(output)
        title, body = actual.paragraphs
        require((title.text, title.style.name, body.text) == (f"移交通知 {station}", "Title", f"档案编号 {identifier}")
                and title.runs[0].bold, f"Data or title style lost in {output.name}")
    return {"merged_files": len(outputs)}


def formula(text, cached=None):
    return {"kind": "formula", "expression": text, "cached": cached}


def sheet(name, rows):
    return {"name": name, "rows": rows}


def bulk_write(root, _audit):
    rows = [[f"R{i:05d}", i, 2 * i, -i, "复核", i % 7] for i in range(21_000)]
    header = ("Record", "Depth", "Elevation", "Offset", "Status", "Batch")
    receipt = apply(root, "et-large-patch",
                    op("et.create", output="before.xlsx", sheets=[sheet("Records", [list(header)]),
                                                                 sheet("Legend", [["Keep"], ["原始记录"]])]),
                    op("et.edit", source="before.xlsx", output="updated.xlsx",
                       writes=[{"sheet": "Records", "start_cell": "A2", "rows": rows}]))
    path = root / "updated.xlsx"
    actual = sheet_values(path, "Records")
    try:
        require(next(actual) == header, "Header changed")
        for index, (written, expected) in enumerate(zip_longest(actual, rows), 2):
            require(expected is not None and written == tuple(expected), f"Row {index} differs")
    finally:
        actual.close()
    require(list(sheet_values(path, "Legend")) == [("Keep",), ("原始记录",)], "An untouched sheet changed")
    require(receipt["operations"][1]["result"]["cells_written"] == 126_000, "Wrong written cell count")
    return {"rows": len(rows), "cells_written": 126_000}


def types_and_dates(root, _audit):
    apply(root, "et-preserve-types", op("et.create", output="dates.xlsx", sheets=[{
        "name": "Intake", "date_format": "yyyy-mm-dd hh:mm:ss", "rows": [
            ["档案号", "Sampled at", "Comment"],
            ["000071", {"kind": "date", "value": "2026-10-28T14:23:08"}, "=keep as text"],
        ],
    }]))
    path = root / "dates.xlsx"
    book = load_workbook(path, read_only=True)
    try:
        row = next(book["Intake"].iter_rows(min_row=2, max_row=2))
        require([cell.value for cell in row] == ["000071", datetime(2026, 10, 28, 14, 23, 8), "=keep as text"]
                and row[0].data_type == row[2].data_type == "s" and row[1].is_date,
                "A text ID, date serial, or literal formula-like string lost its type")
    finally:
        book.close()
    return {"text_id": "000071", "local_datetime": "2026-10-28T14:23:08"}


def baseline_sheet():
    return sheet("Ledger", [["ID", "Legacy", "Value", "Review"],
                            ["0007", formula("=NA()", "#N/A"), 12, formula("=C2*2", 24)],
                            ["0102", 0, 7, formula("=C3*2", 14)]])


def formula_diff(root, _audit):
    apply(root, "et-formula-diff",
          op("et.create", output="before.xlsx", sheets=[baseline_sheet()]),
          op("et.edit", source="before.xlsx", output="after.xlsx",
             writes=[{"sheet": "Ledger", "start_cell": "D3", "rows": [[formula("=C3*3", 21)]]}]),
          op("et.edit", source="after.xlsx", output="defect.xlsx",
             writes=[{"sheet": "Ledger", "start_cell": "D3", "rows": [[formula("=#REF!")]]}]))
    baseline = root / "before.xlsx"
    good = verify_office(root / "after.xlsx", baseline=baseline)
    bad = verify_office(root / "defect.xlsx", baseline=baseline)
    require(good["ok"] and [(item["cell"], item["error"]) for item in good["existing"]] == [("B2", "#N/A")],
            "The pre-existing #N/A must be reported without failing the clean edit")
    require(not bad["ok"] and [(item["cell"], item["error"]) for item in bad["issues"]] == [("D3", "#REF!")],
            "The newly introduced #REF! escaped differential checking")
    return {"existing_errors": 1, "new_errors_detected_in_control": 1}


def conditional_consolidation(root, _audit):
    apply(root, "et-consolidate-branches",
          op("et.create", output="north.xlsx", sheets=[sheet("Data", [
              ["Station", "Cost", "Record"], ["North", 27, "007"], ["North", 5, "004"],
          ])]),
          op("et.create", output="west.xlsx", sheets=[sheet("Data", [
              ["Record", "Station", "Cost"], ["014", "West", 19], ["009", "West", 8],
          ])]),
          op("et.merge_by_condition", output="review.xlsx", sources=[
              {"path": "north.xlsx", "sheet": "Data"}, {"path": "west.xlsx", "sheet": "Data"},
          ], conditions=[{"column": "Cost", "operator": "ge", "value": 10}]))
    values = list(sheet_values(root / "review.xlsx", data_only=True))
    require(values == [("Station", "Cost", "Record"), ("North", 27, "007"), ("West", 19, "014")],
            f"Filtered merge got the wrong records or column order: {values}")
    return {"matched_rows": len(values) - 1}


def split_and_merge(root):
    header = ["Station", "Record", "Cost"]
    rows = [header, ["东站", "0007", 12], ["西站", "0102", 8], ["东站", "0009", 19], ["东站", "0009", 19]]
    keys = {"东站": "east.xlsx", "西站": "west.xlsx"}
    apply(root, "et-split-merge",
          op("et.create", output="original.xlsx", sheets=[sheet("Data", rows)]),
          op("et.split_workbook_by_column", source="original.xlsx", sheet="Data", column="Station", outputs=keys),
          op("et.consolidate", output="merged.xlsx",
             sources=[{"source": path, "sheet": "Data"} for path in keys.values()]))
    for station, name in keys.items():
        require(list(sheet_values(root / name)) == [tuple(header), *[
            tuple(row) for row in rows[1:] if row[0] == station
        ]], f"Partition {station} lost or misrouted rows")
    return root / "original.xlsx", root / "merged.xlsx"


def split_by_station(root, _audit):
    before, after = split_and_merge(root)
    original, merged = list(sheet_values(before)), list(sheet_values(after))
    require(original[0] == merged[0] and Counter(original[1:]) == Counter(merged[1:]),
            "Split and merge changed the row multiset or header")
    return {"partitions": 2, "data_rows": len(merged) - 1, "duplicate_rows_retained": 1}


def controls(root, _audit):
    options = {
        "validations": [{"kind": "list", "area": "A2:A3", "choices": ["North", "South"]}],
        "conditional_formats": [{"kind": "data_bar", "area": "B2:B3"}],
        "outlines": [{"first_row": 2, "last_row": 3, "summary_row": 4, "collapsed": True,
                      "subtotals": [{"column": "B"}]}],
        "protection": {"locks": [{"area": "B2", "locked": False}]},
    }
    apply(root, "et-controls",
          op("et.create", output="base.xlsx", sheets=[sheet("Data", [
              ["Region", "Amount"], ["North", 8], ["South", 20],
          ])]),
          op("et.configure", source="base.xlsx", output="controlled.xlsx", sheet="Data", options=options))
    book = load_workbook(root / "controlled.xlsx")
    try:
        target = book.active
        require([(item.type, str(item.sqref), item.formula1) for item in target.data_validations.dataValidation]
                == [("list", "A2:A3", '"North,South"')], "List validation differs")
        require([(item.type, str(area.sqref)) for area in target.conditional_formatting for item in area.rules]
                == [("dataBar", "B2:B3")], "Conditional format differs")
        require(target["B4"].value == "=SUBTOTAL(9,B2:B3)" and target.row_dimensions[2].hidden
                and target.row_dimensions[3].outlineLevel == 1 and target.row_dimensions[4].collapsed,
                "The collapsed subtotal outline differs")
        require(target.protection.sheet and not target["B2"].protection.locked and target["B3"].protection.locked,
                "The sheet or individual cell locks differ")
    finally:
        book.close()
    return {"validation_rules": 1, "conditional_formats": 1, "outline_groups": 1, "unlocked_cells": 1}
