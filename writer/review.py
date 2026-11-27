# SPDX-License-Identifier: Apache-2.0
"""Saved WordprocessingML revision review and comparison."""

from copy import deepcopy
from datetime import datetime, timezone
from difflib import SequenceMatcher
from hashlib import sha256
from itertools import count
from pathlib import Path
from zipfile import ZipFile

from lxml import etree

from core.opc_parts import OFFICE, Parts, part_report
from core.package_edit import internal_target, main_part, relationships


W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W14 = "http://schemas.microsoft.com/office/word/2010/wordml"
W15 = "http://schemas.microsoft.com/office/word/2012/wordml"
SPACE = "{http://www.w3.org/XML/1998/namespace}space"
NS = {"w": W, "m": M}
REVISION_TYPES = {
    "ins", "del", "moveFrom", "moveTo", "pPrChange", "rPrChange", "sectPrChange",
    "tblPrChange", "tblGridChange", "tblPrExChange", "trPrChange", "tcPrChange",
    "cellIns", "cellDel", "cellMerge",
}
MOVE_RANGES = {"moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd"}


def q(name):
    return f"{{{W}}}{name}"


def node(name, **attributes):
    return etree.Element(q(name), {q(key): str(value) for key, value in attributes.items()})


def child(parent, name, **attributes):
    element = node(name, **attributes)
    parent.append(element)
    return element


def word_suffix(source, output):
    if Path(source).suffix.lower() not in {".docx", ".docm"}:
        raise ValueError("The source must be DOCX or DOCM")
    if Path(source).suffix.lower() != Path(output).suffix.lower():
        raise ValueError("The edited Word file must keep its extension")


def utc_date():
    return datetime.now(timezone.utc).isoformat(timespec="seconds").replace("+00:00", "Z")


def stories(archive):
    main = main_part(archive)
    yield main
    for rel in relationships(archive, main):
        if rel.get("Type") in {OFFICE + kind for kind in ("header", "footer", "footnotes", "endnotes")}:
            yield internal_target(main, rel)


def _label(element):
    return etree.QName(element).localname


def _text(element):
    return "".join(item.text or "" for item in element.iter(q("t"), q("delText"), f"{{{M}}}t"))


def _revisions(root):
    for element in root.iter():
        if isinstance(element.tag, str) and element.tag.startswith("{" + W + "}") and _label(element) in REVISION_TYPES:
            yield element


def list_revisions(path, *, offset=0, limit=50):
    if offset < 0 or not 1 <= limit <= 200:
        raise ValueError("Use offset >= 0 and a limit of 1–200")
    result, total = [], 0
    with ZipFile(path) as archive:
        package = Parts(archive)
        for part in stories(archive):
            for element in _revisions(package.xml(part)):
                if offset <= total < offset + limit:
                    result.append({"part": part, "id": element.get(q("id")), "kind": _label(element),
                                   "author": element.get(q("author")), "date": element.get(q("date")),
                                   "text": _text(element)[:500]})
                total += 1
    return {"total": total, "revisions": result, "next_offset": offset + limit if total > offset + limit else None}


def _replace_children(element, parent):
    index = parent.index(element)
    parent.remove(element)
    for item in element:
        parent.insert(index, item)
        index += 1


def _restore_deleted_text(element):
    for item in element.iter(q("delText"), q("delInstrText")):
        item.tag = q("t" if item.tag == q("delText") else "instrText")


def _decide(element, accept):
    parent = element.getparent()
    kind = _label(element)
    if kind.endswith("Change"):
        previous = next((item for item in element if item.tag == parent.tag), None)
        parent.remove(element)
        if not accept and previous is not None:
            parent.attrib.clear()
            parent.attrib.update(previous.attrib)
            parent[:] = list(previous)
    elif kind == "cellMerge":
        value = element.get(q("vMerge") if accept else q("vMergeOrig"))
        merge = parent.find(q("vMerge"))
        if merge is not None:
            parent.remove(merge)
        if value:
            element.addprevious(node("vMerge", val={"cont": "continue", "rest": "restart"}.get(value, value)))
        parent.remove(element)
    elif parent.tag in {q("trPr"), q("tcPr")}:
        discard = accept == (kind in {"del", "cellDel"})
        if discard:
            row_or_cell = parent.getparent()
            row_or_cell.getparent().remove(row_or_cell)
        else:
            parent.remove(element)
    elif parent.tag == q("rPr") and parent.getparent().tag == q("pPr"):
        paragraph = parent.getparent().getparent()
        parent.remove(element)
        if accept == (kind == "del"):
            following = paragraph.getnext()
            remaining = [item for item in paragraph if item.tag != q("pPr")]
            if not remaining:
                paragraph.getparent().remove(paragraph)
            elif following is not None and following.tag == q("p"):
                start = int(following.find(q("pPr")) is not None)
                for item in reversed(remaining):
                    following.insert(start, item)
                paragraph.getparent().remove(paragraph)
    elif not accept and kind in {"del", "moveFrom"}:
        _restore_deleted_text(element)
        _replace_children(element, parent)
    elif accept and kind in {"ins", "moveTo"}:
        _replace_children(element, parent)
    else:
        parent.remove(element)


def accept_or_reject_revisions(source, output, *, action, ids=None):
    word_suffix(source, output)
    if action not in {"accept", "reject"}:
        raise ValueError("Use accept or reject")
    chosen = None if ids is None else set(ids)
    count_applied = 0
    with ZipFile(source) as archive:
        package = Parts(archive)
        for part in stories(archive):
            root = package.xml(part)
            matched = [element for element in _revisions(root) if chosen is None or element.get(q("id")) in chosen]
            if not matched:
                continue
            if chosen is not None and any(_label(item) in {"moveFrom", "moveTo"} for item in matched):
                raise ValueError("Resolve all revisions together when they include native moves")
            for element in reversed(matched):
                if element.getparent() is not None and element.getroottree().getroot() is root:
                    _decide(element, action == "accept")
            for table in list(root.iter(q("tbl"))):
                if not len(table.findall(q("tr"))) and table.getparent() is not None:
                    table.getparent().remove(table)
            if chosen is None:
                for element in tuple(root.iter(*(q(name) for name in MOVE_RANGES))):
                    element.getparent().remove(element)
            count_applied += len(matched)
            package.set(part, root)
        if not count_applied:
            raise ValueError("No matching revisions")
        changes = package.commit(source, output)
    return {"action": action, "applied": count_applied, **part_report(changes)}


def _canonical(element):
    return etree.tostring(element, method="c14n", exclusive=True, with_comments=False)


def _fingerprint(element):
    return sha256(_canonical(element)).hexdigest()


def _describe(block):
    if block is None:
        return None
    data = {"kind": _label(block), "text": _text(block)[:500],
            "styles": [item.get(q("val")) for item in block.iter(q("pStyle"), q("rStyle"), q("tblStyle"))],
            "formulas": [_fingerprint(item) for item in block.iter(f"{{{M}}}oMath")]}
    if block.tag == q("tbl"):
        data["rows"] = len(block.findall(q("tr")))
    return data


class _Compare:
    def __init__(self, roots, author):
        self.author, self.now = author, utc_date()
        ids = (int(item.get(q("id"))) for root in roots for item in _revisions(root)
               if (item.get(q("id")) or "").isdecimal())
        self.ids = count(max(ids, default=0) + 1)

    def marker(self, name):
        return node(name, id=next(self.ids), author=self.author, date=self.now)

    def wrap(self, parent, values, accepted):
        if not values:
            return
        mark = self.marker("ins" if accepted else "del")
        for value in values:
            element = deepcopy(value)
            if not accepted:
                for item in element.iter(q("t"), q("instrText")):
                    item.tag = q("delText" if item.tag == q("t") else "delInstrText")
            mark.append(element)
        parent.append(mark)

    def block(self, block, accepted):
        block = deepcopy(block)
        kind = "ins" if accepted else "del"
        if block.tag == q("tbl"):
            for row in block.findall(q("tr")):
                props = row.find(q("trPr"))
                if props is None:
                    props = node("trPr")
                    row.insert(int(row.find(q("tblPrEx")) is not None), props)
                props.append(self.marker(kind))
        elif block.tag == q("p"):
            props = block.find(q("pPr"))
            if props is None:
                props = node("pPr")
                block.insert(0, props)
            format_props = props.find(q("rPr"))
            if format_props is None:
                format_props = node("rPr")
                following = next((item for item in props if item.tag in {q("sectPr"), q("pPrChange")}), None)
                if following is None:
                    props.append(format_props)
                else:
                    following.addprevious(format_props)
            format_props.append(self.marker(kind))
            content = list(block)[1:]
            for item in content:
                block.remove(item)
            self.wrap(block, content, accepted)
        else:
            raise ValueError(f"Tracked compare cannot add or remove a {_label(block)} block")
        return block

    def paragraph(self, before, after):
        result = deepcopy(before)
        result[:] = []
        old_props, new_props = before.find(q("pPr")), after.find(q("pPr"))
        if (None if old_props is None else _canonical(old_props)) != (
                None if new_props is None else _canonical(new_props)):
            props = deepcopy(new_props) if new_props is not None else node("pPr")
            change = self.marker("pPrChange")
            change.append(deepcopy(old_props) if old_props is not None else node("pPr"))
            props.append(change)
            result.append(props)
        elif old_props is not None:
            result.append(deepcopy(old_props))
        old = [item for item in before if item.tag != q("pPr")]
        new = [item for item in after if item.tag != q("pPr")]
        for mode, left, right, start, end in _diff(old, new):
            if mode == "equal":
                result.extend(deepcopy(old[left:right]))
            else:
                self.wrap(result, old[left:right], False)
                self.wrap(result, new[start:end], True)
        return result


def _diff(before, after):
    return SequenceMatcher(None, list(map(_fingerprint, before)), list(map(_fingerprint, after)),
                           autojunk=False).get_opcodes()


def _review_styles(base, revised, left, right, document):
    first, second = base.related(left, OFFICE + "styles"), revised.related(right, OFFICE + "styles")
    if not first or not second:
        return []
    old_root, new_root = base.xml(first), revised.xml(second)
    old = {item.get(q("styleId")): item for item in old_root.findall(q("style"))}
    new = {item.get(q("styleId")): item for item in new_root.findall(q("style"))}
    report, remapped = [], {}
    for key in sorted(old.keys() | new.keys()):
        if key in old and key in new and _fingerprint(old[key]) == _fingerprint(new[key]):
            continue
        report.append({"style_id": key, "kind": "modified" if key in old and key in new else
                       "added" if key in new else "removed"})
        if key in new:
            tag = key if key not in old else f"Review{_fingerprint(new[key])[:18]}"
            while tag in old or tag in remapped.values():
                tag += "R"
            remapped[key] = tag
    for element in document.iter(q("pStyle"), q("rStyle"), q("tblStyle")):
        if element.get(q("val")) in remapped:
            element.set(q("val"), remapped[element.get(q("val"))])
    for key, tag in remapped.items():
        item = deepcopy(new[key])
        item.set(q("styleId"), tag)
        item.attrib.pop(q("default"), None)
        for link in item.iter(q("basedOn"), q("next"), q("link")):
            if link.get(q("val")) in remapped:
                link.set(q("val"), remapped[link.get(q("val"))])
        old_root.append(item)
    if remapped:
        base.set(first, old_root)
    return report


def _relationship_check(base, revised, left, right, body):
    old = {item.get("Id"): item for item in relationships(base, left)}
    new = {item.get("Id"): item for item in relationships(revised, right)}
    relationship_namespace = "{" + OFFICE.rstrip("/") + "}"
    for element in body.iter():
        for name, value in element.attrib.items():
            if not name.startswith(relationship_namespace) or not value:
                continue
            if value not in old or value not in new or dict(old[value].attrib) != dict(new[value].attrib):
                raise ValueError(f"The compared body has a new or changed link or embedded object: {value}")
            if new[value].get("TargetMode") != "External":
                old_part, new_part = internal_target(left, old[value]), internal_target(right, new[value])
                if base.read(old_part) != revised.read(new_part):
                    raise ValueError(f"The compared body has different embedded bytes: {value}")


def compare_documents(original, revised, output, *, author="WPS Core"):
    word_suffix(original, output)
    word_suffix(revised, output)
    with ZipFile(original) as base, ZipFile(revised) as comparison:
        package, donor = Parts(base), Parts(comparison)
        left, right = main_part(base), main_part(comparison)
        old, new = package.xml(left), donor.xml(right)
        old_body, new_body = old.find(q("body")), new.find(q("body"))
        if old_body is None or new_body is None:
            raise ValueError("Expected two Word document bodies")
        if any(_revisions(old)) or any(_revisions(new)):
            raise ValueError("Resolve existing revisions before comparing these copies")
        _relationship_check(base, comparison, left, right, new_body)
        styles = _review_styles(package, donor, left, right, new)
        before = [item for item in old_body if item.tag != q("sectPr")]
        after = [item for item in new_body if item.tag != q("sectPr")]
        compare = _Compare((old, new), author)
        body, report = [], []
        for kind, a, b, c, d in _diff(before, after):
            if kind == "equal":
                body.extend(before[a:b])
                continue
            for index in range(max(b - a, d - c)):
                first = before[a + index] if index < b - a else None
                second = after[c + index] if index < d - c else None
                report.append({"kind": "modified" if first is not None and second is not None else
                               "removed" if first is not None else "added",
                               "original_index": a + index + 1 if first is not None else None,
                               "revised_index": c + index + 1 if second is not None else None,
                               "original": _describe(first), "revised": _describe(second)})
                if first is not None and second is not None and first.tag == second.tag == q("p"):
                    body.append(compare.paragraph(first, second))
                else:
                    if first is not None:
                        body.append(compare.block(first, False))
                    if second is not None:
                        body.append(compare.block(second, True))
        old_body[:] = body + old_body.findall(q("sectPr"))
        package.set(left, old)
        changes = package.commit(original, output)
    return {"difference_count": len(report), "differences": report[:100], "style_differences": styles[:100],
            "style_difference_count": len(styles), **part_report(changes)}
