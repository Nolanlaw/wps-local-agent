# SPDX-License-Identifier: Apache-2.0
"""Read GB/T 33190 OFD package structure and declared signature coverage."""

from pathlib import Path, PurePosixPath
from zipfile import BadZipFile, ZipFile

from lxml import etree

from core._package import members, part_reference, read_xml


_NS = {"ofd": "http://www.ofdspec.org/2016"}
_FILE_RESOURCES = {"FontFile", "MediaFile", "Profile"}
_RESOURCE_ATTRIBUTES = {"Font", "DrawParam", "ResourceID", "ColorSpace"}


def _tag(local):
    return f"{{{_NS['ofd']}}}{local}"


def _elements(node, path):
    return node.findall(path, _NS)


def _text(node, path):
    return (node.findtext(path, default="", namespaces=_NS) or "").strip()


class _Inspector:
    def __init__(self, archive, report):
        self.archive = archive
        self.report = report
        self.parts = members(archive)
        self.roots = {}
        report["signatures"]["index_parts"] = [
            part for part in sorted(self.parts) if PurePosixPath(part).name == "Signatures.xml"
        ]

    def issue(self, owner, message):
        self.report["issues"].append({"part": owner, "message": message})

    def reference(self, owner, value, role):
        try:
            part = part_reference(owner, (value or "").strip())
        except ValueError as error:
            self.issue(owner, f"{role}: {error}")
            return None
        if part not in self.parts:
            self.issue(owner, f"{role} points to a missing package part: {part}")
            return None
        return part

    def parse(self, part, expected):
        if part is None:
            return None
        if part not in self.roots:
            try:
                self.roots[part] = read_xml(self.archive, part)
            except (BadZipFile, KeyError, OSError, RuntimeError, ValueError, etree.LxmlError) as error:
                self.issue(part, str(error))
                self.roots[part] = None
        root = self.roots[part]
        if root is not None and root.tag != _tag(expected):
            self.issue(part, f"Expected OFD {expected}, found {root.tag}")
            return None
        return root

    def resources(self, owner, locations):
        ids, parts = set(), []
        for location in dict.fromkeys(locations):
            part = self.reference(owner, location, "Resource XML")
            root = self.parse(part, "Res")
            if root is None:
                continue
            parts.append(part)
            base = root.get("BaseLoc", "")
            for element in root.iter():
                if not isinstance(element.tag, str) or not element.tag.startswith("{" + _NS["ofd"] + "}"):
                    continue
                if value := element.get("ID"):
                    if value in ids:
                        self.issue(part, f"Duplicate resource ID: {value}")
                    ids.add(value)
                if etree.QName(element).localname in _FILE_RESOURCES:
                    location = (element.text or "").strip()
                    if not location:
                        self.issue(part, f"Missing {etree.QName(element).localname} location")
                        continue
                    if base and not location.startswith("/"):
                        location = f"{base.rstrip('/')}/{location}"
                    self.reference(part, location, etree.QName(element).localname)
        return ids, parts

    def page(self, owner, entry, shared_ids, template_ids, role):
        part = self.reference(owner, entry.get("BaseLoc"), role)
        result = {"id": entry.get("ID"), "part": part, "resource_parts": [], "text": ""}
        root = self.parse(part, "Page")
        if root is None:
            return result
        locations = [item.text for item in _elements(root, "ofd:PageRes")]
        local_ids, result["resource_parts"] = self.resources(part, locations)
        for template in _elements(root, "ofd:Template"):
            if template.get("TemplateID") not in template_ids:
                self.issue(part, f"Page points to an unknown template: {template.get('TemplateID')!r}")
        resource_ids = shared_ids | local_ids
        for item in root.iter():
            if not isinstance(item.tag, str) or not item.tag.startswith("{" + _NS["ofd"] + "}"):
                continue
            for name, value in item.attrib.items():
                if name in _RESOURCE_ATTRIBUTES and value not in resource_ids:
                    self.issue(part, f"{name} points to an unknown resource ID: {value!r}")
        result["text"] = "\n".join(item.text or "" for item in _elements(root, ".//ofd:TextCode"))
        return result

    def document(self, body):
        part = self.reference("OFD.xml", _text(body, "ofd:DocRoot"), "DocRoot")
        root = self.parse(part, "Document")
        if root is None:
            return None
        shared, resource_parts = self.resources(part, [
            item.text for name in ("PublicRes", "DocumentRes")
            for item in _elements(root, f"ofd:CommonData/ofd:{name}")
        ])
        templates = _elements(root, "ofd:CommonData/ofd:TemplatePage")
        pages = _elements(root, "ofd:Pages/ofd:Page")
        ids = [entry.get("ID") for entry in (*templates, *pages)]
        if not pages:
            self.issue(part, "Document must declare at least one page")
        if None in ids or "" in ids or len(set(ids)) != len(ids):
            self.issue(part, "Page and template IDs must be present and distinct")
        template_ids = {entry.get("ID") for entry in templates}
        return {
            "part": part, "resource_parts": resource_parts,
            "templates": [self.page(part, item, shared, template_ids, "TemplatePage") for item in templates],
            "pages": [self.page(part, item, shared, template_ids, "Page") for item in pages],
        }

    def signatures(self, declaration, document):
        part = self.reference("OFD.xml", declaration, "Signatures")
        index = {"declaration": declaration, "part": part, "entries": []}
        self.report["signatures"]["declarations"].append(index)
        root = self.parse(part, "Signatures")
        if root is None:
            return

        expected = set()
        if document is not None:
            expected = {document["part"], *(page["part"] for page in document["pages"])}
            expected.discard(None)
        signatures = _elements(root, "ofd:Signature")
        signature_ids = set()
        for reference in signatures:
            signature_id = reference.get("ID")
            if not signature_id or signature_id in signature_ids:
                self.issue(part, f"Missing or duplicate signature ID: {signature_id!r}")
            signature_ids.add(signature_id)
            signature_part = self.reference(part, reference.get("BaseLoc"), "Signature BaseLoc")
            entry = {"id": signature_id, "type": reference.get("Type"), "part": signature_part}
            index["entries"].append(entry)
            signature = self.parse(signature_part, "Signature")
            if signature is None:
                continue
            references = signature.find("ofd:SignedInfo/ofd:References", _NS)
            if references is None:
                self.issue(signature_part, "Missing SignedInfo/References")
                continue
            entry["check_method"] = references.get("CheckMethod")
            coverage = []
            for link in _elements(references, "ofd:Reference"):
                raw = link.get("FileRef")
                target = self.reference(signature_part, raw, "Signature FileRef")
                check_value_present = bool(_text(link, "ofd:CheckValue"))
                if not check_value_present:
                    self.issue(signature_part, f"Missing CheckValue for {raw!r}")
                coverage.append({
                    "file_ref": raw, "part": target, "exists": target is not None,
                    "check_value_present": check_value_present,
                })
            if not coverage:
                self.issue(signature_part, "No signed file references declared")
            entry["coverage"] = coverage
            entry["document_and_pages_not_declared"] = sorted(expected - {item["part"] for item in coverage})
            entry["signed_value_part"] = self.reference(
                signature_part, _text(signature, "ofd:SignedValue"), "SignedValue",
            )

    def inspect(self):
        ofd = self.parse("OFD.xml", "OFD")
        if ofd is None:
            return
        self.report["version"] = ofd.get("Version")
        if not ofd.get("Version") or ofd.get("DocType") != "OFD":
            self.issue("OFD.xml", "Expected Version and DocType=OFD")
        bodies = _elements(ofd, "ofd:DocBody")
        if not bodies:
            self.issue("OFD.xml", "Missing DocBody")
        for body in bodies:
            document = self.document(body)
            if document is not None:
                self.report["documents"].append(document)
            for declaration in _elements(body, "ofd:Signatures"):
                self.signatures(declaration.text or "", document)


def inspect_ofd(path: Path | str) -> dict:
    """Return structure, logical XML text order and signature declarations."""
    report = {
        "format": "OFD", "path": str(path), "version": None, "documents": [], "text": "", "issues": [],
        "signatures": {"index_parts": [], "declarations": [], "cryptographic_verification": "not_performed"},
    }
    try:
        with ZipFile(path) as archive:
            _Inspector(archive, report).inspect()
    except (BadZipFile, OSError, RuntimeError, ValueError) as error:
        report["issues"].append({"part": None, "message": str(error)})
    report["text"] = "\n".join(
        page["text"] for document in report["documents"] for page in document["pages"] if page["text"]
    )
    signatures = report["signatures"]
    if signatures["declarations"]:
        signatures["presence"] = (
            "declared" if all(item["part"] for item in signatures["declarations"]) else "declared_missing"
        )
    else:
        signatures["presence"] = "present_unreferenced" if signatures["index_parts"] else "absent"
    report["structural_valid"] = not report["issues"]
    return report
