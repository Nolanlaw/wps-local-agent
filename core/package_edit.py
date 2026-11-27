# SPDX-License-Identifier: Apache-2.0
"""Publish new files and splice an explicit set of OPC parts."""

from contextlib import contextmanager
import os
from pathlib import Path, PurePosixPath
import posixpath
from shutil import copyfileobj
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree

from ._package import part_reference, read_xml
from .opc_guard import assert_local_edit


REL = "http://schemas.openxmlformats.org/package/2006/relationships"
TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
MANIFEST = "[Content_Types].xml"


def xml_bytes(node):
    return etree.tostring(node, encoding="UTF-8", xml_declaration=True, standalone=True)


def relation_part(owner):
    path = PurePosixPath(owner)
    return str(path.parent / "_rels" / (path.name + ".rels"))


def relationships(archive, owner):
    part = relation_part(owner) if owner else "_rels/.rels"
    try:
        return read_xml(archive, part)
    except KeyError:
        return etree.Element(f"{{{REL}}}Relationships", nsmap={None: REL})


def internal_target(owner, relation):
    if relation.get("TargetMode", "Internal") != "Internal":
        raise ValueError("An internal document part is required")
    return part_reference(owner, relation.get("Target"))


def main_part(archive):
    matches = [rel for rel in relationships(archive, "") if rel.get("Type", "").endswith("/officeDocument")]
    if len(matches) != 1:
        raise ValueError("Expected one office document part")
    return internal_target("", matches[0])


def add_relationship(root, kind, owner, target, *, external=False):
    used = {node.get("Id") for node in root}
    index = 1
    while f"rId{index}" in used:
        index += 1
    attributes = {"Id": f"rId{index}", "Type": kind}
    if external:
        attributes.update(Target=target, TargetMode="External")
    else:
        attributes["Target"] = posixpath.relpath(target, posixpath.dirname(owner) or ".")
    if not any(node.get("Id") == attributes["Id"] for node in root):
        etree.SubElement(root, f"{{{REL}}}Relationship", attributes)
    return attributes["Id"]


def declare_part(manifest, part, content_type):
    etree.SubElement(manifest, f"{{{TYPES}}}Override",
                     PartName="/" + part, ContentType=content_type)


@contextmanager
def new_output(output):
    """Stage on the destination volume and publish without replacing any file."""
    output = Path(output)
    if output.exists() or output.is_symlink():
        raise FileExistsError(output)
    with TemporaryDirectory(prefix=".wps-core-", dir=output.parent) as directory:
        candidate = Path(directory) / output.name
        yield candidate
        if not candidate.is_file():
            raise ValueError("The operation produced no artifact")
        if os.name == "nt":
            candidate.rename(output)
        else:
            os.link(candidate, output)


def rewrite_opc(source, output, *, changed=None, added=None):
    """Change only named members. Existing metadata and other payloads survive."""
    changed, added = changed or {}, added or {}
    if set(changed) & set(added):
        raise ValueError("Each edited OPC part must have one role")
    with new_output(output) as candidate:
        with ZipFile(source) as incoming, ZipFile(candidate, "w", ZIP_DEFLATED) as outgoing:
            names = set(incoming.namelist())
            if set(changed) - names or names & set(added):
                raise ValueError("OPC edit names do not match the source package")
            outgoing.comment = incoming.comment
            for item in incoming.infolist():
                if item.filename in changed:
                    outgoing.writestr(item, changed[item.filename])
                elif item.is_dir():
                    outgoing.writestr(item, b"")
                else:
                    with incoming.open(item) as payload, outgoing.open(item, "w", force_zip64=True) as target:
                        copyfileobj(payload, target)
            for name, payload in added.items():
                outgoing.writestr(name, payload)
        return assert_local_edit(source, candidate, allow_changed=changed, allow_added=added)
