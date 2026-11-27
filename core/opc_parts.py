# SPDX-License-Identifier: Apache-2.0
"""Build a local OPC edit with explicit parts, relationships and content types."""

from pathlib import PurePosixPath
from posixpath import dirname, relpath
from urllib.parse import quote

from lxml import etree

from ._package import members, read_xml
from .opc_guard import _content_types
from .package_edit import internal_target, rewrite_opc, xml_bytes


TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
REL = "http://schemas.openxmlformats.org/package/2006/relationships"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
RID = "{" + OFFICE.rstrip("/") + "}id"
MANIFEST = "[Content_Types].xml"


def rel_part(owner):
    path = PurePosixPath(owner)
    return str(path.parent / "_rels" / (path.name + ".rels"))


def content_types(archive):
    return _content_types(archive, {name.casefold(): name for name in members(archive, case_insensitive=True)})


class Parts:
    def __init__(self, archive):
        self.archive = archive
        self.names = {name.casefold() for name in members(archive, case_insensitive=True)}
        self.added, self.changed = {}, {}
        self.roots = {}

    def contains(self, name):
        return name.casefold() in self.names or name in self.added

    def allocate(self, pattern):
        for index in range(1, len(self.names) + len(self.added) + 2):
            name = pattern.format(index)
            if not self.contains(name):
                return name
        raise ValueError(f"Cannot allocate a package part for {pattern}")

    def xml(self, name):
        if name not in self.roots:
            if name in self.added and isinstance(self.added[name], etree._Element):
                self.roots[name] = self.added[name]
            else:
                self.roots[name] = read_xml(self.archive, name)
        return self.roots[name]

    def set(self, name, root):
        (self.changed if name.casefold() in self.names else self.added)[name] = root
        if isinstance(root, etree._Element):
            self.roots[name] = root

    def add(self, name, payload, content_type):
        if self.contains(name):
            raise ValueError(f"Package part already exists: {name}")
        self.added[name] = payload
        manifest = self.xml(MANIFEST)
        etree.SubElement(manifest, f"{{{TYPES}}}Override", PartName="/" + quote(name, safe="/"),
                         ContentType=content_type)
        self.set(MANIFEST, manifest)

    def rels(self, owner):
        name = rel_part(owner)
        if not self.contains(name):
            self.added[name] = etree.Element(f"{{{REL}}}Relationships", nsmap={None: REL})
        return self.added[name] if name in self.added else self.xml(name)

    def relate(self, owner, target, kind, *, external=False, identifier=None):
        root = self.rels(owner)
        ids = {item.get("Id") for item in root}
        if identifier is None:
            identifier = next(f"rId{i}" for i in range(1, len(ids) + 2) if f"rId{i}" not in ids)
        if identifier in ids:
            raise ValueError(f"Duplicate relationship ID {identifier} in {owner}")
        path = target if external else quote(relpath(target, dirname(owner) or "."), safe="/")
        attributes = {"Id": identifier, "Type": kind, "Target": path}
        if external:
            attributes["TargetMode"] = "External"
        etree.SubElement(root, f"{{{REL}}}Relationship", attributes)
        self.set(rel_part(owner), root)
        return identifier

    def related(self, owner, kind):
        name = rel_part(owner)
        if not self.contains(name):
            return None
        found = [item for item in self.rels(owner) if item.get("Type") == kind]
        if len(found) > 1:
            raise ValueError(f"Expected one {kind} relationship from {owner}")
        return internal_target(owner, found[0]) if found else None

    def commit(self, source, output):
        def serialize(entries):
            return {name: value if isinstance(value, bytes) else xml_bytes(value)
                    for name, value in entries.items()}

        return rewrite_opc(source, output, changed=serialize(self.changed), added=serialize(self.added))


def part_report(changes):
    return {"changed_parts": sorted(changes.changed), "added_parts": sorted(changes.added)}
