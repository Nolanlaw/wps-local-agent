# SPDX-License-Identifier: Apache-2.0
"""Slide order and local relationship imports for PresentationML edits."""

from copy import deepcopy
from pathlib import PurePosixPath
import posixpath

from core._package import read_xml
from core.package_edit import (
    MANIFEST, TYPES, add_relationship, declare_part, internal_target,
    main_part, relation_part, relationships, xml_bytes,
)
from wps_saved_presentation import NS, P, R, q


A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def deck_slides(archive):
    part = main_part(archive)
    root = read_xml(archive, part)
    if root.tag != q("presentation"):
        raise ValueError("Expected a PresentationML document")
    ids = {rel.get("Id"): rel for rel in relationships(archive, part)}
    slides = []
    for item in root.findall("./p:sldIdLst/p:sldId", NS):
        rel = ids[item.get(f"{{{R}}}id")]
        if not rel.get("Type", "").endswith("/slide"):
            raise ValueError("Slide list uses a non-slide relationship")
        slides.append(internal_target(part, rel))
    return part, root, slides


def saved_slide(archive, index):
    _, _, slides = deck_slides(archive)
    if not 1 <= index <= len(slides):
        raise ValueError(f"Slide index must be in 1..{len(slides)}")
    part = slides[index - 1]
    return part, read_xml(archive, part)


def shape_tree(root):
    result = root.find("p:cSld/p:spTree", NS)
    if result is None:
        raise ValueError("The slide has no shape tree")
    return result


def shape_element(root, name):
    result = [shape for shape in shape_tree(root)
              if any(prop.get("name") == name for prop in shape.findall("./*/p:cNvPr", NS))]
    if len(result) != 1:
        raise ValueError(f"Expected one shape named {name!r}, found {len(result)}")
    return result[0]


def _content_type(manifest, part):
    overrides = {item.get("PartName"): item.get("ContentType") for item in manifest.findall(f"{{{TYPES}}}Override")}
    if "/" + part in overrides:
        return overrides["/" + part]
    ext = PurePosixPath(part).suffix.lower().removeprefix(".")
    for item in manifest.findall(f"{{{TYPES}}}Default"):
        if item.get("Extension", "").lower() == ext:
            return item.get("ContentType")
    raise ValueError(f"No content type for {part}")


class SlideRelationships:
    """Import relation dependencies while retaining the original destination parts."""

    def __init__(self, src, dst, source_owner, dest_owner, *, same_package=False, slides=None):
        self.src, self.dst = src, dst
        self.same_package = same_package
        self.source_owner, self.dest_owner = source_owner, dest_owner
        self.dest_rel_part = relation_part(dest_owner)
        self.result = relationships(dst, dest_owner)
        self.source_rels = {rel.get("Id"): rel for rel in relationships(src, source_owner)}
        self.source_manifest = read_xml(src, MANIFEST)
        self.manifest = read_xml(dst, MANIFEST)
        self.dest_names = {name.casefold() for name in dst.namelist()}
        self.slides = slides or {}
        self.added, self.part_map, self.id_map = {}, {}, {}

    def _allocate(self, source_part):
        path = PurePosixPath(source_part)
        name = source_part
        index = 0
        while name.casefold() in self.dest_names or relation_part(name).casefold() in self.dest_names:
            index += 1
            name = str(path.with_name(f"{path.stem}-core-{index}{path.suffix}"))
        self.dest_names.update((name.casefold(), relation_part(name).casefold()))
        return name

    def _import_part(self, source_part, relation_type):
        if relation_type.endswith("/slide"):
            if source_part in self.slides:
                return self.slides[source_part]
            if self.same_package:
                return source_part
            raise ValueError("Provide a destination slide mapping for the copied link")
        if self.same_package:
            return source_part
        if source_part in self.part_map:
            return self.part_map[source_part]
        destination = self._allocate(source_part)
        self.part_map[source_part] = destination
        self.added[destination] = self.src.read(source_part)
        declare_part(self.manifest, destination, _content_type(self.source_manifest, source_part))
        if relation_part(source_part) in self.src.namelist():
            rels = relationships(self.src, source_part)
            for rel in rels:
                if rel.get("TargetMode", "Internal") == "Internal":
                    child = self._import_part(internal_target(source_part, rel), rel.get("Type", ""))
                    rel.set("Target", posixpath.relpath(child, posixpath.dirname(destination)))
            self.added[relation_part(destination)] = xml_bytes(rels)
        return destination

    def remap(self, old_id):
        if old_id in self.id_map:
            return self.id_map[old_id]
        if old_id not in self.source_rels:
            raise ValueError(f"Missing source relationship {old_id}")
        rel = self.source_rels[old_id]
        kind = rel.get("Type", "")
        external = rel.get("TargetMode", "Internal") == "External"
        target = rel.get("Target") if external else self._import_part(internal_target(self.source_owner, rel), kind)
        new_id = add_relationship(self.result, kind, self.dest_owner, target, external=external)
        self.id_map[old_id] = new_id
        return new_id

    def attributes(self, root):
        for node in root.iter():
            for key, value in list(node.attrib.items()):
                if key.startswith(f"{{{R}}}") and value:
                    node.set(key, self.remap(value))

    def updates(self):
        changed, added = {}, dict(self.added)
        if self.added:
            changed[MANIFEST] = xml_bytes(self.manifest)
        if self.id_map:
            group = changed if self.dest_rel_part in self.dst.namelist() else added
            group[self.dest_rel_part] = xml_bytes(self.result)
        return changed, added
