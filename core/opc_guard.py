# SPDX-License-Identifier: Apache-2.0
"""Check exact ZIP payload boundaries and OPC references before publication."""

from collections import Counter
from dataclasses import dataclass
from hashlib import file_digest
from pathlib import Path, PurePosixPath
from urllib.parse import unquote, urlsplit
from zipfile import BadZipFile, ZipFile

from lxml import etree

from ._package import members, part_reference, read_xml


_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
_OFFICE_RELS = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "http://purl.oclc.org/ooxml/officeDocument/relationships",
)
_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
_KNOWN_NAMESPACES = (
    "http://schemas.openxmlformats.org/",
    "http://purl.oclc.org/ooxml/",
    "http://www.w3.org/",
    "http://purl.org/dc/",
)
_MANIFEST = "[Content_Types].xml"
_RELATION_ATTRS = frozenset({"id", "embed", "link"})
_DIAGRAM_REL_IDS = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}relIds"
_DIAGRAM_RELATION_ATTRS = _RELATION_ATTRS | {"dm", "lo", "qs", "cs"}


class OpcViolation(ValueError):
    """A malformed package or an edit outside the permitted part boundary."""


@dataclass(frozen=True)
class PartChanges:
    changed: frozenset[str]
    added: frozenset[str]
    removed: frozenset[str]


def _tag(namespace, name):
    return f"{{{namespace}}}{name}"


def _content_types(archive, names):
    defaults, overrides = {}, {}
    root = read_xml(archive, _MANIFEST)
    if root.tag != _tag(_TYPES, "Types"):
        raise OpcViolation("Invalid OPC content types root")
    for item in root:
        if not isinstance(item.tag, str):
            continue
        if item.tag == _tag(_TYPES, "Default"):
            mapping, key = defaults, item.get("Extension", "").casefold()
        elif item.tag == _tag(_TYPES, "Override"):
            location = item.get("PartName", "")
            if not location.startswith("/"):
                raise OpcViolation(f"Override must name an absolute part: {location!r}")
            mapping, key = overrides, _resolve_target("", location, names).casefold()
        else:
            raise OpcViolation(f"Invalid content type declaration: {item.tag}")
        content_type = item.get("ContentType")
        if not key or not content_type or key in mapping:
            raise OpcViolation(f"Invalid or duplicate content type declaration: {key!r}")
        mapping[key] = content_type

    found = {}
    for key, name in names.items():
        if name == _MANIFEST:
            continue
        extension = name.rsplit("/", 1)[-1].rpartition(".")[2].casefold()
        value = overrides.get(key, defaults.get(extension))
        if value is None:
            raise OpcViolation(f"No content type for {name}")
        found[name] = value
    return found


def _resolve_target(owner, target, names):
    uri = urlsplit(target)
    if uri.scheme or uri.netloc or uri.query or target.startswith("//"):
        raise OpcViolation(f"Invalid internal URI from {owner or '/'}: {target!r}")
    if not uri.path and uri.fragment and owner:
        return owner
    # Escaped names are used as stored. Never turn an escape into a path separator.
    decoded = unquote(uri.path)
    if decoded.count("/") != uri.path.count("/") or "\\" in decoded:
        raise OpcViolation(f"Invalid escaped separator in {target!r}")
    if decoded != uri.path:
        for literal, normalized in zip(uri.path.split("/"), decoded.split("/")):
            if normalized in {".", ".."} and literal != normalized:
                raise OpcViolation(f"Invalid escaped dot segment in {target!r}")
    part = part_reference(owner, uri.path)
    candidates = [part]
    if decoded != uri.path:
        candidates.append(part_reference(owner, decoded))
    for candidate in candidates:
        if candidate.casefold() in names:
            return names[candidate.casefold()]
    raise OpcViolation(f"Dangling internal reference from {owner or '/'} to {target!r}")


def _relationships(archive, names, content_types):
    graph, protected = {}, {}
    for name in names.values():
        path = PurePosixPath(name)
        if path.suffix.casefold() != ".rels" and path.name.casefold() != ".rels":
            continue
        if path.parent.name.casefold() != "_rels":
            raise OpcViolation(f"Relationship part has no _rels directory: {name}")
        if name.casefold() == "_rels/.rels":
            owner = ""
        else:
            source = str(path.parent.parent / path.name[:-5])
            owner = names.get(source.casefold())
            if owner is None or owner == _MANIFEST or owner.casefold().endswith(".rels"):
                raise OpcViolation(f"Relationship part has no valid source: {name}")
        if content_types[name] != "application/vnd.openxmlformats-package.relationships+xml":
            raise OpcViolation(f"Incorrect relationships content type: {name}")
        root = read_xml(archive, name)
        if root.tag != _tag(_REL, "Relationships"):
            raise OpcViolation(f"Invalid relationship root: {name}")
        ids = set()
        for item in root:
            if not isinstance(item.tag, str):
                continue
            rel_id, kind, target = (item.get(attr) for attr in ("Id", "Type", "Target"))
            mode = item.get("TargetMode", "Internal")
            if (item.tag != _tag(_REL, "Relationship") or not rel_id or rel_id in ids
                    or not kind or not target or mode not in {"Internal", "External"}):
                raise OpcViolation(f"Invalid or duplicate relationship in {name}: {rel_id!r}")
            ids.add(rel_id)
            if mode == "Internal":
                resolved = _resolve_target(owner, target, names)
                if resolved == _MANIFEST or resolved.casefold().endswith(".rels"):
                    raise OpcViolation(f"Relationship targets a package metadata part: {name} {rel_id}")
            if (mode == "External" or "vba" in kind.casefold()
                    or not kind.startswith(tuple(base + "/" for base in _OFFICE_RELS))):
                protected[(name, rel_id)] = tuple(sorted(item.attrib.items()))
        graph[owner] = ids
    return graph, protected


def _is_unknown(namespace):
    return namespace and not namespace.startswith(_KNOWN_NAMESPACES)


def _extensions(root, content_type):
    """Fingerprint extension payloads in XML parts which may be edited."""
    tree = root.getroottree()
    payloads = Counter()
    comments = content_type == "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
    comments_ex = content_type == "application/vnd.ms-word.commentsExt+xml"
    para_id = "{http://schemas.microsoft.com/office/word/2010/wordml}paraId"
    extension_ns = "http://schemas.microsoft.com/office/word/2012/wordml"
    for node in root.iter():
        if not isinstance(node.tag, str):
            continue
        name = etree.QName(node)
        supported_comment_node = comments_ex and name.namespace == extension_ns and (
            (node is root and name.localname == "commentsEx")
            or (node.getparent() is root and name.localname == "commentEx")
        )
        if (name.localname == "extLst" or node.tag == _tag(_MC, "AlternateContent")
                or (_is_unknown(name.namespace) and not supported_comment_node)):
            payloads[(tree.getelementpath(node), etree.tostring(node, method="c14n"))] += 1
        for attr, value in node.attrib.items():
            if (comments and attr == para_id and name.localname == "p"
                    and name.namespace == "http://schemas.openxmlformats.org/wordprocessingml/2006/main"):
                continue
            if supported_comment_node and attr in {_tag(extension_ns, item)
                                                   for item in ("paraId", "paraIdParent", "done")}:
                continue
            attr_namespace = etree.QName(attr).namespace
            if _is_unknown(attr_namespace) or attr_namespace == _MC:
                payloads[(tree.getelementpath(node), attr, value)] += 1
    return payloads


def _inspect(path):
    with ZipFile(path) as archive:
        items = members(archive, case_insensitive=True)
        names = {name.casefold(): name for name in items}
        content_types = _content_types(archive, names)
        graph, protected_rels = _relationships(archive, names, content_types)
        hashes, extensions = {}, {}
        for name, item in items.items():
            with archive.open(item) as payload:
                hashes[name] = file_digest(payload, "sha256").hexdigest()
            content_type = content_types.get(name, "")
            if name == _MANIFEST or name.casefold().endswith(".rels"):
                continue
            if not (name.casefold().endswith(".xml") or content_type.endswith("+xml")):
                continue
            root = read_xml(archive, name)
            ids = graph.get(name, set())
            for node in root.iter():
                relation_attrs = _DIAGRAM_RELATION_ATTRS if node.tag == _DIAGRAM_REL_IDS else _RELATION_ATTRS
                for attr, value in node.attrib.items():
                    qname = etree.QName(attr)
                    if (qname.namespace in _OFFICE_RELS and qname.localname in relation_attrs
                            and value and value not in ids):
                        raise OpcViolation(f"{name} uses missing relationship {value!r}")
            extension_payloads = _extensions(root, content_type)
            if extension_payloads:
                extensions[name] = extension_payloads
    return hashes, content_types, protected_rels, extensions


def verify_opc(path):
    hashes, _, protected, extensions = _inspect(path)
    return {"valid": True, "parts": len(hashes), "protected_relationships": len(protected),
            "parts_with_extension_markup": len(extensions)}


def assert_local_edit(
    original: Path | str, candidate: Path | str, *,
    allow_changed=(), allow_added=(), allow_removed=(),
) -> PartChanges:
    """Validate both OPC graphs and allow SHA-256 differences only in named parts."""
    try:
        old, old_types, old_rels, old_extensions = _inspect(original)
        new, new_types, new_rels, new_extensions = _inspect(candidate)
    except (BadZipFile, KeyError, OSError, ValueError, etree.LxmlError) as error:
        if isinstance(error, OpcViolation):
            raise
        raise OpcViolation(str(error)) from error

    shared = old.keys() & new.keys()
    changes = PartChanges(
        frozenset(name for name in shared if old[name] != new[name]),
        frozenset(new.keys() - old.keys()), frozenset(old.keys() - new.keys()),
    )
    for role, observed, allowed in (
        ("changed", changes.changed, allow_changed), ("added", changes.added, allow_added),
        ("removed", changes.removed, allow_removed),
    ):
        if unexpected := observed - set(allowed):
            raise OpcViolation(f"Unauthorized {role} parts: {', '.join(sorted(unexpected))}")

    for name, content_type in old_types.items():
        is_macro = ("vba" in content_type.casefold() or "vba" in PurePosixPath(name).name.casefold()
                    or name.casefold().endswith((".docm", ".xlsm", ".pptm")))
        if is_macro and old[name] != new.get(name):
            raise OpcViolation(f"Macro payload was altered: {name}")
        if name in shared and content_type != new_types.get(name):
            raise OpcViolation(f"Existing content type changed: {name}")
    for key, value in old_rels.items():
        if new_rels.get(key) != value:
            raise OpcViolation(f"External, macro or unknown relationship changed: {key}")
    for part, values in old_extensions.items():
        if values - new_extensions.get(part, Counter()):
            raise OpcViolation(f"Extension markup changed: {part}")
    return changes
