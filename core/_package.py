# SPDX-License-Identifier: Apache-2.0
"""ZIP member and XML helpers shared by the two package readers."""

from pathlib import PurePosixPath
from zipfile import ZipFile

from lxml import etree


def members(archive: ZipFile, *, case_insensitive: bool = False) -> dict:
    result, seen = {}, set()
    for item in archive.infolist():
        if item.is_dir():
            continue
        name = item.orig_filename
        if (name != item.filename or any(c in name for c in "\\:\0")
                or any(piece in {"", ".", ".."} for piece in name.split("/"))):
            raise ValueError(f"Invalid ZIP part name: {name!r}")
        key = name.casefold() if case_insensitive else name
        if key in seen:
            raise ValueError(f"Duplicate ZIP part: {name}")
        seen.add(key)
        result[name] = item
    return result


def part_reference(owner: str, location: str) -> str:
    """Resolve a package path relative to its referring XML file."""
    if not location or any(c in location for c in "\\:\0") or location.startswith("//"):
        raise ValueError(f"Invalid package reference: {location!r}")
    base = [] if location.startswith("/") else list(PurePosixPath(owner).parts[:-1])
    for piece in location.lstrip("/").split("/"):
        if piece == "..":
            if not base:
                raise ValueError(f"Package reference escapes root: {location!r}")
            base.pop()
        elif piece and piece != ".":
            base.append(piece)
    if not base:
        raise ValueError(f"Reference must resolve to a file: {location!r}")
    return "/".join(base)


def read_xml(archive: ZipFile, part: str):
    parser = etree.XMLParser(resolve_entities=False, load_dtd=False, no_network=True)
    root = etree.fromstring(archive.read(part), parser)
    if root.getroottree().docinfo.doctype:
        raise ValueError(f"DOCTYPE is forbidden in package XML: {part}")
    return root
