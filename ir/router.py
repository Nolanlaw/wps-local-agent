# SPDX-License-Identifier: Apache-2.0
"""Choose a persisted OPC or build-gated native ET execution path."""

from dataclasses import asdict, dataclass
from pathlib import Path
from zipfile import ZipFile

from lxml import etree

from core.opc_parts import content_types
from spreadsheet.oxml_et import q, workbook_parts


NATIVE_MAX_CELLS = 120_000
NATIVE_MAX_BYTES = 24 * 1024 * 1024
_KNOWN_XLSX = {
    "sheet.main+xml", "worksheet+xml", "styles+xml", "theme+xml", "sharedStrings+xml",
    "calcChain+xml", "drawing+xml", "drawingml.chart+xml", "table+xml", "comments+xml",
    "externalLink+xml", "pivotTable+xml", "pivotCacheDefinition+xml", "pivotCacheRecords+xml",
    "extended-properties+xml", "custom-properties+xml", "sheetMetadata+xml",
}


@dataclass(frozen=True)
class WorkbookFacts:
    bytes: int = 0
    cells: int = 0
    has_macros: bool = False
    has_external: bool = False
    unknown_parts: tuple[str, ...] = ()


def workbook_facts(path):
    path = Path(path)
    with ZipFile(path) as archive:
        types = content_types(archive)
        _, _, sheets = workbook_parts(archive)
        macros = path.suffix.casefold() == ".xlsm"
        external = False
        unknown = []
        for name, content_type in types.items():
            lowered = content_type.lower()
            macros |= "vba" in lowered or "macroenabled" in lowered
            external |= name.casefold().startswith("xl/externallinks/")
            if name.casefold().endswith(".rels"):
                from core._package import read_xml

                external |= any(item.get("TargetMode") == "External" for item in read_xml(archive, name))
            elif content_type not in {
                "application/xml", "application/vnd.openxmlformats-package.core-properties+xml",
            } and not (
                content_type.startswith("image/")
                or (content_type.startswith("application/vnd.openxmlformats-officedocument.")
                    and content_type.removeprefix("application/vnd.openxmlformats-officedocument.")
                    .removeprefix("spreadsheetml.") in _KNOWN_XLSX)
            ):
                unknown.append(name)
            elif content_type == "application/xml":
                unknown.append(name)
        cells = 0
        size = max(path.stat().st_size, sum(item.file_size for item in archive.infolist()))
        if size <= NATIVE_MAX_BYTES:
            for part in sheets.values():
                with archive.open(part) as stream:
                    for _, cell in etree.iterparse(stream, events=("end",), tag=q("c"),
                                                   resolve_entities=False, no_network=True):
                        cells += 1
                        cell.clear()
                        while cell.getprevious() is not None:
                            del cell.getparent()[0]
                        if cells > NATIVE_MAX_CELLS:
                            break
                if cells > NATIVE_MAX_CELLS:
                    break
    return WorkbookFacts(size, cells, macros, external, tuple(sorted(unknown)))


def write_facts(writes):
    cells, size = 0, 0
    for write in writes:
        if write.data is not None:
            size += write.data.path.stat().st_size
        else:
            cells += sum(len(row) for row in write.rows or ())
    return cells, size


def choose_et(feature, *, facts=WorkbookFacts(), profile=None, build=None, extra_cells=0, external_bytes=0,
              prefer="auto", native_equivalent=True, require_native=False):
    reasons = []
    if feature == "create":
        reasons.append("streaming_workbook_creation")
    if facts.has_macros:
        reasons.append("macro_payload")
    if facts.has_external:
        reasons.append("external_relationship")
    if facts.unknown_parts:
        reasons.append("unknown_opc_parts")
    if facts.cells + extra_cells > NATIVE_MAX_CELLS or facts.bytes + external_bytes > NATIVE_MAX_BYTES:
        reasons.append("large_workload")
    if external_bytes:
        reasons.append("external_data_stream")
    if not native_equivalent:
        reasons.append("saved_ooxml_features")
    if build is None or profile is None or not profile.allows_et(build, feature):
        reasons.append("native_feature_not_attested_for_build")
    if prefer == "opc":
        reasons.append("opc_requested")
    if not reasons:
        plane, backend = "A", "clean_com"
        reasons.append("small_supported_workload_on_attested_build")
    elif require_native or prefer == "com":
        plane, backend = None, None
    else:
        plane, backend = "B", "xlsxwriter" if feature == "create" else "local_opc"
    evidence = asdict(facts)
    evidence["unknown_parts"] = list(facts.unknown_parts)
    return {"plane": plane, "backend": backend, "feature": feature, "build": build, "reasons": reasons,
            "workbook": evidence, "extra_cells": extra_cells, "external_data_bytes": external_bytes}
