# SPDX-License-Identifier: Apache-2.0
"""Inventory the pinned clean-room profile and its installed runtime dependencies."""

import argparse
from collections import deque
from datetime import datetime, timezone
from hashlib import sha256
from importlib import metadata
import json
from pathlib import Path
import platform
import re
import struct

from packaging.markers import default_environment
from packaging.requirements import Requirement
from packaging.utils import canonicalize_name


ROOT = Path(__file__).resolve().parents[1]
MANIFEST = ROOT / "core" / "sbom.spdx.json"
_LICENSES = {"PSF": "PSF-2.0", "Python Software Foundation License": "PSF-2.0",
             "The MIT License (MIT)": "MIT", "MIT License": "MIT", "BSD License": "BSD-3-Clause"}
_NOTICE_LICENSES = {"colorama": "BSD-3-Clause"}


def _applicable(requirement, extras):
    return requirement.marker is None or any(requirement.marker.evaluate({"extra": name}) for name in {"", *extras})


def _license(distribution):
    record = distribution.metadata
    name = canonicalize_name(record["Name"])
    value = record.get("License-Expression") or record.get("License")
    if not value:
        value = _NOTICE_LICENSES.get(name)
    if not value:
        classifiers = [item.split(" :: ")[-1] for item in record.get_all("Classifier", [])
                       if item.startswith("License ::")]
        value = next((item for item in classifiers if item in _LICENSES), None)
    value = _LICENSES.get(value, value)
    if not value or not re.fullmatch(r"[A-Za-z0-9.()+\- ]+", value):
        raise ValueError(f"The distribution {name} needs an explicit SPDX license mapping")
    if "AGPL" in value.upper():
        raise ValueError(f"AGPL distribution in the clean-room closure: {name}")
    return value


def inventory(requirements=ROOT / "requirements-core.txt"):
    """Resolve requirements and extras using the running interpreter's environment."""
    direct = []
    for line in Path(requirements).read_text(encoding="utf-8").splitlines():
        text = line.strip()
        if text and not text.startswith("#"):
            requirement = Requirement(text)
            if _applicable(requirement, ()):
                direct.append(requirement)
    pending = deque(direct)
    distributions, visited, edges = {}, {}, {}
    while pending:
        requirement = pending.popleft()
        name = canonicalize_name(requirement.name)
        if name == "wps-mcp":
            raise ValueError("The legacy distribution is outside the clean-room requirements")
        distribution = distributions.setdefault(name, metadata.distribution(name))
        if not requirement.specifier.contains(distribution.version):
            raise ValueError(f"Installed {name}=={distribution.version} does not satisfy {requirement}")
        extras = set(requirement.extras)
        if name in visited and extras <= visited[name]:
            continue
        visited.setdefault(name, set()).update(extras)
        edges.setdefault(name, set())
        for dependency in map(Requirement, distribution.requires or ()):
            if _applicable(dependency, visited[name]):
                edges[name].add(canonicalize_name(dependency.name))
                pending.append(dependency)
    return distributions, edges, {canonicalize_name(requirement.name) for requirement in direct}


def _id(package):
    return "SPDXRef-PyPI-" + package


def _notices(distribution):
    result = []
    for path in sorted(distribution.files or (), key=str):
        name = path.as_posix()
        if "/licenses/" in name and path.hash is not None:
            result.append(f"{name} ({path.hash.mode}:{path.hash.value})")
    return result


def make_sbom(*, created=None):
    distributions, edges, direct = inventory()
    project = "SPDXRef-WPSCore"
    packages = [{
        "name": "wps-core", "SPDXID": project, "versionInfo": "2.3.0", "downloadLocation": "NOASSERTION",
        "filesAnalyzed": False, "licenseConcluded": "Apache-2.0", "licenseDeclared": "Apache-2.0",
        "copyrightText": "NOASSERTION",
    }]
    relationships = [{"spdxElementId": "SPDXRef-DOCUMENT", "relationshipType": "DESCRIBES",
                      "relatedSpdxElement": project}]
    for name, distribution in sorted(distributions.items()):
        license_id = _license(distribution)
        notices = _notices(distribution)
        packages.append({
            "name": distribution.metadata["Name"],
            "SPDXID": _id(name), "versionInfo": distribution.version, "downloadLocation": "NOASSERTION",
            "filesAnalyzed": False, "licenseConcluded": "NOASSERTION", "licenseDeclared": license_id,
            "copyrightText": "NOASSERTION",
            "externalRefs": [{"referenceCategory": "PACKAGE-MANAGER", "referenceType": "purl",
                              "referenceLocator": f"pkg:pypi/{name}@{distribution.version}"}],
            "comment": "Wheel license notices from RECORD: " + ", ".join(notices) if notices else
                       "License declaration from installed distribution metadata.",
        })
        related = [_id(dependency) for dependency in sorted(edges[name])]
        relationships.extend({"spdxElementId": _id(name), "relationshipType": "DEPENDS_ON",
                              "relatedSpdxElement": dependency} for dependency in related)
    relationships.extend({"spdxElementId": project, "relationshipType": "DEPENDS_ON",
                          "relatedSpdxElement": _id(name)} for name in sorted(direct))
    runtime = default_environment()
    platform_name = f"{runtime['sys_platform']}-{runtime['platform_machine']}-{struct.calcsize('P') * 8}bit"
    identity = sha256(json.dumps(packages, sort_keys=True).encode("utf-8")).hexdigest()[:24]
    return {
        "spdxVersion": "SPDX-2.3", "dataLicense": "CC0-1.0", "SPDXID": "SPDXRef-DOCUMENT",
        "name": "wps-core-2.3.0-" + platform_name,
        "documentNamespace": "https://wps-core.example.invalid/spdx/" + identity,
        "creationInfo": {"creators": ["Tool: wps-core-sbom"],
                         "created": created or datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")},
        "documentDescribes": [project],
        "comment": f"Runtime Python wheel dependency closure for {platform.python_implementation()} "
                   f"{platform.python_version()} on {platform_name}. Bundled notices are referenced from wheels. "
                   "Host applications, operating-system libraries and test-only packages are outside this inventory.",
        "packages": packages, "relationships": relationships,
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--write", action="store_true", help="refresh the committed SPDX JSON using this environment")
    args = parser.parse_args()
    if args.write:
        document = make_sbom()
        MANIFEST.write_text(json.dumps(document, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    else:
        document = json.loads(MANIFEST.read_text(encoding="utf-8"))
        if document != make_sbom(created=document["creationInfo"]["created"]):
            parser.error("The checked-in SBOM does not match this runtime environment")
    print(f"{len(document['packages']) - 1} Python distributions, no AGPL declaration")


if __name__ == "__main__":
    main()
