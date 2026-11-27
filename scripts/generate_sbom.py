# SPDX-License-Identifier: Apache-2.0
"""Generate or check the SPDX inventory for the installed WPS core profile."""

import argparse
from importlib import metadata
from importlib.util import find_spec
import json
from pathlib import Path
import re
import sys

ROOT = Path(__file__).resolve().parents[1]
if __package__ in (None, ""):
    sys.path.insert(0, str(ROOT))

from packaging.licenses import canonicalize_license_expression
from packaging.utils import canonicalize_name

from core.sbom import MANIFEST, make_sbom


OUTPUT = ROOT / "SBOM-core.json"
PERMISSIVE = frozenset({
    "Apache-2.0", "BSD-2-Clause", "BSD-3-Clause", "MIT", "MIT-0", "MIT-CMU", "PSF-2.0",
})


def core_sbom():
    """Take a release snapshot of the resolved runtime closure."""
    if any(name.split(".")[0] == "wps_mcp" for name in sys.modules) or find_spec("wps_mcp") is not None:
        raise ValueError("wps_mcp must be absent from the clean-room interpreter")
    try:
        metadata.distribution("wps-mcp")
    except metadata.PackageNotFoundError:
        pass
    else:
        raise ValueError("wps-mcp must be absent from the clean-room interpreter")

    # Keep the timestamp of the core release snapshot so regeneration is byte-stable.
    created = json.loads(MANIFEST.read_text(encoding="utf-8"))["creationInfo"]["created"]
    document = make_sbom(created=created)
    for package in document["packages"]:
        name = canonicalize_name(package["name"])
        expression = canonicalize_license_expression(package["licenseDeclared"])
        terms = set(re.findall(r"[A-Za-z0-9.+-]+", expression)) - {"AND", "OR"}
        if name == "wps-mcp" or not terms or not terms <= PERMISSIVE:
            raise ValueError(f"License outside the core policy: {name} ({expression})")
    return document


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, default=OUTPUT)
    parser.add_argument("--check", action="store_true", help="compare the saved SPDX snapshot byte for byte")
    args = parser.parse_args(argv)
    try:
        document = core_sbom()
        encoded = (json.dumps(document, ensure_ascii=False, indent=2) + "\n").encode("utf-8")
        if args.check:
            if args.output.read_bytes() != encoded:
                raise ValueError(f"SBOM does not match this interpreter: {args.output}")
        else:
            args.output.write_bytes(encoded)
    except (OSError, ValueError) as error:
        parser.exit(1, f"{error}\n")
    print(f"SPDX-2.3: {len(document['packages']) - 1} runtime distributions, "
          f"{len(document['relationships'])} relationships, 0 AGPL declarations")


if __name__ == "__main__":
    main()
