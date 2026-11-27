# SPDX-License-Identifier: Apache-2.0
"""Read-back checks for handoffs and opaque vendor parts."""

from dataclasses import dataclass
from hashlib import sha256
import json
from pathlib import PurePosixPath
import re
from zipfile import ZipFile

from core.handoff import FileScope
from core.opc_guard import assert_local_edit
from core.session import disk_token


class CheckFailure(ValueError):
    """A saved artifact differs from the stated contract."""


def require(condition, message):
    if not condition:
        raise CheckFailure(message)


def verify_manifest(root, manifest):
    """Verify a portable handoff's scoped file references and their digests."""
    scope = FileScope(root)
    payload = json.loads(scope.path(manifest).read_text(encoding="utf-8"))
    require(isinstance(payload, dict) and payload.get("schema") == "handoff.manifest.v1",
            "Invalid handoff manifest schema")
    artifacts, inputs = payload.get("artifacts"), payload.get("inputs")
    require(isinstance(artifacts, list) and isinstance(inputs, dict)
            and isinstance(payload.get("operations"), list)
            and isinstance(payload.get("operation_key"), str), "Incomplete handoff manifest")
    require(all(isinstance(item, dict) and set(item) == {"path", "sha256"} for item in artifacts),
            "Invalid artifact entry")
    for entries in (inputs.items(), ((item["path"], item["sha256"]) for item in artifacts)):
        seen = set()
        for name, expected in entries:
            require(isinstance(name, str) and name and "\\" not in name and ":" not in name,
                    f"Invalid handoff path: {name!r}")
            relative = PurePosixPath(name)
            require(not relative.is_absolute() and ".." not in relative.parts and relative.as_posix() == name,
                    f"Invalid handoff path: {name!r}")
            require(name.casefold() not in seen, f"Duplicate handoff path: {name}")
            seen.add(name.casefold())
            require(isinstance(expected, str) and re.fullmatch(r"[a-f0-9]{64}", expected),
                    f"Invalid SHA-256 for {name}")
            require(disk_token(scope.path(name)).sha256 == expected, f"Handoff SHA-256 mismatch: {name}")
    return payload


@dataclass
class OpaquePartAudit:
    checked: int = 0
    damaged: int = 0

    def compare(self, source, output, names, **permissions):
        """Sample opaque ZIP members independently before checking the full OPC graph."""
        with ZipFile(source) as previous, ZipFile(output) as current:
            actual = set(current.namelist())
            for name in names:
                old_hash = sha256(previous.read(name)).digest()
                self.checked += 1
                self.damaged += name not in actual or old_hash != sha256(current.read(name)).digest()
        changes = assert_local_edit(source, output, **permissions)
        require(self.damaged == 0, "An opaque OPC part was altered or removed")
        return changes
