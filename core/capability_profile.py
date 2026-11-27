# SPDX-License-Identifier: Apache-2.0
"""Persisted WPS observations, keyed by an exact four-component build number."""

from dataclasses import asdict, dataclass, field
from enum import StrEnum
import json
import os
from pathlib import Path
import re
from tempfile import NamedTemporaryFile


TRIGGER_DISPID = 2012
TRIGGER_PARAMETERS = ("pShape", "effectId", "trigger", "pTriggerShape", "bookmark", "Level")


class Status(StrEnum):
    NOT_RUN = "not_run"
    PASSED = "passed"
    FAILED = "failed"
    BLOCKED = "blocked"


@dataclass(frozen=True)
class InterfaceGate:
    qi: Status = Status.NOT_RUN
    comtypes: Status = Status.NOT_RUN
    pywin32: Status = Status.NOT_RUN
    comtypes_semantics: Status = Status.NOT_RUN
    pywin32_semantics: Status = Status.NOT_RUN
    build_attested: bool = False

    def allows(self, backend: str) -> bool:
        if backend == "comtypes":
            wrapper, semantics = self.comtypes, self.comtypes_semantics
        elif backend == "pywin32":
            wrapper, semantics = self.pywin32, self.pywin32_semantics
        else:
            return False
        return self.build_attested is True and self.qi == wrapper == semantics == Status.PASSED


@dataclass(frozen=True)
class TriggerGate:
    status: Status = Status.NOT_RUN
    dispid: int | None = None
    parameters: tuple[str, ...] = ()
    reference_matches: bool = False
    saved_reopen: bool = False
    duplicate_slide: bool = False
    repeat_clicks: bool = False
    last_document_reconnect: bool = False
    backend: str | None = None

    @property
    def allows_com(self) -> bool:
        return (
            self.status == Status.PASSED and type(self.dispid) is int and self.dispid == TRIGGER_DISPID
            and self.parameters == TRIGGER_PARAMETERS
            and self.backend in {"pywin32", "comtypes"}
            and all(value is True for value in (
                self.reference_matches, self.saved_reopen, self.duplicate_slide,
                self.repeat_clicks, self.last_document_reconnect,
            ))
        )


_BUILD = re.compile(r"[0-9]+(?:\.[0-9]+){3}\Z")


def _check_build(build: str) -> None:
    if not isinstance(build, str) or _BUILD.fullmatch(build) is None:
        raise ValueError("Expected an exact four-component WPS build number")


@dataclass(frozen=True)
class CapabilityProfile:
    build: str
    interfaces: dict[str, InterfaceGate] = field(default_factory=dict)
    trigger: TriggerGate = field(default_factory=TriggerGate)
    publish_xml: Status = Status.NOT_RUN
    et_native: dict[str, Status] = field(default_factory=dict)

    def __post_init__(self):
        _check_build(self.build)

    def allows_interface(self, build: str, interface: str, backend: str) -> bool:
        return build == self.build and self.interfaces.get(interface, InterfaceGate()).allows(backend)

    def trigger_path(self, build: str) -> str:
        return "com" if build == self.build and self.trigger.allows_com else "saved_ooxml"

    def allows_et(self, build: str, feature: str) -> bool:
        return build == self.build and self.et_native.get(feature) == Status.PASSED


class ProfileStore:
    def __init__(self, directory: Path | str):
        self.directory = Path(directory)

    def _path(self, build: str) -> Path:
        _check_build(build)
        return self.directory / f"{build}.json"

    def load(self, build: str) -> CapabilityProfile:
        path = self._path(build)
        empty = CapabilityProfile(build)
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            if type(data["schema"]) is not int or data["schema"] != 1 or data["build"] != build:
                return empty
            interfaces = {
                name: InterfaceGate(**{
                    key: value if key == "build_attested" else Status(value)
                    for key, value in details.items()
                })
                for name, details in data["interfaces"].items()
            }
            trigger = data["trigger"]
            trigger["status"] = Status(trigger["status"])
            trigger["parameters"] = tuple(trigger["parameters"])
            et_native = {name: Status(value) for name, value in data.get("et_native", {}).items()}
            return CapabilityProfile(build, interfaces, TriggerGate(**trigger), Status(data["publish_xml"]), et_native)
        except (FileNotFoundError, OSError, AttributeError, KeyError, TypeError, ValueError):
            return empty

    def save(self, profile: CapabilityProfile) -> Path:
        path = self._path(profile.build)
        self.directory.mkdir(parents=True, exist_ok=True)
        encoded = json.dumps({"schema": 1, **asdict(profile)}, indent=2, sort_keys=True) + "\n"
        with NamedTemporaryFile(
            mode="w", encoding="utf-8", dir=self.directory, prefix=".profile-", delete=False,
        ) as stage:
            candidate = Path(stage.name)
            try:
                stage.write(encoded)
                stage.flush()
                os.fsync(stage.fileno())
                stage.close()
                os.replace(candidate, path)
            finally:
                candidate.unlink(missing_ok=True)
        return path
