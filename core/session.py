# SPDX-License-Identifier: Apache-2.0
"""Optimistic disk and host version checks for one cooperating document session."""

from dataclasses import dataclass
from hashlib import file_digest
import os
from pathlib import Path
from stat import S_ISREG
from threading import RLock
from typing import Callable


class SessionConflict(RuntimeError):
    """The document or staged file no longer has the expected identity."""


def _local_path(path: Path | str) -> Path:
    path = Path(path)
    if path.is_symlink():
        raise SessionConflict(f"Refusing a symbolic link: {path}")
    return path.parent.resolve(strict=True) / path.name


def _file_version(stat):
    if not S_ISREG(stat.st_mode):
        raise SessionConflict("Expected a regular file")
    return stat.st_dev, stat.st_ino, stat.st_size, stat.st_mtime_ns, stat.st_ctime_ns


@dataclass(frozen=True)
class DiskToken:
    path: Path
    identity: tuple[int, int, int, int, int]
    sha256: str


@dataclass(frozen=True)
class HostToken:
    document_id: str
    generation: int
    dirty: bool

    def __post_init__(self):
        if (not isinstance(self.document_id, str) or not self.document_id
                or type(self.generation) is not int or self.generation < 0 or type(self.dirty) is not bool):
            raise ValueError("Host token requires a stable document ID, generation and dirty flag")


@dataclass(frozen=True)
class SessionToken:
    path: Path
    disk: DiskToken | None
    host: HostToken


def disk_token(path: Path | str, *, flush: bool = False) -> DiskToken:
    path = _local_path(path)
    with path.open("r+b" if flush else "rb") as file:
        before = _file_version(os.fstat(file.fileno()))
        if flush:
            os.fsync(file.fileno())
        checksum = file_digest(file, "sha256").hexdigest()
        if before != _file_version(os.fstat(file.fileno())):
            raise SessionConflict(f"File changed during hashing: {path}")
        # On Windows, path stat and handle stat can expose different ctime values.
        # Compare two live handles with the same stat implementation.
        try:
            if path.is_symlink():
                raise SessionConflict(f"File was replaced by a symbolic link: {path}")
            with path.open("rb") as named:
                if before != _file_version(os.fstat(named.fileno())):
                    raise SessionConflict(f"File was replaced during hashing: {path}")
        except FileNotFoundError as error:
            raise SessionConflict(f"File disappeared during hashing: {path}") from error
    return DiskToken(path, before, checksum)


def _optional_disk_token(path):
    try:
        return disk_token(path)
    except FileNotFoundError:
        return None


class SessionGuard:
    """Share one guard per document and serialize host changes under its lock.

    An independent writer with access to the destination can race the final
    filesystem call. The new-file path uses an atomic no-clobber primitive.
    """

    def __init__(self, read_host: Callable[[], HostToken]):
        self.read_host = read_host
        self.lock = RLock()

    def capture(self, destination: Path | str) -> SessionToken:
        with self.lock:
            path = _local_path(destination)
            host = self.read_host()
            if host.dirty:
                raise SessionConflict("The host document has unsaved changes")
            disk = _optional_disk_token(path)
            if self.read_host() != host:
                raise SessionConflict("The host document changed during capture")
            return SessionToken(path, disk, host)

    def check(self, expected: SessionToken) -> None:
        with self.lock:
            if expected.host.dirty or self.read_host() != expected.host:
                raise SessionConflict("The host identity, generation or dirty flag changed")
            if _optional_disk_token(expected.path) != expected.disk:
                raise SessionConflict("The saved file identity or content changed")
            if self.read_host() != expected.host:
                raise SessionConflict("The host document changed during disk verification")

    def publish(self, staged: DiskToken, expected: SessionToken) -> None:
        """Publish a verified, exclusively owned staged file on the same volume."""
        with self.lock:
            if staged.path == expected.path or (
                expected.disk is not None and staged.identity[:2] == expected.disk.identity[:2]
            ):
                raise SessionConflict("Staging must be a distinct file")
            if staged.identity[0] != expected.path.parent.stat().st_dev:
                raise SessionConflict("Staging and destination must be on the same volume")
            if disk_token(staged.path, flush=True) != staged:
                raise SessionConflict("The staged file changed after verification")
            self.check(expected)
            if expected.disk is not None:
                os.replace(staged.path, expected.path)
            elif os.name == "nt":
                os.rename(staged.path, expected.path)
            else:
                os.link(staged.path, expected.path)
                staged.path.unlink()
