# SPDX-License-Identifier: Apache-2.0
"""Durable operation journal. Unknown outcomes require observed reconciliation."""

from __future__ import annotations

from contextlib import closing, contextmanager
from dataclasses import dataclass
from enum import StrEnum
from hashlib import sha256
import json
from pathlib import Path
import sqlite3
from typing import Callable


class State(StrEnum):
    ACCEPTED = "accepted"
    APPLYING = "applying"
    STAGED = "staged"
    VERIFIED = "verified"
    PUBLISHED = "published"
    NEEDS_RECONCILE = "needs_reconcile"
    CANCELLED = "cancelled"


class CancelResult(StrEnum):
    CANCELLED = "cancelled"
    REQUESTED = "requested"
    RECONCILE_REQUIRED = "reconcile_required"
    TOO_LATE = "too_late"


class LedgerConflict(ValueError):
    """An operation key or revision conflicts with the ledger."""


class InvalidTransition(ValueError):
    """The current state does not permit the requested change."""


def canonical_json(value) -> str:
    """Sort string keys and hash UTF-8 JSON without non-JSON Python values."""
    _validate_json(value)
    return json.dumps(value, sort_keys=True, separators=(",", ":"), ensure_ascii=False, allow_nan=False)


def _validate_json(value) -> None:
    if isinstance(value, list):
        for item in value:
            _validate_json(item)
    elif isinstance(value, dict):
        for key, item in value.items():
            if not isinstance(key, str):
                raise TypeError("JSON object keys must be strings")
            _validate_json(item)
    elif value is not None and not isinstance(value, (str, int, float, bool)):
        raise TypeError(f"Unsupported JSON value: {type(value).__name__}")


def request_digest(request) -> str:
    return sha256(canonical_json(request).encode("utf-8")).hexdigest()


@dataclass(frozen=True)
class Operation:
    operation_key: str
    request_sha256: str
    state: State
    revision: int
    cancel_requested: bool
    publish_pending: bool


_NEXT = {
    State.ACCEPTED: State.APPLYING,
    State.APPLYING: State.STAGED,
    State.STAGED: State.VERIFIED,
}
_ACTIVE = {State.APPLYING, State.STAGED, State.VERIFIED}


class Ledger:
    def __init__(self, path: Path | str, *, initialize=True):
        self.path = Path(path).resolve()
        if not initialize:
            return
        with closing(self._connect()) as db:
            if db.execute("PRAGMA journal_mode=WAL").fetchone()[0] != "wal":
                raise RuntimeError("SQLite could not enable WAL mode")
            states = ", ".join(f"'{state.value}'" for state in State)
            db.executescript(f"""
                CREATE TABLE IF NOT EXISTS operations (
                    operation_key TEXT PRIMARY KEY,
                    request_sha256 TEXT NOT NULL,
                    state TEXT NOT NULL CHECK (state IN ({states})),
                    revision INTEGER NOT NULL,
                    cancel_requested INTEGER NOT NULL CHECK (cancel_requested IN (0, 1)),
                    publish_pending INTEGER NOT NULL CHECK (publish_pending IN (0, 1))
                );
                CREATE TABLE IF NOT EXISTS events (
                    operation_key TEXT NOT NULL REFERENCES operations(operation_key),
                    revision INTEGER NOT NULL,
                    previous_state TEXT,
                    state TEXT NOT NULL,
                    action TEXT NOT NULL,
                    evidence TEXT NOT NULL,
                    utc TEXT NOT NULL DEFAULT (strftime('%Y-%m-%dT%H:%M:%fZ', 'now')),
                    PRIMARY KEY (operation_key, revision)
                );
            """)

    def _connect(self):
        db = sqlite3.connect(self.path, timeout=5)
        db.row_factory = sqlite3.Row
        db.execute("PRAGMA foreign_keys=ON")
        db.execute("PRAGMA synchronous=FULL")
        return db

    @contextmanager
    def _write(self):
        with closing(self._connect()) as db, db:
            db.execute("BEGIN IMMEDIATE")
            yield db

    @staticmethod
    def _get(db, key: str) -> Operation | None:
        row = db.execute("SELECT * FROM operations WHERE operation_key=?", (key,)).fetchone()
        if row is None:
            return None
        return Operation(
            row["operation_key"], row["request_sha256"], State(row["state"]), row["revision"],
            bool(row["cancel_requested"]), bool(row["publish_pending"]),
        )

    @staticmethod
    def _event(db, operation, previous, action, evidence):
        db.execute(
            """INSERT INTO events (operation_key, revision, previous_state, state, action, evidence)
               VALUES (?, ?, ?, ?, ?, ?)""",
            (operation.operation_key, operation.revision, previous, operation.state, action, evidence),
        )

    def _update(self, db, current, state, action, evidence, *, cancel=None, pending=False):
        operation = Operation(
            current.operation_key, current.request_sha256, state, current.revision + 1,
            current.cancel_requested if cancel is None else cancel, pending,
        )
        db.execute(
            """UPDATE operations SET state=?, revision=?, cancel_requested=?, publish_pending=?
               WHERE operation_key=?""",
            (state, operation.revision, operation.cancel_requested, pending, current.operation_key),
        )
        self._event(db, operation, current.state, action, evidence)
        return operation

    def _require_current(self, db, operation):
        if self._get(db, operation.operation_key) != operation:
            raise LedgerConflict(f"Operation revision changed: {operation.operation_key}")

    def get(self, operation_key: str) -> Operation | None:
        with closing(self._connect()) as db:
            return self._get(db, operation_key)

    def history(self, operation_key: str, *, offset=0, limit=None) -> list[dict]:
        with closing(self._connect()) as db:
            rows = db.execute(
                "SELECT * FROM events WHERE operation_key=? ORDER BY revision LIMIT ? OFFSET ?",
                (operation_key, -1 if limit is None else limit, offset),
            )
            return [dict(row) | {"evidence": json.loads(row["evidence"])} for row in rows]

    def accept(self, operation_key: str, request) -> Operation:
        if not isinstance(operation_key, str) or not operation_key.strip():
            raise ValueError("operation_key must be a nonempty string")
        digest = request_digest(request)
        with self._write() as db:
            current = self._get(db, operation_key)
            if current is not None:
                if current.request_sha256 != digest:
                    raise LedgerConflict(f"operation_key is already bound to another request: {operation_key}")
                return current
            operation = Operation(operation_key, digest, State.ACCEPTED, 0, False, False)
            db.execute(
                "INSERT INTO operations VALUES (?, ?, ?, 0, 0, 0)",
                (operation_key, digest, operation.state),
            )
            self._event(db, operation, None, "accept", "null")
            return operation

    def advance(self, operation: Operation, state: State, *, evidence=None) -> Operation:
        state = State(state)
        with self._write() as db:
            self._require_current(db, operation)
            if state == State.NEEDS_RECONCILE and operation.state in _ACTIVE:
                return self._update(db, operation, state, "uncertain", canonical_json(evidence))
            if operation.cancel_requested or operation.publish_pending or _NEXT.get(operation.state) != state:
                raise InvalidTransition(f"{operation.state} cannot advance to {state}")
            return self._update(db, operation, state, "advance", canonical_json(evidence))

    def cancel(self, operation_key: str) -> CancelResult:
        with self._write() as db:
            current = self._get(db, operation_key)
            if current is None:
                raise KeyError(operation_key)
            if current.state == State.PUBLISHED:
                return CancelResult.TOO_LATE
            if current.state == State.ACCEPTED:
                self._update(db, current, State.CANCELLED, "cancel", "null", cancel=True)
                return CancelResult.CANCELLED
            if current.state == State.CANCELLED:
                return CancelResult.CANCELLED
            if current.state == State.APPLYING:
                if not current.cancel_requested:
                    self._update(db, current, current.state, "request_cancel", "null", cancel=True)
                return CancelResult.REQUESTED
            if not current.cancel_requested:
                self._update(db, current, State.NEEDS_RECONCILE, "request_cancel", "null", cancel=True)
            return CancelResult.RECONCILE_REQUIRED

    def checkpoint(self, operation_key: str, evidence: dict) -> Operation:
        """Record a verified, private candidate before starting another unit of work."""
        encoded = canonical_json(evidence)
        with self._write() as db:
            current = self._get(db, operation_key)
            if current is None or current.state != State.APPLYING or current.cancel_requested:
                raise InvalidTransition("Checkpoint requires an active job without a cancellation request")
            return self._update(db, current, State.APPLYING, "checkpoint", encoded)

    def reconcile(self, operation: Operation, outcome: State, *, evidence: dict) -> Operation:
        """Record a checked outcome after interruption or completed cancellation cleanup."""
        outcome = State(outcome)
        if not isinstance(evidence, dict) or not evidence:
            raise ValueError("Reconciliation requires nonempty evidence")
        with self._write() as db:
            self._require_current(db, operation)
            eligible = operation.state == State.NEEDS_RECONCILE or operation.publish_pending
            if operation.state == State.APPLYING and operation.cancel_requested:
                eligible = outcome == State.CANCELLED
            allowed = {State.CANCELLED, State.PUBLISHED} if operation.cancel_requested else {
                State.ACCEPTED, State.STAGED, State.VERIFIED, State.PUBLISHED,
            }
            if not eligible or outcome not in allowed:
                raise InvalidTransition(f"{operation.state} cannot reconcile to {outcome}")
            return self._update(db, operation, outcome, "reconcile", canonical_json(evidence))

    def publish(self, operation: Operation, commit: Callable[[], None], *, evidence=None) -> Operation:
        """Journal intent, then serialize a short atomic file commit against cancellation.

        A crash after the intent leaves a pending record, even if the filesystem write
        happened before the SQLite commit. The caller must check disk before retrying.
        """
        encoded = canonical_json(evidence)
        with self._write() as db:
            self._require_current(db, operation)
            if operation.state != State.VERIFIED or operation.cancel_requested or operation.publish_pending:
                raise InvalidTransition("Publish requires a verified operation without pending work")
            pending = self._update(db, operation, State.VERIFIED, "begin_publish", encoded, pending=True)

        failure = None
        with self._write() as db:
            self._require_current(db, pending)
            try:
                commit()
            except Exception as error:
                failure = error
                self._update(db, pending, State.NEEDS_RECONCILE, "publish_error",
                             canonical_json({"error_type": type(error).__name__}))
            else:
                return self._update(db, pending, State.PUBLISHED, "published", encoded)
        raise failure
