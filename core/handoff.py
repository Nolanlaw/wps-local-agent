# SPDX-License-Identifier: Apache-2.0
"""Bind a plan to local files, stage its outputs, and journal their publication."""

from contextlib import contextmanager
from dataclasses import asdict, dataclass, replace
from hashlib import sha256
import os
import json
from pathlib import Path
import shutil
from tempfile import mkdtemp
from zipfile import ZipFile

from PIL import Image

from core._package import members, read_xml
from core.package_edit import main_part
from core.session import HostToken, SessionConflict, SessionGuard, disk_token
from core.wal import Ledger, LedgerConflict, State, canonical_json
from verify.ofd_inspector import inspect_ofd


STATE_DIRECTORY = ".wps-core-state"


class PlanFailure(RuntimeError):
    def __init__(self, code, message, **detail):
        super().__init__(message)
        self.code, self.detail = code, detail

    def report(self):
        return {"ok": False, "code": self.code, "message": str(self), **self.detail}


class FileScope:
    def __init__(self, root):
        self.root = Path(root).resolve(strict=True)
        if not self.root.is_dir() or str(self.root).startswith("\\\\"):
            raise ValueError("The WPS core root must be a local directory")

    def path(self, value, *, exists=True):
        supplied = Path(value)
        if (supplied.drive and not supplied.is_absolute()) or str(supplied).startswith("\\\\"):
            raise ValueError("Use local paths rooted in the configured working directory")
        path = supplied if supplied.is_absolute() else self.root / supplied
        try:
            relative = path.relative_to(self.root)
        except ValueError as error:
            raise ValueError("Path is outside the configured working directory") from error
        if not relative.parts or relative.parts[0].casefold() == STATE_DIRECTORY.casefold():
            raise ValueError("Use a document or data file inside the working directory")
        present = self.root
        for component in relative.parts:
            if component == ".." or ":" in component or component.rstrip(" .") != component:
                raise ValueError("Path contains an unsupported component")
            present = present / component
            if _redirected(present):
                raise ValueError("A path may not traverse a link or junction")
        if not present.parent.is_dir():
            raise ValueError(f"Parent directory does not exist for {relative}")
        if exists and not present.is_file():
            raise FileNotFoundError(str(relative))
        return present


def _redirected(path):
    return path.is_symlink() or (hasattr(path, "is_junction") and path.is_junction())


@dataclass(frozen=True)
class _Action:
    name: str
    params: object
    route: object
    records: tuple = ()
    prepared_destinations: tuple[Path, ...] = ()

    @property
    def destinations(self):
        if self.route.read_only:
            return ()
        if self.name == "writer.mail_merge_batch":
            return self.prepared_destinations
        return list(self.params.outputs.values()) if hasattr(self.params, "outputs") else [self.params.output]

    def run(self, resolve_input, resolve_output, context):
        def remap(value, resolve):
            if isinstance(value, Path):
                return resolve(value)
            if isinstance(value, list):
                return [remap(item, resolve) for item in value]
            if isinstance(value, tuple):
                return tuple(remap(item, resolve) for item in value)
            if isinstance(value, dict):
                return {key: remap(item, resolve) for key, item in value.items()}
            return value

        params = self.params.model_dump(mode="python")
        for key, value in params.items():
            if key != "output_dir":
                params[key] = remap(value, resolve_output if key in {"output", "outputs"} else resolve_input)
        typed = self.route.schema.model_validate(params)
        return self.route.perform(typed, context) if self.route.context else self.route.perform(typed)


def _action(item):
    from ir.op_catalog import bind

    name, route, params = bind(item.op, item.params)
    return _Action(name, params, route)


@dataclass(frozen=True)
class _Context:
    et_profile: object
    check_cancel: object
    resolve_output: object = None
    checkpoint_read: object = None
    checkpoint_save: object = None
    records: tuple = ()
    destinations: tuple = ()


@contextmanager
def _job_lock(path):
    if _redirected(path):
        raise PlanFailure("INVALID_STATE_PATH", "The job lock is redirected")
    with path.open("a+b") as handle:
        handle.seek(0)
        if os.name == "nt":
            import msvcrt

            try:
                msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            except OSError as error:
                raise PlanFailure("JOB_RUNNING", "This operation key already has a running job") from error
            try:
                yield
            finally:
                handle.seek(0)
                msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
        else:
            import fcntl

            try:
                fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            except BlockingIOError as error:
                raise PlanFailure("JOB_RUNNING", "This operation key already has a running job") from error
            yield


def _artifact(path):
    kind = path.suffix.lower()
    if kind in {".docx", ".docm", ".xlsx", ".xlsm", ".pptx", ".pptm"}:
        with ZipFile(path) as archive:
            members(archive, case_insensitive=True)
            if archive.testzip() is not None:
                raise ValueError("The generated OPC package failed its CRC check")
            read_xml(archive, main_part(archive))
    elif kind == ".ofd":
        if not inspect_ofd(path)["structural_valid"]:
            raise ValueError("The generated OFD failed structural verification")
    elif kind == ".png":
        with Image.open(path) as image:
            if image.format != "PNG":
                raise ValueError("The generated image is not a PNG")
            image.verify()
    elif kind == ".pdf":
        with path.open("rb") as handle:
            if handle.read(5) != b"%PDF-":
                raise ValueError("The generated file is not a PDF")
    elif kind == ".md":
        try:
            path.read_text(encoding="utf-8-sig")
        except UnicodeError:
            path.read_text(encoding="utf-16")
    elif kind == ".json":
        data = json.loads(path.read_text(encoding="utf-8"))
        if data.get("schema") != "handoff.manifest.v1" or not isinstance(data.get("artifacts"), list):
            raise ValueError("The handoff manifest failed its schema check")
    else:
        raise ValueError(f"Unexpected output type: {path.suffix}")
    return disk_token(path, flush=True)


class Handoff:
    def __init__(self, root):
        self.scope = FileScope(root)
        self.state = self.scope.root / STATE_DIRECTORY
        self.database = self.state / "operations.sqlite"

    def _ledger(self, create):
        if _redirected(self.state) or _redirected(self.database):
            raise PlanFailure("INVALID_STATE_PATH", "The plan state path is redirected")
        if create:
            self.state.mkdir(exist_ok=True)
        elif not self.database.is_file():
            raise PlanFailure("JOB_NOT_FOUND", "The core journal contains no jobs")
        return Ledger(self.database, initialize=create)

    def status(self, key, *, offset=0, limit=50, artifact_offset=0, artifact_limit=100):
        if offset < 0 or artifact_offset < 0 or not 1 <= limit <= 200 or not 1 <= artifact_limit <= 200:
            raise ValueError("Use nonnegative offsets and limits between 1 and 200")
        ledger = self._ledger(False)
        current = ledger.get(key)
        if current is None:
            raise PlanFailure("JOB_NOT_FOUND", f"Unknown operation key: {key}")
        total = current.revision + 1
        history = ledger.history(key, offset=offset, limit=min(limit, max(0, total - offset)))
        for event in history:
            evidence = event["evidence"]
            if isinstance(evidence, dict) and len(evidence.get("artifacts", ())) > 200:
                evidence["artifact_count"] = len(evidence["artifacts"])
                evidence["artifacts"] = evidence["artifacts"][:200]
        manifest = self._pending_manifest(ledger, key) if current.state == State.PUBLISHED else None
        return {**asdict(current), "history": history, "history_total": total,
                "history_next_offset": offset + limit if offset + limit < total else None,
                **self._artifact_page(manifest, artifact_offset, artifact_limit)}

    def cancel(self, key):
        ledger = self._ledger(False)
        try:
            result = ledger.cancel(key)
        except KeyError as error:
            raise PlanFailure("JOB_NOT_FOUND", f"Unknown operation key: {key}") from error
        return {"operation_key": key, "result": result, "state": ledger.get(key).state}

    def _relative(self, path):
        return path.relative_to(self.scope.root).as_posix()

    def et_profile(self):
        from core.capability_profile import ProfileStore
        from core.native_host import installed_wps

        found = installed_wps("et")
        if found is None:
            return None, None
        _, build = found
        directory = self.state / "profiles"
        if _redirected(self.state) or _redirected(directory) or _redirected(directory / f"{build}.json"):
            raise PlanFailure("INVALID_STATE_PATH", "The ET capability profile path is redirected")
        return build, ProfileStore(directory).load(build)

    def read(self, item):
        action = _action(item)
        if not action.route.read_only:
            raise ValueError("Writes require a plan and an operation key")
        tokens = {}

        def resolve(value):
            path = self.scope.path(value)
            if path not in tokens:
                tokens[path] = disk_token(path)
            return path

        report = action.run(resolve, None, _Context(self.et_profile, lambda: None))
        if any(disk_token(path) != token for path, token in tokens.items()):
            raise SessionConflict("An input changed during readback")
        return report

    def _prepare(self, actions):
        from writer.collaboration import merge_names, merge_records

        prepared, tokens = [], {}
        for action in actions:
            if action.name == "writer.mail_merge_batch":
                params = action.params
                data = self.scope.path(params.data)
                token = disk_token(data)
                records = tuple(merge_records(data, max_records=params.max_records))
                if disk_token(data) != token:
                    raise SessionConflict("The mail merge data changed during preparation")
                if data in tokens and tokens[data] != token:
                    raise SessionConflict("A shared mail merge data file changed during preparation")
                tokens[data] = token
                files = merge_names(params.source, params.prefix, len(records))
                action = replace(action, records=records,
                                 prepared_destinations=tuple(params.output_dir / filename for filename in files))
            prepared.append(action)
        return prepared, tokens

    def apply(self, plan):
        actions = [_action(item) for item in plan.operations]
        checkpoints = plan.checkpoints or any(action.name == "writer.mail_merge_batch" for action in actions)
        manifest_path = None
        if plan.handoff_manifest is not None:
            manifest_path = self.scope.path(plan.handoff_manifest, exists=False)
            if manifest_path.name != "handoff.manifest.v1.json":
                raise ValueError("Name the requested output handoff.manifest.v1.json")
        ledger = self._ledger(True)
        key = plan.operation_key
        lockname = sha256(key.encode("utf-8")).hexdigest() + ".lock"
        with _job_lock(self.state / lockname):
            previous = ledger.get(key)
            if previous is None and plan.expected_revision not in (None, 0):
                raise LedgerConflict("A new job starts at revision 0")
            current = ledger.accept(key, plan.intent())
            if current.state not in {State.PUBLISHED, State.CANCELLED} and plan.expected_revision not in (None, current.revision):
                raise LedgerConflict(f"Expected job revision {plan.expected_revision}, found {current.revision}")
            if current.state == State.CANCELLED:
                return self._result(current, None, replay=True)
            pending = self._pending_manifest(ledger, key)
            if pending is not None:
                targets = [self.scope.path(item["path"], exists=False) for item in pending["artifacts"]]
                _, result = self._recover(ledger, current, targets)
                return result
            actions, inputs = self._prepare(actions)
            targets = [self.scope.path(path, exists=False) for action in actions for path in action.destinations]
            if manifest_path is not None:
                targets.append(manifest_path)
            if len(set(targets)) != len(targets):
                raise ValueError("Use a distinct new output path for each plan artifact")
            resume = None
            if current.state != State.ACCEPTED:
                if checkpoints and not current.cancel_requested and not any(target.exists() for target in targets):
                    resume = self._resume(ledger, key, targets, inputs)
                current, completed = self._recover(ledger, current, targets, keep_stage=resume is not None)
                if completed is not None:
                    return completed
            return self._stage(ledger, current, actions, targets, inputs=inputs, checkpoints=checkpoints,
                               resume=resume, manifest_path=manifest_path)

    def _stage(self, ledger, current, actions, targets, *, inputs, checkpoints, resume, manifest_path):
        key = current.operation_key
        stage, saved, prior_inputs = resume or (Path(mkdtemp(prefix="stage-", dir=self.state)), {}, {})
        staged = {target: stage / f"{index}{target.suffix.lower()}" for index, target in enumerate(targets)}
        guard = SessionGuard(lambda: HostToken(str(self.scope.root), 0, False))
        tokens, input_tokens, used_outputs, results = {}, {**prior_inputs, **inputs}, set(), []

        def resolve_input(request):
            path = self.scope.path(request, exists=False)
            if path in used_outputs:
                return staged[path]
            if path in staged:
                raise ValueError("A plan may only consume an output from an earlier operation")
            if path not in input_tokens:
                input_tokens[path] = disk_token(self.scope.path(path))
            return path

        def resolve_output(request):
            return staged[self.scope.path(request, exists=False)]

        def save(step, unit, artifacts, result):
            if checkpoints:
                ledger.checkpoint(key, {"stage": stage.name, "step": step, "unit": unit,
                                       "outputs": {path.name: _artifact(path).sha256 for path in artifacts},
                                       "inputs": {self._relative(path): token.sha256 for path, token in input_tokens.items()},
                                       "result": result})

        try:
            current = ledger.advance(current, State.APPLYING, evidence={"stage": stage.name})
            for target in targets:
                token = guard.capture(target)
                if token.disk is not None:
                    raise FileExistsError(f"Use a new output file: {self._relative(target)}")
                tokens[target] = token
            for step, action in enumerate(actions):
                self._check_cancel(ledger, key)
                previous = saved.get((step, 0))
                if previous is None:
                    def read_unit(unit, path):
                        record = saved.get((step, unit))
                        return record["result"] if record and path.name in record["outputs"] else None

                    context = _Context(self.et_profile, lambda: self._check_cancel(ledger, key), resolve_output,
                                       read_unit, lambda unit, path, result: save(step, unit, [path], result),
                                       action.records, tuple(action.destinations))
                    result = action.run(resolve_input, resolve_output, context)
                    save(step, 0, [resolve_output(item) for item in action.destinations], result)
                else:
                    result = previous["result"]
                used_outputs.update(self.scope.path(path, exists=False) for path in action.destinations)
                results.append({"op": action.name, "result": result})
            self._check_cancel(ledger, key)
            candidate_tokens = {target: _artifact(path) for target, path in staged.items() if target != manifest_path}
            manifest = {
                "stage": stage.name,
                "artifacts": [{"path": self._relative(target), "candidate": token.path.name,
                               "sha256": token.sha256} for target, token in candidate_tokens.items()],
                "inputs": {self._relative(path): token.sha256 for path, token in input_tokens.items()},
                "operations": results,
            }
            if manifest_path is not None:
                payload = {"schema": "handoff.manifest.v1", "operation_key": key,
                           "artifacts": [{k: item[k] for k in ("path", "sha256")} for item in manifest["artifacts"]],
                           "inputs": manifest["inputs"], "operations": results}
                path = staged[manifest_path]
                path.write_text(canonical_json(payload) + "\n", encoding="utf-8")
                token = candidate_tokens[manifest_path] = _artifact(path)
                manifest["artifacts"].append({"path": self._relative(manifest_path), "candidate": token.path.name,
                                              "sha256": token.sha256})
            current = ledger.get(key)
            current = ledger.advance(current, State.STAGED, evidence=manifest)
            self._check_inputs(manifest, input_tokens)
            for target, token in tokens.items():
                guard.check(token)
            self._check_cancel(ledger, key)
            current = ledger.advance(current, State.VERIFIED, evidence=manifest)

            def publish():
                self._check_inputs(manifest, input_tokens)
                for target, token in tokens.items():
                    guard.check(token)
                for target, candidate in candidate_tokens.items():
                    guard.publish(candidate, tokens[target])

            current = ledger.publish(current, publish, evidence=manifest)
        except Exception as error:
            if not self._pending_manifest(ledger, key):
                latest = ledger.get(key)
                retained = checkpoints and not latest.cancel_requested and any(
                    event["action"] == "checkpoint" and event["evidence"]["stage"] == stage.name
                    for event in ledger.history(key))
                if not retained:
                    self._discard_stage(stage.name)
                if latest.state == State.CANCELLED:
                    return self._result(latest, None)
                if latest.cancel_requested and latest.state in {State.APPLYING, State.NEEDS_RECONCILE}:
                    latest = ledger.reconcile(latest, State.CANCELLED, evidence={"stage_discarded": True})
                    return self._result(latest, None)
                if latest.state in {State.APPLYING, State.STAGED, State.VERIFIED}:
                    ledger.advance(latest, State.NEEDS_RECONCILE,
                                   evidence={"stage_discarded": not retained, "failure_type": type(error).__name__})
            raise
        self._discard_stage(stage.name)
        return self._result(current, manifest)

    def _resume(self, ledger, key, targets, inputs):
        events = ledger.history(key)
        latest = next((event["evidence"] for event in reversed(events)
                       if event["action"] == "advance" and event["state"] == State.APPLYING), None)
        if latest is None:
            return None
        stage = self._stage_path(latest["stage"])
        if not stage.is_dir():
            return None
        records = {(entry["step"], entry["unit"]): entry for event in events if event["action"] == "checkpoint"
                   and (entry := event["evidence"])["stage"] == stage.name}
        if not records:
            return None
        paths = {f"{index}{target.suffix.lower()}" for index, target in enumerate(targets)}
        candidates, expected_inputs = {}, {}
        try:
            for entry in records.values():
                expected_inputs.update(entry["inputs"])
                candidates.update(entry["outputs"])
            if candidates.keys() - paths:
                return None
            for filename, checksum in candidates.items():
                path = stage / filename
                if _redirected(path) or disk_token(path).sha256 != checksum:
                    return None
            tokens = {}
            for name, expected in expected_inputs.items():
                target = self.scope.path(name)
                token = tokens[target] = disk_token(target)
                if token.sha256 != expected or (target in inputs and inputs[target] != token):
                    return None
            for filename in paths - candidates.keys():
                path = stage / filename
                if _redirected(path):
                    return None
                path.unlink(missing_ok=True)
        except (OSError, SessionConflict):
            return None
        return stage, records, tokens

    @staticmethod
    def _check_cancel(ledger, key):
        if ledger.get(key).cancel_requested:
            raise PlanFailure("CANCEL_REQUESTED", "The plan has a cancellation request")

    def _check_inputs(self, manifest, tokens=None):
        for relative, checksum in manifest["inputs"].items():
            path = self.scope.path(relative)
            current = disk_token(path)
            if current.sha256 != checksum or (tokens is not None and current != tokens[path]):
                raise SessionConflict(f"Input changed while processing: {relative}")

    @staticmethod
    def _pending_manifest(ledger, key):
        for event in reversed(ledger.history(key)):
            if event["action"] in {"begin_publish", "published"}:
                return event["evidence"]
            if event["state"] == State.APPLYING and event["action"] == "advance":
                break
        return None

    def _recover(self, ledger, current, targets, *, keep_stage=False):
        key = current.operation_key
        if current.state == State.CANCELLED:
            return current, self._result(current, None, replay=True)
        manifest = self._pending_manifest(ledger, key)
        if manifest is None:
            if any(path.exists() for path in targets):
                raise PlanFailure("OUTPUT_CONFLICT", "An output path became occupied before publication", operation_key=key)
            for event in reversed(ledger.history(key)):
                evidence = event["evidence"] or {}
                if "stage" in evidence:
                    if not keep_stage:
                        self._discard_stage(evidence["stage"])
                    break
            if current.state not in {State.NEEDS_RECONCILE, State.PUBLISHED}:
                current = ledger.advance(current, State.NEEDS_RECONCILE, evidence={"no_publish_intent": True})
            outcome = State.CANCELLED if current.cancel_requested else State.ACCEPTED
            current = ledger.reconcile(current, outcome, evidence={"output_paths_absent": True})
            return current, self._result(current, None, replay=True) if outcome == State.CANCELLED else None
        if {self.scope.path(item["path"], exists=False) for item in manifest["artifacts"]} != set(targets):
            raise PlanFailure("RECONCILE_REQUIRED", "Recorded output paths differ from the request", operation_key=key)
        missing = self._published_state(manifest)
        if not missing:
            if current.state != State.PUBLISHED:
                if not current.publish_pending and current.state != State.NEEDS_RECONCILE:
                    current = ledger.advance(current, State.NEEDS_RECONCILE, evidence={"outputs_observed": True})
                current = ledger.reconcile(current, State.PUBLISHED, evidence={"verified_output_hashes": True})
            self._discard_stage(manifest["stage"])
            return current, self._result(current, manifest, replay=True)
        if current.state == State.PUBLISHED:
            raise PlanFailure("PUBLISHED_OUTPUT_MISSING", "A previously published file is missing", operation_key=key,
                              missing=[item["path"] for item in missing])
        if current.cancel_requested:
            if len(missing) != len(manifest["artifacts"]):
                raise PlanFailure("RECONCILE_REQUIRED", "Only part of the plan was published before cancellation",
                                  operation_key=key, remaining=[item["path"] for item in missing])
            current = ledger.reconcile(current, State.CANCELLED, evidence={"output_paths_absent": True})
            self._discard_stage(manifest["stage"])
            return current, self._result(current, None, replay=True)
        self._check_inputs(manifest)
        guard = SessionGuard(lambda: HostToken(str(self.scope.root), 0, False))
        stage = self._stage_path(manifest["stage"])
        commits = []
        for item in missing:
            path = self.scope.path(item["path"], exists=False)
            candidate = stage / Path(item["candidate"]).name
            if candidate.parent != stage or not candidate.is_file() or _redirected(candidate):
                raise PlanFailure("RECONCILE_REQUIRED", "A missing output has no verified staged file", path=item["path"])
            token = disk_token(candidate)
            if token.sha256 != item["sha256"]:
                raise PlanFailure("RECONCILE_REQUIRED", "A staged file changed after preparation", path=item["path"])
            expected = guard.capture(path)
            if expected.disk is not None:
                raise SessionConflict(f"A destination changed during reconciliation: {item['path']}")
            commits.append((token, expected))
        if current.state != State.VERIFIED or current.publish_pending:
            current = ledger.reconcile(current, State.VERIFIED, evidence={"remaining": [i["path"] for i in missing]})

        def publish():
            self._check_inputs(manifest)
            if self._published_state(manifest) != missing:
                raise SessionConflict("Published artifacts changed during reconciliation")
            for token, expected in commits:
                guard.publish(token, expected)

        current = ledger.publish(current, publish, evidence=manifest)
        self._discard_stage(manifest["stage"])
        return current, self._result(current, manifest, replay=True)

    def _published_state(self, manifest):
        missing = []
        for item in manifest["artifacts"]:
            target = self.scope.path(item["path"], exists=False)
            if not target.exists():
                missing.append(item)
            elif disk_token(target).sha256 != item["sha256"]:
                raise PlanFailure("OUTPUT_CONFLICT", "A destination contains different bytes",
                                  path=item["path"])
        return missing

    def _stage_path(self, name):
        if not name.startswith("stage-") or name != Path(name).name:
            raise ValueError("Invalid staging directory")
        stage = self.state / name
        if _redirected(stage) or stage.resolve().parent != self.state:
            raise ValueError("Staging directory was redirected")
        return stage

    def _discard_stage(self, name):
        stage = self._stage_path(name)
        if stage.is_dir():
            shutil.rmtree(stage)

    @staticmethod
    def _artifact_page(manifest, offset, limit):
        artifacts = (manifest or {}).get("artifacts", [])
        return {"artifacts": [{k: item[k] for k in ("path", "sha256")} for item in artifacts[offset:offset + limit]],
                "artifact_count": len(artifacts),
                "artifact_next_offset": offset + limit if offset + limit < len(artifacts) else None}

    @staticmethod
    def _result(operation, manifest, replay=False):
        return {"ok": operation.state == State.PUBLISHED, "operation_key": operation.operation_key,
                "state": operation.state, "revision": operation.revision, "idempotent_replay": replay,
                **Handoff._artifact_page(manifest, 0, 200), "operations": (manifest or {}).get("operations", [])}
