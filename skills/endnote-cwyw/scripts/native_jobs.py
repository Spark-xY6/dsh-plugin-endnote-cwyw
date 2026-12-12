"""Persistent JSON/stdio MCP interface to isolated native format and import jobs.

No arbitrary commands and no retry of interrupted native writes. Formatting and the
existing bibliographic importer share one durable queue, input freeze and lease.
Use one persistent state directory across clients.
"""
from __future__ import annotations

import argparse
from contextlib import contextmanager, nullcontext
import json
import os
from pathlib import Path
import sqlite3
import subprocess
import sys
import threading
import time
import uuid

from native_session import NativeMutex, desktop_state, digest, probe, state_root, write_json

TERMINAL = {"succeeded", "failed_preflight", "cancelled", "reviewed"}
FORMAT_PARAMETERS = {"input", "output", "enl", "style", "expect_main", "expect_references", "expect_record_ids", "require_superscript", "timeout", "style_route"}
IMPORT_PARAMETERS = {"project_config", "manifest", "output_dir", "timeout"}


def prepare_import(parameters: dict, *, lock: bool = True) -> dict:
    """Validate and freeze the existing bibliography plan without starting Office."""
    if not isinstance(parameters, dict) or set(parameters) - IMPORT_PARAMETERS:
        raise ValueError("Only documented import parameters are accepted")
    params = dict(parameters)
    for key in ("project_config", "manifest", "output_dir"):
        if not isinstance(params.get(key), str) or not Path(params[key]).is_absolute():
            raise ValueError(f"{key} requires an absolute path")
        params[key] = str(Path(params[key]).resolve())
    timeout = params.setdefault("timeout", 300)
    if type(timeout) not in (int, float) or not 5 <= timeout <= 1800:
        raise ValueError("timeout must be between 5 and 1800 seconds")
    output = Path(params["output_dir"])
    if not output.parent.is_dir():
        raise ValueError("Create the import output parent directory first")

    import bibliography_batch as batch
    import library_registry as registry

    config_path = Path(params["project_config"]).resolve(strict=True)
    manifest_path = Path(params["manifest"]).resolve(strict=True)
    if config_path.suffix.lower() != ".json" or manifest_path.suffix.lower() != ".json":
        raise ValueError("project_config and manifest must be JSON files")
    config_hash = digest(config_path)
    config = registry.load_config(config_path)
    if digest(config_path) != config_hash:
        raise RuntimeError("Project config changed while it was being read")
    configured_index = Path(config["index_dir"]).resolve()
    output = Path(batch.work_path(output))
    params["output_dir"] = str(output)
    guard = registry.locked(configured_index) if lock else nullcontext()
    with guard:
        # Lock the configured index, then bind the plan to the identical config bytes.
        if digest(config_path) != config_hash:
            raise ValueError("Project config changed while the registry lock was acquired")
        config = registry.load_config(config_path)
        if Path(config["index_dir"]).resolve() != configured_index or digest(config_path) != config_hash:
            raise ValueError("Project config/index binding changed; no import plan was accepted")
        plan, batch_data, _ = batch.import_plan(config, manifest_path)
        expected_hashes = {
            str(config_path): config_hash,
            str(manifest_path): plan["manifest_sha256"],
            str(Path(plan["source"]["enl"]).resolve()): plan["source"]["enl_sha256"],
            str(Path(plan["source"]["database"]).resolve()): plan["source"]["database_sha256"],
        }
        for name, wanted in plan["protected_hashes"].items():
            resolved = str(Path(name).resolve())
            if resolved == str(config_path) and str(wanted).casefold() != config_hash.casefold():
                raise ValueError("Import plan used a different project config version")
            expected_hashes[resolved] = wanted
        expected_hashes[str(config_path)] = config_hash
        for name, wanted in batch_data["artifacts"].items():
            artifact = (manifest_path.parent / name).resolve(strict=True)
            if artifact.parent != manifest_path.parent:
                raise ValueError("Batch artifact escaped its manifest directory")
            expected_hashes[str(artifact)] = wanted
        data_root = Path(plan["source"]["database"]).resolve().parents[1]
        data_tree_sha256 = batch.tree_digest(data_root)
        frozen_hashes = {}
        for name, wanted in expected_hashes.items():
            actual = digest(Path(name))
            if actual.casefold() != str(wanted).casefold():
                raise ValueError(f"Frozen import input changed: {name}")
            frozen_hashes[name] = actual
        if batch.tree_digest(data_root) != data_tree_sha256:
            raise ValueError("Canonical .Data tree changed while its files were being frozen")
        delta_enw_sha256 = batch.delta_enw_sha256(plan, batch_data)
    return {"kind": "import", "parameters": params, "plan": plan, "input_hashes": frozen_hashes,
            "canonical_data_tree_sha256": data_tree_sha256, "delta_enw_sha256": delta_enw_sha256}


def import_candidate_binding(payload: dict, candidate: dict) -> dict:
    """Validate every frozen-plan, readback and input/record binding or raise."""
    import bibliography_batch as batch

    batch.verify_seal(candidate)
    plan = payload["plan"]
    if candidate.get("plan") != plan or candidate.get("status") != "CANDIDATE_IMPORTED_REVIEW_REQUIRED":
        raise ValueError("Candidate plan/status does not match the frozen import")
    if candidate.get("master_published") is not False:
        raise ValueError("A queued import must never publish the permanent master")
    if candidate.get("native_reopen") != "UNVERIFIED" or candidate.get("word_refresh") != "NOT_RUN":
        raise ValueError("Candidate overstates native reopen or Word refresh")
    native = candidate.get("native_result", {})
    if native.get("status") != "PASS":
        raise ValueError("Native importer did not return PASS")
    output_dir = Path(payload["parameters"]["output_dir"]).resolve()
    enl = Path(native.get("enl_path", "")).resolve()
    if not enl.is_absolute() or enl.parent != output_dir / "library" or not enl.is_file():
        raise ValueError("Candidate library escaped the frozen output directory")
    database = enl.with_suffix(".Data") / "sdb/sdb.eni"
    if not database.is_file():
        raise ValueError("Candidate database is missing")
    new_ids = native.get("new_record_ids")
    if (not isinstance(new_ids, list) or any(type(rid) is not int or rid < 1 for rid in new_ids)
            or len(set(new_ids)) != len(new_ids)):
        raise ValueError("Invalid or duplicate new EndNote record IDs")
    before_count, after_count = native.get("before_active_count"), native.get("after_active_count")
    if type(before_count) is not int or type(after_count) is not int:
        raise ValueError("Native active-record counts must be integers")
    dedup_before = plan["dedup_before"]
    if (before_count != dedup_before["active_count"] or len(new_ids) != plan["new_unique_count"]
            or after_count != before_count + len(new_ids)):
        raise ValueError("Absolute native counts do not match the frozen plan")
    if native.get("library_id") != dedup_before["library_id"]:
        raise ValueError("Candidate library identity differs from the frozen source")
    expected_source = plan["source"]
    source_signature = native.get("source_signature")
    if (not isinstance(source_signature, list) or len(source_signature) != 2
            or [str(v).casefold() for v in source_signature] != [expected_source["enl_sha256"].casefold(), expected_source["database_sha256"].casefold()]):
        raise ValueError("Candidate import is not bound to the frozen canonical source")

    aliases = plan["input_to_canonical"]
    canonical_ids = set(aliases.values())
    mapping = candidate.get("input_to_record_id", {})
    by_pdf = native.get("by_pdf_id", {})
    if set(mapping) != set(aliases) or set(by_pdf) != canonical_ids:
        raise ValueError("Input/canonical mapping does not cover exactly the frozen item sets")
    existing, pending = plan["existing"], set(plan["pending_item_ids"])
    assigned_new = {}
    for input_id, canonical_id in aliases.items():
        rid = mapping[input_id]
        if type(rid) is not int or rid < 1 or by_pdf[canonical_id].get("record_id") != rid:
            raise ValueError("Input mapping contains an invalid or inconsistent record ID")
        if canonical_id in existing:
            if rid != existing[canonical_id] or rid in new_ids or by_pdf[canonical_id].get("sync_status") != "reused_existing":
                raise ValueError("A reused input is not bound to its frozen existing record")
        elif canonical_id in pending:
            if rid not in new_ids or by_pdf[canonical_id].get("sync_status") != "newly_imported":
                raise ValueError("A pending input is not bound to a verified new record")
            if canonical_id in assigned_new and assigned_new[canonical_id] != rid:
                raise ValueError("Aliases of one canonical input map to different new records")
            assigned_new[canonical_id] = rid
        else:
            raise ValueError("Canonical input is absent from both existing and pending plans")
    if set(assigned_new) != pending or set(assigned_new.values()) != set(new_ids):
        raise ValueError("Pending inputs do not consume every new ID exactly once")

    import_info = native.get("import_info")
    if (new_ids and (not import_info or import_info.get("cleanly_closed") is not True)) or (not new_ids and import_info is not None):
        raise ValueError("Native import/close receipt does not match the new-record plan")
    readback_name = "after.eni" if new_ids else "before.eni"
    readback = (output_dir / "audit" / readback_name).resolve(strict=True)
    if Path(native.get("readback_snapshot_path", "")).resolve() != readback:
        raise ValueError("Metadata readback snapshot escaped the candidate audit directory")
    readback_sha256 = digest(readback)
    if (native.get("readback_snapshot_sha256", "").casefold() != readback_sha256
            or native.get("candidate_database_sha256", "").casefold() != readback_sha256
            or digest(database) != readback_sha256):
        raise ValueError("Live candidate DB is not the database that passed metadata readback")
    before = (output_dir / "audit/before.eni").resolve(strict=True)
    if (Path(native.get("before_snapshot_path", "")).resolve() != before
            or native.get("before_snapshot_sha256", "").casefold() != expected_source["database_sha256"].casefold()
            or digest(before).casefold() != expected_source["database_sha256"].casefold()):
        raise ValueError("Before snapshot is not bound to the frozen canonical database")
    if new_ids:
        delta = (output_dir / "audit/delta_import.enw").resolve(strict=True)
        if (Path(native.get("delta_enw_path", "")).resolve() != delta
                or native.get("delta_enw_sha256", "").casefold() != payload["delta_enw_sha256"].casefold()
                or digest(delta).casefold() != payload["delta_enw_sha256"].casefold()):
            raise ValueError("Native delta ENW on disk is not the frozen import byte stream")
    elif native.get("delta_enw_path") is not None or native.get("delta_enw_sha256") is not None:
        raise ValueError("Reuse-only candidate unexpectedly references a delta ENW")
    return {"enl": enl, "database": database, "readback": readback, "new_record_ids": new_ids}


def import_delivery_verified(payload: dict, receipt: dict, returncode: int) -> bool:
    """Independently bind the on-disk candidate receipt to its frozen job."""
    try:
        output_dir = Path(payload["parameters"]["output_dir"]).resolve()
        candidate_path = output_dir / "candidate-receipt.json"
        candidate = json.loads(candidate_path.read_text(encoding="utf-8"))
        binding = import_candidate_binding(payload, candidate)
        if receipt.get("master_published") is not False:
            return False
        if returncode != 0 or receipt.get("status") != "PASS" or receipt.get("result_status") != candidate["status"]:
            return False
        if (receipt.get("metadata_readback") != "PASS" or receipt.get("native_reopen") != candidate["native_reopen"]
                or receipt.get("word_refresh") != candidate["word_refresh"]):
            return False
        if Path(receipt.get("enl_path", "")).resolve() != binding["enl"] or receipt.get("new_record_ids") != binding["new_record_ids"]:
            return False
        return bool(
            digest(candidate_path) == receipt.get("candidate_receipt_sha256", "").lower()
            and digest(binding["enl"]) == receipt.get("library_sha256", "").lower()
            and digest(binding["database"]) == receipt.get("database_sha256", "").lower()
        )
    except (OSError, ValueError, TypeError, KeyError, json.JSONDecodeError):
        return False


class Jobs:
    def __init__(self):
        self.root = state_root()
        self.db = self.root / "jobs.sqlite3"
        with self.connect() as con:
            con.execute("CREATE TABLE IF NOT EXISTS jobs (id TEXT PRIMARY KEY, token TEXT UNIQUE NOT NULL, output TEXT UNIQUE NOT NULL, state TEXT NOT NULL, created REAL NOT NULL, updated REAL NOT NULL, payload TEXT NOT NULL, detail TEXT NOT NULL)")

    @contextmanager
    def connect(self):
        con = sqlite3.connect(self.db, timeout=10)
        con.row_factory = sqlite3.Row
        try:
            with con:
                yield con
        finally:
            con.close()

    def submit(self, parameters: dict) -> dict:
        if not isinstance(parameters, dict) or set(parameters) - FORMAT_PARAMETERS:
            raise ValueError("Only documented format parameters are accepted")
        params = dict(parameters)
        for key in ("input", "output", "enl"):
            if not isinstance(params.get(key), str) or not Path(params[key]).is_absolute():
                raise ValueError(f"{key} requires an absolute path")
            params[key] = str(Path(params[key]).resolve())
        source, output, library = (Path(params[k]) for k in ("input", "output", "enl"))
        database = library.with_suffix(".Data") / "sdb/sdb.eni"
        if source.suffix.lower() != ".docx" or library.suffix.lower() != ".enl" or output.suffix.lower() != ".docx":
            raise ValueError("Expected .docx input/output and an .enl library")
        if source == output or not source.is_file() or not library.is_file() or not database.is_file():
            raise ValueError("Missing input/library pair, or output equals input")
        if not output.parent.is_dir():
            raise ValueError("Create the output directory first")
        for key in ("expect_main", "expect_references"):
            if key in params and (type(params[key]) is not int or params[key] < 0):
                raise ValueError(f"{key} must be a nonnegative integer")
        if "require_superscript" in params and type(params["require_superscript"]) is not bool:
            raise ValueError("require_superscript must be boolean")
        if "style" in params and (not isinstance(params["style"], str) or not params["style"].strip()):
            raise ValueError("style must be a nonempty installed style name")
        if "expect_record_ids" in params and (not isinstance(params["expect_record_ids"], list) or not params["expect_record_ids"] or any(type(n) is not int or n < 1 for n in params["expect_record_ids"])):
            raise ValueError("expect_record_ids must be a nonempty array of positive integers")
        timeout = params.setdefault("timeout", 180)
        if type(timeout) not in (int, float) or not 5 <= timeout <= 1800:
            raise ValueError("timeout must be between 5 and 1800 seconds")
        if params.get("style_route", "auto") not in ("auto", "layout", "dialog"):
            raise ValueError("style_route must be auto, layout or dialog")
        payload = {"kind": "format", "parameters": params, "source_sha256": digest(source), "library_sha256": digest(library), "database_sha256": digest(database)}
        return self._store(payload, output)

    def submit_import(self, parameters: dict) -> dict:
        payload = prepare_import(parameters)
        return self._store(payload, Path(payload["parameters"]["output_dir"]))

    def _store(self, payload: dict, output: Path) -> dict:
        encoded = json.dumps(payload, sort_keys=True, ensure_ascii=False)
        import hashlib
        token = hashlib.sha256(encoded.encode()).hexdigest()
        with self.connect() as con:
            con.execute("BEGIN IMMEDIATE")
            existing = con.execute("SELECT id FROM jobs WHERE token=?", (token,)).fetchone()
            if existing:
                return self.status(existing["id"])
            if output.exists():
                raise FileExistsError("Output already exists; inspect it and choose a fresh candidate")
            job_id, now = uuid.uuid4().hex, time.time()
            con.execute("INSERT INTO jobs VALUES (?,?,?,?,?,?,?,?)", (job_id, token, os.path.normcase(str(output)), "queued", now, now, encoded, "{}"))
        return self.status(job_id)

    def status(self, job_id: str | None = None) -> dict:
        with self.connect() as con:
            rows = con.execute("SELECT * FROM jobs WHERE id=?" if job_id else "SELECT * FROM jobs ORDER BY created DESC LIMIT 100", (job_id,) if job_id else ()).fetchall()
        if job_id and not rows:
            raise KeyError(f"Unknown job: {job_id}")
        results = []
        for row in rows:
            item = dict(row)
            item.pop("token")
            item["payload"], item["detail"] = json.loads(item["payload"]), json.loads(item["detail"])
            log = self.root / item["id"] / "stderr.log"
            if log.exists():
                with log.open("rb") as stream:
                    stream.seek(max(0, log.stat().st_size - 32768))
                    lines = stream.read().decode("utf-8", errors="replace").splitlines()
                events = []
                for line in lines:
                    if line.startswith("CWYW_EVENT="):
                        try:
                            events.append(json.loads(line[11:]))
                        except ValueError:
                            pass
                item["progress"] = events[-10:]
            if item["state"] in ("running", "needs_attention"):
                item["desktop"] = desktop_state()
                item["next"] = "Inspect the progress/dialog and saved files. A running job cannot be force-cancelled. Resolve only after the operation has ended and its outcome was checked."
            results.append(item)
        return results[0] if job_id else {"jobs": results}

    def cancel(self, job_id: str) -> dict:
        with self.connect() as con:
            con.execute("UPDATE jobs SET state='cancelled', updated=? WHERE id=? AND state='queued'", (time.time(), job_id))
        result = self.status(job_id)
        if result["state"] not in TERMINAL:
            result["cancel_notice"] = "Already started: no process was killed. Inspect the active operation; do not submit it again."
        return result

    def update(self, job_id: str, state: str, detail: dict) -> None:
        with self.connect() as con:
            con.execute("UPDATE jobs SET state=?,updated=?,detail=? WHERE id=?", (state, time.time(), json.dumps(detail, ensure_ascii=False), job_id))

    def run_one(self) -> bool:
        with self.connect() as con:
            con.execute("BEGIN IMMEDIATE")
            if con.execute("SELECT 1 FROM jobs WHERE state IN ('running','needs_attention')").fetchone():
                return False
            row = con.execute("SELECT * FROM jobs WHERE state='queued' ORDER BY created,id LIMIT 1").fetchone()
            if not row:
                return False
            con.execute("UPDATE jobs SET state='running',updated=?,detail=? WHERE id=?", (time.time(), json.dumps({"worker_pid": os.getpid(), "phase": "preparing"}), row["id"]))
        job_id, payload = row["id"], json.loads(row["payload"])
        params = payload["parameters"]
        kind = payload.get("kind", "format")
        folder = self.root / job_id
        started = False
        detail = {"worker_pid": os.getpid(), "phase": "preparing", "kind": kind}
        try:
            if kind == "import":
                fresh = prepare_import(params)
                if fresh != payload:
                    raise ValueError("Import plan or frozen inputs changed while queued; review and submit a fresh job")
                output_path = Path(params["output_dir"])
                if output_path.exists():
                    raise FileExistsError("Import output appeared while queued; no overwrite attempted")
                folder.mkdir()
                frozen_path = folder / "frozen-import.json"
                write_json(frozen_path, payload)
                report = folder / "import.json"
                command = [sys.executable, "-B", "-X", "utf8", str(Path(__file__).with_name("queued_import.py")), "--frozen", str(frozen_path), "--report", str(report)]
            elif kind == "format":
                for path, wanted in ((Path(params["input"]), payload["source_sha256"]), (Path(params["enl"]), payload["library_sha256"]), (Path(params["enl"]).with_suffix(".Data") / "sdb/sdb.eni", payload["database_sha256"])):
                    if digest(path) != wanted:
                        raise ValueError(f"Input changed while queued: {path.name}; review and submit a fresh job")
                output_path = Path(params["output"])
                if output_path.exists():
                    raise FileExistsError("Output appeared while queued; no overwrite attempted")
                folder.mkdir()
                report = folder / "format.json"
                command = [sys.executable, "-B", "-X", "utf8", str(Path(__file__).with_name("format_cwyw.py")), "--report", str(report), "--expected-source-sha256", payload["source_sha256"], "--expected-library-sha256", payload["library_sha256"], "--expected-database-sha256", payload["database_sha256"]]
                for key, value in params.items():
                    flag = "--" + key.replace("_", "-")
                    if key == "require_superscript":
                        if value:
                            command.append(flag)
                    else:
                        command.extend((flag, ",".join(map(str, value)) if key == "expect_record_ids" else str(value)))
            else:
                raise ValueError(f"Unknown queued job kind: {kind}")
            with (folder / "stdout.log").open("x", encoding="utf-8") as out, (folder / "stderr.log").open("x", encoding="utf-8") as err:
                child = subprocess.Popen(command, stdout=out, stderr=err, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
                started = True
                detail = {"worker_pid": os.getpid(), "phase": "spawned", "kind": kind, "child_pid": child.pid, "report": str(report), "started": time.time()}
                self.update(job_id, "running", detail)
                # Native calls can finish after a COM timeout. Never kill and retry the writer.
                deadline = time.monotonic() + 3 * float(params["timeout"]) + 180
                while child.poll() is None:
                    if time.monotonic() >= deadline:
                        detail["error"] = "Watchdog expired. Child/Office were left intact; review the receipt and desktop before resolving."
                        self.update(job_id, "needs_attention", detail)
                        return False
                    time.sleep(.25)
                detail["exit_code"] = child.returncode
            receipt = json.loads(report.read_text(encoding="utf-8")) if report.exists() else {}
            if kind == "import":
                success = import_delivery_verified(payload, receipt, child.returncode)
                if success and prepare_import(params) != payload:
                    raise RuntimeError("Import plan or frozen inputs changed after native completion; candidate requires review")
            else:
                success = child.returncode == 0 and receipt.get("status") == "PASS" and Path(params["output"]).is_file() and digest(Path(params["output"])) == receipt.get("output_sha256", "").lower()
            detail["result"] = receipt
            self.update(job_id, "succeeded" if success else "needs_attention", detail)
        except Exception as exc:
            detail["error"] = f"{type(exc).__name__}: {exc}"
            self.update(job_id, "needs_attention" if started else "failed_preflight", detail)
        return True

    def resolve(self, note: str, startup_review_job_ids=()) -> dict:
        if not isinstance(note, str) or len(note.strip()) < 12:
            raise ValueError("Provide a concrete review note describing the observed outcome and saved-output checks")
        if (not isinstance(startup_review_job_ids, (list, tuple))
                or any(not isinstance(job_id, str) or not job_id for job_id in startup_review_job_ids)):
            raise ValueError("startup_review_job_ids must be an array of explicitly inspected job IDs")
        reviewed_startup_ids = set(startup_review_job_ids)
        with NativeMutex(timeout=1):
            if desktop_state()["processes"]:
                if sys.platform != "darwin":
                    raise RuntimeError("Save and close Word/EndNote normally first; no review clearance was written")
                from macos_cwyw import require_idle
                require_idle()
            operation = self.root / "desktop-operation.json"
            if operation.exists():
                previous = json.loads(operation.read_text(encoding="utf-8"))
                if previous.get("state") in ("running", "needs_attention"):
                    owner = previous.get("pid")
                    if not owner or process_alive(int(owner)):
                        raise RuntimeError("Desktop operation owner is active or unknown; inspect its process identity before clearance")
                elif previous.get("state") not in ("succeeded", "reviewed"):
                    raise RuntimeError("Unknown desktop receipt format; preserve it for manual investigation")
            # The native child must also have exited; a Python caller may still be waiting before COM.
            with self.connect() as con:
                con.execute("BEGIN IMMEDIATE")
                rows = con.execute("SELECT id,state,detail FROM jobs WHERE state IN ('running','needs_attention')").fetchall()
                for row in rows:
                    detail = json.loads(row["detail"])
                    if row["state"] == "running" and (not detail.get("worker_pid") or process_alive(int(detail["worker_pid"]))):
                        raise RuntimeError("The queue runner is active or its identity is unknown; review cannot race a job startup")
                    pid = detail.get("child_pid")
                    if not pid and row["id"] not in reviewed_startup_ids:
                        raise RuntimeError("Interrupted startup has no verified child identity. After process/receipt investigation, explicitly name this job in startup_review_job_ids")
                    if pid and process_alive(int(pid)):
                        raise RuntimeError(f"Native child PID {pid} is still running; wait and inspect it")
                receipt = {"state": "reviewed", "time": time.time(), "review_note": note, "jobs": [row["id"] for row in rows], "startup_review_job_ids": sorted(reviewed_startup_ids)}
                write_json(self.root / ("review-" + uuid.uuid4().hex + ".json"), receipt)
                write_json(self.root / "desktop-operation.json", receipt)
                con.execute("UPDATE jobs SET state='reviewed',updated=?,detail=? WHERE state IN ('running','needs_attention')", (time.time(), json.dumps(receipt, ensure_ascii=False)))
        return receipt


def process_alive(pid: int) -> bool:
    if pid <= 0:
        raise ValueError("Expected a positive process identifier")
    if sys.platform != "win32":
        try:
            os.kill(pid, 0)  # existence check only, never signals the target
        except ProcessLookupError:
            return False
        except PermissionError:
            return True
        return True
    import ctypes
    from ctypes import wintypes
    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
    kernel.OpenProcess.restype = wintypes.HANDLE
    kernel.CloseHandle.argtypes = [wintypes.HANDLE]
    kernel.GetExitCodeProcess.argtypes = [wintypes.HANDLE, ctypes.POINTER(wintypes.DWORD)]
    kernel.GetExitCodeProcess.restype = wintypes.BOOL
    handle = kernel.OpenProcess(0x1000, False, pid)
    if handle:
        try:
            code = wintypes.DWORD()
            if not kernel.GetExitCodeProcess(handle, ctypes.byref(code)):
                raise ctypes.WinError(ctypes.get_last_error())
            return code.value == 259
        finally:
            kernel.CloseHandle(handle)
    error = ctypes.get_last_error()
    if error == 87:
        return False
    raise ctypes.WinError(error)  # Access denied/unknown is not evidence of process exit.


def serve(jobs: Jobs) -> None:
    """Local stdio only. No listening port, arbitrary command or environment mutation."""
    stop = threading.Event()

    def worker():
        while not stop.is_set():
            try:
                jobs.run_one()
            except Exception as exc:
                print(f"Queue worker error: {exc}", file=sys.stderr, flush=True)
            stop.wait(.5)

    thread = threading.Thread(target=worker, daemon=True)
    thread.start()
    schemas = {
        "endnote_probe": {"library": {"type": "string"}},
        "endnote_submit_format": {"parameters": {"type": "object", "description": "Absolute input/output/enl; optional style, counts, record ID array, timeout and style_route."}},
        "endnote_submit_import": {"parameters": {"type": "object", "description": "Absolute project_config, manifest and new output_dir; optional timeout. Reuses the verified bibliography import plan and freezes every input."}},
        "endnote_job_status": {"job_id": {"type": "string"}},
        "endnote_cancel_queued": {"job_id": {"type": "string"}},
        "endnote_resolve_reviewed": {"note": {"type": "string"}, "startup_review_job_ids": {"type": "array", "items": {"type": "string"}, "description": "Only after manual startup investigation: interrupted jobs lacking child_pid that the operator explicitly reviewed."}},
    }
    required = {"endnote_submit_format": ["parameters"], "endnote_submit_import": ["parameters"], "endnote_cancel_queued": ["job_id"], "endnote_resolve_reviewed": ["note"]}
    try:
        for line in sys.stdin:
            request = None
            try:
                request = json.loads(line)
                if not isinstance(request, dict) or request.get("jsonrpc") != "2.0":
                    raise ValueError("Expected a JSON-RPC 2.0 object")
                if "id" not in request:
                    continue
                method, params = request.get("method"), request.get("params", {})
                if method == "initialize":
                    result = {"protocolVersion": "2025-06-18", "capabilities": {"tools": {}}, "serverInfo": {"name": "endnote-cwyw-jobs", "version": "0.9.0"}}
                elif method == "ping":
                    result = {}
                elif method == "tools/list":
                    result = {"tools": [{"name": name, "description": name.replace("_", " ") + ". Persistent local EndNote queue; no automatic retries.", "inputSchema": {"type": "object", "properties": props, "required": required.get(name, []), "additionalProperties": False}} for name, props in schemas.items()]}
                elif method == "tools/call":
                    name, args = params["name"], params.get("arguments", {})
                    if name not in schemas or not isinstance(args, dict) or set(args) - set(schemas[name]) or any(k not in args for k in required.get(name, [])):
                        raise ValueError("Unknown tool or invalid arguments")
                    try:
                        if name == "endnote_probe":
                            value = probe(args.get("library"))
                        elif name == "endnote_submit_format":
                            value = jobs.submit(args["parameters"])
                        elif name == "endnote_submit_import":
                            value = jobs.submit_import(args["parameters"])
                        elif name == "endnote_job_status":
                            value = jobs.status(args.get("job_id"))
                        elif name == "endnote_cancel_queued":
                            value = jobs.cancel(args["job_id"])
                        else:
                            value = jobs.resolve(args["note"], args.get("startup_review_job_ids", []))
                        result = {"content": [{"type": "text", "text": json.dumps(value, ensure_ascii=False)}], "isError": False}
                    except Exception as exc:
                        result = {"content": [{"type": "text", "text": str(exc)}], "isError": True}
                else:
                    raise ValueError("Unsupported method")
                response = {"jsonrpc": "2.0", "id": request["id"], "result": result}
            except Exception as exc:
                response = {"jsonrpc": "2.0", "id": request.get("id") if isinstance(request, dict) else None, "error": {"code": -32600, "message": str(exc)}}
            print(json.dumps(response, ensure_ascii=False), flush=True)
    finally:
        stop.set()  # Started native children keep their own lease and receipt; never terminate them.


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    sub.add_parser("serve")
    sub.add_parser("run")
    sub.add_parser("probe").add_argument("--enl")
    sub.add_parser("submit").add_argument("--request", type=Path, required=True)
    sub.add_parser("submit-import").add_argument("--request", type=Path, required=True)
    sub.add_parser("status").add_argument("--job-id")
    sub.add_parser("cancel").add_argument("--job-id", required=True)
    review = sub.add_parser("resolve")
    review.add_argument("--note", required=True)
    review.add_argument("--startup-review-job-id", action="append", default=[])
    args = parser.parse_args()
    jobs = Jobs()
    if args.command == "serve":
        serve(jobs)
        return 0
    if args.command == "run":
        while jobs.run_one():
            pass
        result = jobs.status()
    elif args.command == "probe":
        result = probe(args.enl)
    elif args.command == "submit":
        result = jobs.submit(json.loads(args.request.read_text(encoding="utf-8-sig")))
    elif args.command == "submit-import":
        result = jobs.submit_import(json.loads(args.request.read_text(encoding="utf-8-sig")))
    elif args.command == "status":
        result = jobs.status(args.job_id)
    elif args.command == "cancel":
        result = jobs.cancel(args.job_id)
    else:
        result = jobs.resolve(args.note, args.startup_review_job_id)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
