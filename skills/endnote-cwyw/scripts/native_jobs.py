"""Persistent JSON/stdio MCP interface to the existing, isolated native formatter.

No arbitrary commands, no automatic import, no retry of interrupted native writes.
Use one persistent state directory across clients. Native imports use the same lease.
"""
from __future__ import annotations

import argparse
from contextlib import contextmanager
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
PARAMETERS = {"input", "output", "enl", "style", "expect_main", "expect_references", "expect_record_ids", "require_superscript", "timeout", "style_route"}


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
        if not isinstance(parameters, dict) or set(parameters) - PARAMETERS:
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
        payload = {"parameters": params, "source_sha256": digest(source), "library_sha256": digest(library), "database_sha256": digest(database)}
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
        folder = self.root / job_id
        started = False
        detail = {"worker_pid": os.getpid(), "phase": "preparing"}
        try:
            for path, wanted in ((Path(params["input"]), payload["source_sha256"]), (Path(params["enl"]), payload["library_sha256"]), (Path(params["enl"]).with_suffix(".Data") / "sdb/sdb.eni", payload["database_sha256"])):
                if digest(path) != wanted:
                    raise ValueError(f"Input changed while queued: {path.name}; review and submit a fresh job")
            if Path(params["output"]).exists():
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
            with (folder / "stdout.log").open("x", encoding="utf-8") as out, (folder / "stderr.log").open("x", encoding="utf-8") as err:
                child = subprocess.Popen(command, stdout=out, stderr=err, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
                started = True
                detail = {"worker_pid": os.getpid(), "phase": "spawned", "child_pid": child.pid, "report": str(report), "started": time.time()}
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
            success = child.returncode == 0 and receipt.get("status") == "PASS" and Path(params["output"]).is_file() and digest(Path(params["output"])) == receipt.get("output_sha256", "").lower()
            detail["result"] = receipt
            self.update(job_id, "succeeded" if success else "needs_attention", detail)
        except Exception as exc:
            detail["error"] = f"{type(exc).__name__}: {exc}"
            self.update(job_id, "needs_attention" if started else "failed_preflight", detail)
        return True

    def resolve(self, note: str) -> dict:
        if not isinstance(note, str) or len(note.strip()) < 12:
            raise ValueError("Provide a concrete review note describing the observed outcome and saved-output checks")
        with NativeMutex(timeout=1):
            if desktop_state()["processes"]:
                raise RuntimeError("Save and close Word/EndNote normally first; no review clearance was written")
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
                    if not pid:
                        raise RuntimeError("Interrupted startup has no verified child identity. Keep it blocked for manual process/receipt investigation")
                    if pid and process_alive(int(pid)):
                        raise RuntimeError(f"Native child PID {pid} is still running; wait and inspect it")
                receipt = {"state": "reviewed", "time": time.time(), "review_note": note, "jobs": [row["id"] for row in rows]}
                write_json(self.root / ("review-" + uuid.uuid4().hex + ".json"), receipt)
                write_json(self.root / "desktop-operation.json", receipt)
                con.execute("UPDATE jobs SET state='reviewed',updated=?,detail=? WHERE state IN ('running','needs_attention')", (time.time(), json.dumps(receipt, ensure_ascii=False)))
        return receipt


def process_alive(pid: int) -> bool:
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
        "endnote_job_status": {"job_id": {"type": "string"}},
        "endnote_cancel_queued": {"job_id": {"type": "string"}},
        "endnote_resolve_reviewed": {"note": {"type": "string"}},
    }
    required = {"endnote_submit_format": ["parameters"], "endnote_cancel_queued": ["job_id"], "endnote_resolve_reviewed": ["note"]}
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
                    result = {"protocolVersion": "2025-06-18", "capabilities": {"tools": {}}, "serverInfo": {"name": "endnote-cwyw-jobs", "version": "0.7.0"}}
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
                        elif name == "endnote_job_status":
                            value = jobs.status(args.get("job_id"))
                        elif name == "endnote_cancel_queued":
                            value = jobs.cancel(args["job_id"])
                        else:
                            value = jobs.resolve(args["note"])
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
    sub.add_parser("status").add_argument("--job-id")
    sub.add_parser("cancel").add_argument("--job-id", required=True)
    sub.add_parser("resolve").add_argument("--note", required=True)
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
    elif args.command == "status":
        result = jobs.status(args.job_id)
    elif args.command == "cancel":
        result = jobs.cancel(args.job_id)
    else:
        result = jobs.resolve(args.note)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
