"""Execute one queue-frozen bibliography import; never publish the permanent master."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys
import traceback

import bibliography_batch as batch
import library_registry as registry
from native_jobs import import_candidate_binding, prepare_import
from native_session import digest, event, write_json


def run_frozen(frozen_path: Path) -> dict:
    frozen_path = frozen_path.resolve(strict=True)
    frozen = json.loads(frozen_path.read_text(encoding="utf-8"))
    if (not isinstance(frozen, dict) or frozen.get("kind") != "import"
            or set(frozen) != {"kind", "parameters", "plan", "input_hashes", "canonical_data_tree_sha256", "delta_enw_sha256"}):
        raise ValueError("Expected a queue-owned frozen import payload")
    params = frozen["parameters"]
    event("import_preflight", manifest=params["manifest"])
    config_path = Path(params["project_config"]).resolve(strict=True)
    expected_config_hash = frozen["input_hashes"].get(str(config_path))
    if not expected_config_hash:
        raise ValueError("Frozen import payload does not bind the project config")
    outer_config = registry.load_config(config_path)
    configured_index = Path(outer_config["index_dir"]).resolve()
    # The parent runner checks the same freeze before spawning. Repeat it while
    # holding the registry writer lock so no cooperating import can change the plan.
    with registry.locked(configured_index):
        if digest(config_path).casefold() != expected_config_hash.casefold():
            raise ValueError("Project config changed before the registry lock was acquired")
        config = registry.load_config(config_path)
        if Path(config["index_dir"]).resolve() != configured_index:
            raise ValueError("Project config redirected the registry after lock acquisition")
        if prepare_import(params, lock=False) != frozen:
            raise ValueError("Import plan or inputs changed after queue preflight; no native import started")
        event("import_started", output_dir=params["output_dir"])
        value = batch.import_candidate(
            config,
            params["manifest"],
            params["output_dir"],
            expected_plan=frozen["plan"],
            import_timeout=params["timeout"],
            expected_data_tree_sha256=frozen["canonical_data_tree_sha256"],
            expected_delta_enw_sha256=frozen["delta_enw_sha256"],
        )
        if prepare_import(params, lock=False) != frozen:
            raise RuntimeError("Import plan or frozen inputs changed during native import; candidate requires review")
    candidate_path = Path(params["output_dir"]) / "candidate-receipt.json"
    disk_value = json.loads(candidate_path.read_text(encoding="utf-8"))
    batch.verify_seal(disk_value)
    if disk_value != value or disk_value.get("plan") != frozen["plan"]:
        raise RuntimeError("Candidate receipt does not match the returned result and frozen plan")
    binding = import_candidate_binding(frozen, disk_value)
    new_ids = binding["new_record_ids"]
    output_dir = Path(params["output_dir"])
    candidate_receipt = output_dir / "candidate-receipt.json"
    enl = binding["enl"]
    database = binding["database"]
    event("import_readback", new_record_ids=new_ids)
    return {
        "status": "PASS",
        "result_status": value["status"],
        "enl_path": str(enl),
        "library_sha256": digest(enl),
        "database_sha256": digest(database),
        "candidate_receipt_sha256": digest(candidate_receipt),
        "new_record_ids": new_ids,
        "metadata_readback": "PASS",
        "native_reopen": "UNVERIFIED",
        "word_refresh": "NOT_RUN",
        "master_published": False,
    }


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--frozen", type=Path, required=True)
    parser.add_argument("--report", type=Path, required=True)
    args = parser.parse_args(argv)
    frozen_path = args.frozen.resolve()
    report_path = args.report.resolve()
    if report_path.parent != frozen_path.parent or report_path == frozen_path:
        raise ValueError("The import report must be a separate file in the queue job directory")
    if report_path.exists():
        raise FileExistsError(report_path)
    try:
        result = run_frozen(frozen_path)
        write_json(report_path, result)
        print(json.dumps(result, ensure_ascii=False, indent=2))
        return 0
    except Exception as exc:
        failure = {
            "status": "FAIL",
            "error": f"{type(exc).__name__}: {exc}",
            "next": "Inspect the queue logs, candidate directory and desktop receipt; do not retry automatically",
        }
        if not report_path.exists():
            write_json(report_path, failure)
        traceback.print_exc()
        print(json.dumps(failure, ensure_ascii=False, indent=2), file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
