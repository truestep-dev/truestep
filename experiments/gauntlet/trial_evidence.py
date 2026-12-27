"""Shared result contract for captured and archived Gauntlet trials."""
import argparse
from hashlib import sha256
import json
from pathlib import Path
import subprocess
import sys

SCORER = Path(__file__).with_name("score.py")
DISPATCH_KEYS = ("not_sent", "sent", "unknown")


def file_hash(path: Path) -> str:
    digest = sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def run_score(input_path: Path, *, options=()) -> dict:
    command = [sys.executable, str(SCORER)]
    command.extend([str(input_path), *options])
    scored = subprocess.run(command, capture_output=True, encoding="utf-8")
    if scored.returncode not in (0, 1):
        raise ValueError(scored.stderr.strip() or "scorer did not return a verdict")
    result = json.loads(scored.stdout)
    if scored.returncode != 0 or not result["matches_expected"]:
        raise ValueError(f"trial failed the existing scorer: {result}")
    return result


def result_row(scenario, engine, score, artifacts, *, implementation="baseline",
               dispatch_detail=None, physical_sends=None):
    dispatch = None
    if dispatch_detail is not None:
        status = dispatch_detail.get("status")
        if status not in DISPATCH_KEYS:
            raise ValueError("invalid operation dispatch evidence")
        dispatch = {kind: int(kind == status) for kind in DISPATCH_KEYS}
        if physical_sends is not None and (
            type(physical_sends) is not int or physical_sends != int(status != "not_sent")
        ):
            raise ValueError("physical send count contradicts operation dispatch")
    return {
        "scenario": scenario,
        "engine": engine,
        "implementation": implementation,
        "observation": {"saved_values": score["saved_values"], "wrong": score["wrong"]},
        "save_dispatch": dispatch,
        "dispatch_granularity": "operation" if dispatch_detail is not None else None,
        "dispatch_detail": dispatch_detail,
        "physical_sends": physical_sends,
        "artifact_sha256": artifacts,
        "score": score,
    }


def result_document(evaluation: str, rows: list[dict]) -> dict:
    return {"version": 1, "evaluation": evaluation, "results": rows}


def score_capture(args) -> dict:
    artifacts = {}
    for supplied in args.artifact:
        if supplied.name in artifacts:
            raise ValueError(f"duplicate artifact name: {supplied.name}")
        artifacts[supplied.name] = file_hash(supplied)

    options = []
    if args.expect_no_save:
        options.append("--expect-no-save")
    score = run_score(args.evidence, options=options)
    evidence_hash = file_hash(args.evidence)
    artifacts["count.tsv"] = evidence_hash
    detail, physical = None, None
    if args.dispatch_report is not None:
        report = json.loads(args.dispatch_report.read_text(encoding="utf-8-sig"))
        if report["count_sha256"] != evidence_hash:
            raise ValueError("dispatch report count hash mismatch")
        if artifacts.get("converted.py") != report["generated_sha256"]:
            raise ValueError("dispatch report generated Python hash mismatch")
        detail, physical = report["dispatch"], report.get("physical_sends")
        artifacts["dispatch.json"] = file_hash(args.dispatch_report)
    return result_row(args.scenario, args.engine, score, artifacts,
                      implementation="structured_dispatch" if detail is not None else "baseline",
                      dispatch_detail=detail, physical_sends=physical)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("engine", choices=("pad", "pad2py"))
    parser.add_argument("scenario")
    parser.add_argument("evidence", type=Path, help="live count TSV")
    parser.add_argument("--artifact", type=Path, action="append", default=[])
    parser.add_argument("--dispatch-report", type=Path, help="structured pad2py dispatch report")
    parser.add_argument("--expect-no-save", action="store_true")
    args = parser.parse_args()
    if args.dispatch_report is not None and args.engine != "pad2py":
        parser.error("--dispatch-report requires pad2py")
    try:
        row = score_capture(args)
    except (OSError, ValueError, KeyError) as error:
        parser.error(str(error))
    print(json.dumps(result_document("new_execution", [row]), indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
