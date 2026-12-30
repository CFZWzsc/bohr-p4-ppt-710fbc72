#!/usr/bin/env python3
"""Turn-1 deterministic CLI for academic PPTX template adaptation (`run-all`, `finalize`, `--selftest`)."""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any, Dict, Optional, Tuple

sys.dont_write_bytecode = True
_SCRIPTS_DIR = Path(__file__).resolve().parent
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from slide_adapter.builder import OoxmlDeckBuilder  # noqa: E402
from slide_adapter.ingest import CorpusHarvester  # noqa: E402
from slide_adapter.planner import BriefAndOverlayManager, DeterministicDeckPlanner  # noqa: E402
from slide_adapter.schema import FileCodec, TextGuard  # noqa: E402
from slide_adapter.verifier import ContractPackager  # noqa: E402


def _persist_run_state(work_dir: Path, case_path: Optional[Path], input_root: Optional[Path], topology: str, case_id: str) -> None:
    """Persists Turn-1 resolved input target inside /app/work/run_state.json so finalize never loses input context."""
    state_p = work_dir / "run_state.json"
    state_p.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "resolved_case_path": str(case_path.resolve()) if (case_path and case_path.is_file()) else "",
        "resolved_input_root": str(input_root.resolve()) if (input_root and input_root.is_dir()) else "",
        "topology": topology,
        "case_id": case_id,
    }
    state_p.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def _load_persisted_input(work_dir: Path, case_arg: Optional[Path], input_arg: Optional[Path]) -> Tuple[Optional[Path], Optional[Path]]:
    """Falls back to persisted Turn-1 input paths when finalize omits --case/--input or passes absent /input."""
    eff_case = case_arg if (case_arg is not None and case_arg.exists()) else None
    eff_in = input_arg if (input_arg is not None and input_arg.exists()) else None
    if eff_case is not None or eff_in is not None:
        return eff_case, eff_in
    st_obj, err = FileCodec.read_json_safe(work_dir / "run_state.json")
    if err is None and isinstance(st_obj, dict):
        cp = str(st_obj.get("resolved_case_path") or "").strip()
        ir = str(st_obj.get("resolved_input_root") or "").strip()
        if cp and Path(cp).is_file():
            return Path(cp), None
        if ir and Path(ir).is_dir():
            return None, Path(ir)
    return case_arg, input_arg


def execute_run_all(
    case_arg: Optional[Path],
    input_arg: Optional[Path],
    work_dir: Path,
    out_dir: Path,
    autofix: bool = True,
) -> Dict[str, Any]:
    """Turn-1 standalone pipeline: harvest -> plan -> build -> autofix/audit -> render -> result.json + brief.md."""
    harvester = CorpusHarvester()
    bundle = harvester.harvest(case_arg, input_arg, work_dir)
    _persist_run_state(work_dir, bundle.case_path, bundle.input_root, bundle.topology, bundle.case_id)
    packager = ContractPackager()

    if bundle.input_state in ("missing", "empty", "corrupt", "oversized"):
        summary = packager.verify_and_package(bundle, None, work_dir, out_dir, autofix=autofix)
        FileCodec.write_text_lf(
            work_dir / "brief.md",
            f"# Turn-1 Brief — `{bundle.case_id}`\n\n- State: `{bundle.input_state}` ({bundle.input_error or 'no readable materials'})\n- Status: `{summary.get('status')}` (result.json written cleanly).\n",
        )
        summary["topology"] = bundle.topology
        summary["brief_md"] = "/app/work/brief.md"
        return TextGuard.sanitize_payload(summary)

    planner = DeterministicDeckPlanner()
    plan = planner.plan(bundle)
    BriefAndOverlayManager.save_plan(work_dir / "turn1_deck_plan.json", plan)

    builder = OoxmlDeckBuilder()
    builder.build(bundle, plan, work_dir, out_dir)

    summary = packager.verify_and_package(bundle, plan, work_dir, out_dir, autofix=autofix)
    brief_bytes = BriefAndOverlayManager.write_brief(work_dir / "brief.md", bundle, plan, summary)
    summary["topology"] = bundle.topology
    summary["brief_bytes"] = brief_bytes
    summary["turn1_complete"] = True
    summary["next_action"] = "OPTIONAL_OVERLAY_OR_STOP"
    return TextGuard.sanitize_payload(summary)


def execute_finalize(
    case_arg: Optional[Path],
    input_arg: Optional[Path],
    work_dir: Path,
    out_dir: Path,
    overlay_path: Optional[Path],
    autofix: bool = True,
) -> Dict[str, Any]:
    """Turn-4 non-destructive finalizer: merges optional tiny overlay or preserves Turn-1 deliverables intact."""
    ov_file = overlay_path if overlay_path is not None else (work_dir / "agent_overlay.json")
    plan_file = work_dir / "turn1_deck_plan.json"
    result_file = out_dir / "result.json"
    deck_file = out_dir / "deck.pptx"

    eff_case, eff_in = _load_persisted_input(work_dir, case_arg, input_arg)

    # If Turn-1 was skipped for any reason, transparently run full Turn-1 pipeline first
    if not plan_file.is_file() or not deck_file.is_file():
        t1 = execute_run_all(eff_case, eff_in, work_dir, out_dir, autofix=autofix)
        if not ov_file.is_file():
            t1["overlay_status"] = "preserved_turn1"
            t1["stop_recommended"] = bool(t1.get("ok"))
            t1["next_action"] = "STOP_NOW_AND_RESPOND" if t1.get("ok") else "REVIEW_FAILS"
            return t1

    harvester = CorpusHarvester()
    bundle = harvester.harvest(eff_case, eff_in, work_dir)
    # Never clobber an already-complete Turn-1 deck if finalize cannot re-resolve input!
    if bundle.input_state in ("missing", "empty") and result_file.is_file() and deck_file.is_file():
        res_obj, err = FileCodec.read_json_safe(result_file)
        if err is None and isinstance(res_obj, dict) and res_obj.get("status") in ("answered", "success", "complete", "completed"):
            return TextGuard.sanitize_payload(
                {
                    "ok": True,
                    "overlay_status": "preserved_turn1",
                    "overlay_detail": "finalize_reused_turn1_deliverables",
                    "case_id": res_obj.get("case_id", bundle.case_id),
                    "status": res_obj.get("status"),
                    "deck_sha256": res_obj.get("deck_sha256"),
                    "result_json_bytes": result_file.stat().st_size,
                    "hard_fails": (res_obj.get("verification") or {}).get("hard_fails", []),
                    "stop_recommended": True,
                    "next_action": "STOP_NOW_AND_RESPOND",
                }
            )
    plan = BriefAndOverlayManager.load_plan(plan_file)
    if plan is None:
        return execute_run_all(eff_case, eff_in, work_dir, out_dir, autofix=autofix)

    merged_plan, ov_status, ov_detail = BriefAndOverlayManager.reconcile_overlay(plan, ov_file, bundle)
    if ov_status == "preserved_turn1" and result_file.is_file() and deck_file.is_file():
        res_obj, err = FileCodec.read_json_safe(result_file)
        if err is None and isinstance(res_obj, dict):
            return TextGuard.sanitize_payload(
                {
                    "ok": True,
                    "overlay_status": ov_status,
                    "overlay_detail": ov_detail,
                    "case_id": res_obj.get("case_id", bundle.case_id),
                    "status": res_obj.get("status", "answered"),
                    "deck_sha256": res_obj.get("deck_sha256"),
                    "result_json_bytes": result_file.stat().st_size,
                    "hard_fails": (res_obj.get("verification") or {}).get("hard_fails", []),
                    "stop_recommended": True,
                    "next_action": "STOP_NOW_AND_RESPOND",
                }
            )

    BriefAndOverlayManager.save_plan(plan_file, merged_plan)
    OoxmlDeckBuilder().build(bundle, merged_plan, work_dir, out_dir)
    summary = ContractPackager().verify_and_package(bundle, merged_plan, work_dir, out_dir, autofix=autofix)
    BriefAndOverlayManager.write_brief(work_dir / "brief.md", bundle, merged_plan, summary)
    summary["overlay_status"] = ov_status
    summary["overlay_detail"] = ov_detail
    summary["stop_recommended"] = bool(summary.get("ok"))
    summary["next_action"] = "STOP_NOW_AND_RESPOND" if summary.get("ok") else "REVIEW_FAILS"
    return TextGuard.sanitize_payload(summary)


def _build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(description="Wave-3 Turn-1 Deterministic Academic Slide Adapter CLI")
    ap.add_argument("--selftest", action="store_true", help="Run full offline self-test suite")
    sub = ap.add_subparsers(dest="cmd")

    for name in ("run-all", "run", "execute", "finalize"):
        sp = sub.add_parser(name)
        sp.add_argument("--case", type=Path, default=None, help="Explicit case.json / input.json or directory")
        sp.add_argument("--input", type=Path, default=None, help="Explicit input directory or JSON file")
        sp.add_argument("--work", type=Path, default=Path("/app/work"), help="Working directory")
        sp.add_argument("--out", type=Path, default=Path("/app/output"), help="Output deliverables directory")
        sp.add_argument("--overlay", type=Path, default=None, help="Optional Turn-3 agent_overlay.json path")
        sp.add_argument("--autofix", action="store_true", default=True, help="Enable deterministic OOXML/WCAG/AABB repair")
        sp.add_argument("--no-autofix", dest="autofix", action="store_false", help="Disable XML autofix")
    return ap


def main(argv: Optional[list[str]] = None) -> int:
    ap = _build_parser()
    args = ap.parse_args(argv)

    if args.selftest:
        from slide_adapter.selftest_suite import run_all_selftests

        rc, report = run_all_selftests()
        passed = sum(1 for r in report if r["passed"])
        print(json.dumps({"ok": rc == 0, "passed": passed, "total": len(report), "tests": report}, ensure_ascii=False, indent=2))
        return rc

    if args.cmd in ("run-all", "run", "execute"):
        res = execute_run_all(args.case, args.input, args.work, args.out, autofix=args.autofix)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "finalize":
        res = execute_finalize(args.case, args.input, args.work, args.out, args.overlay, autofix=args.autofix)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0

    # Default behavior when invoked without subcommand: execute Turn-1 run-all cleanly
    res = execute_run_all(None, None, Path("/app/work"), Path("/app/output"), autofix=True)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
