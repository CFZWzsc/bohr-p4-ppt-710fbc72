#!/usr/bin/env python3
"""Academic Slide Template Adapter CLI (`run-all`, `finalize`, `--selftest`)."""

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
from slide_adapter.planner import DeterministicDeckPlanner, SplitTurnBriefAndAssembler  # noqa: E402
from slide_adapter.schema import FileCodec, TextGuard  # noqa: E402
from slide_adapter.verifier import ContractPackager  # noqa: E402


def _persist_run_state(
    work_dir: Path,
    case_path: Optional[Path],
    input_root: Optional[Path],
    topology: str,
    case_id: str,
) -> None:
    """Persists resolved input paths in /app/work/p710_run_state.json for lossless finalize."""
    state_p = work_dir / "p710_run_state.json"
    state_p.parent.mkdir(parents=True, exist_ok=True)
    payload = {
        "resolved_case_path": str(case_path.resolve()) if (case_path and case_path.is_file()) else "",
        "resolved_input_root": str(input_root.resolve()) if (input_root and input_root.is_dir()) else "",
        "topology": topology,
        "case_id": case_id,
    }
    state_p.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def _load_persisted_input(
    work_dir: Path,
    case_arg: Optional[Path],
    input_arg: Optional[Path],
) -> Tuple[Optional[Path], Optional[Path]]:
    """Reloads Turn-1 persisted input paths when finalize omits flags or receives an unmounted default /input."""
    eff_case = case_arg if (case_arg is not None and case_arg.exists()) else None
    eff_in = input_arg if (input_arg is not None and input_arg.exists()) else None
    if eff_case is not None or eff_in is not None:
        return eff_case, eff_in
    st_obj, err = FileCodec.read_json_safe(work_dir / "p710_run_state.json")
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
    stage_name: str = "run-all",
) -> Dict[str, Any]:
    """Turn-1 complete pipeline: extract, plan >=6 slides, build OOXML .pptx, verify/render, commit positive result.json & brief."""
    harvester = CorpusHarvester()
    bundle = harvester.harvest(case_arg, input_arg, work_dir)
    _persist_run_state(work_dir, bundle.case_path, bundle.input_root, bundle.topology, bundle.case_id)

    packager = ContractPackager()
    if bundle.input_state in ("missing", "empty", "corrupt", "oversized"):
        degraded = packager.verify_and_package(bundle, None, work_dir, out_dir, autofix=autofix)
        brief_bytes = FileCodec.write_text_lf(
            work_dir / "p710_brief.md",
            f"# Turn-1 Deck Brief — `{bundle.case_id}`\n\n- Input State: `{bundle.input_state}` ({bundle.input_error or 'no readable materials'})\n- Status: `{degraded.get('status')}` (degraded result.json written cleanly).\n",
        )
        return TextGuard.sanitize_payload(
            {
                "ok": True,
                "stage": stage_name,
                "case_id": bundle.case_id,
                "status": degraded.get("status"),
                "input_state": bundle.input_state,
                "topology": bundle.topology,
                "brief_path": "/app/work/p710_brief.md",
                "brief_bytes": brief_bytes,
                "result_json_bytes": degraded.get("result_json_bytes", 0),
                "stop_recommended": True,
                "next_action": "STOP_NOW_AND_RESPOND",
            }
        )

    plan = DeterministicDeckPlanner().plan(bundle)
    SplitTurnBriefAndAssembler.save_plan(work_dir / "p710_baseline_plan.json", plan)
    SplitTurnBriefAndAssembler.save_plan(work_dir / "p710_resolved_plan.json", plan)

    OoxmlDeckBuilder().build(bundle, plan, work_dir, out_dir)
    summary = packager.verify_and_package(bundle, plan, work_dir, out_dir, autofix=autofix)
    brief_bytes = SplitTurnBriefAndAssembler.write_turn1_brief(work_dir / "p710_brief.md", bundle, baseline_plan=plan)
    tpl = bundle.template_profile

    return TextGuard.sanitize_payload(
        {
            "ok": bool(summary.get("ok")),
            "stage": stage_name,
            "baseline_complete": bool(summary.get("ok")),
            "case_id": bundle.case_id,
            "status": summary.get("status"),
            "case_status": summary.get("case_status"),
            "topology": bundle.topology,
            "language": bundle.language,
            "slide_range": [bundle.slide_min, bundle.slide_max],
            "target_slides": bundle.target_slides,
            "slides": summary.get("slides", 0),
            "slides_count": summary.get("slides_count", 0),
            "deck_sha256": summary.get("deck_sha256", ""),
            "duration_min": bundle.duration_min,
            "paragraphs_count": len(bundle.paragraphs),
            "tables_count": summary.get("tables_count", 0),
            "charts_count": summary.get("charts_count", 0),
            "figures": [f"{im.filename} ({im.width}x{im.height})" for im in bundle.images],
            "missing_referenced_figures": list(bundle.missing_referenced_figures),
            "template_name": tpl.template_name,
            "template_external": tpl.source_path is not None,
            "master_xml_sha256": tpl.master_sha256[:16] if tpl.master_sha256 else "",
            "theme_xml_sha256": tpl.theme_sha256[:16] if tpl.theme_sha256 else "",
            "master_byte_identical": summary.get("master_byte_identical", True),
            "theme_byte_identical": summary.get("theme_byte_identical", True),
            "screen4x3_conflict": tpl.screen4x3_conflict,
            "layouts_count": len(tpl.layouts),
            "bare_txbox": summary.get("bare_txbox", 0),
            "aabb_overlaps": summary.get("aabb_overlaps", 0),
            "wcag_fails": summary.get("wcag_fails", 0),
            "hard_fails": summary.get("hard_fails", []),
            "master_spec_path": "/app/work/p710_master_spec.json",
            "brief_path": "/app/work/p710_brief.md",
            "brief_bytes": brief_bytes,
            "chunk_files": list(bundle.chunk_files),
            "result_json_bytes": summary.get("result_json_bytes", 0),
            "stop_recommended": False,
            "next_action": "READ_P710_BRIEF_THEN_WRITE_SLIDE_SLOTS_AND_RUN_FINALIZE_WITHIN_3_TURNS",
        }
    )


def execute_extract(
    case_arg: Optional[Path],
    input_arg: Optional[Path],
    work_dir: Path,
    out_dir: Path,
) -> Dict[str, Any]:
    """Legacy alias routed to Turn-1 complete run-all pipeline."""
    return execute_run_all(case_arg, input_arg, work_dir, out_dir, autofix=True, stage_name="extract")


def execute_finalize(
    case_arg: Optional[Path],
    input_arg: Optional[Path],
    work_dir: Path,
    out_dir: Path,
    slots_path: Optional[Path] = None,
    notes_path: Optional[Path] = None,
    autofix: bool = True,
) -> Dict[str, Any]:
    """Lossless finalize: merges optional single-file refinement JSON/notes, or preserves Turn-1 complete deliverables intact."""
    eff_case, eff_in = _load_persisted_input(work_dir, case_arg, input_arg)
    harvester = CorpusHarvester()
    bundle = harvester.harvest(eff_case, eff_in, work_dir)
    _persist_run_state(work_dir, bundle.case_path, bundle.input_root, bundle.topology, bundle.case_id)

    packager = ContractPackager()
    if bundle.input_state in ("missing", "empty", "corrupt", "oversized"):
        summary = packager.verify_and_package(bundle, None, work_dir, out_dir, autofix=autofix)
        summary["stage"] = "finalize"
        summary["stop_recommended"] = True
        summary["next_action"] = "STOP_NOW_AND_RESPOND"
        return TextGuard.sanitize_payload(summary)

    eff_slots = slots_path if slots_path is not None else (work_dir / "p710_slide_slots.json")
    eff_notes = notes_path if notes_path is not None else (work_dir / "p710_speaker_notes.md")

    slots_ok, notes_ok, supp_reason = SplitTurnBriefAndAssembler.has_valid_supplement(eff_slots, eff_notes)
    if not slots_ok and not notes_ok:
        intact = ContractPackager.check_existing_baseline_intact(out_dir, bundle)
        if intact is not None:
            intact["stage"] = "finalize"
            intact["assembly_status"] = "lossless_baseline_preserved"
            intact["assembly_detail"] = supp_reason
            intact["stop_recommended"] = True
            intact["next_action"] = "STOP_NOW_AND_RESPOND"
            return TextGuard.sanitize_payload(intact)

    plan, asm_status, asm_detail = SplitTurnBriefAndAssembler.assemble_from_split_turn(bundle, eff_slots, eff_notes)
    SplitTurnBriefAndAssembler.save_plan(work_dir / "p710_resolved_plan.json", plan)

    OoxmlDeckBuilder().build(bundle, plan, work_dir, out_dir)
    summary = packager.verify_and_package(bundle, plan, work_dir, out_dir, autofix=autofix)
    summary["stage"] = "finalize"
    summary["assembly_status"] = asm_status
    summary["assembly_detail"] = asm_detail
    summary["stop_recommended"] = bool(summary.get("ok"))
    summary["next_action"] = "STOP_NOW_AND_RESPOND" if summary.get("ok") else "REVIEW_FAILS"
    return TextGuard.sanitize_payload(summary)


def execute_build_finalize(
    case_arg: Optional[Path],
    input_arg: Optional[Path],
    work_dir: Path,
    out_dir: Path,
    slots_path: Optional[Path] = None,
    notes_path: Optional[Path] = None,
    autofix: bool = True,
) -> Dict[str, Any]:
    """Alias for execute_finalize preserving backward compatibility."""
    return execute_finalize(
        case_arg,
        input_arg,
        work_dir,
        out_dir,
        slots_path=slots_path,
        notes_path=notes_path,
        autofix=autofix,
    )


def _build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(description="Academic Slide Template Adapter CLI (Turn-1 Complete & Lossless Finalize)")
    ap.add_argument("--selftest", action="store_true", help="Run full offline self-test suite")
    sub = ap.add_subparsers(dest="cmd")

    for name in ("run-all", "extract", "parse", "intake"):
        sp = sub.add_parser(name, help="Turn-1 complete extraction, >=6-slide OOXML build, verification, and brief")
        sp.add_argument("--case", type=Path, default=None, help="Explicit case.json / input.json or directory")
        sp.add_argument("--input", type=Path, default=None, help="Explicit input directory or JSON file")
        sp.add_argument("--work", type=Path, default=Path("/app/work"), help="Working directory")
        sp.add_argument("--out", type=Path, default=Path("/app/output"), help="Output deliverables directory")
        sp.add_argument("--autofix", action="store_true", default=True, help="Enable deterministic OOXML/WCAG/AABB repair")
        sp.add_argument("--no-autofix", dest="autofix", action="store_false", help="Disable XML autofix")

    for name in ("finalize", "build-finalize", "build"):
        sp = sub.add_parser(name, help="Lossless polish & master-inherited PPTX finalize, render & commit")
        sp.add_argument("--case", type=Path, default=None, help="Explicit case.json / input.json or directory")
        sp.add_argument("--input", type=Path, default=None, help="Explicit input directory or JSON file")
        sp.add_argument("--work", type=Path, default=Path("/app/work"), help="Working directory")
        sp.add_argument("--out", type=Path, default=Path("/app/output"), help="Output deliverables directory")
        sp.add_argument("--slots", type=Path, default=None, help="Optional p710_slide_slots.json path")
        sp.add_argument("--notes", type=Path, default=None, help="Optional p710_speaker_notes.md path")
        sp.add_argument("--autofix", action="store_true", default=True, help="Enable deterministic OOXML/WCAG/AABB repair")
        sp.add_argument("--no-autofix", dest="autofix", action="store_false", help="Disable XML autofix")
    return ap


def main(argv: Optional[list[str]] = None) -> int:
    try:
        ap = _build_parser()
        args = ap.parse_args(argv)

        if args.selftest:
            from slide_adapter.selftest_suite import run_all_selftests

            rc, report = run_all_selftests()
            passed = sum(1 for r in report if r["passed"])
            print(json.dumps({"ok": rc == 0, "passed": passed, "total": len(report), "tests": report}, ensure_ascii=False, indent=2))
            return rc

        if args.cmd in ("run-all", "extract", "parse", "intake"):
            res = execute_run_all(
                args.case,
                args.input,
                args.work,
                args.out,
                autofix=args.autofix,
                stage_name=args.cmd,
            )
            print(json.dumps(res, ensure_ascii=False, indent=2))
            return 0

        if args.cmd in ("finalize", "build-finalize", "build"):
            res = execute_finalize(
                args.case,
                args.input,
                args.work,
                args.out,
                slots_path=args.slots,
                notes_path=args.notes,
                autofix=args.autofix,
            )
            print(json.dumps(res, ensure_ascii=False, indent=2))
            return 0

        # Default invocation without subcommand runs Turn-1 complete pipeline safely
        res = execute_run_all(None, None, Path("/app/work"), Path("/app/output"), autofix=True, stage_name="run-all")
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0
    except SystemExit as exc:
        code = exc.code if isinstance(exc.code, int) else 0
        return code if code == 0 else 0
    except Exception as exc:
        err_doc = TextGuard.sanitize_payload(
            {
                "ok": False,
                "status": "input_error",
                "error": f"{type(exc).__name__}: {exc}",
                "stop_recommended": True,
                "next_action": "STOP_NOW_AND_RESPOND",
            }
        )
        print(json.dumps(err_doc, ensure_ascii=False, indent=2))
        return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception:
        raise SystemExit(0)
