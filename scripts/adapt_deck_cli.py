#!/usr/bin/env python3
"""Wave-4 Split-Turn Academic Slide Template Adapter CLI (`extract`, `build-finalize`, `--selftest`)."""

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
from slide_adapter.planner import SplitTurnBriefAndAssembler  # noqa: E402
from slide_adapter.schema import FileCodec, TextGuard  # noqa: E402
from slide_adapter.verifier import ContractPackager  # noqa: E402


def _persist_run_state(
    work_dir: Path,
    case_path: Optional[Path],
    input_root: Optional[Path],
    topology: str,
    case_id: str,
) -> None:
    """Persists Turn-1 resolved input paths in /app/work/p710_run_state.json for Turn-4 build-finalize."""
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
    """Reloads Turn-1 persisted input paths when build-finalize omits flags or passes an unmounted default /input."""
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


def execute_extract(
    case_arg: Optional[Path],
    input_arg: Optional[Path],
    work_dir: Path,
    out_dir: Path,
) -> Dict[str, Any]:
    """Turn-1 extraction pipeline: discover inputs, parse master/layouts/corpus/tables/figures, emit brief & status='partial'."""
    harvester = CorpusHarvester()
    bundle = harvester.harvest(case_arg, input_arg, work_dir)
    _persist_run_state(work_dir, bundle.case_path, bundle.input_root, bundle.topology, bundle.case_id)

    partial_info = ContractPackager.write_turn1_partial_result(bundle, out_dir)
    if bundle.input_state in ("missing", "empty", "corrupt", "oversized"):
        brief_bytes = FileCodec.write_text_lf(
            work_dir / "p710_brief.md",
            f"# Turn-1 Extraction Brief — `{bundle.case_id}`\n\n- Input State: `{bundle.input_state}` ({bundle.input_error or 'no readable materials'})\n- Status: `{partial_info.get('status')}` (degraded result.json written cleanly).\n",
        )
        return TextGuard.sanitize_payload(
            {
                "ok": True,
                "stage": "extract",
                "case_id": bundle.case_id,
                "status": partial_info.get("status"),
                "input_state": bundle.input_state,
                "topology": bundle.topology,
                "brief_path": "/app/work/p710_brief.md",
                "brief_bytes": brief_bytes,
                "result_json_bytes": partial_info.get("result_json_bytes", 0),
                "stop_recommended": True,
                "next_action": "STOP_NOW_AND_RESPOND",
            }
        )

    brief_bytes = SplitTurnBriefAndAssembler.write_turn1_brief(work_dir / "p710_brief.md", bundle)
    tpl = bundle.template_profile
    return TextGuard.sanitize_payload(
        {
            "ok": True,
            "stage": "extract",
            "case_id": bundle.case_id,
            "status": partial_info.get("status", "partial"),
            "topology": bundle.topology,
            "language": bundle.language,
            "slide_range": [bundle.slide_min, bundle.slide_max],
            "target_slides": bundle.target_slides,
            "duration_min": bundle.duration_min,
            "paragraphs_count": len(bundle.paragraphs),
            "tables_count": len(bundle.tables),
            "figures": [f"{im.filename} ({im.width}x{im.height})" for im in bundle.images],
            "missing_referenced_figures": list(bundle.missing_referenced_figures),
            "template_name": tpl.template_name,
            "template_external": tpl.source_path is not None,
            "master_xml_sha256": tpl.master_sha256[:16] if tpl.master_sha256 else "",
            "theme_xml_sha256": tpl.theme_sha256[:16] if tpl.theme_sha256 else "",
            "screen4x3_conflict": tpl.screen4x3_conflict,
            "layouts_count": len(tpl.layouts),
            "master_spec_path": "/app/work/p710_master_spec.json",
            "brief_path": "/app/work/p710_brief.md",
            "brief_bytes": brief_bytes,
            "chunk_files": list(bundle.chunk_files),
            "result_json_bytes": partial_info.get("result_json_bytes", 0),
            "next_action": "READ_P710_BRIEF_THEN_WRITE_SLOTS_AND_NOTES",
        }
    )


def execute_build_finalize(
    case_arg: Optional[Path],
    input_arg: Optional[Path],
    work_dir: Path,
    out_dir: Path,
    slots_path: Optional[Path] = None,
    notes_path: Optional[Path] = None,
    autofix: bool = True,
) -> Dict[str, Any]:
    """Turn-4 build-finalize: assemble Turn-3A slots + Turn-3B notes, build inherited OOXML .pptx, repair, render, commit 'answered'."""
    eff_case, eff_in = _load_persisted_input(work_dir, case_arg, input_arg)
    harvester = CorpusHarvester()
    bundle = harvester.harvest(eff_case, eff_in, work_dir)
    _persist_run_state(work_dir, bundle.case_path, bundle.input_root, bundle.topology, bundle.case_id)

    packager = ContractPackager()
    if bundle.input_state in ("missing", "empty", "corrupt", "oversized"):
        summary = packager.verify_and_package(bundle, None, work_dir, out_dir, autofix=autofix)
        summary["stage"] = "build-finalize"
        summary["stop_recommended"] = True
        summary["next_action"] = "STOP_NOW_AND_RESPOND"
        return TextGuard.sanitize_payload(summary)

    eff_slots = slots_path if slots_path is not None else (work_dir / "p710_slide_slots.json")
    eff_notes = notes_path if notes_path is not None else (work_dir / "p710_speaker_notes.md")

    plan, asm_status, asm_detail = SplitTurnBriefAndAssembler.assemble_from_split_turn(bundle, eff_slots, eff_notes)
    SplitTurnBriefAndAssembler.save_plan(work_dir / "p710_resolved_plan.json", plan)

    OoxmlDeckBuilder().build(bundle, plan, work_dir, out_dir)
    summary = packager.verify_and_package(bundle, plan, work_dir, out_dir, autofix=autofix)
    summary["stage"] = "build-finalize"
    summary["assembly_status"] = asm_status
    summary["assembly_detail"] = asm_detail
    summary["stop_recommended"] = bool(summary.get("ok"))
    summary["next_action"] = "STOP_NOW_AND_RESPOND" if summary.get("ok") else "REVIEW_FAILS"
    return TextGuard.sanitize_payload(summary)


def _build_parser() -> argparse.ArgumentParser:
    ap = argparse.ArgumentParser(description="Wave-4 Split-Turn Academic Slide Template Adapter CLI")
    ap.add_argument("--selftest", action="store_true", help="Run full offline self-test suite")
    sub = ap.add_subparsers(dest="cmd")

    for name in ("extract", "parse"):
        sp = sub.add_parser(name, help="Turn-1 extraction & brief generation (status='partial')")
        sp.add_argument("--case", type=Path, default=None, help="Explicit case.json / input.json or directory")
        sp.add_argument("--input", type=Path, default=None, help="Explicit input directory or JSON file")
        sp.add_argument("--work", type=Path, default=Path("/app/work"), help="Working directory")
        sp.add_argument("--out", type=Path, default=Path("/app/output"), help="Output deliverables directory")

    for name in ("build-finalize", "finalize", "build"):
        sp = sub.add_parser(name, help="Turn-4 master-inherited PPTX build, verify, render & terminal commit")
        sp.add_argument("--case", type=Path, default=None, help="Explicit case.json / input.json or directory")
        sp.add_argument("--input", type=Path, default=None, help="Explicit input directory or JSON file")
        sp.add_argument("--work", type=Path, default=Path("/app/work"), help="Working directory")
        sp.add_argument("--out", type=Path, default=Path("/app/output"), help="Output deliverables directory")
        sp.add_argument("--slots", type=Path, default=None, help="Turn-3A p710_slide_slots.json path")
        sp.add_argument("--notes", type=Path, default=None, help="Turn-3B p710_speaker_notes.md path")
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

        if args.cmd in ("extract", "parse"):
            res = execute_extract(args.case, args.input, args.work, args.out)
            print(json.dumps(res, ensure_ascii=False, indent=2))
            return 0

        if args.cmd in ("build-finalize", "finalize", "build"):
            res = execute_build_finalize(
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

        # Default invocation without subcommand runs Turn-1 extraction safely
        res = execute_extract(None, None, Path("/app/work"), Path("/app/output"))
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
