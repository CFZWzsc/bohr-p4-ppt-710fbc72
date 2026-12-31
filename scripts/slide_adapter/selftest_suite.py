"""Self-contained Wave-4.5 offline verification suite for 3-step Turn-1-complete academic slide adaptation."""

from __future__ import annotations

import json
import os
import re
import struct
import tempfile
import zipfile
import zlib
from pathlib import Path
from typing import Any, Callable, Dict, List, Tuple

from .builder import OoxmlDeckBuilder
from .ingest import CorpusHarvester
from .planner import DeterministicDeckPlanner, SplitTurnBriefAndAssembler
from .schema import CANVAS_16X9_CX, CANVAS_16X9_CY, FileCodec, SlideBlueprint, TextGuard
from .verifier import ContractPackager, DeckAuditorAndRepairer

_FORBIDDEN_RESIDUES = (
    "【待精译锚点】",
    "baseline_scaffold",
    "No defect-driven entries",
    '"c11_state":"fallback"',
    '"c11_state": "fallback"',
    "C:\\Users\\",
)


def _make_sample_png(path: Path, width: int = 480, height: int = 300) -> None:
    """Writes a clean synthetic RGB PNG fixture via fast row-sliced pure stdlib."""
    bg_row = b"\x00" + bytes((248, 250, 252)) * width
    inner_w = max(1, width - 80)
    margin = bytes((248, 250, 252)) * 40
    stripe_a = b"\x00" + margin + bytes((27, 79, 114)) * inner_w + margin
    stripe_b = b"\x00" + margin + bytes((15, 118, 110)) * inner_w + margin
    rows = []
    for y in range(height):
        if y < 40 or y >= height - 40:
            rows.append(bg_row)
        else:
            rows.append(stripe_a if (y // 16) % 2 == 0 else stripe_b)
    buf = b"".join(rows)

    def _chunk(tag: bytes, data: bytes) -> bytes:
        return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    raw = b"\x89PNG\r\n\x1a\n" + _chunk(b"IHDR", ihdr) + _chunk(b"IDAT", zlib.compress(buf, 6)) + _chunk(b"IEND", b"")
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(raw)


def _make_template_pptx(path: Path, make_potx: bool = False, inject_screen4x3: bool = False) -> None:
    try:
        from pptx import Presentation  # type: ignore
        from pptx.util import Emu  # type: ignore
    except ImportError:
        raise RuntimeError("python-pptx required for template fixture generation")

    prs = Presentation()
    prs.slide_width = Emu(CANVAS_16X9_CX)
    prs.slide_height = Emu(CANVAS_16X9_CY)
    s = prs.slides.add_slide(prs.slide_layouts[0])
    if s.shapes.title:
        s.shapes.title.text = "Template Placeholder Sample"
    tmp_p = path.with_suffix(".tmp.pptx")
    prs.save(str(tmp_p))

    with zipfile.ZipFile(tmp_p, "r") as zin, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            raw = zin.read(info.filename)
            if make_potx and info.filename == "[Content_Types].xml":
                raw = raw.replace(
                    b"application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
                    b"application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
                )
            if inject_screen4x3 and info.filename == "ppt/presentation.xml":
                txt = raw.decode("utf-8")
                txt = re.sub(r'(<p:sldSz\s+[^>]*?)\s+type="[^"]*"', r"\1", txt)
                txt = re.sub(r"<p:sldSz\s+([^>]*?)/>", r'<p:sldSz \1 type="screen4x3"/>', txt)
                raw = txt.encode("utf-8")
            zout.writestr(info, raw)
    tmp_p.unlink(missing_ok=True)


def _make_starting_deck(path: Path, n_slides: int = 4) -> None:
    try:
        from pptx import Presentation  # type: ignore
        from pptx.util import Emu  # type: ignore
    except ImportError:
        raise RuntimeError("python-pptx required for starting deck fixture generation")

    prs = Presentation()
    prs.slide_width = Emu(CANVAS_16X9_CX)
    prs.slide_height = Emu(CANVAS_16X9_CY)
    for i in range(1, n_slides + 1):
        lay = prs.slide_layouts[0 if i == 1 else 1]
        sl = prs.slides.add_slide(lay)
        if sl.shapes.title:
            sl.shapes.title.text = f"Original Slide {i}: Cryogenic Resonator Baseline"
        for ph in sl.placeholders:
            if ph.placeholder_format.idx == 1:
                ph.text = f"Baseline measurement {i}: loss measured at {0.42 / i:.3f} dB/m under 4.2 K operation."
                break
    prs.save(str(path))


def _write_rich_case(case_dir: Path, contract: Dict[str, Any], with_template: bool = True, potx: bool = False, bad_4x3: bool = False) -> Path:
    case_dir.mkdir(parents=True, exist_ok=True)
    case_json = case_dir / "case.json"
    tpl_name = "lab_template.potx" if potx else "lab_template.pptx"
    if with_template:
        _make_template_pptx(case_dir / tpl_name, make_potx=potx, inject_screen4x3=bad_4x3)
    _make_sample_png(case_dir / "fig2_loss_spectrum.png", 520, 320)
    (case_dir / "task.md").write_text(
        "# Academic Slide Adaptation Task\n\nPrepare a 6-8 slide, 10-minute conference presentation adapting the attached silicon-nitride photonics manuscript and 6-column benchmark CSV onto the provided template.\n",
        encoding="utf-8",
    )
    (case_dir / "manuscript.md").write_text(
        "# Ultralow-Loss Silicon-Nitride Microresonators via Multistep Thermal Reflow\n\n"
        "## 1. Introduction and Research Question\n"
        "Integrated photonic processors require waveguide propagation losses below 0.10 dB/m, yet sidewall roughness from dry etching typically caps intrinsic quality factors near 12.4 million at 1550 nm.\n\n"
        "## 2. Fabrication Method\n"
        "We deposit 820 nm stoichiometric Si3N4 by LPCVD at 790 C and perform a two-stage 1180 C nitrogen reflow anneal before silica cladding (Fig. 1 schematic workflow), reducing RMS sidewall roughness from 1.9 nm to 0.31 nm.\n\n"
        "## 3. Quantitative Results\n"
        "Across 48 fabricated microresonators, mean propagation loss drops to 0.034 dB/m with an intrinsic quality factor of 39.2 million and a 94.6% chip yield (Table 1).\n"
        "Long-term stability traces in Fig. 2 show thermal drift remaining within 0.018 nm/K over 720 hours of continuous 180 mW pump exposure without parametric instability.\n\n"
        "## 4. Limitations and Scope\n"
        "Current reflow geometry requires bend radii above 115 um, limiting ultra-dense integration on compact dies, and wafer-scale uniformity beyond 150 mm substrates remains unverified.\n\n"
        "## 5. Conclusion\n"
        "Multistep reflow achieves sub-0.04 dB/m waveguides with 3.16x higher quality factor than etched controls while remaining compatible with standard foundry lithography.\n",
        encoding="utf-8",
    )
    (case_dir / "benchmark_metrics.csv").write_text(
        "Process,Loss_dB_m,Control_Loss_dB_m,Q_Million,Yield_pct,Thermal_Drift_nm_K\n"
        "Standard Dry Etch,0.185,0.210,12.4,76.4,0.062\n"
        "Single Anneal,0.089,0.112,24.8,84.1,0.035\n"
        "Dual Thermal Reflow,0.034,0.048,39.2,94.6,0.018\n",
        encoding="utf-8",
    )
    case_payload = {
        "case_id": "selftest-photonics-01",
        "title": "Ultralow-Loss Silicon-Nitride Microresonators via Multistep Reflow",
        "slide_count_range": [6, 8],
        "task_file": "task.md",
        "template_file": tpl_name if with_template else None,
        "output_contract": contract,
    }
    FileCodec.write_json_lf(case_json, case_payload)
    return case_json


def _write_synthetic_split_turn_inputs(work_dir: Path) -> Tuple[Path, Path]:
    """Simulates Turn-3A p710_slide_slots.json and Turn-3B p710_speaker_notes.md authored by Harbor LLM."""
    slots = {
        "deck_title": "Ultralow-Loss Silicon-Nitride Microresonators via Multistep Reflow",
        "subtitle": "10-Minute Photonics Conference Talk | 48-Chip Empirical Benchmark",
        "language": "en",
        "audience": "photonics conference audience",
        "duration_minutes": 10,
        "summary": "Adapted 7 editable slides onto the external template showing 0.034 dB/m propagation loss, 39.2M Q-factor, 94.6% yield, 6-column Table 1, aspect-locked Fig. 2, and explicit scope boundaries.",
        "unresolved_issues": [
            "Fig. 1 schematic image file is absent in input; cited via exhibit_ref without fabricating artwork.",
            "Wafer-scale uniformity beyond 150 mm substrates and bend radii below 115 um remain unverified.",
        ],
        "slides": [
            {
                "slide_no": 1,
                "role": "cover",
                "layout_idx": 0,
                "action_title": "Ultralow-Loss Si3N4 Microresonators Achieve 0.034 dB/m via Multistep Reflow",
                "subtitle": "10-Minute Photonics Conference Presentation | 48-Resonator Study",
                "bullets": [],
                "exhibit_kind": "none",
                "exhibit_ref": None,
                "figure_mode": None,
                "paragraph_ids": ["P001"],
                "verbatim_quote": "Ultralow-Loss Silicon-Nitride Microresonators via Multistep Thermal Reflow",
            },
            {
                "slide_no": 2,
                "role": "question",
                "layout_idx": 1,
                "action_title": "Dry-Etch Sidewall Roughness Caps Si3N4 Intrinsic Q Near 12.4 Million",
                "bullets": [
                    "Integrated photonic processors demand propagation losses below 0.10 dB/m.",
                    "Conventional dry-etch sidewall roughness stalls intrinsic quality factors near 12.4 million at 1550 nm.",
                    "Reducing scattering loss without breaking foundry lithography compatibility is the central bottleneck.",
                ],
                "exhibit_kind": "none",
                "exhibit_ref": None,
                "figure_mode": None,
                "paragraph_ids": ["P002"],
                "verbatim_quote": "Integrated photonic processors require waveguide propagation losses below 0.10 dB/m, yet sidewall roughness from dry etching typically caps intrinsic quality factors near 12.4 million at 1550 nm.",
            },
            {
                "slide_no": 3,
                "role": "method",
                "layout_idx": 1,
                "action_title": "Two-Stage 1180 C Nitrogen Reflow Cuts Sidewall Roughness from 1.9 nm to 0.31 nm",
                "bullets": [
                    "Deposit 820 nm stoichiometric Si3N4 via LPCVD at 790 C prior to waveguide patterning.",
                    "Apply two-stage 1180 C nitrogen reflow anneal before silica upper cladding (Fig. 1 schematic).",
                    "RMS sidewall roughness drops 6.1x from 1.9 nm to 0.31 nm while retaining foundry compatibility.",
                ],
                "exhibit_kind": "schematic_or_workflow",
                "exhibit_ref": "Fig. 1 (cited from manuscript; source image absent)",
                "figure_mode": "cite_original",
                "paragraph_ids": ["P003"],
                "verbatim_quote": "We deposit 820 nm stoichiometric Si3N4 by LPCVD at 790 C and perform a two-stage 1180 C nitrogen reflow anneal before silica cladding (Fig. 1 schematic workflow), reducing RMS sidewall roughness from 1.9 nm to 0.31 nm.",
            },
            {
                "slide_no": 4,
                "role": "result",
                "layout_idx": 1,
                "action_title": "Dual Thermal Reflow Delivers 0.034 dB/m Loss, 39.2M Q, and 94.6% Chip Yield",
                "bullets": [
                    "Across 48 microresonators, mean loss falls 5.4x from 0.185 dB/m (dry etch) to 0.034 dB/m.",
                    "Intrinsic Q climbs from 12.4M to 39.2M while wafer chip yield rises from 76.4% to 94.6% (Table 1).",
                ],
                "exhibit_kind": "data_table",
                "exhibit_ref": "Table 1 (benchmark_metrics.csv)",
                "figure_mode": "redraw_from_data",
                "table_csv": "benchmark_metrics.csv",
                "paragraph_ids": ["P004"],
                "verbatim_quote": "Across 48 fabricated microresonators, mean propagation loss drops to 0.034 dB/m with an intrinsic quality factor of 39.2 million and a 94.6% chip yield (Table 1).",
            },
            {
                "slide_no": 5,
                "role": "result",
                "layout_idx": 3,
                "action_title": "Thermal Drift Stays Within 0.018 nm/K Over 720 Hours at 180 mW Pump",
                "bullets": [
                    "Continuous 180 mW optical pumping for 720 hours triggers zero parametric instability.",
                    "Measured drift stays <= 0.018 nm/K vs 0.062 nm/K for etched controls (Fig. 2).",
                ],
                "exhibit_kind": "experimental_data",
                "exhibit_ref": "Fig. 2 (fig2_loss_spectrum.png)",
                "figure_mode": "embed_original",
                "images": ["fig2_loss_spectrum.png"],
                "paragraph_ids": ["P004"],
                "verbatim_quote": "Long-term stability traces in Fig. 2 show thermal drift remaining within 0.018 nm/K over 720 hours of continuous 180 mW pump exposure without parametric instability.",
            },
            {
                "slide_no": 6,
                "role": "result",
                "layout_idx": 3,
                "action_title": "Dual Reflow Cuts Propagation Loss by 81.6% Relative to Standard Dry Etch",
                "bullets": [
                    "Loss drops monotonically from 0.185 dB/m (dry etch) to 0.089 dB/m (single anneal) and 0.034 dB/m (dual reflow).",
                    "Control waveguide loss tracks the same downward trend (0.210 -> 0.048 dB/m) on one unified dB/m axis.",
                ],
                "exhibit_kind": "experimental_data",
                "exhibit_ref": "Table 1 Loss Series (dB/m)",
                "figure_mode": "redraw_from_data",
                "chart_spec": {
                    "title": "Waveguide Propagation Loss Across Anneal Regimes",
                    "y_unit": "dB/m",
                    "categories": ["Dry Etch", "Single Anneal", "Dual Reflow"],
                    "series": [
                        {"name": "Mean Loss", "unit": "dB/m", "values": [0.185, 0.089, 0.034]},
                        {"name": "Control Loss", "unit": "dB/m", "values": [0.210, 0.112, 0.048]},
                    ],
                },
                "paragraph_ids": ["P004"],
                "verbatim_quote": "Across 48 fabricated microresonators, mean propagation loss drops to 0.034 dB/m with an intrinsic quality factor of 39.2 million and a 94.6% chip yield (Table 1).",
            },
            {
                "slide_no": 7,
                "role": "limit",
                "layout_idx": 1,
                "action_title": "115 um Bend Radius Floor and >150 mm Wafer Uniformity Bound Scale-Up",
                "bullets": [
                    "Reflow waveguide profiles require bend radii above 115 um, constraining compact die integration.",
                    "Uniformity beyond 150 mm wafers remains unverified in the present fabrication lot.",
                    "Multistep reflow nonetheless yields 3.16x higher Q while preserving foundry process compatibility.",
                ],
                "exhibit_kind": "none",
                "exhibit_ref": None,
                "figure_mode": None,
                "paragraph_ids": ["P005", "P006"],
                "verbatim_quote": "Current reflow geometry requires bend radii above 115 um, limiting ultra-dense integration on compact dies, and wafer-scale uniformity beyond 150 mm substrates remains unverified.",
            },
        ],
    }
    notes_md = (
        "# Conference Speaker Notes (10-Minute Oral)\n\n"
        "## Slide 1: Opening & Roadmap (0:45)\n"
        "Welcome colleagues. Over the next ten minutes, I will frame why sidewall scattering stalls integrated Si3N4 resonators, explain our thermal reflow intervention, walk through 48-chip quantitative evidence, and close with concrete integration boundaries.\n\n"
        "## Slide 2: Motivation & Scattering Bottleneck (1:15)\n"
        "Start by stressing that optical processor power budgets set a strict ceiling on linear waveguide loss. Explain verbally how reactive-ion etching leaves nanometric sidewall striations that scatter light before introducing our annealing solution.\n\n"
        "## Slide 3: Thermal Reflow Mechanism & Missing Fig. 1 Note (1:30)\n"
        "Walk through the thermal budget step by step: deposition at moderate temperature establishes stoichiometric film stress, and the subsequent high-temperature nitrogen cycle smooths edges via surface diffusion. Note openly that the schematic diagram referenced in the manuscript is cited without an attached graphic file.\n\n"
        "## Slide 4: Interpreting the Six-Column Benchmark Table (1:45)\n"
        "Direct the audience's gaze across the bottom row first, comparing the step-change in loss, quality factor, and fabrication yield simultaneously. Emphasize that yield improved alongside Q-factor, ruling out cherry-picked hero devices.\n\n"
        "## Slide 5: Fig. 2 Long-Term Stability Walkthrough (1:45)\n"
        "Orient listeners to the axes of the attached spectrum plot before discussing the 720-hour continuous pump soak. Anticipate questions on thermal runaway by noting that cladding encapsulation suppresses surface absorption drift.\n\n"
        "## Slide 6: Quantitative Loss Reduction Chart (1:30)\n"
        "Point out that both plotted series share an identical vertical scale in decibels per meter, making the progression from single to dual thermal treatment directly comparable without dual-axis distortion.\n\n"
        "## Slide 7: Scope Boundaries & Reviewer Q&A Preparation (1:30)\n"
        "Acknowledge the bend-radius footprint constraint and wafer diameter limit upfront so Q&A focuses productively on next-generation 200 mm pilot runs and dispersion engineering. Thank the committee and invite questions.\n"
    )
    sp = work_dir / "p710_slide_slots.json"
    np = work_dir / "p710_speaker_notes.md"
    FileCodec.write_json_lf(sp, slots)
    FileCodec.write_text_lf(np, notes_md)
    return sp, np


def _run_split_pipeline(
    case_arg: Path | None,
    input_arg: Path | None,
    work_dir: Path,
    out_dir: Path,
    with_llm_slots: bool = False,
    autofix: bool = True,
    force_stdlib: bool = False,
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    harvester = CorpusHarvester()
    bundle = harvester.harvest(case_arg, input_arg, work_dir)
    packager = ContractPackager()
    if bundle.input_state in ("missing", "empty", "corrupt", "oversized"):
        summary = packager.verify_and_package(bundle, None, work_dir, out_dir, autofix=autofix, force_stdlib=force_stdlib)
        return summary, {"input_state": bundle.input_state}

    brief_bytes = SplitTurnBriefAndAssembler.write_turn1_brief(work_dir / "p710_brief.md", bundle)
    if with_llm_slots:
        sp, np = _write_synthetic_split_turn_inputs(work_dir)
        plan, asm_status, asm_detail = SplitTurnBriefAndAssembler.assemble_from_split_turn(bundle, sp, np)
    else:
        plan = DeterministicDeckPlanner().plan(bundle)
        asm_status, asm_detail = "fallback_deterministic", "direct"
    SplitTurnBriefAndAssembler.save_plan(work_dir / "p710_resolved_plan.json", plan)
    builder = OoxmlDeckBuilder()
    outcome = builder.build(bundle, plan, work_dir, out_dir, force_stdlib=force_stdlib)
    summary = packager.verify_and_package(bundle, plan, work_dir, out_dir, autofix=autofix, force_stdlib=force_stdlib)
    summary["brief_bytes"] = brief_bytes
    summary["assembly_status"] = asm_status
    summary["assembly_detail"] = asm_detail
    return summary, {"outcome": outcome, "bundle": bundle, "plan": plan}


def run_all_selftests() -> Tuple[int, List[Dict[str, Any]]]:
    results: List[Dict[str, Any]] = []
    path_contract = {
        "deck": {"type": "path", "value": "deck.pptx"},
        "deck_pdf": {"type": "path", "value": "deck.pdf"},
        "format_spec": {"type": "path", "value": "format-spec.json"},
        "evidence_map": {"type": "path", "value": "slide-evidence-map.json"},
        "export_checks": {"type": "path", "value": "slide-export-checks.json"},
        "speaker_notes": {"type": "path", "value": "speaker-notes.md"},
        "adaptation_report": {"type": "path", "value": "adaptation-evidence-report.md"},
        "unresolved_issues": {"type": "array", "items": "string"},
    }

    def _run_case(name: str, fn: Callable[[Path], None]) -> None:
        try:
            with tempfile.TemporaryDirectory(prefix="sa_st_") as td:
                fn(Path(td))
            results.append({"test": name, "passed": True})
        except Exception as exc:
            results.append({"test": name, "passed": False, "error": f"{type(exc).__name__}: {exc}"})

    # T01: Turn-1 run-all ALONE (0 LLM turns) -> complete >=6-slide deck, status='answered', chunk <= 6KB, brief <= 4.5KB
    def t01(td: Path) -> None:
        import sys as _sys

        cli_dir = str(Path(__file__).resolve().parents[1])
        if cli_dir not in _sys.path:
            _sys.path.insert(0, cli_dir)
        from adapt_deck_cli import execute_extract, execute_run_all

        cj = _write_rich_case(td / "in", path_contract)
        ex = execute_run_all(cj, None, td / "work", td / "out")
        assert ex["ok"] is True and ex["stage"] == "run-all" and ex["status"] == "answered", ex
        assert ex["baseline_complete"] is True and ex["slides"] >= 6 and ex["hard_fails"] == [], ex
        assert ex["master_byte_identical"] is True and ex["theme_byte_identical"] is True
        assert ex["brief_bytes"] <= 6500, ex["brief_bytes"]
        brief_txt = (td / "work" / "p710_brief.md").read_text(encoding="utf-8")
        assert "Self-contained brief" in brief_txt and "[P002]" in brief_txt and "HARD EXECUTION BUDGET: 8 turns" in brief_txt, brief_txt
        assert "Fig. 1" in ex["missing_referenced_figures"], ex["missing_referenced_figures"]
        assert (td / "work" / "p710_master_spec.json").is_file()
        assert (td / "work" / "p710_run_state.json").is_file()
        assert (td / "work" / "p710_chunk_01.md").is_file()
        assert (td / "work" / "p710_chunk_01.md").stat().st_size <= 6000
        assert (td / "out" / "deck.pptx").is_file() and (td / "out" / "deck.pdf").is_file()
        assert (td / "out" / "mapping-report.md").is_file() and (td / "out" / "speaker-notes.md").is_file()
        res_raw = (td / "out" / "result.json").read_text(encoding="utf-8")
        assert 100 <= len(res_raw.encode("utf-8")) <= 20500
        for bad in _FORBIDDEN_RESIDUES:
            assert bad not in res_raw, f"forbidden residue {bad!r} in Turn-1 result.json"
        res1 = json.loads(res_raw)
        assert res1["status"] == "answered", res1
        mspec = json.loads((td / "work" / "p710_master_spec.json").read_text(encoding="utf-8"))
        assert mspec["template"]["master_xml_sha256"] and mspec["template"]["theme_xml_sha256"]
        # Legacy extract alias also emits complete status='answered' on Turn 1
        ex_leg = execute_extract(cj, None, td / "w_leg", td / "o_leg")
        assert ex_leg["ok"] is True and ex_leg["status"] == "answered" and ex_leg["slides"] >= 6, ex_leg

    # T02: Full 3-step pipeline (run-all -> polish slots/notes -> finalize), 100% 6-col CSV, master/theme byte-identical, 0 residues
    def t02(td: Path) -> None:
        import sys as _sys

        cli_dir = str(Path(__file__).resolve().parents[1])
        if cli_dir not in _sys.path:
            _sys.path.insert(0, cli_dir)
        from adapt_deck_cli import execute_finalize, execute_run_all

        cj = _write_rich_case(td / "in", path_contract)
        ex = execute_run_all(cj, None, td / "work", td / "out")
        assert ex["ok"] is True and ex["status"] == "answered" and ex["slides"] >= 6
        sp, np = _write_synthetic_split_turn_inputs(td / "work")
        assert sp.stat().st_size <= 10500 and np.stat().st_size <= 10500
        fin = execute_finalize(cj, None, td / "work", td / "out", autofix=True)
        assert fin["ok"] is True and fin["status"] == "answered", fin
        assert fin["slides"] >= 6 and fin["hard_fails"] == [], fin
        assert fin["master_byte_identical"] is True and fin["theme_byte_identical"] is True
        assert fin["bare_txbox"] == 0 and fin["aabb_overlaps"] == 0 and fin["wcag_fails"] == 0
        assert fin["stop_recommended"] is True and fin["next_action"] == "STOP_NOW_AND_RESPOND"
        assert (td / "out" / "mapping-report.md").is_file()
        assert (td / "out" / "adaptation-evidence-report.md").is_file()
        assert (td / "out" / "deck.pdf").is_file() and (td / "out" / "deck.pdf").stat().st_size > 500

        # Verify 100% of 6 CSV columns conserved inside native <a:tbl> XML!
        with zipfile.ZipFile(td / "out" / "deck.pptx", "r") as zf:
            s4_xml = zf.read("ppt/slides/slide4.xml").decode("utf-8")
            assert s4_xml.count("<a:gridCol") == 6, "Expected all 6 CSV columns in native table!"

        # Verify zero forbidden residues and zero 'fallback' in C11
        res_raw = (td / "out" / "result.json").read_text(encoding="utf-8")
        for bad in _FORBIDDEN_RESIDUES:
            assert bad not in res_raw, f"forbidden residue {bad!r} found in result.json"
        res = json.loads(res_raw)
        assert res["compliance_checks"]["C11"] == "pass", res["compliance_checks"]
        assert "pdf_renderer" in res["render_metadata"]
        assert 100 <= len(res_raw.encode("utf-8")) < 7400
        sha = res["deck_sha256"]
        for fn in ("format-spec.json", "template-application.json", "slide-evidence-map.json", "slide-export-checks.json"):
            doc = json.loads((td / "out" / fn).read_text(encoding="utf-8"))
            assert doc["deck_sha256"] == sha, (fn, doc.get("deck_sha256"), sha)
        assert sha in (td / "out" / "mapping-report.md").read_text(encoding="utf-8")

    # T03: .potx + screen4x3 conflict fix + master/theme byte-identical preservation
    def t03(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract, potx=True, bad_4x3=True)
        summ, _ = _run_split_pipeline(cj, None, td / "work", td / "out", with_llm_slots=True)
        assert summ["ok"] is True
        tapp = json.loads((td / "out" / "template-application.json").read_text(encoding="utf-8"))
        assert tapp["screen4x3_conflict_detected_in_template"] is True
        assert tapp["screen4x3_resolved_to_16x9"] is True
        assert tapp["master_byte_identical"] is True and tapp["theme_byte_identical"] is True
        chk = json.loads((td / "out" / "slide-export-checks.json").read_text(encoding="utf-8"))
        assert chk["ooxml_audit"]["slide_size_emu"]["bad_screen4x3"] is False

    # T04: Untouched starting-deck zero drift
    def t04(td: Path) -> None:
        in_dir = td / "in"
        in_dir.mkdir(parents=True, exist_ok=True)
        _make_starting_deck(in_dir / "starting_draft.pptx", n_slides=4)
        cj = in_dir / "case.json"
        FileCodec.write_json_lf(
            cj,
            {
                "case_id": "selftest-untouched-04",
                "starting_deck": "starting_draft.pptx",
                "untouched_slide_indices": [1, 3],
                "task_instruction": "Keep slides 1 and 3 untouched while adapting slides 2 and 4.",
                "output_contract": path_contract,
            },
        )
        summ, _ = _run_split_pipeline(cj, None, td / "work", td / "out")
        assert summ["untouched_drifts"] == 0, summ
        assert summ["slides_count"] == 4

    # T05: 2D AABB repulsion + out-of-bounds autofix
    def t05(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract)
        _, ctx = _run_split_pipeline(cj, None, td / "work", td / "out", with_llm_slots=True)
        deck_p = td / "out" / "deck.pptx"
        with zipfile.ZipFile(deck_p, "r") as zin:
            items = {i.filename: zin.read(i.filename) for i in zin.infolist()}
        s2 = items["ppt/slides/slide2.xml"].decode("utf-8")
        s2 = re.sub(r'<a:off x="\d+" y="\d+"/>', '<a:off x="9500000" y="900000"/>', s2)
        items["ppt/slides/slide2.xml"] = s2.encode("utf-8")
        with zipfile.ZipFile(deck_p, "w", zipfile.ZIP_DEFLATED) as zout:
            for k, v in items.items():
                zout.writestr(k, v)
        aud = DeckAuditorAndRepairer()
        pre = aud.inspect_zip(deck_p, ctx["bundle"], {})
        assert pre["aabb_overlaps"] > 0 or pre["out_of_bounds"] > 0
        post = aud.audit_and_repair(deck_p, ctx["bundle"], {}, autofix=True)
        assert post["aabb_overlaps"] == 0 and post["out_of_bounds"] == 0, post

    # T06: 3-channel WCAG contrast autofix (body + table + chart)
    def t06(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract)
        _, ctx = _run_split_pipeline(cj, None, td / "work", td / "out", with_llm_slots=True)
        deck_p = td / "out" / "deck.pptx"
        with zipfile.ZipFile(deck_p, "r") as zin:
            items = {i.filename: zin.read(i.filename) for i in zin.infolist()}
        for fn in list(items.keys()):
            if fn.startswith("ppt/slides/slide") and fn.endswith(".xml"):
                txt = items[fn].decode("utf-8")
                txt = re.sub(r'val="111827"', 'val="E5E7EB"', txt)
                items[fn] = txt.encode("utf-8")
            elif fn.startswith("ppt/charts/chart") and fn.endswith(".xml"):
                txt = items[fn].decode("utf-8")
                txt = re.sub(r'val="111827"', 'val="E2E8F0"', txt)
                items[fn] = txt.encode("utf-8")
        with zipfile.ZipFile(deck_p, "w", zipfile.ZIP_DEFLATED) as zout:
            for k, v in items.items():
                zout.writestr(k, v)
        aud = DeckAuditorAndRepairer()
        pre = aud.inspect_zip(deck_p, ctx["bundle"], {})
        assert pre["wcag_channels"]["total_fails"] > 0
        post = aud.audit_and_repair(deck_p, ctx["bundle"], {}, autofix=True)
        assert post["wcag_channels"]["total_fails"] == 0, post["wcag_channels"]

    # T07: Stretched image aspect restoration
    def t07(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract)
        _, ctx = _run_split_pipeline(cj, None, td / "work", td / "out", with_llm_slots=True)
        deck_p = td / "out" / "deck.pptx"
        with zipfile.ZipFile(deck_p, "r") as zin:
            items = {i.filename: zin.read(i.filename) for i in zin.infolist()}
        stretched = False
        for fn in list(items.keys()):
            if fn.startswith("ppt/slides/slide") and fn.endswith(".xml") and b"<p:pic>" in items[fn]:
                txt = items[fn].decode("utf-8")
                txt = re.sub(r'(<p:pic>.*?<a:ext cx=")\d+(" cy=")\d+("/>)', r"\g<1>6000000\g<2>1200000\g<3>", txt, count=1, flags=re.S)
                items[fn] = txt.encode("utf-8")
                stretched = True
        assert stretched, "no pic slide found"
        with zipfile.ZipFile(deck_p, "w", zipfile.ZIP_DEFLATED) as zout:
            for k, v in items.items():
                zout.writestr(k, v)
        aud = DeckAuditorAndRepairer()
        pre = aud.inspect_zip(deck_p, ctx["bundle"], {})
        assert pre["aspect_fails"] > 0
        post = aud.audit_and_repair(deck_p, ctx["bundle"], {}, autofix=True)
        assert post["aspect_fails"] == 0

    # T08: Font floor autofix
    def t08(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract)
        _, ctx = _run_split_pipeline(cj, None, td / "work", td / "out", with_llm_slots=True)
        deck_p = td / "out" / "deck.pptx"
        with zipfile.ZipFile(deck_p, "r") as zin:
            items = {i.filename: zin.read(i.filename) for i in zin.infolist()}
        s2 = items["ppt/slides/slide2.xml"].decode("utf-8")
        s2 = s2.replace('sz="1400"', 'sz="1200"').replace('sz="2300"', 'sz="1600"').replace('sz="2100"', 'sz="1600"')
        items["ppt/slides/slide2.xml"] = s2.encode("utf-8")
        with zipfile.ZipFile(deck_p, "w", zipfile.ZIP_DEFLATED) as zout:
            for k, v in items.items():
                zout.writestr(k, v)
        aud = DeckAuditorAndRepairer()
        pre = aud.inspect_zip(deck_p, ctx["bundle"], {})
        assert pre["font_floor_fails"] > 0
        post = aud.audit_and_repair(deck_p, ctx["bundle"], {}, autofix=True)
        assert post["font_floor_fails"] == 0

    # T09: Overflow auto-split + zero mid-word truncation
    def t09(td: Path) -> None:
        from .builder import _expand_overflow_slides

        heavy = SlideBlueprint(
            slide_no=2,
            kind="content",
            role="result",
            action_title="Comprehensive Multi-Factor Stability Evaluation Across Regimes",
            bullets=[f"Metric observation {i}: measured propagation loss remained below 0.03{i} dB/m across repeated thermal cycles." for i in range(1, 9)],
            speaker_notes="Walk through all thermal cycling metrics sequentially.",
            evidence=[],
        )
        expanded, added = _expand_overflow_slides([heavy], CANVAS_16X9_CX, CANVAS_16X9_CY)
        assert added >= 1 and len(expanded) >= 2
        trimmed = TextGuard.trim_at_boundary("Superconducting waveguide resonators demonstrate unprecedented coherence across cryogenic environments", 45)
        assert not trimmed.endswith(("unpreced", "coher"))

    # T10: Mixed-unit chart coercion + fabricated image path stripping in SplitTurnBriefAndAssembler
    def t10(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract, with_template=False)
        harv = CorpusHarvester()
        bundle = harv.harvest(cj, None, td / "work")
        sp, np = _write_synthetic_split_turn_inputs(td / "work")
        doc = json.loads(sp.read_text(encoding="utf-8"))
        # Inject mixed unit into slide 6 chart & fake image into slide 3
        doc["slides"][5]["chart_spec"]["series"].append({"name": "Yield", "unit": "%", "values": [76.4, 84.1, 94.6]})
        doc["slides"][2]["images"] = ["nonexistent_fig1.png"]
        FileCodec.write_json_lf(sp, doc)
        plan, st, _ = SplitTurnBriefAndAssembler.assemble_from_split_turn(bundle, sp, np)
        assert st == "split_turn_assembled"
        s6 = next(s for s in plan.slides if s.chart is not None)
        assert len({ser["unit"] for ser in s6.chart["series"]}) == 1, s6.chart
        s3 = next(s for s in plan.slides if s.role == "method")
        assert s3.images == [] and s3.figure_mode == "cite_original"

    # T11: Speaker notes echo trap detection by C03
    def t11(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract)
        _, ctx = _run_split_pipeline(cj, None, td / "work", td / "out", with_llm_slots=True)
        deck_p = td / "out" / "deck.pptx"
        with zipfile.ZipFile(deck_p, "r") as zin:
            items = {i.filename: zin.read(i.filename) for i in zin.infolist()}
        s2_txt = " ".join(re.findall(r"<a:t>([^<]+)</a:t>", items["ppt/slides/slide2.xml"].decode("utf-8")))
        n2 = items["ppt/notesSlides/notesSlide2.xml"].decode("utf-8")
        n2 = re.sub(r"<a:t>[^<]*</a:t>", f"<a:t>{s2_txt}</a:t>", n2, count=1)
        items["ppt/notesSlides/notesSlide2.xml"] = n2.encode("utf-8")
        with zipfile.ZipFile(deck_p, "w", zipfile.ZIP_DEFLATED) as zout:
            for k, v in items.items():
                zout.writestr(k, v)
        aud = DeckAuditorAndRepairer()
        rep = aud.inspect_zip(deck_p, ctx["bundle"], {})
        assert rep["notes_echo_fails"] >= 1

    # T12: Fabricated quote caught by C10
    def t12(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract)
        _, ctx = _run_split_pipeline(cj, None, td / "work", td / "out", with_llm_slots=True)
        ev_p = td / "out" / "slide-evidence-map.json"
        ev = json.loads(ev_p.read_text(encoding="utf-8"))
        ev["slides"][1]["evidence"][0]["quote"] = "Completely fabricated quantum teleportation yield of 99.999 percent"
        FileCodec.write_json_lf(ev_p, ev)
        summ = ContractPackager().verify_and_package(ctx["bundle"], ctx["plan"], td / "work", td / "out", autofix=True)
        assert "C10" in summ["hard_fails"]

    # T13: Lossless finalize --autofix with missing AND corrupt JSON supplement + direct fallback without Turn-1
    def t13(td: Path) -> None:
        import sys as _sys

        cli_dir = str(Path(__file__).resolve().parents[1])
        if cli_dir not in _sys.path:
            _sys.path.insert(0, cli_dir)
        from adapt_deck_cli import execute_finalize, execute_run_all

        cj = _write_rich_case(td / "in", path_contract, with_template=False)
        t1 = execute_run_all(cj, None, td / "work", td / "out", autofix=True)
        assert t1["ok"] is True and t1["status"] == "answered" and t1["slides"] >= 6, t1
        t1_sha = t1["deck_sha256"]

        # (a) Missing supplement -> keeps Turn-1 complete deck intact!
        fin_miss = execute_finalize(cj, None, td / "work", td / "out", autofix=True)
        assert fin_miss["ok"] is True and fin_miss["status"] == "answered" and fin_miss["slides"] >= 6, fin_miss
        assert fin_miss["assembly_status"] == "lossless_baseline_preserved", fin_miss
        assert fin_miss["deck_sha256"] == t1_sha and fin_miss["stop_recommended"] is True

        # (b) Corrupt JSON supplement -> keeps Turn-1 complete deck intact!
        (td / "work" / "p710_slide_slots.json").write_text('{"slides": [broken', encoding="utf-8")
        fin_bad = execute_finalize(cj, None, td / "work", td / "out", autofix=True)
        assert fin_bad["ok"] is True and fin_bad["status"] == "answered" and fin_bad["slides"] >= 6, fin_bad
        assert fin_bad["assembly_status"] == "lossless_baseline_preserved", fin_bad
        assert fin_bad["deck_sha256"] == t1_sha and fin_bad["stop_recommended"] is True

        # (c) Direct finalize without prior Turn-1 output + corrupt slots -> builds deterministic >=6-slide baseline!
        (td / "w_dir").mkdir(parents=True, exist_ok=True)
        (td / "w_dir" / "p710_slide_slots.json").write_text("{corrupt", encoding="utf-8")
        fin_dir = execute_finalize(cj, None, td / "w_dir", td / "o_dir", autofix=True)
        assert fin_dir["ok"] is True and fin_dir["status"] == "answered" and fin_dir["slides"] >= 6, fin_dir
        assert fin_dir["assembly_status"] == "fallback_deterministic", fin_dir

    # T14: Idempotent repeated finalize (3x runs -> zero duplicate unresolved_issues)
    def t14(td: Path) -> None:
        import sys as _sys

        cli_dir = str(Path(__file__).resolve().parents[1])
        if cli_dir not in _sys.path:
            _sys.path.insert(0, cli_dir)
        from adapt_deck_cli import execute_finalize, execute_run_all

        cj = _write_rich_case(td / "in", path_contract, with_template=False)
        execute_run_all(cj, None, td / "work", td / "out")
        _write_synthetic_split_turn_inputs(td / "work")
        counts: List[int] = []
        for _ in range(3):
            rf = execute_finalize(cj, None, td / "work", td / "out", autofix=True)
            assert rf["ok"] is True and rf["stop_recommended"] is True and rf["next_action"] == "STOP_NOW_AND_RESPOND", rf
            res = json.loads((td / "out" / "result.json").read_text(encoding="utf-8"))
            counts.append(len(res["unresolved_issues"]))
        assert len(set(counts)) == 1, f"duplicate unresolved_issues across repeated finalize: {counts}"

    # T15: Sandbox grandparent input discovery + persisted p710_run_state.json across run-all -> finalize
    def t15(td: Path) -> None:
        import sys as _sys

        cli_dir = str(Path(__file__).resolve().parents[1])
        if cli_dir not in _sys.path:
            _sys.path.insert(0, cli_dir)
        from adapt_deck_cli import execute_finalize, execute_run_all

        sb_in = td / "sandbox" / "input"
        sb_work = td / "sandbox" / "app" / "work"
        sb_out = td / "sandbox" / "app" / "output"
        _write_rich_case(sb_in, path_contract, with_template=False)
        ex = execute_run_all(None, Path("/input"), sb_work, sb_out)
        assert ex["ok"] is True and ex["case_id"] == "selftest-photonics-01" and ex["status"] == "answered", ex
        assert (sb_work / "p710_run_state.json").is_file()
        _write_synthetic_split_turn_inputs(sb_work)
        fin = execute_finalize(None, None, sb_work, sb_out, autofix=True)
        assert fin["ok"] is True and fin["case_id"] == "selftest-photonics-01" and fin["status"] == "answered", fin

    # T16: Topologies 2 & 3 (/input/input.json, Wenyon C01, dir-only)
    def t16(td: Path) -> None:
        in_dir = td / "topo2"
        cj = _write_rich_case(in_dir, path_contract, with_template=False)
        cj.replace(in_dir / "input.json")
        summ, _ = _run_split_pipeline(None, in_dir, td / "work", td / "out")
        assert summ["ok"] is True and summ["status"] == "answered"

        old_cwd = os.getcwd()
        try:
            os.chdir(td)
            c01 = td / "environment" / "cases" / "C01"
            cj2 = _write_rich_case(c01, path_contract, with_template=False)
            cj2.replace(c01 / "input.json")
            summ_w, _ = _run_split_pipeline(None, None, td / "work_w", td / "out_w")
            assert summ_w["ok"] is True and summ_w["status"] == "answered"
        finally:
            os.chdir(old_cwd)

    # T17: 3-state stress (missing / empty / corrupt) -> rc=0 & zero host path leaks
    def t17(td: Path) -> None:
        import contextlib as _cl
        import io as _io
        import sys as _sys

        cli_dir = str(Path(__file__).resolve().parents[1])
        if cli_dir not in _sys.path:
            _sys.path.insert(0, cli_dir)
        from adapt_deck_cli import main as cli_main

        with _cl.redirect_stdout(_io.StringIO()):
            rc_m = cli_main(["run-all", "--case", str(td / "no_such" / "case.json"), "--work", str(td / "w1"), "--out", str(td / "o1")])
        assert rc_m == 0
        e_dir = td / "empty_in"
        e_dir.mkdir()
        (e_dir / "case.json").write_text("{}\n", encoding="utf-8")
        with _cl.redirect_stdout(_io.StringIO()):
            rc_e = cli_main(["finalize", "--case", str(e_dir / "case.json"), "--work", str(td / "w2"), "--out", str(td / "o2")])
        assert rc_e == 0
        c_dir = td / "corrupt_in"
        c_dir.mkdir()
        (c_dir / "case.json").write_text("{broken json", encoding="utf-8")
        with _cl.redirect_stdout(_io.StringIO()):
            rc_c = cli_main(["finalize", "--case", str(c_dir / "case.json"), "--work", str(td / "w3"), "--out", str(td / "o3")])
        assert rc_c == 0
        for od in (td / "o1", td / "o2", td / "o3"):
            raw = (od / "result.json").read_text(encoding="utf-8")
            assert ":\\" not in raw and "/Users/" not in raw

    # T18: Flat contract exceptions strictly list[str], never summary prose + custom status enum
    def t18(td: Path) -> None:
        flat_contract = {
            "status": {"type": "string", "enum": ["success", "incomplete", "failed"]},
            "editable_source": "",
            "export_artifact": "",
            "exceptions": "",
            "slide_outline": "",
            "page_evidence_map": "",
            "render_and_version_log": "",
            "compliance_checks": "",
            "content_map": "",
        }
        cj = _write_rich_case(td / "in", flat_contract, with_template=False)
        summ, _ = _run_split_pipeline(cj, None, td / "work", td / "out", with_llm_slots=True)
        assert summ["ok"] is True and summ["status"] == "success", summ
        res = json.loads((td / "out" / "result.json").read_text(encoding="utf-8"))
        assert isinstance(res["exceptions"], list) and all(isinstance(x, str) for x in res["exceptions"])
        assert res["editable_source"] == "deck.pptx" and res["export_artifact"] == "deck.pdf"
        for k in flat_contract:
            assert k in res and res[k] is not None

    # T19: Pure-stdlib fallback (zero python-pptx, zero Pillow, zero LibreOffice) + zero 'fallback' C11
    def t19(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract, with_template=False)
        summ, _ = _run_split_pipeline(cj, None, td / "work", td / "out", force_stdlib=True)
        assert summ["ok"] is True and summ["hard_fails"] == [], summ
        assert (td / "out" / "deck.pdf").read_bytes().startswith(b"%PDF-1.4")
        assert (td / "out" / "previews" / "slide_01.png").read_bytes().startswith(b"\x89PNG\r\n\x1a\n")
        res = json.loads((td / "out" / "result.json").read_text(encoding="utf-8"))
        assert res["compliance_checks"]["C11"] == "pass"
        assert res["render_metadata"]["pdf_renderer"] == "stdlib_vector_pdf"

    # T20: CJK preview + zero-height 0.0 bar + filename-first Fig. 2B pairing
    def t20(td: Path) -> None:
        in_dir = td / "zh_zero"
        in_dir.mkdir(parents=True, exist_ok=True)
        _make_sample_png(in_dir / "fig2_pv_stability.png", 520, 320)
        (in_dir / "task.md").write_text("生成 6-8 页中文演示文稿并对比零基线与优化指标。\n", encoding="utf-8")
        (in_dir / "paper_excerpt.md").write_text(
            "# 双功能分子桥连钝化钙钛矿电池\n\n"
            "## 1. 问题\n反式钙钛矿器件埋底界面存在碘迁移导致开路电压受限。\n\n"
            "## 2. 方法\n采用 3.2 nm 分子桥连钝化工艺（Fig. 1 器件叠层示意）改善能级对齐。\n\n"
            "## 3. 结果\n器件效率提升至 32.6%（Table 1）。在 85 °C / 85% RH 加速湿热老化 1,000 小时后（Fig. 2B），器件仍保持 93.8% 初始效率。\n\n"
            "## 4. 局限\n当前测试仅限 1.04 cm2 小面积样品。\n",
            encoding="utf-8",
        )
        (in_dir / "metrics.csv").write_text("Sample_ID,Carbon_wt_pct,Retention_pct\nBare,0.0,71.2\nMod,4.8,93.8\n", encoding="utf-8")
        cj = in_dir / "case.json"
        FileCodec.write_json_lf(cj, {"case_id": "selftest-zh-zero-20", "task_file": "task.md", "output_contract": path_contract})
        summ, _ = _run_split_pipeline(cj, None, td / "work", td / "out")
        assert summ["ok"] is True and summ["charts_count"] >= 1
        assert (td / "out" / "previews" / "slide_01.png").stat().st_size > 2000
        ev_map = json.loads((td / "out" / "slide-evidence-map.json").read_text(encoding="utf-8"))
        fig2_s = next(s for s in ev_map["slides"] if "fig2_pv_stability.png" in (s.get("images") or []))
        assert "Fig. 2" in str(fig2_s["exhibit_ref"])

    # T21: Host path sanitizer + format-spec image aspect audit
    def t21(td: Path) -> None:
        dirty = {"msg": r"Error at D:\HostWorkspace\private\a.pptx and C:\Users\alice\x.py"}
        clean = TextGuard.sanitize_payload(dirty)
        assert "HostWorkspace" not in clean["msg"] and "C:\\Users\\" not in clean["msg"]
        cj = _write_rich_case(td / "in", path_contract)
        _run_split_pipeline(cj, None, td / "work", td / "out", with_llm_slots=True)
        fspec = json.loads((td / "out" / "format-spec.json").read_text(encoding="utf-8"))
        assert fspec["image_aspect_audit"] and fspec["image_aspect_audit"][0]["aspect_drift_pct"] <= 4.0

    # T22: Zero-Invention Honesty Firewall (neutralizes ungrounded J-V/1SD/encapsulation/line-chart, preserves genuine source terms) + 2-line wrapped chart title
    def t22(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract, with_template=False)
        harv = CorpusHarvester()
        bundle = harv.harvest(cj, None, td / "work")
        sp, np = _write_synthetic_split_turn_inputs(td / "work")
        doc = json.loads(sp.read_text(encoding="utf-8"))
        # Inject ungrounded hallucinations into Slide 5 bullets & Slide 6 bar-chart title/bullets + speaker notes
        doc["slides"][4]["bullets"].append("Fig. 2A：J-V 曲线显示填充因子的拐点更方、串联电阻更低，均值与一倍标准差优于对照。")
        doc["slides"][5]["bullets"].append("重绘折线图清晰展示两组器件下降趋势，且封装方式两组完全一致。")
        doc["slides"][5]["chart_spec"]["title"] = "Waveguide Propagation Loss Comparison Across Standard Dry Etch, Single Anneal, and Dual Thermal Reflow"
        FileCodec.write_json_lf(sp, doc)
        notes_txt = np.read_text(encoding="utf-8") + "\n## Slide 6: Notes\n讲解重绘折线与一倍标准差时注意封装方式两组完全一致，并指出 J-V 曲线的串联电阻差异。\n"
        FileCodec.write_text_lf(np, notes_txt)

        plan, st, _ = SplitTurnBriefAndAssembler.assemble_from_split_turn(bundle, sp, np)
        assert st == "split_turn_assembled"
        s5_all = " ".join(plan.slides[4].bullets + [plan.slides[4].speaker_notes])
        s6_all = " ".join(plan.slides[5].bullets + [plan.slides[5].speaker_notes])
        for bad_tok in ("J-V", "串联电阻", "拐点更方", "一倍标准差", "封装方式两组完全一致", "重绘折线"):
            assert bad_tok not in s5_all and bad_tok not in s6_all, (bad_tok, s5_all, s6_all)
        assert "柱状图" in s6_all, s6_all

        # Positive preservation check: if source corpus genuinely states J-V and 1 SD, keep them untouched!
        kept = SplitTurnBriefAndAssembler._scrub_ungrounded_claims(
            "J-V curves report mean ± 1 SD across 12 devices.",
            "Measured J-V curves report mean ± 1 SD across 12 devices.",
            has_bar_chart=False,
            lang="en",
        )
        assert "J-V" in kept and "1 SD" in kept, kept

        # Honest SD/SEM disclaimer preservation + strict 100% idempotency scrub(scrub(x)) == scrub(x)!
        for sample_txt, sl_lang in (
            ("± 未说明 1 SD 或 SEM（SD/SEM definition not specified in source）。", "zh"),
            ("Reported ± ranges (SD/SEM definition not specified in source).", "en"),
            ("表中给出均值与一倍标准差，且封装方式两组完全一致。", "zh"),
            ("Values show mean ± 1 SD across 12 cells.", "en"),
        ):
            once = SplitTurnBriefAndAssembler._scrub_ungrounded_claims(sample_txt, "PCE is 32.6% ± 0.3%.", has_bar_chart=False, lang=sl_lang)
            twice = SplitTurnBriefAndAssembler._scrub_ungrounded_claims(once, "PCE is 32.6% ± 0.3%.", has_bar_chart=False, lang=sl_lang)
            assert once == twice, (sample_txt, once, twice)
            assert once.count("原文所列均值±误差区间") <= 1 and once.count("reported mean ± uncertainty range") <= 1, once
            if "not specified" in sample_txt:
                assert once == sample_txt, (sample_txt, once)

        # Verify long 2-line chart title builds and renders cleanly without crash
        OoxmlDeckBuilder().build(bundle, plan, td / "work", td / "out")
        summ = ContractPackager().verify_and_package(bundle, plan, td / "work", td / "out", autofix=True)
        assert summ["ok"] is True and (td / "out" / "previews" / "slide_06.png").stat().st_size > 2000

    # T23: Zero synthetic "Data table ..." pseudo-paragraphs & zero .csv labeled fidelity="verbatim"
    def t23(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract, with_template=False)
        summ, ctx = _run_split_pipeline(cj, None, td / "work", td / "out", with_llm_slots=True)
        assert summ["ok"] is True
        assert not any(p.text.startswith("Data table ") for p in ctx["bundle"].paragraphs)
        ev_map = json.loads((td / "out" / "slide-evidence-map.json").read_text(encoding="utf-8"))
        for sl in ev_map["slides"]:
            for ev in sl["evidence"]:
                assert not str(ev.get("quote") or "").startswith("Data table "), ev
                assert not str(ev.get("source_id") or "").lower().endswith(".csv"), ev
                assert ev.get("fidelity") == "verbatim", ev

        # Table-only input without manuscript -> raw CSV rows tagged fidelity="tabular_extract", NEVER "verbatim"
        csv_only = td / "csv_only"
        csv_only.mkdir(parents=True, exist_ok=True)
        (csv_only / "samples.csv").write_text("Sample_ID,Cap_mAh_g,Retention_pct\nBare,141.2,74.0\nMod,161.4,92.0\n", encoding="utf-8")
        (csv_only / "task.md").write_text("Summarize samples.csv in 6 slides.\n", encoding="utf-8")
        cj2 = csv_only / "case.json"
        FileCodec.write_json_lf(cj2, {"case_id": "selftest-csv-only-23", "task_file": "task.md", "output_contract": path_contract})
        summ2, _ = _run_split_pipeline(cj2, None, td / "w2", td / "o2", with_llm_slots=False)
        assert summ2["ok"] is True
        ev_map2 = json.loads((td / "o2" / "slide-evidence-map.json").read_text(encoding="utf-8"))
        for sl in ev_map2["slides"]:
            for ev in sl["evidence"]:
                assert not str(ev.get("quote") or "").startswith("Data table "), ev
                if str(ev.get("source_id") or "").lower().endswith(".csv"):
                    assert ev.get("fidelity") == "tabular_extract", ev

    # T24: Multi-slide overflow split (3+ overflowing slides) -> C03 pass, status='answered', zero notes_clone; 4-bullet visual slides stay compact <= 8 slides
    def t24(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract, with_template=False)
        harv = CorpusHarvester()
        bundle = harv.harvest(cj, None, td / "work")
        sp, np = _write_synthetic_split_turn_inputs(td / "work")
        doc = json.loads(sp.read_text(encoding="utf-8"))
        # (a) Give Table, Figure, and Chart slides 4 concise bullets -> MUST NOT explode beyond 7 slides!
        for idx in (3, 4, 5):
            while len(doc["slides"][idx]["bullets"]) < 4:
                doc["slides"][idx]["bullets"].append(f"Verified metric point {len(doc['slides'][idx]['bullets']) + 1} from benchmark.")
        FileCodec.write_json_lf(sp, doc)
        plan_compact, _, _ = SplitTurnBriefAndAssembler.assemble_from_split_turn(bundle, sp, np)
        OoxmlDeckBuilder().build(bundle, plan_compact, td / "work", td / "out")
        summ_c = ContractPackager().verify_and_package(bundle, plan_compact, td / "work", td / "out", autofix=True)
        assert summ_c["ok"] is True and summ_c["status"] == "answered" and summ_c["slides"] == 7, summ_c

        # (b) Force 3 slides to overflow into continuations -> distinct notes, C03 pass, status='answered'!
        for idx in (2, 4, 5):
            plan_compact.slides[idx].bullets = [
                f"Slide {idx + 1} verified empirical bullet {k}: propagation loss remains 0.034 dB/m across 48 resonators."
                for k in range(1, 8)
            ]
        OoxmlDeckBuilder().build(bundle, plan_compact, td / "work", td / "o_ov")
        summ_ov = ContractPackager().verify_and_package(bundle, plan_compact, td / "work", td / "o_ov", autofix=True)
        assert summ_ov["ok"] is True and summ_ov["status"] == "answered" and "C03" not in summ_ov["hard_fails"], summ_ov
        assert summ_ov["slides"] >= 10, summ_ov

        # (c) Inject identical cloned notes across 3 slides -> caught by inspect_zip AND auto-repaired by autofix!
        deck_p = td / "o_ov" / "deck.pptx"
        with zipfile.ZipFile(deck_p, "r") as zin:
            items = {i.filename: zin.read(i.filename) for i in zin.infolist()}
        clone_txt = "Walk through the remaining verified points smoothly before moving to the next section."
        for nno in (3, 5, 7):
            key = f"ppt/notesSlides/notesSlide{nno}.xml"
            if key in items:
                xml_s = items[key].decode("utf-8")
                xml_s = re.sub(r"<a:t>[^<]*</a:t>", f"<a:t>{clone_txt}</a:t>", xml_s, count=1)
                items[key] = xml_s.encode("utf-8")
        with zipfile.ZipFile(deck_p, "w", zipfile.ZIP_DEFLATED) as zout:
            for k, v in items.items():
                zout.writestr(k, v)
        aud = DeckAuditorAndRepairer()
        pre = aud.inspect_zip(deck_p, bundle, {})
        assert pre["notes_echo_fails"] >= 2, pre
        post = aud.audit_and_repair(deck_p, bundle, {}, autofix=True)
        assert post["notes_echo_fails"] == 0, post

    # T25: Decimal/filename zero-space preservation, sentence-level disclaimer guard, and sentence-boundary note trim
    def t25(_td: Path) -> None:
        # (a) Decimals & filenames MUST NEVER get injected spaces after '.'
        num_sample = "At 2.5 mg/cm2 loading, Bare-LFP drops to 74.0 % (141.2 mAh/g) while C-LFP-H hits 92.0 % in fig2_cycling_stability.png and table1_samples.csv (Fig. 2)."
        out_num = SplitTurnBriefAndAssembler._scrub_ungrounded_claims(num_sample, "C-LFP-H 92.0%", has_bar_chart=False, lang="en")
        assert out_num == num_sample, (num_sample, out_num)
        for bad_sp in ("2. 5", "74. 0", "141. 2", "92. 0", ". png", ". csv"):
            assert bad_sp not in out_num, out_num

        # (b) Sentence-level disclaimer preservation (both EN & ZH) + adjacent hallucination scrubbing + 100% idempotency
        mixed_en = (
            "Clarify whether that is 1 SD or SEM since the source does not state it. "
            "Do not claim identical encapsulation because material.md says none of that. "
            "Panel A shows J-V curves with lower series resistance and mean ± 1 SD."
        )
        scrub1 = SplitTurnBriefAndAssembler._scrub_ungrounded_claims(mixed_en, "Retention is 92.0 %.", has_bar_chart=False, lang="en")
        scrub2 = SplitTurnBriefAndAssembler._scrub_ungrounded_claims(scrub1, "Retention is 92.0 %.", has_bar_chart=False, lang="en")
        assert scrub1 == scrub2, (scrub1, scrub2)
        assert "whether that is 1 SD or SEM" in scrub1, scrub1
        assert "Do not claim identical encapsulation" in scrub1, scrub1
        assert "J-V" not in scrub1 and "series resistance" not in scrub1, scrub1

        mixed_zh = "原文未说明 ± 是 1 SD 还是 SEM，且未提及封装方式。图中 J-V 曲线显示串联电阻更低，均值与一倍标准差均优。"
        z1 = SplitTurnBriefAndAssembler._scrub_ungrounded_claims(mixed_zh, "认证效率 32.6% ± 0.3%。", has_bar_chart=False, lang="zh")
        z2 = SplitTurnBriefAndAssembler._scrub_ungrounded_claims(z1, "认证效率 32.6% ± 0.3%。", has_bar_chart=False, lang="zh")
        assert z1 == z2, (z1, z2)
        assert "原文未说明 ± 是 1 SD 还是 SEM" in z1, z1
        assert "J-V" not in z1 and "串联电阻" not in z1 and "一倍标准差" not in z1, z1

        # (c) Sentence-boundary note trimming never cuts mid-sentence ("The SD/SEM")
        long_note = ("First sentence confirms 2.5 mg/cm2 loading and 74.0 % retention in fig2_cycling_stability.png. " * 18) + "The SD/SEM definition is not reported in the manuscript."
        trimmed = SplitTurnBriefAndAssembler._trim_at_sentence_end(long_note, 1450)
        assert len(trimmed) <= 1450 and trimmed.endswith("."), trimmed[-60:]
        assert not trimmed.endswith("The SD/SEM") and "2.5 mg/cm2" in trimmed and "fig2_cycling_stability.png" in trimmed

    # T26: Single-file <=7.5KB p710_slide_slots.json with inline speaker_notes (no separate .md file)
    def t26(td: Path) -> None:
        import sys as _sys

        cli_dir = str(Path(__file__).resolve().parents[1])
        if cli_dir not in _sys.path:
            _sys.path.insert(0, cli_dir)
        from adapt_deck_cli import execute_finalize, execute_run_all

        cj = _write_rich_case(td / "in", path_contract)
        t1 = execute_run_all(cj, None, td / "work", td / "out", autofix=True)
        assert t1["ok"] is True and t1["status"] == "answered" and t1["brief_bytes"] <= 6500

        # Create ONE compact <=7.5KB JSON with inline speaker_notes and NO p710_speaker_notes.md
        sp, np = _write_synthetic_split_turn_inputs(td / "work")
        np.unlink(missing_ok=True)
        doc = json.loads(sp.read_text(encoding="utf-8"))
        inline_cues = [
            "Welcome colleagues; over ten minutes we connect dry-etch scattering limits, thermal reflow, and 48-chip benchmarks.",
            "Stress orally how reactive-ion etching creates sidewall roughness that stalls optical processor power budgets.",
            "Walk causally through LPCVD stress control and surface diffusion smoothing, noting Fig. 1 has no raster file.",
            "Direct eyes across the bottom row of Table 1 so listeners see yield rising alongside quality factor.",
            "Orient listeners to spectrum axes before explaining how cladding suppresses thermal drift over 720 hours.",
            "Confirm both plotted bar series share one vertical unit in decibels per meter without mixed scales.",
            "Acknowledge bend-radius and wafer-diameter scope upfront so Q&A targets 200 mm pilot runs productively.",
        ]
        for sl, cue in zip(doc["slides"], inline_cues):
            sl["speaker_notes"] = cue
        FileCodec.write_json_lf(sp, doc, minify=True)
        assert sp.stat().st_size <= 10500, sp.stat().st_size
        assert not (td / "work" / "p710_speaker_notes.md").exists()

        fin = execute_finalize(cj, None, td / "work", td / "out", autofix=True)
        assert fin["ok"] is True and fin["status"] == "answered" and fin["hard_fails"] == [], fin
        assert "inline_notes=7" in str(fin.get("assembly_detail") or ""), fin
        notes_out = (td / "out" / "speaker-notes.md").read_text(encoding="utf-8")
        assert "200 mm pilot runs" in notes_out and "bottom row of Table 1" in notes_out

    # T27: Minimal 4-key patch-overlay merge inheriting Turn-1 exhibits/layouts/quotes + outcome-column chart ranking
    def t27(td: Path) -> None:
        import sys as _sys

        cli_dir = str(Path(__file__).resolve().parents[1])
        if cli_dir not in _sys.path:
            _sys.path.insert(0, cli_dir)
        from adapt_deck_cli import execute_finalize, execute_run_all

        cdir = td / "lfp_case"
        cdir.mkdir(parents=True, exist_ok=True)
        _make_template_pptx(cdir / "conf_tpl.pptx", inject_screen4x3=True)
        _make_sample_png(cdir / "fig2_cycling_stability.png", 540, 340)
        (cdir / "task.md").write_text("Create a 6-7 slide English conference deck from material.md and table1_samples.csv.\n", encoding="utf-8")
        (cdir / "material.md").write_text(
            "# Hierarchical Carbon-Coated LiFePO4 Cathode for High-Rate Cycling\n\n"
            "## Problem\nOlivine LiFePO4 cathodes suffer from low intrinsic electronic conductivity and sluggish Li+ diffusion.\n\n"
            "## Method\nWe fabricated a hierarchical porous carbon-coated LFP composite (C-LFP-H, 4.8 wt% carbon) at 2.5 mg/cm2 loading.\n\n"
            "## Results\nThe electrode retained 92.0% of its initial capacity after 500 cycles at 1 A/g (161.4 mAh/g initial vs 141.2 mAh/g Bare-LFP, Table 1).\n"
            "Figure 2 presents the cycling stability across Bare-LFP, C-LFP-U, and C-LFP-H over 500 cycles.\n\n"
            "## Limitations\nFull-cell pouch testing against graphite anodes and high-loading (>10 mg/cm2) cathodes remain unverified.\n",
            encoding="utf-8",
        )
        (cdir / "table1_samples.csv").write_text(
            "Sample_ID,Carbon_wt_pct,Mass_Loading_mg_cm2,Initial_Cap_mAh_g,Retention_500cyc_1A_g_pct,Replicates_n\n"
            "Bare-LFP,0.0,2.5,141.2,74.0,3\n"
            "C-LFP-U,3.1,2.5,152.6,84.5,3\n"
            "C-LFP-H,4.8,2.5,161.4,92.0,3\n",
            encoding="utf-8",
        )
        cj = cdir / "case.json"
        FileCodec.write_json_lf(
            cj,
            {
                "case_id": "selftest-patch-lfp-27",
                "title": "Hierarchical Carbon-Coated LFP Cathode",
                "slide_count_range": [6, 7],
                "task_file": "task.md",
                "template_file": "conf_tpl.pptx",
                "output_contract": path_contract,
            },
        )
        t1 = execute_run_all(cj, None, td / "work", td / "out", autofix=True)
        assert t1["ok"] is True and t1["status"] == "answered" and t1["slides"] >= 6, t1
        # Verify outcome-column ranking: Retention_500cyc_1A_g_pct (%) strictly beats Carbon_wt_pct (wt%)!
        base_plan = json.loads((td / "work" / "p710_baseline_plan.json").read_text(encoding="utf-8"))
        chart_sl = next((s for s in base_plan["slides"] if s.get("chart")), None)
        assert chart_sl is not None, base_plan["slides"]
        assert chart_sl["chart"]["y_unit"] == "%", chart_sl["chart"]
        assert any("retention" in ser["name"].lower() for ser in chart_sl["chart"]["series"]), chart_sl["chart"]

        # Write minimal 4-key-per-slide polish JSON (OMITTING role, layout_idx, table_csv, chart_spec, images, evidence!)
        patch_slides = []
        for s in base_plan["slides"]:
            sno = s["slide_no"]
            patch_slides.append(
                {
                    "slide_no": sno,
                    "action_title": f"Polished Slide {sno}: C-LFP-H Retains 92.0% After 500 Cycles" if sno > 1 else "Hierarchical Carbon-Coated LiFePO4 Cathode Delivers 92.0% Retention",
                    "bullets": [] if sno == 1 else [f"Verified quantitative highlight on Slide {sno}: C-LFP-H reaches 161.4 mAh/g and 92.0% retention vs 74.0% Bare-LFP."],
                    "speaker_notes": f"Oral walkthrough cue #{sno}: connect experimental evidence calmly to audience questions without reading on-screen text.",
                }
            )
        patch_doc = {
            "deck_title": "Hierarchical Carbon-Coated LiFePO4 Cathode Delivers 92.0% Retention",
            "subtitle": "8-Minute Oral Presentation | Electrochemistry Benchmark",
            "summary": "Polished 7-slide deck confirming 92.0% 500-cycle retention (+18.0 percentage points over Bare-LFP) with full 6-column Table 1 and Fig. 2.",
            "unresolved_issues": ["Full-cell pouch testing against graphite anodes remains unverified."],
            "slides": patch_slides,
        }
        sp = td / "work" / "p710_slide_slots.json"
        FileCodec.write_json_lf(sp, patch_doc)
        assert sp.stat().st_size <= 10500, sp.stat().st_size

        fin = execute_finalize(cj, None, td / "work", td / "out", autofix=True)
        assert fin["ok"] is True and fin["status"] == "answered" and fin["hard_fails"] == [], fin
        assert f"patch_inherited={len(base_plan['slides'])}" in str(fin.get("assembly_detail") or ""), fin
        assert fin["tables_count"] >= 1 and fin["charts_count"] >= 1, fin
        ev_map = json.loads((td / "out" / "slide-evidence-map.json").read_text(encoding="utf-8"))
        assert any("fig2_cycling_stability.png" in (s.get("images") or []) for s in ev_map["slides"]), ev_map["slides"]
        assert all(s.get("evidence") for s in ev_map["slides"]), "Turn-1 verbatim evidence must be inherited!"
        assert ev_map["slides"][1]["action_title"].startswith("Polished Slide 2:"), ev_map["slides"][1]

    # T28: Complete-sentence verbatim quotes (zero mid-sentence chops) + Slide 4/5/6 evidence anchoring & overlay re-anchoring + honest font_substitution status
    def t28(td: Path) -> None:
        import sys as _sys

        cli_dir = str(Path(__file__).resolve().parents[1])
        if cli_dir not in _sys.path:
            _sys.path.insert(0, cli_dir)
        from adapt_deck_cli import execute_finalize, execute_run_all

        cdir = td / "pv_case"
        cdir.mkdir(parents=True, exist_ok=True)
        _make_template_pptx(cdir / "inst_tpl.pptx", inject_screen4x3=True)
        _make_sample_png(cdir / "fig2_pv_stability.png", 600, 300)
        (cdir / "task.md").write_text("生成 6-8 页中文学术汇报演示文稿，包含 6 列性能表与湿热稳定性配图。\n", encoding="utf-8")
        (cdir / "paper_excerpt.md").write_text(
            "# 双功能膦酸分子钝化钙钛矿-硅叠层太阳电池埋底界面研究\n\n"
            "单片钙钛矿-硅叠层太阳电池在商业化绒面硅基底上制备时，空穴传输层自组装单分子层易在金字塔尖端发生团聚与脱附，导致非辐射复合损失显著升高，开路电压（Voc）长期被限制在 1.88 V 以下，且在 85 °C 湿热老化下迅速衰减。\n\n"
            "本研究设计了含咔唑锚定基团与氟代联苯尾链的双功能膦酸分子（FBP-PA），通过两步共组装工艺在绒面硅氧化铟锡界面形成致密单层（Fig. 1 器件叠层与界面键合示意）。XPS 与 KPFM 证实，FBP-PA 将表面功函数由 4.92 eV 提升至 5.21 eV，并使金字塔尖端与谷底的电势起伏从 74 mV 降至 19 mV。\n\n"
            "在标准 AM 1.5G 光照下（有效面积 1.04 cm2），经 FBP-PA 钝化的叠层电池认证光电转换效率（PCE）由对照组的 29.4% 提升至 32.6%，开路电压由 1.87 V 提高至 1.96 V，填充因子（FF）由 79.8% 增至 83.4%（Fig. 2A，Table 1）。依据 IEC 61215 湿热加速测试（85 °C / 85% RH，连续 1,000 小时），封装器件保持了初始效率的 93.8%，显著优于对照组（71.2%，n = 12 器件，p < 0.001，Fig. 2B）。\n\n"
            "本研究存在两项边界条件：（1）当前 32.6% 的认证效率基于 1.04 cm2 实验室小面积电池，面向 M6 尺寸（274 cm2）大面积狭缝涂布的成膜均匀性仍待中试线验证；（2）室外多季节昼夜冷热循环（-40 °C 至 85 °C）下的长期封装界面疲劳尚未完成实测。\n",
            encoding="utf-8",
        )
        (cdir / "table1_pv_metrics.csv").write_text(
            "Group,Voc_V,Jsc_mA_cm2,FF_pct,PCE_pct,DampHeat_1000h_Retention_pct\n"
            "Control (Me-4PACz n=12),1.87 ± 0.02,19.7 ± 0.3,79.8 ± 1.1,29.4 ± 0.5,71.2 ± 2.8\n"
            "FBP-PA Passivated (n=12),1.96 ± 0.01,19.9 ± 0.2,83.4 ± 0.7,32.6 ± 0.3,93.8 ± 1.4\n",
            encoding="utf-8",
        )
        cj = cdir / "case.json"
        FileCodec.write_json_lf(
            cj,
            {
                "case_id": "selftest-pv-quotes-28",
                "title": "钙钛矿-硅叠层太阳电池界面钝化研究",
                "slide_count_range": [6, 8],
                "task_file": "task.md",
                "template_file": "inst_tpl.pptx",
                "output_contract": path_contract,
            },
        )
        t1 = execute_run_all(cj, None, td / "work", td / "out", autofix=True)
        assert t1["ok"] is True and t1["status"] == "answered" and t1["hard_fails"] == [], t1
        ev_map = json.loads((td / "out" / "slide-evidence-map.json").read_text(encoding="utf-8"))
        slides_ev = ev_map["slides"]

        # Slide 4 (Table 1) MUST cite P004 Sentence 1, NEVER P005 (limit)!
        s4_evs = slides_ev[3]["evidence"]
        s4_ev = s4_evs[0]
        assert s4_ev["paragraph_id"] == "P004" and "29.4%" in s4_ev["quote"] and "32.6%" in s4_ev["quote"], s4_ev
        assert s4_ev["quote"].startswith("在标准 AM 1.5G"), s4_ev

        # Slide 5 (Fig. 2 stability) MUST cite P004 Sentence 2 (complete damp-heat sentence with 93.8% & Fig. 2B)!
        s5_evs = slides_ev[4]["evidence"]
        s5_ev = s5_evs[0]
        assert s5_ev["paragraph_id"] == "P004" and s5_ev["quote"].startswith("依据 IEC 61215") and "93.8%" in s5_ev["quote"] and "Fig. 2B" in s5_ev["quote"], s5_ev

        # Slide 6 (FF / PCE bar chart) MUST cite P004 Sentence 1 (83.4% / 79.8%), NOT P003 (XPS work function)!
        s6_evs = slides_ev[5]["evidence"]
        s6_ev = s6_evs[0]
        assert s6_ev["paragraph_id"] == "P004" and "83.4%" in s6_ev["quote"] and "79.8%" in s6_ev["quote"], s6_ev

        # Every slide quote MUST start cleanly (zero mid-word/mid-sentence chops)
        corpus_txt = (td / "work" / "p710_corpus.txt").read_text(encoding="utf-8")
        for s_item in slides_ev:
            for ev in s_item["evidence"]:
                q = ev["quote"]
                assert q in corpus_txt, q
                assert not q.startswith(("，", "。", "；", "）", ")", "、")), q

        # Minimal 4-key patch-overlay re-anchors evidence cleanly to polished Slide 4/5/6 claims!
        base_plan = json.loads((td / "work" / "p710_baseline_plan.json").read_text(encoding="utf-8"))
        patch_slides = []
        for sl in base_plan["slides"]:
            sno = sl["slide_no"]
            if sno == 5:
                at = "湿热 1,000 小时后封装器件保持 93.8% 初始效率，显著优于对照组 71.2%"
                bl = ["85 °C / 85% RH 连续 1,000 小时测试中，FBP-PA 组保持率达 93.8%（Fig. 2B）。", "对照组保持率仅 71.2%（n = 12 器件，p < 0.001）。"]
            elif sno == 6:
                at = "填充因子 FF 由 79.8% 升至 83.4%，认证 PCE 由 29.4% 升至 32.6%"
                bl = ["柱状图对比 Table 1 百分比指标：FF 提升 +3.6 个百分点，PCE 提升 +3.2 个百分点。"]
            else:
                at, bl = sl["action_title"], sl["bullets"]
            patch_slides.append({"slide_no": sno, "action_title": at, "bullets": bl, "speaker_notes": f"第{sno}页口头讲授：紧扣实测参数与实验边界，平稳衔接下一页论证。"})
        base_s1 = base_plan["slides"][0]
        FileCodec.write_json_lf(td / "work" / "p710_slide_slots.json", {"deck_title": base_s1["action_title"], "summary": "精修钙钛矿-硅叠层电池 8 页汇报，覆盖 32.6% PCE、83.4% FF 与 93.8% 湿热保持率。", "slides": patch_slides})
        fin = execute_finalize(cj, None, td / "work", td / "out", autofix=True)
        assert fin["ok"] is True and fin["status"] == "answered" and fin["hard_fails"] == [], fin
        ev_map2 = json.loads((td / "out" / "slide-evidence-map.json").read_text(encoding="utf-8"))
        ev2_s5 = ev_map2["slides"][4]["evidence"]
        ev2_s6 = ev_map2["slides"][5]["evidence"]
        assert ev2_s5[0]["quote"].startswith("依据 IEC 61215"), ev2_s5
        assert "83.4%" in ev2_s6[0]["quote"] and ev2_s6[0]["paragraph_id"] == "P004", ev2_s6

        # Honest font_substitution status when LibreOffice is absent
        exp_chk = json.loads((td / "out" / "slide-export-checks.json").read_text(encoding="utf-8"))
        if not exp_chk["pdf_export"].get("libreoffice_available", False):
            assert exp_chk["font_substitution"]["status"] == "not_verified_libreoffice_unavailable", exp_chk["font_substitution"]

    tests: List[Tuple[str, Callable[[Path], None]]] = [
        ("T01_turn1_run_all_complete_deck_and_brief", t01),
        ("T02_full_3step_polish_6col_csv_zero_residues", t02),
        ("T03_potx_and_screen4x3_conflict_fix", t03),
        ("T04_untouched_starting_deck_zero_drift", t04),
        ("T05_2d_aabb_repulsion_and_oob_autofix", t05),
        ("T06_three_channel_wcag_autofix", t06),
        ("T07_stretched_image_aspect_autofix", t07),
        ("T08_font_floor_autofix", t08),
        ("T09_overflow_auto_split_zero_truncation", t09),
        ("T10_mixed_unit_chart_coercion_and_fake_img_strip", t10),
        ("T11_notes_isolation_and_echo_detection", t11),
        ("T12_fabricated_quote_rejection", t12),
        ("T13_lossless_finalize_missing_and_corrupt_slots", t13),
        ("T14_idempotent_repeated_finalize", t14),
        ("T15_sandbox_discovery_and_p710_run_state", t15),
        ("T16_topologies_input_json_and_wenyon_c01", t16),
        ("T17_three_state_missing_empty_corrupt_rc0", t17),
        ("T18_flat_contract_exceptions_list_and_status_enum", t18),
        ("T19_stdlib_only_fallback_and_clean_c11", t19),
        ("T20_cjk_preview_zero_bar_and_fig2b_pairing", t20),
        ("T21_host_path_sanitizer_and_image_aspect_audit", t21),
        ("T22_zero_invention_honesty_firewall_and_wrapped_chart_title", t22),
        ("T23_zero_synthetic_csv_verbatim_and_tabular_extract_fidelity", t23),
        ("T24_multi_slide_overflow_split_zero_c03_clone_and_compact_4bullet", t24),
        ("T25_decimal_filename_preservation_disclaimer_guard_and_sentence_trim", t25),
        ("T26_single_file_inline_notes_polish_and_lossless_finalize", t26),
        ("T27_minimal_4key_patch_overlay_and_outcome_chart_rank", t27),
        ("T28_complete_sentence_quotes_and_slide456_evidence_anchoring", t28),
    ]
    for tname, tfn in tests:
        _run_case(tname, tfn)

    failed = sum(1 for r in results if not r["passed"])
    return (0 if failed == 0 else 1), results
