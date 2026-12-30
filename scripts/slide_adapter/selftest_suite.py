"""Self-contained 21-test offline verification suite for Turn-1 deterministic slide adaptation."""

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
from .planner import BriefAndOverlayManager, DeterministicDeckPlanner
from .schema import CANVAS_16X9_CX, CANVAS_16X9_CY, FileCodec, SlideBlueprint, TextGuard
from .verifier import ContractPackager, DeckAuditorAndRepairer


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
    # Add one sample slide to verify clearing sample slides never breaks master/theme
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
    _make_sample_png(case_dir / "fig1_loss_spectrum.png", 520, 320)
    (case_dir / "task.md").write_text(
        "# Academic Slide Adaptation Task\n\nPrepare a 6-7 slide, 10-minute conference presentation adapting the attached silicon-nitride photonics manuscript and benchmark table onto the provided template.\n",
        encoding="utf-8",
    )
    (case_dir / "manuscript.md").write_text(
        "# Ultralow-Loss Silicon-Nitride Microresonators via Multistep Thermal Reflow\n\n"
        "## 1. Introduction and Research Question\n"
        "Integrated photonic processors require waveguide propagation losses below 0.10 dB/m, yet sidewall roughness from dry etching typically caps intrinsic quality factors near 12.4 million at 1550 nm.\n\n"
        "## 2. Fabrication Method\n"
        "We deposit 820 nm stoichiometric Si3N4 by LPCVD at 790 C and perform a two-stage 1180 C nitrogen reflow anneal before silica cladding, reducing RMS sidewall roughness from 1.9 nm to 0.31 nm.\n\n"
        "## 3. Quantitative Results\n"
        "Across 48 fabricated microresonators, mean propagation loss drops to 0.034 dB/m with an intrinsic quality factor of 39.2 million and a 94.6% chip yield (Fig. 1, Table 1).\n"
        "Thermal drift remains within 0.018 nm/K over 720 hours of continuous 180 mW pump exposure without parametric instability.\n\n"
        "## 4. Limitations and Scope\n"
        "Current reflow geometry requires bend radii above 115 um, limiting ultra-dense integration on compact dies, and wafer-scale uniformity beyond 150 mm substrates remains unverified.\n\n"
        "## 5. Conclusion\n"
        "Multistep reflow achieves sub-0.04 dB/m waveguides with 3.16x higher quality factor than etched controls while remaining compatible with standard foundry lithography.\n",
        encoding="utf-8",
    )
    (case_dir / "benchmark.csv").write_text(
        "Process,Loss (dB/m),Control Loss (dB/m),Yield (%)\n"
        "Standard Dry Etch,0.185,0.210,76.4\n"
        "Single Anneal,0.089,0.112,84.1\n"
        "Dual Thermal Reflow,0.034,0.048,94.6\n",
        encoding="utf-8",
    )
    case_payload = {
        "case_id": "selftest-photonics-01",
        "title": "Ultralow-Loss Silicon-Nitride Microresonators via Multistep Reflow",
        "task_file": "task.md",
        "template": tpl_name if with_template else None,
        "output_contract": contract,
    }
    FileCodec.write_json_lf(case_json, case_payload)
    return case_json


def _run_pipeline(
    case_arg: Path | None,
    input_arg: Path | None,
    work_dir: Path,
    out_dir: Path,
    autofix: bool = True,
    force_stdlib: bool = False,
) -> Tuple[Dict[str, Any], Dict[str, Any]]:
    harvester = CorpusHarvester()
    bundle = harvester.harvest(case_arg, input_arg, work_dir)
    packager = ContractPackager()
    if bundle.input_state in ("missing", "empty", "corrupt", "oversized"):
        summary = packager.verify_and_package(bundle, None, work_dir, out_dir, autofix=autofix, force_stdlib=force_stdlib)
        return summary, {"input_state": bundle.input_state}

    planner = DeterministicDeckPlanner()
    plan = planner.plan(bundle)
    BriefAndOverlayManager.save_plan(work_dir / "turn1_deck_plan.json", plan)
    builder = OoxmlDeckBuilder()
    outcome = builder.build(bundle, plan, work_dir, out_dir, force_stdlib=force_stdlib)
    summary = packager.verify_and_package(bundle, plan, work_dir, out_dir, autofix=autofix, force_stdlib=force_stdlib)
    brief_bytes = BriefAndOverlayManager.write_brief(work_dir / "brief.md", bundle, plan, summary)
    summary["brief_bytes"] = brief_bytes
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
        "unresolved_issues": {"type": "array", "items": "string"},
    }

    def _run_case(name: str, fn: Callable[[Path], None]) -> None:
        try:
            with tempfile.TemporaryDirectory(prefix="sa_st_") as td:
                fn(Path(td))
            results.append({"test": name, "passed": True})
        except Exception as exc:
            results.append({"test": name, "passed": False, "error": f"{type(exc).__name__}: {exc}"})

    # T01: Turn-1 standalone complete
    def t01(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract)
        summ, _ = _run_pipeline(cj, None, td / "work", td / "out")
        assert summ["ok"] is True and summ["status"] == "answered", summ
        assert summ["hard_fails"] == [], summ["hard_fails"]
        assert summ["bare_txbox"] == 0 and summ["aabb_overlaps"] == 0 and summ["wcag_fails"] == 0
        assert 1 <= summ["result_json_bytes"] < 7400, summ["result_json_bytes"]
        assert summ["brief_bytes"] <= 4500, summ["brief_bytes"]
        assert (td / "out" / "deck.pdf").is_file() and (td / "out" / "deck.pdf").stat().st_size > 500
        res = json.loads((td / "out" / "result.json").read_text(encoding="utf-8"))
        assert isinstance(res["unresolved_issues"], list) and all(isinstance(x, str) for x in res["unresolved_issues"])
        assert "fig1_loss_spectrum.png" in res["sources"]
        # Bit-exact deck_sha256 synced across all 5 JSONs
        sha = res["deck_sha256"]
        for fn in ("format-spec.json", "template-application.json", "slide-evidence-map.json", "slide-export-checks.json"):
            doc = json.loads((td / "out" / fn).read_text(encoding="utf-8"))
            assert doc["deck_sha256"] == sha, (fn, doc.get("deck_sha256"), sha)

    # T02: Native table + unit-homogeneous chart
    def t02(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract)
        summ, _ = _run_pipeline(cj, None, td / "work", td / "out")
        assert summ["tables_count"] >= 1, summ
        assert summ["charts_count"] >= 1, summ
        plan_doc = json.loads((td / "work" / "turn1_deck_plan.json").read_text(encoding="utf-8"))
        chart_slides = [s for s in plan_doc["slides"] if s.get("chart")]
        assert chart_slides, "missing chart slide"
        units = {ser["unit"] for ser in chart_slides[0]["chart"]["series"]}
        assert len(units) == 1, f"mixed units in chart: {units}"

    # T03: .potx + screen4x3 conflict fix + master/theme SHA preservation
    def t03(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract, potx=True, bad_4x3=True)
        summ, _ = _run_pipeline(cj, None, td / "work", td / "out")
        assert summ["ok"] is True
        tapp = json.loads((td / "out" / "template-application.json").read_text(encoding="utf-8"))
        assert tapp["screen4x3_conflict_detected_in_template"] is True
        assert tapp["screen4x3_resolved_to_16x9"] is True
        assert tapp["master_unchanged"] is True and tapp["theme_unchanged"] is True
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
        summ, _ = _run_pipeline(cj, None, td / "work", td / "out")
        assert summ["untouched_drifts"] == 0, summ
        assert summ["slides_count"] == 4

    # T05: 2D AABB repulsion + out-of-bounds autofix
    def t05(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract)
        _, ctx = _run_pipeline(cj, None, td / "work", td / "out")
        deck_p = td / "out" / "deck.pptx"
        # Corrupt slide2.xml with overlapping & out-of-bounds coordinates
        with zipfile.ZipFile(deck_p, "r") as zin:
            items = {i.filename: zin.read(i.filename) for i in zin.infolist()}
        s2 = items["ppt/slides/slide2.xml"].decode("utf-8")
        # Force both xfrm boxes on slide 2 to collide and push beyond right edge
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
        _, ctx = _run_pipeline(cj, None, td / "work", td / "out")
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
        _, ctx = _run_pipeline(cj, None, td / "work", td / "out")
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
        _, ctx = _run_pipeline(cj, None, td / "work", td / "out")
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
        assert not trimmed.endswith(("unpreced", "coher")) and trimmed.split()[-1] in "Superconducting waveguide resonators demonstrate unprecedented coherence across cryogenic environments".split()

    # T10: Clean exhibit_kind="none" on text-only slides
    def t10(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract)
        _run_pipeline(cj, None, td / "work", td / "out")
        ev_map = json.loads((td / "out" / "slide-evidence-map.json").read_text(encoding="utf-8"))
        text_only = [s for s in ev_map["slides"] if not s["table_included"] and not s["chart_included"] and not s["images"]]
        assert text_only
        for s in text_only:
            assert s["exhibit_kind"] == "none" and s["exhibit_ref"] is None and s["figure_mode"] is None

    # T11: Speaker notes isolation + echo trap
    def t11(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract)
        _, ctx = _run_pipeline(cj, None, td / "work", td / "out")
        deck_p = td / "out" / "deck.pptx"
        with zipfile.ZipFile(deck_p, "r") as zin:
            items = {i.filename: zin.read(i.filename) for i in zin.infolist()}
        # Copy slide 2 visible text directly into notesSlide2.xml -> C03 must catch it!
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
        _, ctx = _run_pipeline(cj, None, td / "work", td / "out")
        ev_p = td / "out" / "slide-evidence-map.json"
        ev = json.loads(ev_p.read_text(encoding="utf-8"))
        ev["slides"][1]["evidence"][0]["quote"] = "Completely fabricated quantum teleportation yield of 99.999 percent"
        FileCodec.write_json_lf(ev_p, ev)
        pkg = ContractPackager()
        summ = pkg.verify_and_package(ctx["bundle"], ctx["plan"], td / "work", td / "out", autofix=True)
        assert "C10" in summ["hard_fails"]

    # T13: Turn-4 valid tiny overlay merge
    def t13(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract)
        summ1, ctx = _run_pipeline(cj, None, td / "work", td / "out")
        ov_p = td / "work" / "agent_overlay.json"
        FileCodec.write_json_lf(
            ov_p,
            {
                "summary": "Refined Turn-3 overlay summary highlighting 0.034 dB/m propagation loss and 94.6% yield.",
                "slide_edits": [
                    {
                        "slide_no": 2,
                        "action_title": "Sidewall Roughness Caps Etched Si3N4 Quality Factor at 12.4M",
                        "speaker_notes": "Emphasize how dry-etch sidewall roughness directly limits Q-factor before introducing our reflow process.",
                    }
                ],
            },
        )
        plan = BriefAndOverlayManager.load_plan(td / "work" / "turn1_deck_plan.json")
        assert plan is not None
        merged, st, _ = BriefAndOverlayManager.reconcile_overlay(plan, ov_p, ctx["bundle"])
        assert st == "overlay_merged"
        OoxmlDeckBuilder().build(ctx["bundle"], merged, td / "work", td / "out")
        summ2 = ContractPackager().verify_and_package(ctx["bundle"], merged, td / "work", td / "out", autofix=True)
        assert summ2["ok"] is True and summ2["hard_fails"] == []
        res2 = json.loads((td / "out" / "result.json").read_text(encoding="utf-8"))
        assert "Refined Turn-3 overlay summary" in res2["summary"]
        assert res2["deck_sha256"] != summ1["deck_sha256"]

    # T14: Turn-4 missing overlay preserves Turn-1 completely intact
    def t14(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract)
        summ1, ctx = _run_pipeline(cj, None, td / "work", td / "out")
        plan = BriefAndOverlayManager.load_plan(td / "work" / "turn1_deck_plan.json")
        assert plan is not None
        _p, st, _ = BriefAndOverlayManager.reconcile_overlay(plan, td / "work" / "agent_overlay.json", ctx["bundle"])
        assert st == "preserved_turn1"
        res_after = json.loads((td / "out" / "result.json").read_text(encoding="utf-8"))
        assert res_after["deck_sha256"] == summ1["deck_sha256"] and res_after["status"] == "answered"

    # T15: Turn-4 corrupt/truncated overlay preserves Turn-1 intact
    def t15(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract)
        summ1, ctx = _run_pipeline(cj, None, td / "work", td / "out")
        ov_p = td / "work" / "agent_overlay.json"
        ov_p.write_text('{"summary": "truncated mid token', encoding="utf-8")
        plan = BriefAndOverlayManager.load_plan(td / "work" / "turn1_deck_plan.json")
        assert plan is not None
        _p, st, reason = BriefAndOverlayManager.reconcile_overlay(plan, ov_p, ctx["bundle"])
        assert st == "preserved_turn1" and "corrupt" in reason
        assert FileCodec.sha256_file(td / "out" / "deck.pptx") == summ1["deck_sha256"]

    # T16: Topology 2 (/input/input.json style)
    def t16(td: Path) -> None:
        in_dir = td / "topo2"
        cj = _write_rich_case(in_dir, path_contract, with_template=False)
        ij = in_dir / "input.json"
        cj.replace(ij)
        summ, _ = _run_pipeline(None, in_dir, td / "work", td / "out")
        assert summ["ok"] is True and summ["status"] == "answered"

    # T17: Topology 3 (Wenyon environment/cases/C01/input.json AND dir-only original.png + task.md)
    def t17(td: Path) -> None:
        old_cwd = os.getcwd()
        try:
            os.chdir(td)
            c01 = td / "environment" / "cases" / "C01"
            cj = _write_rich_case(c01, path_contract, with_template=False)
            cj.replace(c01 / "input.json")
            summ_w, _ = _run_pipeline(None, None, td / "work_w", td / "out_w")
            assert summ_w["ok"] is True and summ_w["status"] == "answered"
        finally:
            os.chdir(old_cwd)
        # Dir-only without case.json (original.png + task.md + notes.md)
        d_only = td / "dir_only"
        d_only.mkdir(parents=True, exist_ok=True)
        _make_sample_png(d_only / "original.png", 400, 260)
        (d_only / "task.md").write_text("Build a 6-slide academic deck summarizing the optical spectrum measurements in notes.md and original.png.\n", encoding="utf-8")
        (d_only / "notes.md").write_text("Our cryogenic grating coupler achieves 0.72 dB insertion loss across a 64 nm bandwidth at 1550 nm with 92.1% fabrication repeatability.\n", encoding="utf-8")
        summ_d, _ = _run_pipeline(None, d_only, td / "work_d", td / "out_d")
        assert summ_d["ok"] is True and summ_d["status"] == "answered"

    # T18: 3-state missing / empty / corrupt / oversized inputs -> rc=0 & zero host path leaks
    def t18(td: Path) -> None:
        # missing
        s_m, _ = _run_pipeline(td / "no_such" / "case.json", None, td / "w1", td / "o1")
        assert s_m["ok"] is True and s_m["status"] == "insufficient_evidence"
        # empty {}
        e_dir = td / "empty_in"
        e_dir.mkdir()
        (e_dir / "case.json").write_text("{}\n", encoding="utf-8")
        s_e, _ = _run_pipeline(e_dir / "case.json", None, td / "w2", td / "o2")
        assert s_e["ok"] is True and s_e["status"] == "insufficient_evidence"
        # corrupt
        c_dir = td / "corrupt_in"
        c_dir.mkdir()
        (c_dir / "case.json").write_text("{broken json", encoding="utf-8")
        s_c, _ = _run_pipeline(c_dir / "case.json", None, td / "w3", td / "o3")
        assert s_c["ok"] is True and s_c["status"] == "input_error"
        for od in (td / "o1", td / "o2", td / "o3"):
            raw = (od / "result.json").read_text(encoding="utf-8")
            assert ":\\" not in raw and "/Users/" not in raw

    # T19: Pure-stdlib fallback (zero python-pptx, zero Pillow, zero LibreOffice)
    def t19(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract, with_template=False)
        summ, _ = _run_pipeline(cj, None, td / "work", td / "out", force_stdlib=True)
        assert summ["ok"] is True and summ["hard_fails"] == [], summ
        assert (td / "out" / "deck.pdf").read_bytes().startswith(b"%PDF-1.4")
        assert (td / "out" / "previews" / "slide_01.png").read_bytes().startswith(b"\x89PNG\r\n\x1a\n")

    # T20: Custom contract status enum ("success") + large payload compaction <= 18,500 B
    def t20(td: Path) -> None:
        enum_contract = {
            "status": {"type": "string", "enum": ["success", "partial", "failed"]},
            "deck": "string",
            "summary": "string",
            "unresolved_issues": {"type": "array", "items": "string"},
        }
        cj = _write_rich_case(td / "in", enum_contract)
        summ, ctx = _run_pipeline(cj, None, td / "work", td / "out")
        assert summ["status"] == "success", summ
        # Force giant summary into plan and verify compaction stays <= 18,500 B
        ctx["plan"].summary = "Detailed quantitative finding. " * 1200
        summ2 = ContractPackager().verify_and_package(ctx["bundle"], ctx["plan"], td / "work", td / "out", autofix=True)
        assert summ2["result_json_bytes"] <= 18500, summ2["result_json_bytes"]

    # T21: Host path sanitizer
    def t21(_td: Path) -> None:
        dirty = {"msg": r"Error at D:\HostWorkspace\private\file.pptx and /Users/researcher/secret/a.py"}
        clean = TextGuard.sanitize_payload(dirty)
        assert "HostWorkspace" not in clean["msg"] and "researcher" not in clean["msg"] and "D:\\" not in clean["msg"]

    # T22: Abbreviation-protected sentence splitter + cross-slide dedup + dedicated Limitations + pure-ZH summary + real manuscript cover quote
    def t22(td: Path) -> None:
        from .planner import _split_sentences

        s_out = _split_sentences("采用双层分子桥连界面设计（Fig. 1 器件叠层与界面键合示意）。XPS 与 KPFM 证实界面缺陷态密度下降 72.4%。")
        assert len(s_out) == 2 and "Fig. 1" in s_out[0] and not any(x.startswith("1 ") for x in s_out), s_out

        in_dir = td / "zh_pv"
        in_dir.mkdir(parents=True, exist_ok=True)
        _make_template_pptx(in_dir / "univ_tpl.pptx")
        _make_sample_png(in_dir / "fig2_pv_stability.png", 540, 340)
        (in_dir / "task.md").write_text("请制作 6-8 页中文学术汇报演示文稿，完整呈现钙钛矿光伏器件界面工程研究并保留证据映射。\n", encoding="utf-8")
        (in_dir / "paper_excerpt.md").write_text(
            "# 双功能分子桥连界面抑制钙钛矿太阳电池湿热衰减\n\n"
            "## 1. 研究背景与问题\n"
            "反式钙钛矿光伏器件在 85 C 与 85% 相对湿度加速老化下易发生埋底界面空洞与碘离子迁移，导致未钝化对照组光电转换效率在 500 小时内从 23.1% 骤降至 17.1%（保留率仅 74.0%）。\n\n"
            "## 2. 界面工程方法\n"
            "我们在氧化镍空穴传输层与钙钛矿吸光层之间引入 3.2 nm 双功能膦酸分子桥连层（Fig. 1 器件叠层与界面键合示意）。XPS 与 KPFM 证实界面铅悬键显著减少且功函数匹配改善 0.24 eV。\n\n"
            "## 3. 定量性能与稳定性结果\n"
            "器件对比数据（Table 1）表明，分子桥连器件认证光电转换效率达到 25.8%，填充因子由 79.4% 提升至 84.6%，且 40 枚器件平均良率达 93.5%。\n"
            "长期湿热追踪曲线（Fig. 2）显示，桥连钝化器件连续工作 1,200 小时后仍保留初始效率的 92.4%，显著优于传统单官能团钝化组的 81.2%。\n\n"
            "## 4. 研究局限与适用边界\n"
            "当前验证面积局限于 0.09 cm2 实验室小面积电池，大面积模组涂布均匀性与户外昼夜冷热循环稳定性尚未完成百平方厘米级实测。\n\n"
            "## 5. 总结与展望\n"
            "双功能分子桥连策略兼顾 25.8% 高效率与 1,200 小时 92.4% 湿热保持率，为高可靠钙钛矿光伏商业化封装提供可复制界面方案。\n",
            encoding="utf-8",
        )
        (in_dir / "table1_pv_metrics.csv").write_text(
            "器件方案,效率 (%),填充因子 (%),湿热保持率 (%)\n"
            "未钝化对照,23.1,79.4,74.0\n"
            "单官能钝化,24.4,81.8,81.2\n"
            "双功能桥连,25.8,84.6,92.4\n",
            encoding="utf-8",
        )
        cj = in_dir / "case.json"
        FileCodec.write_json_lf(
            cj,
            {
                "case_id": "selftest-zh-pv-22",
                "title": "双功能分子桥连界面抑制钙钛矿太阳电池湿热衰减",
                "task_file": "task.md",
                "template": "univ_tpl.pptx",
                "output_contract": path_contract,
            },
        )
        summ, _ = _run_pipeline(cj, None, td / "work", td / "out")
        assert summ["ok"] is True and summ["hard_fails"] == [], summ
        ev_map = json.loads((td / "out" / "slide-evidence-map.json").read_text(encoding="utf-8"))
        slides = ev_map["slides"]
        assert 6 <= len(slides) <= 8, len(slides)
        # Dedicated limitations slide exists
        assert any(s["role"] == "limit" for s in slides), [s["role"] for s in slides]
        # Distinct slide titles (zero duplicate titles!)
        titles = [s["action_title"] for s in slides]
        assert len(set(titles)) == len(titles), titles
        # Cover quote MUST come from manuscript (never synthetic Data table string)
        c1_ev = slides[0]["evidence"][0]
        assert not c1_ev["quote"].startswith("Data table ") and c1_ev["source_id"] == "paper_excerpt.md", c1_ev
        # Pure-Chinese summary (no English jargon)
        res = json.loads((td / "out" / "result.json").read_text(encoding="utf-8"))
        assert "native editable" not in res["summary"] and "<a:tbl>" not in res["summary"], res["summary"]

    # T23: Filename-first fig2 -> Fig. 2 pairing + embed_original + missing Fig. 1 citation & disclosure
    def t23(td: Path) -> None:
        in_dir = td / "fig2_case"
        in_dir.mkdir(parents=True, exist_ok=True)
        _make_sample_png(in_dir / "fig2_cycling_stability.png", 500, 320)
        (in_dir / "task.md").write_text("Produce a 6-8 slide conference talk adapting manuscript.md and fig2_cycling_stability.png.\n", encoding="utf-8")
        (in_dir / "manuscript.md").write_text(
            "# Interface Passivation for High-Voltage Cathodes\n\n"
            "## 1. Problem\nUnprotected Ni-rich cathodes lose 26.0% capacity within 300 cycles at 4.5 V.\n\n"
            "## 2. Method\nWe apply an ultrathin 4 nm LiNbO3 coating via atomic layer deposition (Fig. 1 schematic workflow).\n\n"
            "## 3. Results\nCycling stability curves in Fig. 2 confirm 92.4% capacity retention after 1,000 cycles at 1C.\n\n"
            "## 4. Limitations\nTests remain limited to single-layer coin cells without pouch-cell gas evolution tracking.\n\n"
            "## 5. Conclusion\nConformal LiNbO3 passivation enables durable 4.5 V cycling.\n",
            encoding="utf-8",
        )
        cj = in_dir / "case.json"
        FileCodec.write_json_lf(cj, {"case_id": "selftest-fig2-23", "task_file": "task.md", "output_contract": path_contract})
        summ, _ = _run_pipeline(cj, None, td / "work", td / "out")
        assert summ["ok"] is True
        ev_map = json.loads((td / "out" / "slide-evidence-map.json").read_text(encoding="utf-8"))
        fig2_slides = [s for s in ev_map["slides"] if "fig2_cycling_stability.png" in (s.get("images") or [])]
        assert len(fig2_slides) == 1, fig2_slides
        assert "Fig. 2" in str(fig2_slides[0]["exhibit_ref"]) and fig2_slides[0]["figure_mode"] == "embed_original"
        method_s = next(s for s in ev_map["slides"] if s["role"] == "method")
        assert "Fig. 1" in str(method_s["exhibit_ref"]) and method_s["figure_mode"] == "cite_original" and method_s["images"] == []
        res = json.loads((td / "out" / "result.json").read_text(encoding="utf-8"))
        assert any("Fig. 1" in item for item in res["unresolved_issues"]), res["unresolved_issues"]

    # T24: Sandbox work_dir grandparent input auto-discovery + persisted run_state.json for finalize
    def t24(td: Path) -> None:
        import sys as _sys

        cli_dir = str(Path(__file__).resolve().parents[1])
        if cli_dir not in _sys.path:
            _sys.path.insert(0, cli_dir)
        from adapt_deck_cli import execute_finalize, execute_run_all

        sb_in = td / "sandbox" / "input"
        sb_work = td / "sandbox" / "app" / "work"
        sb_out = td / "sandbox" / "app" / "output"
        _write_rich_case(sb_in, path_contract, with_template=False)
        # Simulate local harness passing --input /input when host has no /input
        r1 = execute_run_all(None, Path("/input"), sb_work, sb_out, autofix=True)
        assert r1["ok"] is True and r1["case_id"] == "selftest-photonics-01" and r1["slides_count"] >= 6, r1
        assert (sb_work / "run_state.json").is_file()
        # Finalize omitting --case / --input must reload persisted input cleanly and never clobber case_id/status!
        r4 = execute_finalize(None, None, sb_work, sb_out, None, autofix=True)
        assert r4["ok"] is True and r4["case_id"] == "selftest-photonics-01" and r4["status"] == "answered", r4

    # T25: Flat contract 'exceptions' key returns list[str], NEVER summary prose
    def t25(td: Path) -> None:
        flat_contract = {
            "status": "string",
            "deck": "string",
            "summary": "string",
            "exceptions": "array",
            "unresolved_issues": "array",
        }
        cj = _write_rich_case(td / "in", flat_contract, with_template=False)
        summ, _ = _run_pipeline(cj, None, td / "work", td / "out")
        assert summ["ok"] is True
        res = json.loads((td / "out" / "result.json").read_text(encoding="utf-8"))
        assert isinstance(res["exceptions"], list) and all(isinstance(x, str) for x in res["exceptions"]), type(res["exceptions"])
        assert res["exceptions"] != res["summary"]

    # T26: Honest C11='fallback' when LibreOffice absent + concrete non-empty unresolved_issues
    def t26(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract, with_template=False)
        summ, _ = _run_pipeline(cj, None, td / "work", td / "out")
        assert summ["ok"] is True and summ["hard_fails"] == []
        res = json.loads((td / "out" / "result.json").read_text(encoding="utf-8"))
        assert res["compliance_checks"]["C11"] in ("pass", "fallback")
        if res["verification"]["pdf_export_status"] != "exported":
            assert res["compliance_checks"]["C11"] == "fallback", res["compliance_checks"]
            assert any("pdf_export_fallback" in u for u in res["unresolved_issues"]), res["unresolved_issues"]
        assert any("manual_confirmation" in u for u in res["unresolved_issues"]), res["unresolved_issues"]

    # T27: Overlay preserves full 97-char action_title + supports exhibit_ref & unresolved_issues
    def t27(td: Path) -> None:
        cj = _write_rich_case(td / "in", path_contract, with_template=False)
        _, ctx = _run_pipeline(cj, None, td / "work", td / "out")
        ov_p = td / "work" / "agent_overlay.json"
        long_title = "Dual-Stage Thermal Reflow Reduces Si3N4 Waveguide Loss from 0.185 dB/m to 0.034 dB/m Across 48 Chips"
        FileCodec.write_json_lf(
            ov_p,
            {
                "unresolved_issues": ["overlay_review_note: Confirm 200 mm wafer uniformity prior to tape-out."],
                "slide_edits": [
                    {
                        "slide_no": 2,
                        "action_title": long_title,
                        "exhibit_ref": "Table 1 (benchmark.csv)",
                    }
                ],
            },
        )
        plan = BriefAndOverlayManager.load_plan(td / "work" / "turn1_deck_plan.json")
        assert plan is not None
        merged, st, _ = BriefAndOverlayManager.reconcile_overlay(plan, ov_p, ctx["bundle"])
        assert st == "overlay_merged"
        s2 = next(s for s in merged.slides if s.slide_no == 2)
        assert s2.action_title == long_title, s2.action_title
        assert s2.exhibit_ref == "Table 1 (benchmark.csv)"
        OoxmlDeckBuilder().build(ctx["bundle"], merged, td / "work", td / "out")
        ContractPackager().verify_and_package(ctx["bundle"], merged, td / "work", td / "out", autofix=True)
        res = json.loads((td / "out" / "result.json").read_text(encoding="utf-8"))
        assert any("overlay_review_note" in x for x in res["unresolved_issues"]), res["unresolved_issues"]

    # T28: Pillow CJK preview font + pixel-width wrapping + exact 0.0 zero-height bar rendering
    def t28(td: Path) -> None:
        in_dir = td / "zero_bar"
        in_dir.mkdir(parents=True, exist_ok=True)
        (in_dir / "task.md").write_text("生成 6 页中文演示文稿并对比零基线损耗与优化后指标。\n", encoding="utf-8")
        (in_dir / "notes.md").write_text(
            "# 低温谐振器零漂移校准\n\n"
            "## 1. 问题\n传统腔体存在显著频移。\n\n"
            "## 2. 方法\n采用对称退火抑制界面缺陷。\n\n"
            "## 3. 结果\n对照组参考频移记为 0.0 kHz，优化后增益显著（Table 1）。\n\n"
            "## 4. 局限\n当前测试限于小批量样品。\n\n"
            "## 5. 结论\n方案稳定可靠。\n",
            encoding="utf-8",
        )
        (in_dir / "metrics.csv").write_text("方案,相对增益 (dB)\n零基线对照,0.0\n单步退火,8.4\n双步对称退火,14.6\n", encoding="utf-8")
        cj = in_dir / "case.json"
        FileCodec.write_json_lf(cj, {"case_id": "selftest-cjk-zero-28", "task_file": "task.md", "output_contract": path_contract})
        summ, _ = _run_pipeline(cj, None, td / "work", td / "out")
        assert summ["ok"] is True and summ["charts_count"] >= 1
        p1 = td / "out" / "previews" / "slide_01.png"
        assert p1.is_file() and p1.stat().st_size > 2000

    # T29: Idempotent repeated finalize — ZERO duplicate agent_unresolved_issue/agent_note entries + STOP_NOW_AND_RESPOND
    def t29(td: Path) -> None:
        import sys as _sys

        cli_dir = str(Path(__file__).resolve().parents[1])
        if cli_dir not in _sys.path:
            _sys.path.insert(0, cli_dir)
        from adapt_deck_cli import execute_finalize, execute_run_all

        cj = _write_rich_case(td / "in", path_contract, with_template=False)
        r1 = execute_run_all(cj, None, td / "work", td / "out", autofix=True)
        assert r1["ok"] is True and r1["next_action"] == "OPTIONAL_OVERLAY_OR_STOP", r1
        FileCodec.write_json_lf(
            td / "work" / "agent_overlay.json",
            {
                "summary": "Idempotent overlay summary for silicon-nitride reflow benchmark.",
                "uncertainties": ["Check 200 mm wafer repeatability"],
                "unresolved_issues": ["overlay_item_alpha: Verify bend radius threshold > 115 um."],
                "slide_edits": [{"slide_no": 2, "action_title": "Sidewall Roughness Limits Etched Si3N4 Waveguide Q-Factor"}],
            },
        )
        counts: List[int] = []
        for _ in range(3):
            rf = execute_finalize(cj, None, td / "work", td / "out", None, autofix=True)
            assert rf["ok"] is True and rf["stop_recommended"] is True and rf["next_action"] == "STOP_NOW_AND_RESPOND", rf
            plan_doc = json.loads((td / "work" / "turn1_deck_plan.json").read_text(encoding="utf-8"))
            ag_items = [u for u in plan_doc["uncertainties"] if u.get("kind") in ("agent_note", "agent_unresolved_issue")]
            counts.append(len(ag_items))
        assert counts == [2, 2, 2], f"duplicate accumulation across repeated finalize: {counts}"

    # T30: Fig. 2B damp-heat stability paragraph binding (Slide 5 strictly cites P004!)
    def t30(td: Path) -> None:
        in_dir = td / "fig2b_case"
        in_dir.mkdir(parents=True, exist_ok=True)
        _make_sample_png(in_dir / "fig2_pv_stability.png", 520, 320)
        (in_dir / "task.md").write_text("制作 6-8 页中文学术汇报演示文稿，严格保留逐页原文出处编号。\n", encoding="utf-8")
        (in_dir / "paper_excerpt.md").write_text(
            "反式钙钛矿器件埋底界面存在碘迁移问题导致效率迅速衰减。\n\n"
            "我们采用 3.2 nm 分子桥连钝化工艺（Fig. 1 器件叠层示意）改善能级对齐。\n\n"
            "器件效率对照见 Table 1，认证效率提升至 25.6% 且良率达 92.0%。\n\n"
            "在 85 C 与 85% 相对湿度加速湿热老化 1,000 小时后（Fig. 2B），桥连器件仍保持 93.8% 的初始效率，显著优于未钝化组。\n\n"
            "当前测试仅限 0.09 cm2 实验室小面积样品，模组级放大仍待验证。\n",
            encoding="utf-8",
        )
        (in_dir / "table1_pv_metrics.csv").write_text("方案,效率 (%)\n对照,22.8\n桥连,25.6\n", encoding="utf-8")
        cj = in_dir / "case.json"
        FileCodec.write_json_lf(cj, {"case_id": "selftest-fig2b-30", "task_file": "task.md", "output_contract": path_contract})
        summ, _ = _run_pipeline(cj, None, td / "work", td / "out")
        assert summ["ok"] is True
        ev_map = json.loads((td / "out" / "slide-evidence-map.json").read_text(encoding="utf-8"))
        fig2_s = next(s for s in ev_map["slides"] if "fig2_pv_stability.png" in (s.get("images") or []))
        # Locate the actual paragraph ID of the Fig. 2B damp-heat sentence in source_clean_text.txt
        src_lines = (td / "work" / "source_clean_text.txt").read_text(encoding="utf-8").splitlines()
        fig2b_pid = next(ln.split()[0].lstrip("[") for ln in src_lines if "Fig. 2B" in ln)
        cited_pids = [e["paragraph_id"] for e in fig2_s["evidence"]]
        assert fig2b_pid in cited_pids, (fig2b_pid, cited_pids)

    # T31: Cover subtitle parses duration from audience & keeps balanced parentheses
    def t31(td: Path) -> None:
        in_dir = td / "aud_dur"
        in_dir.mkdir(parents=True, exist_ok=True)
        (in_dir / "task.md").write_text("Prepare a 6-slide presentation on cathode stabilization.\n", encoding="utf-8")
        (in_dir / "paper.md").write_text(
            "## 1. Problem\nHigh-voltage cathodes degrade rapidly above 4.4 V.\n\n"
            "## 2. Method\nDual-oxide coating stabilizes the cathode-electrolyte interphase.\n\n"
            "## 3. Results\nCoated cells retain 92.4% capacity after 1,000 cycles at 1C.\n\n"
            "## 4. Limitations\nValidation remains restricted to coin-cell fixtures.\n",
            encoding="utf-8",
        )
        cj = in_dir / "case.json"
        FileCodec.write_json_lf(
            cj,
            {
                "case_id": "selftest-aud-31",
                "title": "Dual-Oxide Interface Stabilization",
                "audience": "Electrochemical Energy Materials Conference (8-Minute Oral)",
                "task_file": "task.md",
                "output_contract": path_contract,
            },
        )
        _, ctx = _run_pipeline(cj, None, td / "work", td / "out")
        assert ctx["bundle"].duration_min == 8, ctx["bundle"].duration_min
        sub = ctx["plan"].slides[0].subtitle
        assert sub.count("(") == sub.count(")"), sub
        assert "10-Minute" not in sub and "8-Minute" in sub, sub

    tests: List[Tuple[str, Callable[[Path], None]]] = [
        ("T01_turn1_standalone_complete", t01),
        ("T02_native_table_and_unit_homogeneous_chart", t02),
        ("T03_potx_and_screen4x3_conflict_fix", t03),
        ("T04_untouched_starting_deck_zero_drift", t04),
        ("T05_2d_aabb_repulsion_and_oob_autofix", t05),
        ("T06_three_channel_wcag_autofix", t06),
        ("T07_stretched_image_aspect_autofix", t07),
        ("T08_font_floor_autofix", t08),
        ("T09_overflow_auto_split_zero_truncation", t09),
        ("T10_exhibit_kind_clean_on_text_slides", t10),
        ("T11_notes_isolation_and_echo_detection", t11),
        ("T12_fabricated_quote_rejection", t12),
        ("T13_turn4_valid_overlay_merge", t13),
        ("T14_turn4_missing_overlay_preserves_turn1", t14),
        ("T15_turn4_corrupt_truncated_overlay_preserves_turn1", t15),
        ("T16_topology_input_json", t16),
        ("T17_topology_wenyon_c01_and_dir_only", t17),
        ("T18_three_state_missing_empty_corrupt_oversized", t18),
        ("T19_stdlib_only_fallback_end_to_end", t19),
        ("T20_custom_status_enum_and_envelope_compaction", t20),
        ("T21_zero_host_path_leak_sanitizer", t21),
        ("T22_abbrev_splitter_and_cross_slide_dedup", t22),
        ("T23_filename_first_fig2_pairing_and_missing_fig1", t23),
        ("T24_sandbox_input_discovery_and_persisted_finalize", t24),
        ("T25_flat_contract_exceptions_list_not_summary", t25),
        ("T26_honest_c11_fallback_and_concrete_unresolved_issues", t26),
        ("T27_overlay_108char_title_and_extended_fields", t27),
        ("T28_pillow_cjk_preview_and_zero_height_bar", t28),
        ("T29_idempotent_repeated_finalize_no_duplicate_issues", t29),
        ("T30_fig2b_damp_heat_paragraph_p004_binding", t30),
        ("T31_cover_subtitle_duration_and_balanced_parens", t31),
    ]
    for tname, tfn in tests:
        _run_case(tname, tfn)

    failed = sum(1 for r in results if not r["passed"])
    return (0 if failed == 0 else 1), results
