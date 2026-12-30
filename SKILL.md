---
name: academic-deck-adapter-v3
description: Turn-1 deterministic academic slide template adapter for research manuscripts and existing presentations. Auto-discovers Harbor/Wenyon/CLI inputs, preserves .pptx/.potx masters and untouched slides, binds native placeholders, tables, unit-homogeneous charts, and aspect-locked figures, repairs 2D AABB/WCAG geometry, exports deck.pdf and 1280x720 previews, and commits a complete minified result.json immediately on Turn 1 with optional compact Turn-3 overlay refinement.
---

# Academic Slide Template Adapter (Turn-1 Deterministic Workflow)

Convert scientific manuscripts, tables, figures, and optional starting decks into an editable, template-inheriting presentation package under `/app/output`. All execution rules are embedded here; do not browse `/skills` or inspect `scripts/`, `references/`, or `examples/` at runtime.

## Hard Execution Rules

1. **Immediate Turn-1 Completion (Zero Pre-Checks)**: Your VERY FIRST tool call MUST be `adapt_deck_cli.py run-all --input /input --work /app/work --out /app/output` — do NOT call `list_dir`, `ls`, or `cat` before Turn 1 `run-all`. That single command auto-discovers `/input/case.json`, `/input/input.json`, Wenyon `environment/cases/C01/input.json`, or raw input directories, builds the complete presentation, exports `deck.pdf` and `1280x720` PNG previews, verifies C01-C14 checks, and writes the final minified `/app/output/result.json` immediately on Turn 1.
2. **Never Write Full JSON Plans or Full Result Files Manually**: Never call `write_file` to author a large `slide_plan.json` or hand-edit `/app/output/result.json`. If you wish to polish wording after reviewing `/app/work/brief.md`, write at most one compact `/app/work/agent_overlay.json` (`<= 2,500 B`) and let `finalize --input /input --work /app/work --out /app/output --autofix` merge and re-verify everything safely.
3. **Hard-Stop Discipline & Zero Exploratory / Post-Finalize Scripts**: Strictly forbid reading, grepping, or listing `/skills/weekly-skill/scripts/*.py`, `SUBMISSION.md`, `references/`, or `examples/`, and NEVER run pre-run or post-finalize `python3`, `zipfile`, `hashlib`, `ls`, `find`, `cat`, `head`, `grep`, or `list_dir` checks. Target total completion in `<= 5` turns.
4. **Scientific & Template Fidelity**: Match the language of `task.md` and source materials (Chinese for Chinese tasks, English for English tasks). Never alter numeric precision, units, figure IDs, or verbatim quotes. Preserve external `.pptx`/`.potx` `slideMaster` and `theme1.xml` intact (`bare_txbox == 0`), keep untouched starting-deck slides byte-identical (`untouched_drifts == 0`), and keep text-only slides tagged `exhibit_kind="none"`.

## Four-Turn Deterministic Protocol

### Turn 1 — Complete Standalone Build & Audit
```bash
python3 -B /skills/weekly-skill/scripts/adapt_deck_cli.py run-all --input /input --work /app/work --out /app/output
```
Single-pass deterministic actions completed on Turn 1:
- **4-Topology Input Discovery**: Automatically resolves `--case`/`--input`, `/input/case.json`, `/input/input.json`, Wenyon `environment/cases/C01/input.json`, or directory-only inputs (`task.md` + papers/images) with graceful 3-state handling (`rc=0`, zero host path leaks).
- **Template & Corpus Analysis**: Profiles `.pptx`/`.potx` master/theme SHA-256, layout `<p:ph>` slots, `screen4x3` conflicts on 16:9 canvases, starting-deck untouched slides, PDF/MD/TXT/DOCX paragraphs (`[P###]`), CSV/TSV/XLSX/Markdown tables, and source/embedded figure pixel dimensions.
- **Publication-Grade Deck Synthesis**: Composes a 6-7 slide arc (Cover, Motivation, Method, Quantitative Native `<a:tbl>` Table, Unit-Homogeneous Native `<c:chart>` or Aspect-Locked Visual Exhibit, Limitations/Recap) with `<= 4` concise bullets per slide, `<= 95` weighted words, zero mid-word truncation, strict `<p:ph>` binding (`bare_txbox == 0`), and natural non-echoing `speaker-notes.md`.
- **Autofix, Render & Commit**: Applies 2D AABB repulsion (`aabb_overlaps == 0`), boundary clamping, 3-channel WCAG 2.1 `>= 4.5:1` contrast repair (body, tables, charts), `screen4x3` resolution, multi-tier `deck.pdf` + `1280x720` `previews/slide_NN.png` + SVG export, bit-exact `deck_sha256` sync across all JSON artifacts, minified `/app/output/result.json` (`<= 18,500 B`, `< 7,400 B` for path-object contracts, all `output_contract` keys satisfied, positive terminal status), and compact `/app/work/brief.md` (`<= 4,500 B`).

### Turn 2 — Inspect Compact Turn-1 Brief
Call `read_file` once on `/app/work/brief.md` (`<= 4,500 B`) to review the extracted exact numbers, template status, generated slide titles, and C01-C14 audit summary.

### Turn 3 (Optional) — Compact Surgical Overlay (`<= 2,500 B`)
Skip directly to Turn 4 if the Turn-1 slides already cover the paper narrative accurately. Otherwise call `write_file` once to create `/app/work/agent_overlay.json` (`<= 2,500 B`) with targeted refinements only:
```json
{
  "summary": "Optional concise executive summary grounded in verified metrics.",
  "unresolved_issues": ["Optional open boundary or review item"],
  "slide_edits": [
    {
      "slide_no": 2,
      "action_title": "Refined declarative claim title (<= 108 EN / <= 54 ZH chars)",
      "bullets": ["Up to 4 concise evidence-backed bullets with unrounded numbers"],
      "exhibit_ref": "Optional verified Fig./Table reference",
      "speaker_notes": "Spoken transition and Q&A emphasis without repeating visible bullets."
    }
  ]
}
```

### Turn 4 — Non-Destructive Finalization & Hard Stop
```bash
python3 -B /skills/weekly-skill/scripts/adapt_deck_cli.py finalize --input /input --work /app/work --out /app/output --autofix
```
- Call `finalize` at most ONCE. If `/app/work/agent_overlay.json` is valid, `finalize` merges edits idempotently, rebuilds `deck.pptx`, re-runs OOXML/AABB/WCAG repair, regenerates `deck.pdf` and previews, and re-syncs bit-exact `deck_sha256` across all companion files and `/app/output/result.json`. If the overlay is absent, empty, or corrupt, Turn-1 deliverables stay completely intact (`rc=0`).
- **HARD STOP**: The moment `finalize` prints `"ok": true`, `"stop_recommended": true`, `"next_action": "STOP_NOW_AND_RESPOND"`, **STOP ALL TOOL CALLS IMMEDIATELY** and output your concise final text reply. **NEVER run post-finalize `python3`, `zipfile`, `hashlib`, `cat`, `ls`, or `grep` checks** — `finalize` already verified C01-C14, master/theme SHA-256, `deck_sha256` sync, and contract keys!

## Deliverable Map & C01-C14 Gates

| Output Artifact | Verification Scope |
|---|---|
| `/app/output/deck.pptx` | Editable OOXML: `<p:ph>` bound (`bare_txbox=0`), master/theme preserved, `aabb_overlaps=0`, WCAG `>= 4.5:1`, native `<a:tbl>` & unit-homogeneous `<c:chart>`, `untouched_drifts=0` |
| `/app/output/deck.pdf` + `previews/slide_NN.png` | Multi-tier render (LibreOffice + PyMuPDF/pdftoppm -> Pillow 1280x720 + PDF -> stdlib PDF/PNG); matching page counts, non-blank pixels, honest `libreoffice_status` |
| `/app/output/format-spec.json` + `template-application.json` | Measured typography ladder (`title >= 20 pt`, `body/table >= 13 pt`), `slides_layout_trace`, `screen4x3` resolution flags, bit-exact `deck_sha256` |
| `/app/output/slide-evidence-map.json` + `speaker-notes.md` | Verbatim source quotes (`C10`), clean `exhibit_kind="none"` on text-only slides, physically isolated non-echoing speaker notes (`C03`) |
| `/app/output/slide-export-checks.json` + `result.json` | C01-C14 scorecard, `unresolved_issues` as `list[str]`, `sources` including image filenames, all `output_contract` keys satisfied, `pending_human_review` |

## Supported Inputs & Contract Adaptation

| Input Category | Auto-Discovery & Handling |
|---|---|
| Case & Task Specs | `/input/case.json`, `/input/input.json`, `environment/cases/C01/input.json`, `--case`/`--input`, `task.md`, `prompt.md`, `instructions.md` |
| Templates & Drafts | `.pptx` and `.potx` (in-memory content-type normalization, `screen4x3` resolution, `untouched_slide_indices` byte-level preservation) |
| Manuscripts & Tables | `.pdf` (PyMuPDF/pypdf/pdftotext/stdlib), `.md`, `.txt`, `.tex`, `.docx`, `.csv`, `.tsv`, `.xlsx`, Markdown tables, inline JSON text |
| Scientific Figures | `.png`, `.jpg`, `.jpeg`, `.webp`, `.svg` plus figures extracted from PDFs and starting decks, embedded with aspect-ratio lock (`<= 4%` drift) |
| Contract Formats | Path-object contracts (`< 7,400 B`), flat/envelope contracts (`<= 18,500 B`), custom `status` enums (`answered`/`success`), Markdown report paths |

## Degradation & Edge-Case Handling

- **No External Template**: Uses built-in 16:9 OOXML master with genuine `<p:ph>` placeholders and records `layout_source="built_in_layout"`.
- **LibreOffice Unavailable**: Transparently logs `libreoffice_status="unavailable_in_runtime"` while producing real multi-page `deck.pdf` and `1280x720` previews via the fallback renderer; never fabricates LibreOffice success.
- **Missing, Empty, or Corrupt Inputs**: Exits cleanly with code `0`, writes schema-valid `result.json` (`insufficient_evidence` or `input_error`) with zero fabricated scientific values and zero host path leaks.
- **Missing Optional Python Libraries**: Automatically degrades to pure-stdlib PresentationML zip builder, PNG encoder, and PDF 1.4 emitter without crashing.
- **Runtime Budget & Self-Check**: Reference budget is 64 requests / 900 s / 16,384 tokens per response (completes in 2-4 turns). Verify locally via `python3 -B /skills/weekly-skill/scripts/adapt_deck_cli.py --selftest` or `python3 -B /skills/weekly-skill/scripts/run_skill_safe.py`.
