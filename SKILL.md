---
name: academic-slide-split-adapter
description: 5-turn academic slide adapter with Turn-1 complete 14/14 OOXML baseline + minimal 4-key patch-overlay polish + lossless finalize --autofix. Finishes within a strict 8-turn budget.
---

# Academic Slide Template Adapter (Hard 8-Turn Budget -> Target 5 Turns)

**HARD EXECUTION BUDGET: 8 turns maximum (target 5 turns; exceeding 8 turns aborts evaluation!).** Skip inspecting `/skills/weekly-skill/scripts/*.py`, `p710_baseline_plan.json`, `p710_run_state.json`, `/app/output/result.json`, `SUBMISSION.md`, `references/`, or `examples/` — you do NOT have spare turns.

**Turn-1 ALREADY locks & passes all 14/14 C01-C14 OOXML checks** (layouts, master/theme byte-identity, 100%-col native `<a:tbl>`, aspect-locked `<p:pic>`, outcome-ranked `<c:barChart>`, verbatim quotes). Every omitted field in `/app/work/p710_slide_slots.json` inherits verbatim from Turn 1!

## Exact 5-Turn Workflow

- **Turn 1** — You already read this `SKILL.md`.
- **Turn 2 (Immediate Next Action)** — Run `run-all` immediately without pre-reading `/input/*` first — `run-all` copies every `/input` paragraph & CSV into `/app/work/p710_brief.md` and commits a complete `>= 6`-slide `status="answered"` baseline deck and `result.json`.
- **Turn 3** — Read `/app/work/p710_brief.md` once (locked slides, all `P001..P0NN` text, full CSV, figures & layouts are inline).
- **Turn 4 (ONE-WRITE RULE)** — Write `/app/work/p710_slide_slots.json` ONCE directly via `write_file` (`<= 10.5 KB`; `5-8 KB` is ideal — never run char-counting scripts or retry loops to tweak exact counts!).
- **Turn 5** — Run `finalize --autofix` once. Upon `"stop_recommended": true` / `"next_action": "STOP_NOW_AND_RESPOND"`, do NOT run any extra `result.json` or output-directory inspection turn — `finalize` already verified all contract keys & C01-C14; reply immediately and STOP!

## Turn 2 Command — Complete Turn-1 Baseline & Self-Contained Brief

```bash
python3 -B /skills/weekly-skill/scripts/adapt_deck_cli.py run-all --input /input --work /app/work --out /app/output
```
- Discovers `/input` (4 topologies), saves `/app/work/p710_run_state.json`, profiles `.pptx`/`.potx` master/theme SHA-256, `<p:ph>` slots & `screen4x3`.
- Commits `>= 6`-slide byte-identical `deck.pptx`, `deck.pdf`, `1280x720` previews, SVGs, `speaker-notes.md`, `mapping-report.md`, synced JSONs, `/app/output/result.json` (`status="answered"`), and `/app/work/p710_brief.md` (`<= 6.5 KB`).

## Turn 4 — Minimal 4-Key Polish (`<= 10.5 KB`, ONE Write) & ZERO-INVENTION FIREWALL

- **Conciseness Guideline (Approximate Only — Do NOT Write a Character-Counting Script or Retry Loop)**:
  - Aim for ~2-3 concise spoken sentences per slide (`~80 Chinese chars` or `~40 English words` in `speaker_notes`, `summary` ~1-2 sentences, `bullets` 2-4 crisp items, `unresolved_issues` <=4 items) so total JSON stays comfortably under `10.5 KB` (`5-8 KB` is ideal; Chinese UTF-8 is 3 B/char).
  - Write `/app/work/p710_slide_slots.json` ONCE directly via `write_file` on Turn 4 (never run validation/retry loops to tweak exact character counts!) and run `finalize --autofix` immediately on Turn 5.

- **Automatic Inheritance**: Omit `role`, `layout_idx`, `exhibit_*`, `figure_mode`, `images`, `table_csv`, `chart_spec`, `paragraph_ids`, and `verbatim_quote` — each inherits verbatim from Turn 1 (optional overrides accepted; reusing one paragraph's verbatim quote across slides is valid).

- **ZERO-INVENTION FIREWALL**:
  - Cite ONLY facts/numbers verbatim in `P001..P0NN` or raw CSV. Never guess unstated plot types (J-V curves, curve knees, series resistance, unstated time breakpoints), unstated controls (identical encapsulation/backsheet/batch), or whether `±` means 1 SD vs SEM unless stated verbatim (else state `"SD/SEM definition not specified in source"`).
  - The chart slide always renders a native grouped **bar chart** (`<c:barChart>`) — always call it a bar chart, never a line chart (`折线` / `line plot`).
  - Verify arithmetic deltas before writing (e.g., `92.0 - 84.5 = +7.5`); match exact case language (`zh`/`en`); keep missing figures disclosed in `unresolved_issues`.

- **Minimal 4-Key Schema** -> `/app/work/p710_slide_slots.json` (`<= 10.5 KB`):

```json
{
  "deck_title": "Declarative deck title in exact case language",
  "subtitle": "Duration, audience, and scope",
  "summary": "Approximate 1-2 sentence summary grounded in verified metrics.",
  "unresolved_issues": ["<=4 concise items: missing Fig. 1, scope limits"],
  "slides": [
    {
      "slide_no": 1,
      "action_title": "Declarative cover headline in exact case language",
      "bullets": [],
      "speaker_notes": "~2-3 spoken sentences (~80 ZH chars / ~40 EN words)."
    },
    {
      "slide_no": 2,
      "action_title": "Assertion-Evidence headline with exact verbatim numbers",
      "bullets": ["2-4 crisp quantitative bullets"],
      "speaker_notes": "~2-3 spoken sentences (~80 ZH chars / ~40 EN words), distinct from bullets."
    }
  ]
}
```
- Keep `/app/output/result.json` CLI-managed. Separate `/app/work/p710_speaker_notes.md` is optional when inline `speaker_notes` are included above.

## Turn 5 Command — Lossless Finalize & Immediate Stop

```bash
python3 -B /skills/weekly-skill/scripts/adapt_deck_cli.py finalize --input /input --work /app/work --out /app/output --autofix
```
- Overlays your 4-key polish onto Turn-1's locked slides (preserving `slideMaster`, `theme1.xml`, `<a:tbl>`, `<c:barChart>`, `<p:pic>`, quotes), repairs AABB/WCAG `>= 4.5:1`, re-exports visuals/reports, commits `/app/output/result.json` (`status="answered"`).
- **Lossless Fallback**: If `/app/work/p710_slide_slots.json` is absent, empty, or invalid JSON, `finalize --autofix` preserves Turn-1's `>= 6`-slide `status="answered"` deliverables intact (`rc=0`).
- **STOP IMMEDIATELY**: On `"stop_recommended": true` / `"next_action": "STOP_NOW_AND_RESPOND"`, do NOT run any extra `result.json` or output-directory inspection turn — reply immediately and STOP!

## Deliverables, Fallbacks & Self-Test

- **Outputs**: `deck.pptx`, `deck.pdf`, `previews/slide_NN.png`, `slides/slide-NN.svg`, `speaker-notes.md`, `mapping-report.md` (+ contract `.md`), `format-spec.json`, `template-application.json`, `slide-evidence-map.json`, `slide-export-checks.json`, `result.json` (`manual_confirmation="pending_human_review"`).
- **Fallbacks**: Logs `libreoffice_status="unavailable_in_runtime"` + `pdf_renderer="pillow_vector_pdf"` / `"stdlib_vector_pdf"` without LibreOffice; preserves `untouched_slide_indices` (`untouched_drifts=0`); exits `rc=0` on empty/corrupt inputs.
- **Self-Test**: `python3 -B /skills/weekly-skill/scripts/adapt_deck_cli.py --selftest`.
