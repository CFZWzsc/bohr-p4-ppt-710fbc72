---
name: academic-slide-split-adapter
description: Four-stage split-turn academic slide adapter for papers, CSV tables, figures, and legacy decks. Extracts .pptx/.potx master/layout slots, chunked text, tables, and figure inventories on Turn 1; guides split authoring under 9.5 KB each; builds byte-identical master-inherited OOXML deck.pptx with native tables, single-unit bar charts, aspect-locked figures, PDF/PNG previews, mapping-report.md, and terminal result.json.
---

# Academic Slide Template Adapter (Four-Stage Split-Turn Workflow)

Convert scientific manuscripts, tables, figures, and optional legacy drafts under `/input` into an editable, master-inheriting academic deck under `/app/output`. Never browse `/skills` or read `scripts/*.py`, `SUBMISSION.md`, `references/`, or `examples/`.

## Hard Operating Rules & ZERO-INVENTION FIREWALL

1. **Zero Pre-Flight Probing**: Your VERY FIRST tool call MUST run Stage 1 `extract` below. Never call `list_dir`, `ls`, `cat`, `head`, `find`, or `grep` before Turn 1.
2. **Split Authoring (`<= 9,500 B` Each)**: Write `/app/work/p710_slide_slots.json` (Turn 3A) and `/app/work/p710_speaker_notes.md` (Turn 3B) in TWO separate `write_file` calls, keeping EACH strictly `<= 9,500 B`. Never hand-edit `/app/output/result.json`.
3. **ZERO-INVENTION FIREWALL (CRITICAL)**:
   - NEVER guess unstated visual plot types (e.g., J-V curves, curve knees, series resistance, 100h/200h breakpoints), unstated controls (identical encapsulation/backsheet/batch), or whether `±` means 1 SD vs SEM unless written verbatim in `P001..P0NN` or CSV! If absent from text, cite ONLY verbatim metrics/conditions (and state `"SD/SEM definition not specified in source"` if citing `±`).
   - `chart_spec` ALWAYS renders a native grouped **bar chart** (`<c:barChart>`) — NEVER call it a line chart (`折线` / `line plot`).
   - Verify every arithmetic delta before writing (e.g., `92.0 - 84.5 = +7.5`, not `+10.5`).
   - Match exact case language (`zh`/`en`), write Assertion-Evidence titles with verbatim numbers, conserve 100% CSV columns, embed verified images (`figure_mode="embed_original"`), cite missing figures honestly (`figure_mode="cite_original"`, `images=[]`, disclosed in `unresolved_issues`), and copy COMPLETE verbatim sentences from `P001..P0NN`.
4. **Immediate Natural Stop (`<= 8` Turns)**: When Stage 4 `build-finalize` prints `"stop_recommended": true` and `"next_action": "STOP_NOW_AND_RESPOND"`, **STOP ALL TOOL CALLS IMMEDIATELY** and output your concise final reply. Never run post-finalize `python3`, `zipfile`, `cat`, or `ls`.

## Four-Stage Split-Turn Protocol

### Stage 1 (Turn 1) — Extraction (`status="partial"`)
```bash
python3 -B /skills/weekly-skill/scripts/adapt_deck_cli.py extract --input /input --work /app/work --out /app/output
```
Resolves `/input` (all 4 topologies), saves `/app/work/p710_run_state.json`, profiles `.pptx`/`.potx` `master_xml_sha256`, `theme_xml_sha256`, `<p:ph>` slots, and `screen4x3` conflicts, chunks text into `/app/work/p710_chunk_01.md` (`<= 6,000 B`), inventories tables and figures (flagging missing referenced figures), writes `/app/work/p710_master_spec.json` and `/app/work/p710_brief.md` (`<= 5,500 B`), and emits Turn-1 `/app/output/result.json` (`status="partial"`).

### Stage 2 (Turn 2) — Read Extraction Brief
Call `read_file` on `/app/work/p710_brief.md`. Read `/app/work/p710_chunk_01.md` ONLY if the brief states full paragraphs are chunked externally.

### Stage 3A (Turn 3) — Write Slide Slots JSON (`<= 9,500 B`)
Call `write_file` ONCE -> `/app/work/p710_slide_slots.json` (`>= 6` slides, arc `cover -> question -> method -> table -> figure -> chart -> limit -> conclusion`):
```json
{
  "deck_title": "Declarative deck title in case language",
  "subtitle": "Talk duration, audience, and scope",
  "language": "zh|en",
  "audience": "Exact case audience",
  "duration_minutes": 10,
  "summary": "Concise summary grounded strictly in verified metrics and template inheritance.",
  "unresolved_issues": ["Missing Fig. 1 file; template screen4x3 fix; stated study boundaries"],
  "slides": [
    {
      "slide_no": 1,
      "role": "cover|question|method|result|limit|conclusion",
      "layout_idx": 0,
      "action_title": "Assertion-Evidence headline claim with exact verbatim numbers",
      "bullets": ["Up to 4 concise quantitative bullets (empty on cover)"],
      "exhibit_kind": "none|schematic_or_workflow|data_table|experimental_data",
      "exhibit_ref": "Fig. 2 (fig2_xxx.png) | Table 1 (table1_xxx.csv) | Fig. 1 (cited; absent) | null",
      "figure_mode": "embed_original|cite_original|redraw_from_data|null",
      "images": ["Verified image filename only, else []"],
      "table_csv": "CSV filename conserving 100% columns (omit on non-table slides)",
      "chart_spec": {
        "title": "Scientific bar-chart claim title (single Y-axis unit)",
        "y_unit": "%",
        "categories": ["Control", "Modified"],
        "series": [{"name": "Metric", "unit": "%", "values": [29.4, 32.6]}]
      },
      "paragraph_ids": ["P002"],
      "verbatim_quote": "Complete verbatim sentence copied exactly from P002."
    }
  ]
}
```
- **Text-only slides**: `exhibit_kind="none"`, `exhibit_ref=null`, `figure_mode=null`.
- **Tables & bar charts**: bind `table_csv` for 100% CSV columns; plot single-unit series in `chart_spec` (`<c:barChart>`).

### Stage 3B (Turn 4) — Write Conference Speaker Notes (`<= 9,500 B`)
Call `write_file` ONCE -> `/app/work/p710_speaker_notes.md` with `## Slide 1` .. `## Slide N` headings calibrated to `duration_minutes`. Include spoken transitions, verbatim metric highlights, and Q&A grounded strictly in stated limitations — ZERO bullet copying, ZERO invented plot types or unstated controls!

### Stage 4 (Turn 5) — Build, Repair, Render & Finalize (`status="answered"`)
```bash
python3 -B /skills/weekly-skill/scripts/adapt_deck_cli.py build-finalize --input /input --work /app/work --out /app/output --autofix
```
Clones `.pptx`/`.potx` `slideMaster` & `theme1.xml` byte-identically, resolves `screen4x3`, binds `<p:ph>` slots (`bare_txbox=0`), repairs 2D AABB overlaps & 3-channel WCAG `>= 4.5:1`, embeds native 100%-column `<a:tbl>`, single-unit `<c:barChart>`, aspect-locked `<p:pic>`, and `<p:notes>`, exports `deck.pdf` + `1280x720` previews + SVGs + `speaker-notes.md` + `mapping-report.md` + synced JSONs, and commits terminal `/app/output/result.json` (`status="answered"`). **STOP IMMEDIATELY on `STOP_NOW_AND_RESPOND`.**

## Deliverables & Degradation Boundaries

- **Outputs**: `deck.pptx`, `deck.pdf`, `previews/slide_NN.png`, `slides/slide-NN.svg`, `speaker-notes.md`, `mapping-report.md` (+ contract `.md` report), `format-spec.json`, `template-application.json`, `slide-evidence-map.json`, `slide-export-checks.json`, `result.json` (`manual_confirmation="pending_human_review"`).
- **LibreOffice Absent**: Logs `libreoffice_status="unavailable_in_runtime"` and `render_metadata.pdf_renderer="pillow_vector_pdf"` (or `stdlib_vector_pdf`) while delivering verified multi-page `deck.pdf` and `1280x720` previews.
- **Untouched / Degraded Inputs**: Preserves explicit `untouched_slide_indices` (`untouched_drifts=0`); exits `rc=0` on missing/empty/corrupt inputs with zero fabricated values or host paths.
- **Self-Test**: `python3 -B /skills/weekly-skill/scripts/adapt_deck_cli.py --selftest`.
