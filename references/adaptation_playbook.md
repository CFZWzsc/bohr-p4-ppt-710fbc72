# Academic Slide Adaptation Playbook (Turn-1 Deterministic Reference)

This reference documents the deterministic algorithms inside `scripts/slide_adapter/` invoked by `scripts/adapt_deck_cli.py` and `scripts/run_skill_safe.py`. It is intended for human review and maintenance; agents do not need to read this file during runtime execution.

## 1. Turn-1 Deterministic Guarantee & Optional Overlay Contract
- `adapt_deck_cli.py run-all` executes the entire ingestion, academic planning, OOXML construction, deterministic XML autofix, multi-tier rendering, SHA-256 synchronization, and minified `result.json` packaging in one command.
- `/app/work/brief.md` stays strictly within `<= 4,500 B` so Turn-2 reading consumes minimal context tokens.
- `/app/work/agent_overlay.json` (Turn-3, optional, `<= 2,500 B`) accepts only `summary`, `uncertainties`, and targeted `slide_edits[]`. Running `adapt_deck_cli.py finalize --autofix` merges valid edits and re-syncs all artifacts; if the overlay is absent, empty, or truncated/corrupt JSON, Turn-1 deliverables remain completely preserved with exit code `0`.

## 2. PresentationML Inheritance & Geometry Invariants
- **Master & Theme Preservation**: `.potx` files have their `[Content_Types].xml` main presentation type normalized in memory without modifying `slideMaster1.xml` or `theme1.xml` bytes.
- **Placeholder Binding (`bare_txbox == 0`)**: Every title, subtitle, and content text frame writes into genuine layout `<p:ph>` slots; unused placeholders are pruned so zero empty ghost boxes remain.
- **Unit-Homogeneous Charts**: `UnitHomogeneousChartSelector` groups table columns strictly by identical physical unit before creating native `<c:chart>` series, avoiding mixed-unit Y-axes.
- **2D AABB Repulsion & 3-Channel WCAG Repair**: `DeckAuditorAndRepairer` re-unpacks `deck.pptx` independently via stdlib `zipfile`, clamps out-of-bounds shapes, separates colliding bounding boxes iteratively, restores stretched image native aspect ratios, and enforces `>= 4.5:1` contrast across body shapes, `<a:tbl>` cells, and `<c:chart>` XML labels.
- **Untouched Slide Preservation**: When `untouched_slide_indices` is supplied alongside a starting `.pptx`, original slide XML parts are preserved byte-identically (`untouched_drifts == 0`).

## 3. Multi-Tier Rendering & Honest Status Reporting
1. **LibreOffice (`soffice --headless`)**: Isolated temporary user profile -> `deck.pdf` -> PyMuPDF/pdftoppm `1280x720` PNGs + `/BaseFont` font-substitution scan.
2. **Pillow Visual Renderer Fallback**: Renders `1280x720` RGB slides with theme headers, wrapped text, table grids, chart bars, and embedded `ppt/media/*` thumbnails, exporting a real multi-page `deck.pdf` while honestly recording `libreoffice_status="unavailable_in_runtime"`.
3. **Pure-Stdlib Fallback**: Emits valid RGB PNGs (`zlib`) and multi-page `%PDF-1.4` (`deck.pdf`) with zero third-party packages.
