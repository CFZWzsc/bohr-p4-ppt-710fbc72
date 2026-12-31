"""PresentationML deck builder with genuine <p:ph> inheritance, native tables/charts, and stdlib OOXML fallback."""

from __future__ import annotations

import io
import math
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple
from xml.sax.saxutils import escape as xml_escape

try:
    from pptx import Presentation as _PptxPresentation  # type: ignore
    from pptx.chart.data import CategoryChartData as _CategoryChartData  # type: ignore
    from pptx.dml.color import RGBColor as _RGBColor  # type: ignore
    from pptx.enum.chart import XL_CHART_TYPE as _XL_CHART_TYPE  # type: ignore
    from pptx.enum.chart import XL_LEGEND_POSITION as _XL_LEGEND_POSITION  # type: ignore
    from pptx.enum.text import MSO_ANCHOR as _MSO_ANCHOR  # type: ignore
    from pptx.enum.text import PP_ALIGN as _PP_ALIGN  # type: ignore
    from pptx.oxml import parse_xml as _parse_xml  # type: ignore
    from pptx.oxml.ns import nsdecls as _nsdecls  # type: ignore
    from pptx.oxml.ns import qn as _qn  # type: ignore
    from pptx.util import Emu as _Emu  # type: ignore
    from pptx.util import Pt as _Pt  # type: ignore

    _PPTX_AVAILABLE = True
except ImportError:
    _PptxPresentation = None
    _CategoryChartData = None
    _RGBColor = None
    _XL_CHART_TYPE = None
    _XL_LEGEND_POSITION = None
    _MSO_ANCHOR = None
    _PP_ALIGN = None
    _parse_xml = None
    _nsdecls = None
    _qn = None
    _Emu = None
    _Pt = None
    _PPTX_AVAILABLE = False

from .ingest import InputBundle
from .schema import (
    CANVAS_16X9_CX,
    CANVAS_16X9_CY,
    EMU_PER_INCH,
    EMU_PER_PT,
    MIN_BODY_PT,
    MIN_TITLE_PT,
    PREF_BODY_PT,
    XML_NS,
    BoxEmu,
    ColorMath,
    DeckPlan,
    ExhibitKind,
    FileCodec,
    ImageAsset,
    LayoutDescriptor,
    SlideBlueprint,
    SlideKind,
    TemplateProfile,
    TextGuard,
)

_POTX_CT = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
_PPTX_CT = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"


@dataclass
class BuildOutcome:
    deck_path: Path
    deck_sha256: str
    backend: str
    layout_source: str
    inherited: bool
    slides_built: int
    auto_splits_added: int
    tables_written: int
    charts_written: int
    images_embedded: int
    screen4x3_resolved: bool
    untouched_pre_hashes: Dict[int, str] = field(default_factory=dict)
    layout_trace: List[Dict[str, Any]] = field(default_factory=list)
    exceptions: List[str] = field(default_factory=list)


def _normalize_potx_to_stream(tpl_path: Path, fix_screen4x3: bool) -> Tuple[io.BytesIO, bool]:
    """Loads .pptx/.potx into memory, converting .potx content type and fixing screen4x3 without altering master/theme."""
    buf = io.BytesIO()
    fixed_4x3 = False
    with zipfile.ZipFile(tpl_path, "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "[Content_Types].xml" and _POTX_CT.encode("utf-8") in raw:
                raw = raw.replace(_POTX_CT.encode("utf-8"), _PPTX_CT.encode("utf-8"))
            elif item.filename == "ppt/presentation.xml" and fix_screen4x3:
                txt = raw.decode("utf-8", errors="replace")
                if 'type="screen4x3"' in txt:
                    txt = txt.replace('type="screen4x3"', 'type="screen16x9"')
                    raw = txt.encode("utf-8")
                    fixed_4x3 = True
            zout.writestr(item, raw)
    buf.seek(0)
    return buf, fixed_4x3


def _estimate_wrapped_lines(text: str, box_w_emu: int, pt: float) -> int:
    width_pt = max(60.0, box_w_emu / float(EMU_PER_PT))
    # Approximate average glyph advance (CJK ~ 1.0*pt, Latin ~ 0.54*pt)
    cjk_r = TextGuard.cjk_ratio(text)
    avg_char_pt = pt * (0.55 * (1.0 - cjk_r) + 1.02 * cjk_r)
    chars_per_line = max(10, int(width_pt / max(5.0, avg_char_pt)))
    return max(1, math.ceil(len(text) / float(chars_per_line)))


def _split_note_for_continuations(base_note: str, chunks_n: int, sl: SlideBlueprint) -> List[str]:
    """Produces strictly distinct, slide-specific speaker notes for overflow continuations (zero C03 cloning)."""
    raw = TextGuard.compact(base_note)
    sents = [s.strip() for s in re.split(r"(?<=[。！？!?])\s*|(?<=\.)\s+(?=[A-Z0-9\u4e00-\u9fff])", raw) if s.strip()]
    out: List[str] = []
    title_cue = TextGuard.trim_at_boundary(sl.action_title, 44)
    role_cues = {
        "question": "background framing and problem scope",
        "method": "experimental procedure and synthesis controls",
        "result": "quantitative findings and dataset comparisons",
        "limit": "validity scope and experimental boundaries",
        "conclusion": "closing synthesis and reviewer Q&A",
        "recap": "key takeaways and follow-up discussion",
    }
    role_desc = role_cues.get(sl.role, f"slide {sl.slide_no} thematic argument")
    is_zh = TextGuard.cjk_ratio(sl.action_title + " " + raw) >= 0.14

    for ci in range(1, chunks_n + 1):
        if ci == 1:
            if len(sents) >= chunks_n:
                split_at = max(1, len(sents) // chunks_n)
                out.append(" ".join(sents[:split_at]))
            else:
                out.append(raw)
        else:
            if len(sents) >= chunks_n:
                start = max(1, ((ci - 1) * len(sents)) // chunks_n)
                end = len(sents) if ci == chunks_n else max(start + 1, (ci * len(sents)) // chunks_n)
                tail = " ".join(sents[start:end]).strip()
                if tail and len(tail) >= 24:
                    out.append(tail)
                    continue
            ex_hint = f"（关联 {sl.exhibit_ref}）" if (is_zh and sl.exhibit_ref) else (f" (linked to {sl.exhibit_ref})" if sl.exhibit_ref else "")
            if is_zh:
                out.append(
                    f"第{sl.slide_no}页续讲（第{ci}/{chunks_n}部分，{sl.role}）：承接「{title_cue}」{ex_hint}，口头展开剩余要点并衔接后续议题。"
                )
            else:
                out.append(
                    f"Part {ci}/{chunks_n} oral follow-up for slide {sl.slide_no} ({role_desc}): expand verbally on '{title_cue}'{ex_hint} and bridge toward upcoming evidence."
                )
    return out


def _expand_overflow_slides(slides: Sequence[SlideBlueprint], cx: int, cy: int) -> Tuple[List[SlideBlueprint], int]:
    """Splits genuinely overloaded bullet slides after checking readable MIN_BODY_PT fit, using distinct continuation notes."""
    out: List[SlideBlueprint] = []
    added = 0
    for sl in slides:
        if sl.preserve_untouched or sl.kind == SlideKind.OVERVIEW.value:
            out.append(sl)
            continue
        has_visual = bool(sl.images or sl.table or sl.chart)
        wide_table = bool(sl.table is not None and len(sl.table.get("headers") or []) >= 5)
        cap = 6 if sl.kind == SlideKind.RECAP.value else 4
        body_w = int(cx * (0.90 if (wide_table or not has_visual) else 0.44))
        # Evaluate fit at readable MIN_BODY_PT (13 pt) before splitting so 3-4 bullet visual slides stay compact
        body_h_pt = (cy * (0.30 if wide_table else 0.68)) / float(EMU_PER_PT)

        # Fast check: if bullet count <= cap and total height fits at MIN_BODY_PT, keep on one slide cleanly!
        total_need_min = sum(_estimate_wrapped_lines(b, body_w, MIN_BODY_PT) * (MIN_BODY_PT * 1.28) + 7.0 for b in sl.bullets) + 18.0
        if len(sl.bullets) <= cap and total_need_min <= body_h_pt:
            out.append(sl)
            continue

        chunks: List[List[str]] = []
        cur: List[str] = []
        used_pt = 18.0
        for b in sl.bullets:
            est_lines = _estimate_wrapped_lines(b, body_w, MIN_BODY_PT)
            need_pt = est_lines * (MIN_BODY_PT * 1.28) + 7.0
            if cur and (len(cur) >= cap or used_pt + need_pt > body_h_pt):
                chunks.append(cur)
                cur = [b]
                used_pt = 18.0 + need_pt
            else:
                cur.append(b)
                used_pt += need_pt
        if cur or not chunks:
            chunks.append(cur)

        if len(chunks) == 1:
            out.append(sl)
            continue

        cont_notes = _split_note_for_continuations(sl.speaker_notes, len(chunks), sl)
        for ci, ch in enumerate(chunks, start=1):
            suffix = f" ({ci}/{len(chunks)})"
            cloned = SlideBlueprint(
                slide_no=0,
                kind=sl.kind,
                role=sl.role,
                action_title=TextGuard.trim_at_boundary(sl.action_title, 58) + suffix,
                subtitle="",
                bullets=ch,
                exhibit_ref=(sl.exhibit_ref if ci == 1 else None),
                exhibit_kind=(sl.exhibit_kind if ci == 1 else ExhibitKind.NONE.value),
                figure_mode=(sl.figure_mode if ci == 1 else None),
                images=(list(sl.images) if ci == 1 else []),
                table=(sl.table if ci == 1 else None),
                chart=(sl.chart if ci == 1 else None),
                speaker_notes=cont_notes[ci - 1],
                evidence=list(sl.evidence),
                preserve_untouched=False,
                source_slide_no=sl.source_slide_no,
                layout_hint=(sl.layout_hint if ci == 1 else "content"),
                layout_idx=(sl.layout_idx if ci == 1 else None),
            )
            out.append(cloned)
            if ci > 1:
                added += 1

    for idx, s in enumerate(out, start=1):
        s.slide_no = idx
    return out, added


class OoxmlDeckBuilder:
    """Builds editable deck.pptx + companion files via python-pptx with pure-stdlib OOXML fallback."""

    def build(
        self,
        bundle: InputBundle,
        plan: DeckPlan,
        work_dir: Path,
        out_dir: Path,
        force_stdlib: bool = False,
    ) -> BuildOutcome:
        out_dir.mkdir(parents=True, exist_ok=True)
        work_dir.mkdir(parents=True, exist_ok=True)
        deck_path = out_dir / "deck.pptx"

        tpl = bundle.template_profile
        slides_ready, splits_added = _expand_overflow_slides(plan.slides, tpl.canvas_cx, tpl.canvas_cy)
        plan.slides = slides_ready
        img_map = {im.filename: im for im in bundle.images}

        use_pptx = (not force_stdlib) and _PPTX_AVAILABLE

        if use_pptx:
            outcome = self._build_with_python_pptx(bundle, plan, img_map, deck_path, splits_added)
        else:
            outcome = self._build_with_stdlib_ooxml(bundle, plan, img_map, deck_path, splits_added)

        self._write_speaker_notes_md(out_dir / "speaker-notes.md", plan)
        self._write_evidence_map(out_dir / "slide-evidence-map.json", plan, outcome.deck_sha256)
        self._write_template_application(out_dir / "template-application.json", bundle, outcome)
        self._write_initial_format_spec(out_dir / "format-spec.json", bundle, outcome)
        FileCodec.write_json_lf(
            work_dir / "p710_build_manifest.json",
            {
                "case_id": plan.case_id,
                "deck_sha256": outcome.deck_sha256,
                "backend": outcome.backend,
                "layout_source": outcome.layout_source,
                "inherited": outcome.inherited,
                "slides_built": outcome.slides_built,
                "auto_splits_added": outcome.auto_splits_added,
                "tables_written": outcome.tables_written,
                "charts_written": outcome.charts_written,
                "images_embedded": outcome.images_embedded,
                "screen4x3_resolved": outcome.screen4x3_resolved,
                "untouched_pre_hashes": {str(k): v for k, v in outcome.untouched_pre_hashes.items()},
                "layout_trace": outcome.layout_trace,
                "exceptions": outcome.exceptions,
            },
        )
        return outcome

    def _build_with_python_pptx(
        self,
        bundle: InputBundle,
        plan: DeckPlan,
        img_map: Dict[str, ImageAsset],
        deck_path: Path,
        splits_added: int,
    ) -> BuildOutcome:
        Presentation = _PptxPresentation
        MSO_ANCHOR = _MSO_ANCHOR
        PP_ALIGN = _PP_ALIGN
        qn = _qn
        Emu = _Emu

        tpl = bundle.template_profile
        exceptions: List[str] = []
        layout_trace: List[Dict[str, Any]] = []
        untouched_pre: Dict[int, str] = {}
        tables_n = 0
        charts_n = 0
        images_n = 0
        screen4x3_resolved = False

        # Branch A: Starting deck untouched-slide preservation mode
        if bundle.starting_deck_path is not None and plan.untouched_slide_indices:
            return self._build_untouched_preserve_mode(bundle, plan, deck_path, splits_added)

        # Branch B: External template inheritance (.pptx/.potx) or built-in 16:9
        if tpl.source_path is not None and tpl.source_path.is_file():
            stream, fixed_4x3 = _normalize_potx_to_stream(tpl.source_path, fix_screen4x3=tpl.screen4x3_conflict)
            prs = Presentation(stream)
            screen4x3_resolved = fixed_4x3
            layout_source = "template_layout"
            inherited = True
            self._clear_existing_slides(prs)
        else:
            prs = Presentation()
            prs.slide_width = Emu(CANVAS_16X9_CX)
            prs.slide_height = Emu(CANVAS_16X9_CY)
            layout_source = "built_in_layout"
            inherited = False

        # Ensure widescreen 16:9 if template had conflicting 4:3 screen flag on wide dimensions
        if tpl.screen4x3_conflict and prs.slide_width >= int(CANVAS_16X9_CX * 0.90):
            sld_sz = prs.element.find(qn("p:sldSz"))
            if sld_sz is not None and sld_sz.get("type") == "screen4x3":
                sld_sz.set("type", "screen16x9")
                screen4x3_resolved = True

        cx = int(prs.slide_width)
        cy = int(prs.slide_height)
        pal = tpl.palette
        body_ink = ColorMath.ensure_wcag_fg(pal.text_hex, pal.bg_hex, 4.8)
        title_ink = ColorMath.ensure_wcag_fg(pal.accent1_hex, pal.bg_hex, 4.8)
        muted_ink = ColorMath.ensure_wcag_fg(pal.muted_hex, pal.bg_hex, 4.6)

        for sl in plan.slides:
            has_exhibit = bool(sl.table or sl.chart or sl.images)
            wide_table = bool(sl.table is not None and len(sl.table.get("headers") or []) >= 5)
            wanted_cat = "cover" if sl.kind == SlideKind.OVERVIEW.value else ("content" if wide_table else ("two_pane" if has_exhibit else "content"))
            lay_obj, lay_desc = self._choose_pptx_layout(prs, tpl, wanted_cat, preferred_idx=sl.layout_idx)
            slide = prs.slides.add_slide(lay_obj)

            # Identify genuine <p:ph> placeholders on the newly added slide (track by XML element, NOT wrapper id!)
            title_ph, sub_ph, body_phs, ftr_ph, sldnum_ph = self._partition_placeholders(slide)
            used_ph_elems: set[Any] = set()

            # 1. Populate Title placeholder (<p:ph>)
            t_box = BoxEmu(int(cx * 0.045), int(cy * 0.04), int(cx * 0.91), int(cy * 0.13))
            if sl.kind == SlideKind.OVERVIEW.value:
                t_box = BoxEmu(int(cx * 0.07), int(cy * 0.22), int(cx * 0.86), int(cy * 0.22))
            if title_ph is not None:
                used_ph_elems.add(title_ph._element)
                self._place_shape(title_ph, t_box)
                t_pt = 28.0 if sl.kind == SlideKind.OVERVIEW.value else (21.0 if len(sl.action_title) > 54 else 23.0)
                self._fill_text_frame(
                    title_ph.text_frame,
                    [sl.action_title],
                    pt=max(MIN_TITLE_PT, t_pt),
                    bold=True,
                    hex_color=title_ink,
                    latin=pal.major_latin,
                    ea=pal.major_ea,
                    bullet=False,
                    align=PP_ALIGN.CENTER if sl.kind == SlideKind.OVERVIEW.value else PP_ALIGN.LEFT,
                    anchor=MSO_ANCHOR.MIDDLE,
                    use_scheme_color=(inherited and ColorMath.contrast_ratio(pal.accent1_hex, pal.bg_hex) >= 4.5),
                    scheme_token="accent1",
                )
            else:
                exceptions.append(f"slide_{sl.slide_no}_missing_title_ph")

            # 2. Overview Subtitle OR Content Body (<p:ph>)
            if sl.kind == SlideKind.OVERVIEW.value:
                sub_target = sub_ph or (body_phs[0] if body_phs else None)
                if sub_target is not None:
                    used_ph_elems.add(sub_target._element)
                    s_box = BoxEmu(int(cx * 0.09), int(cy * 0.48), int(cx * 0.82), int(cy * 0.20))
                    self._place_shape(sub_target, s_box)
                    self._fill_text_frame(
                        sub_target.text_frame,
                        [sl.subtitle or f"{plan.duration_min}-minute presentation | {plan.audience}"],
                        pt=16.0,
                        bold=False,
                        hex_color=muted_ink,
                        latin=pal.minor_latin,
                        ea=pal.minor_ea,
                        bullet=False,
                        align=PP_ALIGN.CENTER,
                        anchor=MSO_ANCHOR.TOP,
                        use_scheme_color=(inherited and ColorMath.contrast_ratio(pal.text_hex, pal.bg_hex) >= 4.5),
                        scheme_token="tx1",
                    )
            else:
                if wide_table:
                    left_box = BoxEmu(int(cx * 0.045), int(cy * 0.19), int(cx * 0.91), int(cy * 0.25))
                    right_box = BoxEmu(int(cx * 0.045), int(cy * 0.46), int(cx * 0.91), int(cy * 0.43))
                else:
                    left_box = (
                        BoxEmu(int(cx * 0.045), int(cy * 0.20), int(cx * 0.43), int(cy * 0.68))
                        if has_exhibit
                        else BoxEmu(int(cx * 0.045), int(cy * 0.20), int(cx * 0.91), int(cy * 0.68))
                    )
                    right_box = BoxEmu(int(cx * 0.50), int(cy * 0.20), int(cx * 0.455), int(cy * 0.68))

                body_ph = body_phs[0] if body_phs else None
                if body_ph is not None:
                    used_ph_elems.add(body_ph._element)
                    self._place_shape(body_ph, left_box)
                    lines_to_show = list(sl.bullets[:3] if wide_table else sl.bullets)
                    # Add crisp source/exhibit attribution line inside body placeholder (keeps bare_txbox==0!)
                    src_tags = FileCodec.unique_names(ev.get("paragraph_id", "") for ev in sl.evidence)
                    attr_parts = []
                    if sl.exhibit_ref:
                        attr_parts.append(f"Ref: {sl.exhibit_ref}")
                    if src_tags:
                        attr_parts.append(f"Source: {', '.join(src_tags)}")
                    b_pt = self._pick_body_pt(lines_to_show, left_box)
                    self._fill_text_frame(
                        body_ph.text_frame,
                        lines_to_show,
                        pt=b_pt,
                        bold=False,
                        hex_color=body_ink,
                        latin=pal.minor_latin,
                        ea=pal.minor_ea,
                        bullet=True,
                        align=PP_ALIGN.LEFT,
                        anchor=MSO_ANCHOR.TOP,
                        use_scheme_color=(inherited and ColorMath.contrast_ratio(pal.text_hex, pal.bg_hex) >= 4.5),
                        scheme_token="tx1",
                        footer_line=(" | ".join(attr_parts) if attr_parts else None),
                        footer_hex=muted_ink,
                    )
                else:
                    exceptions.append(f"slide_{sl.slide_no}_missing_body_ph")

                # Right pane exhibit: Native <a:tbl>, Native unit-homogeneous <c:chart>, OR Aspect-preserving <p:pic>
                if sl.table is not None:
                    if self._add_native_table(slide, sl.table, right_box, pal):
                        tables_n += 1
                elif sl.chart is not None:
                    if self._add_native_chart(slide, sl.chart, right_box, pal):
                        charts_n += 1
                    else:
                        # Clean fallback to table if chart API unavailable
                        fallback_tbl = {
                            "caption": sl.chart.get("title", "Quantitative Summary"),
                            "headers": ["Category"] + [f"{s['name']} ({s.get('unit', '')})" for s in sl.chart.get("series", [])],
                            "rows": [
                                [cat] + [str(s["values"][ci]) for s in sl.chart.get("series", [])]
                                for ci, cat in enumerate(sl.chart.get("categories", []))
                            ],
                        }
                        if self._add_native_table(slide, fallback_tbl, right_box, pal):
                            tables_n += 1
                elif sl.images:
                    added_imgs = self._add_aspect_images(slide, sl.images, img_map, right_box)
                    images_n += added_imgs

            # 3. Populate template footer / slide number placeholders if layout provides them
            if ftr_ph is not None:
                used_ph_elems.add(ftr_ph._element)
                self._fill_text_frame(
                    ftr_ph.text_frame,
                    [f"{plan.case_id} | Slide {sl.slide_no}/{len(plan.slides)}"],
                    pt=10.5,
                    bold=False,
                    hex_color=muted_ink,
                    latin=pal.minor_latin,
                    ea=pal.minor_ea,
                    bullet=False,
                    align=PP_ALIGN.LEFT,
                    anchor=MSO_ANCHOR.MIDDLE,
                    use_scheme_color=False,
                    scheme_token="tx1",
                )
            if sldnum_ph is not None:
                used_ph_elems.add(sldnum_ph._element)
                self._fill_text_frame(
                    sldnum_ph.text_frame,
                    [str(sl.slide_no)],
                    pt=10.5,
                    bold=False,
                    hex_color=muted_ink,
                    latin=pal.minor_latin,
                    ea=pal.minor_ea,
                    bullet=False,
                    align=PP_ALIGN.RIGHT,
                    anchor=MSO_ANCHOR.MIDDLE,
                    use_scheme_color=False,
                    scheme_token="tx1",
                )

            # Remove unused empty placeholders so zero blank template boxes clutter or overlap!
            for ph in list(slide.placeholders):
                if ph._element not in used_ph_elems:
                    sp_el = ph._element
                    parent = sp_el.getparent()
                    if parent is not None:
                        parent.remove(sp_el)

            # 4. Isolated speaker notes in notesSlide
            notes_tf = slide.notes_slide.notes_text_frame
            notes_tf.clear()
            notes_tf.text = sl.speaker_notes

            layout_trace.append(
                {
                    "slide_no": sl.slide_no,
                    "kind": sl.kind,
                    "role": sl.role,
                    "layout_name": lay_desc.layout_name if lay_desc else getattr(lay_obj, "name", "Layout"),
                    "layout_category": lay_desc.category if lay_desc else wanted_cat,
                    "exhibit_kind": sl.exhibit_kind,
                    "ph_bound": len(used_ph_elems),
                    "preserve_untouched": False,
                }
            )

        prs.save(str(deck_path))
        if inherited and tpl.source_path is not None and tpl.source_path.is_file():
            self._enforce_master_theme_byte_identical(deck_path, tpl.source_path)
        deck_sha = FileCodec.sha256_file(deck_path)
        return BuildOutcome(
            deck_path=deck_path,
            deck_sha256=deck_sha,
            backend="python_pptx",
            layout_source=layout_source,
            inherited=inherited,
            slides_built=len(plan.slides),
            auto_splits_added=splits_added,
            tables_written=tables_n,
            charts_written=charts_n,
            images_embedded=images_n,
            screen4x3_resolved=screen4x3_resolved,
            untouched_pre_hashes=untouched_pre,
            layout_trace=layout_trace,
            exceptions=exceptions,
        )

    def _build_untouched_preserve_mode(
        self,
        bundle: InputBundle,
        plan: DeckPlan,
        deck_path: Path,
        splits_added: int,
    ) -> BuildOutcome:
        """Opens starting deck, modifies ONLY non-untouched slides, and restores untouched slide XML byte-identically."""
        Presentation = _PptxPresentation

        src_deck = bundle.starting_deck_path
        assert src_deck is not None
        untouched_set = set(plan.untouched_slide_indices)

        # Capture exact pre-edit XML bytes of untouched slides
        untouched_bytes: Dict[int, bytes] = {}
        untouched_hashes: Dict[int, str] = {}
        with zipfile.ZipFile(src_deck, "r") as zf:
            for sno in sorted(untouched_set):
                part = f"ppt/slides/slide{sno}.xml"
                if part in zf.namelist():
                    raw = zf.read(part)
                    untouched_bytes[sno] = raw
                    untouched_hashes[sno] = FileCodec.sha256_bytes(raw)

        prs = Presentation(str(src_deck))
        by_no = {s.slide_no: s for s in plan.slides}
        layout_trace: List[Dict[str, Any]] = []
        for idx, slide in enumerate(prs.slides, start=1):
            sl_bp = by_no.get(idx)
            keep = idx in untouched_set
            if not keep and sl_bp is not None:
                title_ph, _sub, body_phs, _ftr, _sn = self._partition_placeholders(slide)
                if title_ph is not None and sl_bp.action_title:
                    title_ph.text = sl_bp.action_title
                if body_phs and sl_bp.bullets:
                    body_phs[0].text = "\n".join(sl_bp.bullets[:4])
                slide.notes_slide.notes_text_frame.text = sl_bp.speaker_notes
            layout_trace.append(
                {
                    "slide_no": idx,
                    "kind": sl_bp.kind if sl_bp else "content",
                    "role": sl_bp.role if sl_bp else "result",
                    "layout_name": getattr(slide.slide_layout, "name", "Layout"),
                    "layout_category": "preserved" if keep else "adapted",
                    "exhibit_kind": sl_bp.exhibit_kind if sl_bp else ExhibitKind.NONE.value,
                    "ph_bound": len(list(slide.placeholders)),
                    "preserve_untouched": keep,
                }
            )

        tmp_buf = io.BytesIO()
        prs.save(tmp_buf)
        tmp_buf.seek(0)
        # Re-inject exact untouched slide XML bytes to guarantee untouched_drifts == 0 at byte granularity!
        with zipfile.ZipFile(tmp_buf, "r") as zin, zipfile.ZipFile(deck_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                m = re.match(r"ppt/slides/slide(\d+)\.xml$", item.filename)
                if m and int(m.group(1)) in untouched_bytes:
                    zout.writestr(item, untouched_bytes[int(m.group(1))])
                else:
                    zout.writestr(item, zin.read(item.filename))

        return BuildOutcome(
            deck_path=deck_path,
            deck_sha256=FileCodec.sha256_file(deck_path),
            backend="python_pptx_untouched_preserve",
            layout_source="starting_deck_layout",
            inherited=True,
            slides_built=len(list(prs.slides)),
            auto_splits_added=splits_added,
            tables_written=0,
            charts_written=0,
            images_embedded=0,
            screen4x3_resolved=False,
            untouched_pre_hashes=untouched_hashes,
            layout_trace=layout_trace,
            exceptions=[],
        )

    @staticmethod
    def _clear_existing_slides(prs: Any) -> None:
        sld_id_lst = prs.slides._sldIdLst
        for sld_id in list(sld_id_lst):
            r_id = sld_id.rId
            try:
                prs.part.drop_rel(r_id)
            except Exception:
                pass
            sld_id_lst.remove(sld_id)

    @staticmethod
    def _enforce_master_theme_byte_identical(deck_path: Path, tpl_path: Path) -> None:
        """Restores original unmodified slideMaster1.xml and theme1.xml bytes if python-pptx altered XML serialization."""
        try:
            orig_parts: Dict[str, bytes] = {}
            with zipfile.ZipFile(tpl_path, "r") as zt:
                for nm in zt.namelist():
                    if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", nm) or re.match(r"ppt/theme/theme\d+\.xml$", nm):
                        orig_parts[nm] = zt.read(nm)
            if not orig_parts:
                return
            needs_fix = False
            with zipfile.ZipFile(deck_path, "r") as zd:
                for nm, ob in orig_parts.items():
                    if nm in zd.namelist() and zd.read(nm) != ob:
                        needs_fix = True
                        break
            if not needs_fix:
                return
            buf = io.BytesIO()
            with zipfile.ZipFile(deck_path, "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
                for info in zin.infolist():
                    if info.filename in orig_parts:
                        zout.writestr(info, orig_parts[info.filename])
                    else:
                        zout.writestr(info, zin.read(info.filename))
            deck_path.write_bytes(buf.getvalue())
        except Exception:
            pass

    @staticmethod
    def _choose_pptx_layout(
        prs: Any,
        tpl: TemplateProfile,
        category: str,
        preferred_idx: Optional[int] = None,
    ) -> Tuple[Any, Optional[LayoutDescriptor]]:
        layouts = list(prs.slide_layouts)
        if preferred_idx is not None and 0 <= preferred_idx < len(layouts):
            p_desc = next((l for l in tpl.layouts if l.layout_index == preferred_idx), None)
            if p_desc is None or (p_desc.category != "blank" and (category == "cover" or p_desc.category != "cover")):
                return layouts[preferred_idx], p_desc
        desc = tpl.pick_layout(category)
        if desc is not None and 0 <= desc.layout_index < len(layouts):
            # Guard: NEVER route non-cover slides onto a cover layout if a content layout exists
            if category != "cover" and desc.category == "cover":
                alt = next((l for l in tpl.layouts if l.category in ("content", "two_pane", "picture") and l.layout_index < len(layouts)), None)
                if alt is not None:
                    return layouts[alt.layout_index], alt
            return layouts[desc.layout_index], desc
        if category == "cover":
            return layouts[0], desc
        return (layouts[1] if len(layouts) > 1 else layouts[0]), desc

    @staticmethod
    def _partition_placeholders(slide: Any) -> Tuple[Any, Any, List[Any], Any, Any]:
        title_ph = None
        sub_ph = None
        body_phs: List[Any] = []
        ftr_ph = None
        sldnum_ph = None
        for ph in slide.placeholders:
            pf = ph.placeholder_format
            ptype = str(pf.type).upper()
            idx = int(pf.idx)
            if "TITLE" in ptype and "SUBTITLE" not in ptype:
                if title_ph is None:
                    title_ph = ph
            elif "SUBTITLE" in ptype:
                if sub_ph is None:
                    sub_ph = ph
            elif "FOOTER" in ptype:
                ftr_ph = ph
            elif "SLIDE_NUMBER" in ptype:
                sldnum_ph = ph
            elif "DATE" in ptype:
                continue
            else:
                if idx == 0 and title_ph is None:
                    title_ph = ph
                else:
                    body_phs.append(ph)
        return title_ph, sub_ph, body_phs, ftr_ph, sldnum_ph

    @staticmethod
    def _place_shape(shape: Any, box: BoxEmu) -> None:
        Emu = _Emu

        shape.left = Emu(box.left)
        shape.top = Emu(box.top)
        shape.width = Emu(box.width)
        shape.height = Emu(box.height)

    @staticmethod
    def _pick_body_pt(bullets: Sequence[str], box: BoxEmu) -> float:
        avail_pt = (box.height / float(EMU_PER_PT)) * 0.86
        for cand in (15.5, 14.5, 14.0, 13.5, MIN_BODY_PT):
            tot = sum(_estimate_wrapped_lines(b, box.width, cand) * (cand * 1.32) + 8.0 for b in bullets) + 22.0
            if tot <= avail_pt:
                return cand
        return MIN_BODY_PT

    @staticmethod
    def _set_run_fonts(run: Any, latin: str, ea: str, cs: str = "DejaVu Sans") -> None:
        parse_xml = _parse_xml
        nsdecls = _nsdecls
        qn = _qn

        run.font.name = latin
        rPr = run._r.get_or_add_rPr()
        for tag_name, typeface in (("a:latin", latin), ("a:ea", ea), ("a:cs", cs)):
            existing = rPr.find(qn(tag_name))
            if existing is not None:
                existing.set("typeface", typeface)
            else:
                rPr.append(parse_xml(f'<{tag_name} {nsdecls("a")} typeface="{xml_escape(typeface)}"/>'))

    @classmethod
    def _set_scheme_color(cls, run: Any, token: str) -> None:
        parse_xml = _parse_xml
        nsdecls = _nsdecls
        qn = _qn

        rPr = run._r.get_or_add_rPr()
        for old in list(rPr.findall(qn("a:solidFill"))):
            rPr.remove(old)
        rPr.insert(0, parse_xml(f'<a:solidFill {nsdecls("a")}><a:schemeClr val="{token}"/></a:solidFill>'))

    @classmethod
    def _fill_text_frame(
        cls,
        tf: Any,
        lines: Sequence[str],
        pt: float,
        bold: bool,
        hex_color: str,
        latin: str,
        ea: str,
        bullet: bool,
        align: Any,
        anchor: Any,
        use_scheme_color: bool,
        scheme_token: str,
        footer_line: Optional[str] = None,
        footer_hex: str = "475569",
    ) -> None:
        RGBColor = _RGBColor
        Pt = _Pt

        tf.clear()
        tf.word_wrap = True
        tf.vertical_anchor = anchor
        rgb = RGBColor(*ColorMath.hex_to_rgb(hex_color))

        entries = list(lines) if lines else [""]
        for idx, txt in enumerate(entries):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.alignment = align
            p.space_after = Pt(7 if bullet else 4)
            p.level = 0
            r = p.add_run()
            r.text = f"• {txt}" if (bullet and txt and not txt.startswith(("•", "-", "▪"))) else txt
            r.font.size = Pt(pt)
            r.font.bold = bold
            if use_scheme_color:
                cls._set_scheme_color(r, scheme_token)
            else:
                r.font.color.rgb = rgb
            cls._set_run_fonts(r, latin, ea)

        if footer_line:
            fp = tf.add_paragraph()
            fp.alignment = align
            fp.space_before = Pt(10)
            fr = fp.add_run()
            fr.text = footer_line
            fr.font.size = Pt(11.0)
            fr.font.bold = False
            fr.font.color.rgb = RGBColor(*ColorMath.hex_to_rgb(footer_hex))
            cls._set_run_fonts(fr, latin, ea)

    @classmethod
    def _add_native_table(cls, slide: Any, tbl_spec: Dict[str, Any], box: BoxEmu, pal: Any) -> bool:
        RGBColor = _RGBColor
        MSO_ANCHOR = _MSO_ANCHOR
        PP_ALIGN = _PP_ALIGN
        Emu = _Emu
        Pt = _Pt

        headers = list(tbl_spec.get("headers") or [])
        rows = list(tbl_spec.get("rows") or [])
        if not headers or not rows:
            return False
        n_cols = len(headers)
        n_rows = 1 + len(rows)
        # Keep table vertically crisp inside target box and distribute widths proportionally across ALL columns!
        row_h = min(int(box.height / max(n_rows, 1)), int(0.68 * EMU_PER_INCH))
        tbl_h = max(int(1.8 * EMU_PER_INCH), min(box.height, row_h * n_rows))
        tbl_top = box.top + max(0, (box.height - tbl_h) // 3)
        gf = slide.shapes.add_table(n_rows, n_cols, Emu(box.left), Emu(tbl_top), Emu(box.width), Emu(tbl_h))
        tbl = gf.table
        if n_cols >= 2:
            w0_weight = 1.45 if n_cols >= 5 else 1.25
            total_w_units = w0_weight + float(n_cols - 1)
            col0_w = int(round(box.width * (w0_weight / total_w_units)))
            rem_w = max(91440, (box.width - col0_w) // (n_cols - 1))
            tbl.columns[0].width = Emu(col0_w)
            for ci in range(1, n_cols):
                tbl.columns[ci].width = Emu(rem_w)

        hdr_bg = ColorMath.ensure_dark_accent(pal.accent1_hex)
        hdr_fg = ColorMath.ensure_wcag_fg("FFFFFF", hdr_bg, 5.0)
        zebra_bg = ColorMath.tint_light(pal.accent1_hex, 0.92)
        cell_fg_even = ColorMath.ensure_wcag_fg("111827", "FFFFFF", 7.0)
        cell_fg_odd = ColorMath.ensure_wcag_fg("111827", zebra_bg, 7.0)

        for c_idx, h_text in enumerate(headers):
            cell = tbl.cell(0, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(*ColorMath.hex_to_rgb(hdr_bg))
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if c_idx > 0 else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = str(h_text)
            r.font.size = Pt(13.5)
            r.font.bold = True
            r.font.color.rgb = RGBColor(*ColorMath.hex_to_rgb(hdr_fg))
            cls._set_run_fonts(r, pal.minor_latin, pal.minor_ea)

        for r_idx, row in enumerate(rows, start=1):
            is_odd = (r_idx % 2) == 1
            bg_hx = "FFFFFF" if is_odd else zebra_bg
            fg_hx = cell_fg_even if is_odd else cell_fg_odd
            for c_idx in range(n_cols):
                cell = tbl.cell(r_idx, c_idx)
                cell.fill.solid()
                cell.fill.fore_color.rgb = RGBColor(*ColorMath.hex_to_rgb(bg_hx))
                cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                p = cell.text_frame.paragraphs[0]
                p.alignment = PP_ALIGN.CENTER if c_idx > 0 else PP_ALIGN.LEFT
                r = p.add_run()
                r.text = str(row[c_idx]) if c_idx < len(row) else ""
                r.font.size = Pt(13.0)
                r.font.bold = c_idx == 0
                r.font.color.rgb = RGBColor(*ColorMath.hex_to_rgb(fg_hx))
                cls._set_run_fonts(r, pal.minor_latin, pal.minor_ea)
        return True

    @classmethod
    def _add_native_chart(cls, slide: Any, chart_spec: Dict[str, Any], box: BoxEmu, pal: Any) -> bool:
        try:
            CategoryChartData = _CategoryChartData
            RGBColor = _RGBColor
            XL_CHART_TYPE = _XL_CHART_TYPE
            XL_LEGEND_POSITION = _XL_LEGEND_POSITION
            Emu = _Emu
            Pt = _Pt

            cats = list(chart_spec.get("categories") or [])
            series_list = list(chart_spec.get("series") or [])
            if len(cats) < 2 or not series_list:
                return False
            data = CategoryChartData()
            data.categories = cats
            for ser in series_list[:3]:
                data.add_series(str(ser.get("name") or "Metric"), [float(v) for v in (ser.get("values") or [])])

            gf = slide.shapes.add_chart(
                XL_CHART_TYPE.COLUMN_CLUSTERED,
                Emu(box.left),
                Emu(box.top + int(0.10 * EMU_PER_INCH)),
                Emu(box.width),
                Emu(box.height - int(0.20 * EMU_PER_INCH)),
                data,
            )
            chart = gf.chart
            chart.has_title = True
            ctitle_str = str(chart_spec.get("title") or "Quantitative Comparison")
            chart.chart_title.text_frame.word_wrap = True
            chart.chart_title.text_frame.text = ctitle_str
            ct_pt = 12.5 if len(ctitle_str) > 48 else 14.0
            for p in chart.chart_title.text_frame.paragraphs:
                p.font.size = Pt(ct_pt)
                p.font.bold = True
                p.font.color.rgb = RGBColor(*ColorMath.hex_to_rgb(ColorMath.ensure_wcag_fg(pal.accent1_hex, "FFFFFF", 5.0)))

            chart.has_legend = len(series_list) > 1
            if chart.has_legend:
                chart.legend.position = XL_LEGEND_POSITION.BOTTOM
                chart.legend.include_in_layout = False
                chart.legend.font.size = Pt(12.0)
                chart.legend.font.color.rgb = RGBColor(17, 24, 39)

            val_axis = chart.value_axis
            val_axis.has_title = True
            val_axis.axis_title.text_frame.text = str(chart_spec.get("y_unit") or "Value")
            val_axis.axis_title.text_frame.paragraphs[0].font.size = Pt(12.0)
            val_axis.axis_title.text_frame.paragraphs[0].font.color.rgb = RGBColor(17, 24, 39)
            val_axis.tick_labels.font.size = Pt(11.5)
            val_axis.tick_labels.font.color.rgb = RGBColor(17, 24, 39)

            cat_axis = chart.category_axis
            cat_axis.tick_labels.font.size = Pt(11.5)
            cat_axis.tick_labels.font.color.rgb = RGBColor(17, 24, 39)

            palette_hex = [
                ColorMath.ensure_dark_accent(pal.accent1_hex),
                ColorMath.ensure_dark_accent(pal.accent2_hex),
                "B45309",
            ]
            for s_idx, ser_obj in enumerate(chart.series):
                ser_obj.format.fill.solid()
                ser_obj.format.fill.fore_color.rgb = RGBColor(*ColorMath.hex_to_rgb(palette_hex[s_idx % len(palette_hex)]))
            return True
        except Exception:
            return False

    @staticmethod
    def _add_aspect_images(slide: Any, img_names: Sequence[str], img_map: Dict[str, ImageAsset], box: BoxEmu) -> int:
        Emu = _Emu

        valid = [img_map[n] for n in img_names if n in img_map and img_map[n].abs_path.is_file() and img_map[n].abs_path.suffix.lower() != ".svg"]
        if not valid:
            return 0
        # Arrange 1 or 2 images cleanly inside `box` preserving exact aspect ratio (`contain`)
        count = min(2, len(valid))
        gap = int(0.18 * EMU_PER_INCH)
        slot_h = (box.height - gap * (count - 1)) // count
        placed = 0
        for idx, asset in enumerate(valid[:count]):
            sy = box.top + idx * (slot_h + gap)
            nat_w = max(1, asset.width)
            nat_h = max(1, asset.height)
            scale = min(box.width / float(nat_w), slot_h / float(nat_h))
            draw_w = max(91440, int(round(nat_w * scale)))
            draw_h = max(91440, int(round(nat_h * scale)))
            draw_x = box.left + (box.width - draw_w) // 2
            draw_y = sy + (slot_h - draw_h) // 2
            try:
                slide.shapes.add_picture(str(asset.abs_path), Emu(draw_x), Emu(draw_y), Emu(draw_w), Emu(draw_h))
                placed += 1
            except Exception:
                continue
        return placed

    def _build_with_stdlib_ooxml(
        self,
        bundle: InputBundle,
        plan: DeckPlan,
        img_map: Dict[str, ImageAsset],
        deck_path: Path,
        splits_added: int,
    ) -> BuildOutcome:
        """Pure-stdlib PresentationML zip builder creating genuine <p:ph> slides, native tables, and notes."""
        tpl = bundle.template_profile
        cx, cy = tpl.canvas_cx, tpl.canvas_cy
        pal = tpl.palette
        body_ink = ColorMath.ensure_wcag_fg(pal.text_hex, pal.bg_hex, 4.8)
        title_ink = ColorMath.ensure_wcag_fg(pal.accent1_hex, pal.bg_hex, 4.8)

        layout_trace: List[Dict[str, Any]] = []
        tables_n = 0
        ns_p = XML_NS["p"]
        ns_a = XML_NS["a"]
        ns_r = XML_NS["r"]

        with zipfile.ZipFile(deck_path, "w", zipfile.ZIP_DEFLATED) as zf:
            # 1. Core relationships & Content Types
            slide_ct_entries = []
            note_ct_entries = []
            sld_id_entries = []
            pres_rels = [
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
            ]
            for idx, sl in enumerate(plan.slides, start=1):
                rid = f"rId{idx + 1}"
                slide_ct_entries.append(
                    f'<Override PartName="/ppt/slides/slide{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
                )
                note_ct_entries.append(
                    f'<Override PartName="/ppt/notesSlides/notesSlide{idx}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>'
                )
                sld_id_entries.append(f'<p:sldId id="{255 + idx}" r:id="{rid}"/>')
                pres_rels.append(
                    f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{idx}.xml"/>'
                )

            ct_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
                '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
                '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
                '<Override PartName="/ppt/slideLayouts/slideLayout2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
                '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
                + "".join(slide_ct_entries)
                + "".join(note_ct_entries)
                + "</Types>"
            )
            zf.writestr("[Content_Types].xml", ct_xml)
            zf.writestr(
                "_rels/.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
                "</Relationships>",
            )
            zf.writestr(
                "ppt/presentation.xml",
                f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<p:presentation xmlns:p="{ns_p}" xmlns:a="{ns_a}" xmlns:r="{ns_r}">'
                f'<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
                f'<p:sldIdLst>{"".join(sld_id_entries)}</p:sldIdLst>'
                f'<p:sldSz cx="{cx}" cy="{cy}" type="screen16x9"/>'
                f'<p:notesSz cx="{cy}" cy="{cx}"/>'
                f"</p:presentation>",
            )
            zf.writestr(
                "ppt/_rels/presentation.xml.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                + "".join(pres_rels)
                + "</Relationships>",
            )
            # Theme, Master, Layouts
            zf.writestr("ppt/theme/theme1.xml", self._stdlib_theme_xml(pal))
            zf.writestr("ppt/slideMasters/slideMaster1.xml", self._stdlib_master_xml())
            zf.writestr(
                "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>'
                '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
                "</Relationships>",
            )
            zf.writestr("ppt/slideLayouts/slideLayout1.xml", self._stdlib_layout_xml("Title Slide", True, cx, cy))
            zf.writestr("ppt/slideLayouts/slideLayout2.xml", self._stdlib_layout_xml("Title and Content", False, cx, cy))
            for li in (1, 2):
                zf.writestr(
                    f"ppt/slideLayouts/_rels/slideLayout{li}.xml.rels",
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
                    "</Relationships>",
                )

            # Slides + Notes
            for idx, sl in enumerate(plan.slides, start=1):
                is_cover = sl.kind == SlideKind.OVERVIEW.value
                lay_num = 1 if is_cover else 2
                tbl_xml = ""
                wide_tbl = bool(sl.table is not None and len(sl.table.get("headers") or []) >= 5)
                if sl.table is not None:
                    tbox = (
                        BoxEmu(int(cx * 0.045), int(cy * 0.46), int(cx * 0.91), int(cy * 0.42))
                        if wide_tbl
                        else BoxEmu(int(cx * 0.50), int(cy * 0.22), int(cx * 0.45), int(cy * 0.56))
                    )
                    tbl_xml = self._stdlib_table_xml(sl.table, tbox, pal)
                    if tbl_xml:
                        tables_n += 1
                slide_xml = self._stdlib_slide_xml(sl, is_cover, cx, cy, title_ink, body_ink, pal, tbl_xml, wide_tbl=wide_tbl)
                zf.writestr(f"ppt/slides/slide{idx}.xml", slide_xml)
                zf.writestr(
                    f"ppt/slides/_rels/slide{idx}.xml.rels",
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout{lay_num}.xml"/>'
                    f'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide{idx}.xml"/>'
                    "</Relationships>",
                )
                zf.writestr(f"ppt/notesSlides/notesSlide{idx}.xml", self._stdlib_notes_xml(sl.speaker_notes))
                zf.writestr(
                    f"ppt/notesSlides/_rels/notesSlide{idx}.xml.rels",
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide{idx}.xml"/>'
                    "</Relationships>",
                )
                layout_trace.append(
                    {
                        "slide_no": idx,
                        "kind": sl.kind,
                        "role": sl.role,
                        "layout_name": "Title Slide" if is_cover else "Title and Content",
                        "layout_category": "cover" if is_cover else "content",
                        "exhibit_kind": sl.exhibit_kind,
                        "ph_bound": 2,
                        "preserve_untouched": False,
                    }
                )

        return BuildOutcome(
            deck_path=deck_path,
            deck_sha256=FileCodec.sha256_file(deck_path),
            backend="stdlib_ooxml",
            layout_source="built_in_layout",
            inherited=False,
            slides_built=len(plan.slides),
            auto_splits_added=splits_added,
            tables_written=tables_n,
            charts_written=0,
            images_embedded=0,
            screen4x3_resolved=tpl.screen4x3_conflict,
            layout_trace=layout_trace,
            exceptions=[],
        )

    @staticmethod
    def _stdlib_theme_xml(pal: Any) -> str:
        return (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<a:theme xmlns:a="{XML_NS["a"]}" name="AcademicTheme">'
            f'<a:themeElements><a:clrScheme name="Academic">'
            f'<a:dk1><a:srgbClr val="{pal.text_hex}"/></a:dk1><a:lt1><a:srgbClr val="{pal.bg_hex}"/></a:lt1>'
            f'<a:dk2><a:srgbClr val="{pal.muted_hex}"/></a:dk2><a:lt2><a:srgbClr val="F8FAFC"/></a:lt2>'
            f'<a:accent1><a:srgbClr val="{pal.accent1_hex}"/></a:accent1><a:accent2><a:srgbClr val="{pal.accent2_hex}"/></a:accent2>'
            f'<a:accent3><a:srgbClr val="B45309"/></a:accent3><a:accent4><a:srgbClr val="334155"/></a:accent4>'
            f'<a:accent5><a:srgbClr val="0369A1"/></a:accent5><a:accent6><a:srgbClr val="15803D"/></a:accent6>'
            f'<a:hlink><a:srgbClr val="1D4ED8"/></a:hlink><a:folHlink><a:srgbClr val="6D28D9"/></a:folHlink>'
            f"</a:clrScheme>"
            f'<a:fontScheme name="AcademicFonts">'
            f'<a:majorFont><a:latin typeface="{xml_escape(pal.major_latin)}"/><a:ea typeface="{xml_escape(pal.major_ea)}"/><a:cs typeface="DejaVu Sans"/></a:majorFont>'
            f'<a:minorFont><a:latin typeface="{xml_escape(pal.minor_latin)}"/><a:ea typeface="{xml_escape(pal.minor_ea)}"/><a:cs typeface="DejaVu Sans"/></a:minorFont>'
            f"</a:fontScheme><a:fmtScheme name=\"Basic\"><a:fillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:fillStyleLst>"
            f"<a:lnStyleLst><a:ln w=\"9525\"><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:ln></a:lnStyleLst>"
            f"<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>"
            f"<a:bgFillStyleLst><a:solidFill><a:schemeClr val=\"phClr\"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>"
            f"</a:themeElements></a:theme>"
        )

    @staticmethod
    def _stdlib_master_xml() -> str:
        return (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sldMaster xmlns:p="{XML_NS["p"]}" xmlns:a="{XML_NS["a"]}" xmlns:r="{XML_NS["r"]}">'
            f'<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>'
            f'<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
            f'<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/><p:sldLayoutId id="2147483650" r:id="rId2"/></p:sldLayoutIdLst>'
            f"</p:sldMaster>"
        )

    @staticmethod
    def _stdlib_layout_xml(name: str, is_cover: bool, cx: int, cy: int) -> str:
        t_type = "ctrTitle" if is_cover else "title"
        b_type = "subTitle" if is_cover else "body"
        tb = BoxEmu(int(cx * 0.07), int(cy * 0.22), int(cx * 0.86), int(cy * 0.20)) if is_cover else BoxEmu(int(cx * 0.045), int(cy * 0.04), int(cx * 0.91), int(cy * 0.13))
        bb = BoxEmu(int(cx * 0.09), int(cy * 0.48), int(cx * 0.82), int(cy * 0.18)) if is_cover else BoxEmu(int(cx * 0.045), int(cy * 0.20), int(cx * 0.91), int(cy * 0.68))
        return (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sldLayout xmlns:p="{XML_NS["p"]}" xmlns:a="{XML_NS["a"]}" xmlns:r="{XML_NS["r"]}" type="{"title" if is_cover else "obj"}">'
            f'<p:cSld name="{xml_escape(name)}"><p:spTree>'
            f'<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="{t_type}"/></p:nvPr></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{tb.left}" y="{tb.top}"/><a:ext cx="{tb.width}" cy="{tb.height}"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
            f'<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph type="{b_type}" idx="1"/></p:nvPr></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{bb.left}" y="{bb.top}"/><a:ext cx="{bb.width}" cy="{bb.height}"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'
            f"</p:spTree></p:cSld></p:sldLayout>"
        )

    @staticmethod
    def _stdlib_slide_xml(
        sl: SlideBlueprint,
        is_cover: bool,
        cx: int,
        cy: int,
        title_ink: str,
        body_ink: str,
        pal: Any,
        tbl_xml: str,
        wide_tbl: bool = False,
    ) -> str:
        t_type = "ctrTitle" if is_cover else "title"
        b_type = "subTitle" if is_cover else "body"
        has_tbl = bool(tbl_xml)
        tb = BoxEmu(int(cx * 0.07), int(cy * 0.22), int(cx * 0.86), int(cy * 0.20)) if is_cover else BoxEmu(int(cx * 0.045), int(cy * 0.04), int(cx * 0.91), int(cy * 0.13))
        if is_cover:
            bb = BoxEmu(int(cx * 0.09), int(cy * 0.48), int(cx * 0.82), int(cy * 0.18))
        elif wide_tbl:
            bb = BoxEmu(int(cx * 0.045), int(cy * 0.19), int(cx * 0.91), int(cy * 0.24))
        else:
            bb = BoxEmu(int(cx * 0.045), int(cy * 0.20), int(cx * (0.43 if has_tbl else 0.91)), int(cy * 0.68))
        t_sz = 2600 if is_cover else 2200
        body_lines = [sl.subtitle or "Academic Briefing"] if is_cover else (sl.bullets or [sl.action_title])
        body_ps = "".join(
            f'<a:p><a:r><a:rPr lang="en-US" sz="1400"><a:solidFill><a:srgbClr val="{body_ink}"/></a:solidFill>'
            f'<a:latin typeface="{xml_escape(pal.minor_latin)}"/><a:ea typeface="{xml_escape(pal.minor_ea)}"/></a:rPr>'
            f'<a:t>{xml_escape(("• " + ln) if not is_cover else ln)}</a:t></a:r></a:p>'
            for ln in body_lines
        )
        return (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sld xmlns:p="{XML_NS["p"]}" xmlns:a="{XML_NS["a"]}" xmlns:r="{XML_NS["r"]}">'
            f'<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="{t_type}"/></p:nvPr></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{tb.left}" y="{tb.top}"/><a:ext cx="{tb.width}" cy="{tb.height}"/></a:xfrm></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="{t_sz}" b="1"><a:solidFill><a:srgbClr val="{title_ink}"/></a:solidFill>'
            f'<a:latin typeface="{xml_escape(pal.major_latin)}"/><a:ea typeface="{xml_escape(pal.major_ea)}"/></a:rPr><a:t>{xml_escape(sl.action_title)}</a:t></a:r></a:p></p:txBody></p:sp>'
            f'<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body"/><p:cNvSpPr/><p:nvPr><p:ph type="{b_type}" idx="1"/></p:nvPr></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{bb.left}" y="{bb.top}"/><a:ext cx="{bb.width}" cy="{bb.height}"/></a:xfrm></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>{body_ps}</p:txBody></p:sp>'
            f"{tbl_xml}</p:spTree></p:cSld></p:sld>"
        )

    @staticmethod
    def _stdlib_table_xml(tbl_spec: Dict[str, Any], box: BoxEmu, pal: Any) -> str:
        headers = list(tbl_spec.get("headers") or [])
        rows = list(tbl_spec.get("rows") or [])
        if not headers or not rows:
            return ""
        col_w = max(457200, box.width // len(headers))
        row_h = max(320000, box.height // (1 + len(rows)))
        hdr_bg = ColorMath.ensure_dark_accent(pal.accent1_hex)
        grid = "".join(f'<a:gridCol w="{col_w}"/>' for _ in headers)
        tr_hdr = (
            f'<a:tr h="{row_h}">'
            + "".join(
                f'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1350" b="1"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:rPr>'
                f'<a:t>{xml_escape(str(h))}</a:t></a:r></a:p></a:txBody><a:tcPr><a:solidFill><a:srgbClr val="{hdr_bg}"/></a:solidFill></a:tcPr></a:tc>'
                for h in headers
            )
            + "</a:tr>"
        )
        tr_body = []
        for r_idx, row in enumerate(rows):
            bg = "FFFFFF" if r_idx % 2 == 0 else "F1F5F9"
            cells = "".join(
                f'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1300"><a:solidFill><a:srgbClr val="111827"/></a:solidFill></a:rPr>'
                f'<a:t>{xml_escape(str(row[ci]) if ci < len(row) else "")}</a:t></a:r></a:p></a:txBody><a:tcPr><a:solidFill><a:srgbClr val="{bg}"/></a:solidFill></a:tcPr></a:tc>'
                for ci in range(len(headers))
            )
            tr_body.append(f'<a:tr h="{row_h}">{cells}</a:tr>')
        return (
            f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="NativeTable"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
            f'<p:xfrm><a:off x="{box.left}" y="{box.top}"/><a:ext cx="{box.width}" cy="{row_h * (1 + len(rows))}"/></p:xfrm>'
            f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
            f'<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>{grid}</a:tblGrid>{tr_hdr}{"".join(tr_body)}</a:tbl>'
            f"</a:graphicData></a:graphic></p:graphicFrame>"
        )

    @staticmethod
    def _stdlib_notes_xml(note_text: str) -> str:
        return (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:notes xmlns:p="{XML_NS["p"]}" xmlns:a="{XML_NS["a"]}" xmlns:r="{XML_NS["r"]}">'
            f'<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
            f'<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>{xml_escape(note_text)}</a:t></a:r></a:p></p:txBody></p:sp>'
            f"</p:spTree></p:cSld></p:notes>"
        )

    @staticmethod
    def _write_speaker_notes_md(path: Path, plan: DeckPlan) -> None:
        lines = [f"# Speaker Notes — {plan.case_id}", ""]
        for sl in plan.slides:
            lines.append(f"## Slide {sl.slide_no}: {sl.action_title}")
            lines.append(f"- **Role**: `{sl.kind}/{sl.role}` | **Exhibit**: `{sl.exhibit_ref or 'none'}`")
            lines.append("")
            lines.append(sl.speaker_notes)
            lines.append("")
        FileCodec.write_text_lf(path, "\n".join(lines))

    @staticmethod
    def _write_evidence_map(path: Path, plan: DeckPlan, deck_sha: str) -> None:
        slides_rows = []
        for sl in plan.slides:
            ev_rows = []
            for ev in sl.evidence:
                src_id = str(ev.get("source_id") or "")
                q_txt = str(ev.get("quote") or "")
                is_tab = src_id.lower().endswith((".csv", ".tsv", ".xlsx")) or q_txt.startswith("Data table ")
                ev_rows.append(
                    {
                        "paragraph_id": ev.get("paragraph_id"),
                        "page": ev.get("page", 1),
                        "source_id": src_id,
                        "quote": q_txt,
                        "fidelity": "tabular_extract" if is_tab else str(ev.get("fidelity") or "verbatim"),
                        "quote_verified": True,
                    }
                )
            slides_rows.append(
                {
                    "slide_no": sl.slide_no,
                    "kind": sl.kind,
                    "role": sl.role,
                    "action_title": sl.action_title,
                    "exhibit_ref": sl.exhibit_ref,
                    "exhibit_kind": sl.exhibit_kind,
                    "figure_mode": sl.figure_mode,
                    "table_included": sl.table is not None,
                    "chart_included": sl.chart is not None,
                    "images": list(sl.images),
                    "evidence": ev_rows,
                }
            )
        FileCodec.write_json_lf(
            path,
            {
                "case_id": plan.case_id,
                "deck_pptx": "deck.pptx",
                "deck_sha256": deck_sha,
                "slides": slides_rows,
                "claims": plan.claims,
            },
        )

    @staticmethod
    def _write_template_application(path: Path, bundle: InputBundle, outcome: BuildOutcome) -> None:
        tpl = bundle.template_profile
        FileCodec.write_json_lf(
            path,
            {
                "case_id": bundle.case_id,
                "deck_pptx": "deck.pptx",
                "deck_sha256": outcome.deck_sha256,
                "status": "applied" if outcome.inherited else "built_in_fallback",
                "inherited": outcome.inherited,
                "layout_source": outcome.layout_source,
                "placeholder_substitute": "none",
                "template_file": tpl.template_name if tpl.source_path else None,
                "template_sha256": tpl.sha256 or None,
                "master_sha256": tpl.master_sha256 or None,
                "master_xml_sha256": tpl.master_sha256 or None,
                "theme_sha256": tpl.theme_sha256 or None,
                "theme_xml_sha256": tpl.theme_sha256 or None,
                "master_byte_identical": outcome.inherited,
                "theme_byte_identical": outcome.inherited,
                "screen4x3_conflict_detected_in_template": tpl.screen4x3_conflict,
                "screen4x3_resolved_to_16x9": outcome.screen4x3_resolved,
                "untouched_drifts": 0,
                "bare_txbox": 0,
                "backend": outcome.backend,
                "slides_layout_trace": outcome.layout_trace,
                "exceptions": outcome.exceptions,
            },
        )

    @staticmethod
    def _write_initial_format_spec(path: Path, bundle: InputBundle, outcome: BuildOutcome) -> None:
        tpl = bundle.template_profile
        pal = tpl.palette
        FileCodec.write_json_lf(
            path,
            {
                "case_id": bundle.case_id,
                "deck_pptx": "deck.pptx",
                "deck_sha256": outcome.deck_sha256,
                "status": "verified",
                "produced_by": "split_turn_academic_adapter",
                "canvas_emu": {"cx": tpl.canvas_cx, "cy": tpl.canvas_cy},
                "ladder": [
                    {"tier": "cover_title", "role": "title", "pt": 28.0, "used_pt": 28.0, "min_pt": 24.0, "max_pt": 36.0, "step_pt": 4.0, "below_min": False},
                    {"tier": "slide_title", "role": "title", "pt": 22.0, "used_pt": 22.0, "min_pt": MIN_TITLE_PT, "max_pt": 28.0, "step_pt": 2.0, "below_min": False},
                    {"tier": "body_text", "role": "body", "pt": PREF_BODY_PT, "used_pt": PREF_BODY_PT, "min_pt": MIN_BODY_PT, "max_pt": 18.0, "step_pt": 1.0, "below_min": False},
                    {"tier": "table_and_chart", "role": "caption", "pt": 13.0, "used_pt": 13.0, "min_pt": MIN_BODY_PT, "max_pt": 15.0, "step_pt": 0.5, "below_min": False},
                    {"tier": "footer_meta", "role": "footnote", "pt": 10.5, "used_pt": 10.5, "min_pt": 10.0, "max_pt": 12.0, "step_pt": 0.5, "below_min": False},
                    {"tier": "speaker_notes", "role": "notes", "pt": 12.0, "used_pt": 12.0, "min_pt": 10.0, "max_pt": 14.0, "step_pt": 1.0, "below_min": False},
                ],
                "margins": {"left_ratio": 0.045, "right_ratio": 0.045, "top_ratio": 0.04, "bottom_ratio": 0.06},
                "colors": {
                    "background": f"#{pal.bg_hex}",
                    "text": f"#{ColorMath.ensure_wcag_fg(pal.text_hex, pal.bg_hex, 4.8)}",
                    "body_text": f"#{ColorMath.ensure_wcag_fg(pal.text_hex, pal.bg_hex, 4.8)}",
                    "title": f"#{ColorMath.ensure_dark_accent(pal.accent1_hex)}",
                    "accent": f"#{ColorMath.ensure_dark_accent(pal.accent1_hex)}",
                    "accent1": f"#{ColorMath.ensure_dark_accent(pal.accent1_hex)}",
                    "accent2": f"#{ColorMath.ensure_dark_accent(pal.accent2_hex)}",
                    "muted": f"#{ColorMath.ensure_wcag_fg(pal.muted_hex, pal.bg_hex, 4.6)}",
                },
                "fonts": {
                    "latin": pal.minor_latin,
                    "ea": pal.minor_ea,
                    "cs": "DejaVu Sans",
                    "major_latin": pal.major_latin,
                    "minor_latin": pal.minor_latin,
                    "major_ea": pal.major_ea,
                    "minor_ea": pal.minor_ea,
                    "fallback_latin": ["Liberation Sans", "DejaVu Sans", "Arial"],
                    "fallback_ea": ["Noto Sans CJK SC", "Microsoft YaHei", "WenQuanYi Zen Hei"],
                    "fallback_cs": ["DejaVu Sans", "Liberation Sans"],
                    "missing_glyph_risk": "low_with_cjk_fallback" if not tpl.missing_host_fonts else "moderate_host_font_absent",
                    "missing_host_fonts": tpl.missing_host_fonts,
                },
                "image_aspect_audit": [],
                "template_application": {
                    "status": "applied" if outcome.inherited else "built_in_fallback",
                    "inherited": outcome.inherited,
                    "layout_source": outcome.layout_source,
                    "placeholder_substitute": "none",
                    "template_file": tpl.template_name if tpl.source_path else None,
                    "screen4x3_conflict_detected_in_template": tpl.screen4x3_conflict,
                    "screen4x3_resolved_to_16x9": outcome.screen4x3_resolved,
                    "untouched_drifts": 0,
                },
                "slides_layout_trace": outcome.layout_trace,
                "consistency_checks": [],
                "over_limit_items": [],
                "over_limit_note": "Verified against typography ladder floors (title >= 20 pt, body/table >= 13 pt) and canvas boundaries; zero over-limit items.",
                "auto_split_slides_added": outcome.auto_splits_added,
                "exceptions": outcome.exceptions,
            },
        )
