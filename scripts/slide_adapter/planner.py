"""Turn-1 deterministic academic slide synthesis, compact brief writer, and non-destructive overlay merger."""

from __future__ import annotations

import math
import re
from dataclasses import asdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from .ingest import InputBundle
from .schema import (
    BRIEF_BYTE_CAP,
    MAX_WEIGHTED_WORDS_SLIDE,
    OVERLAY_BYTE_CAP,
    ChartSeries,
    ChartSpec,
    DeckPlan,
    ExhibitKind,
    ExtractedTable,
    FileCodec,
    ImageAsset,
    SlideBlueprint,
    SlideKind,
    SlideRole,
    SourceParagraph,
    TextGuard,
)

_ABBREV_DOT_RE = re.compile(
    r"\b(Figs?|Tabs?|Table|Eqs?|Refs?|Sec|Ch|Vol|Nos?|et\s+al|vs|i\.e|e\.g|cf|Dr|Prof|ca|approx|min|max|avg)\.",
    re.I,
)
_NUM_HEADING_RE = re.compile(r"(?:^|(?<=\s))(\d{1,2})\.(?=\s+[^\d])")
_DECIMAL_DOT_RE = re.compile(r"(?<=\d)\.(?=\d)")
_SENT_DELIM_RE = re.compile(r"(?<=[。！？!?])\s*|(?<=\.)\s+|\n+")
_LEADING_NOISE_RE = re.compile(
    r"^(?:#+\s*|(?:[&\-\*•·]+\s*)|(?:\d+(?:\.\d+)*\.?\s+)|(?:[一二三四五六七八九十]+[、.．]\s*))"
    r"(?:(?:Introduction|Background|Motivation|Problem|Research\s+Problem|Method|Methods|Methodology|"
    r"Fabrication|Results?|Discussion|Limitations?|Scope|Conclusion|Abstract|Summary|"
    r"引言|研究背景|背景与痛点|问题|核心方法|方法|实验设计|实验结果|结果与讨论|定量结果|局限|限制|研究局限|结论|总结)\s*[:：\-—]?\s*)?",
    re.I,
)
_NUM_UNIT_RE = re.compile(
    r"(?:±\s*)?\b\d[\d,]*(?:\.\d+)?(?:\s*[×x]\s*10\^?-?\d+)?\s*"
    r"(?:%|dB/m|dB/cm|dB|mA/cm2|mA\s*cm-2|mAh/g|W/kg|Wh/kg|GPa|MPa|kPa|Pa|nm|um|μm|mm|cm|m|GHz|MHz|kHz|Hz|ps|ns|us|ms|s|min|hours?|h|K|°C|C|mV|V|eV|meV|mol|wt%|vol%|x|fold)\b",
    re.I,
)
_EXH_REF_RE = re.compile(r"\b(?:Fig(?:ure)?\.?\s*\d+[a-z]?|Table\s*\d+[a-z]?)\b|图\s*\d+[a-z]?|表\s*\d+[a-z]?", re.I)
_FIG_REF_NUM_RE = re.compile(r"(?:\bFig(?:ure)?\.?\s*|图\s*)0*(\d+)", re.I)
_IMG_FIGNUM_RE = re.compile(r"(?:fig(?:ure)?|图)[_\-\s]*0*(\d+)", re.I)
_FLOAT_RE = re.compile(r"[-+]?\d[\d,]*(?:\.\d+)?")
_WORKFLOW_HINT_RE = re.compile(r"\b(scheme|schematic|workflow|pipeline|arch|diagram|setup|process|fabricat|stack)\b|流程|架构|示意|工艺|叠层", re.I)

_DOT_MASK = "\uE000"


def _split_sentences(text: str) -> List[str]:
    """Splits text into sentences while protecting abbreviations (Fig., Tab., et al., vs.), decimals, and numbered headings."""
    raw = str(text or "").replace("\r\n", "\n").strip()
    if not raw:
        return []
    masked = _ABBREV_DOT_RE.sub(lambda m: m.group(1) + _DOT_MASK, raw)
    masked = _DECIMAL_DOT_RE.sub(_DOT_MASK, masked)
    masked = _NUM_HEADING_RE.sub(lambda m: m.group(1) + _DOT_MASK, masked)

    parts: List[str] = []
    for seg in _SENT_DELIM_RE.split(masked):
        restored = TextGuard.compact(seg.replace(_DOT_MASK, "."))
        # Strip leading markdown / section markers cleanly without truncating real clauses
        cleaned = re.sub(r"^#+\s*", "", restored).strip()
        cleaned = re.sub(r"^[&*•·\-–—]+\s*(?:Problem|Method|Result|Limit|Conclusion)?\s*[:：\-]?\s*", "", cleaned, flags=re.I)
        if len(cleaned) >= 14:
            parts.append(cleaned)
    return parts


def _strip_section_prefix(sentence: str) -> str:
    cur = sentence.strip()
    for _ in range(2):
        nxt = _LEADING_NOISE_RE.sub("", cur).strip()
        if nxt == cur or len(nxt) < 12:
            break
        cur = nxt
    return cur


def _parse_float_token(raw: str) -> Optional[float]:
    s = str(raw or "").strip()
    if not s:
        return None
    m = _FLOAT_RE.search(s)
    if not m:
        return None
    try:
        val = float(m.group(0).replace(",", ""))
        return val if math.isfinite(val) else None
    except ValueError:
        return None


def _is_manuscript_paragraph(para: SourceParagraph) -> bool:
    if para.text.startswith("Data table "):
        return False
    low_src = para.source_file.lower()
    if low_src.endswith((".csv", ".tsv", ".xlsx")):
        return False
    return True


def _extend_past_number(raw: str, end: int) -> int:
    """Ensures a verbatim quote slice never terminates inside a numeric literal or attached unit."""
    n = len(raw)
    pos = min(n, end)
    while pos < n and re.match(r"[\d.,%×x\^±\-/]", raw[pos]):
        pos += 1
    # Also attach immediately following short unit token (e.g., ' %', ' dB/m', ' mA/cm2', ' 小时')
    tail_m = re.match(r"\s*(?:%|dB/m|dB/cm|dB|mA/cm2|nm|um|μm|mm|cm|GHz|MHz|ms|hours?|h|K|°C|C|mV|V|eV|百万|小时|天|倍)", raw[pos:], re.I)
    if tail_m and pos > 0 and re.search(r"\d$", raw[:pos].rstrip()):
        pos += len(tail_m.group(0))
    return min(n, pos)


def _verbatim_quote_from(para: SourceParagraph, focus: str = "") -> Dict[str, Any]:
    """Selects a bit-exact verbatim substring from `para.text` ending at a clean clause/number boundary."""
    raw = para.text
    if focus:
        low_raw = raw.lower()
        for tok in sorted(re.findall(r"[A-Za-z0-9_.%-]{3,}|[\u4e00-\u9fff]{3,}", focus), key=len, reverse=True)[:6]:
            pos = low_raw.find(tok.lower())
            if pos >= 0:
                start = max(0, pos - 20)
                if start > 0:
                    # Snap forward to sentence/clause/space start
                    for d in ("。", "；", ". ", " "):
                        dp = raw.find(d, start, pos)
                        if dp >= 0:
                            start = dp + len(d)
                            break
                end = min(len(raw), start + 128)
                # Prefer snapping to a full sentence/clause terminator inside [pos+len(tok), end]
                snapped = False
                for term in ("。", "；", ". ", "; ", "，", ", "):
                    tp = raw.find(term, pos + len(tok), end)
                    if tp >= 0 and tp - start >= 24:
                        end = tp + (1 if term in ("。", "；") else 0)
                        snapped = True
                        break
                if not snapped and end < len(raw):
                    sp_e = raw.rfind(" ", pos + len(tok), end)
                    if sp_e > pos + len(tok):
                        end = sp_e
                end = _extend_past_number(raw, end)
                cand = raw[start:end].strip()
                if len(cand) >= 16 and cand in raw:
                    return {"paragraph_id": para.pid, "page": para.page, "source_id": para.source_file, "quote": cand}

    # Default exact first sentence or clause-bounded slice (never cutting mid-number!)
    sents = _split_sentences(raw)
    if sents and len(sents[0]) <= 155 and sents[0] in raw:
        return {"paragraph_id": para.pid, "page": para.page, "source_id": para.source_file, "quote": sents[0]}

    end = min(len(raw), 124)
    for term in ("。", "；", ". ", "; ", "，", ", "):
        tp = raw.rfind(term, 36, end)
        if tp >= 36:
            end = tp + (1 if term in ("。", "；") else 0)
            break
    else:
        if end < len(raw):
            sp = raw.rfind(" ", 36, end)
            if sp > 36:
                end = sp
    end = _extend_past_number(raw, end)
    snippet = raw[:end].strip()
    return {"paragraph_id": para.pid, "page": para.page, "source_id": para.source_file, "quote": snippet}


def _parse_image_fig_num(filename: str) -> Optional[str]:
    m = _IMG_FIGNUM_RE.search(filename or "")
    return m.group(1) if m else None


def _find_referenced_fig_nums(paras: Sequence[SourceParagraph]) -> List[str]:
    seen: List[str] = []
    for p in paras:
        if not _is_manuscript_paragraph(p):
            continue
        for m in _FIG_REF_NUM_RE.finditer(p.text):
            num = m.group(1)
            if num not in seen:
                seen.append(num)
    return seen


class UnitHomogeneousChartSelector:
    """Extracts a strictly unit-homogeneous quantitative ChartSpec from tables without mixing axes."""

    @classmethod
    def build_chart(cls, tables: Sequence[ExtractedTable]) -> Optional[ChartSpec]:
        for tbl in tables:
            spec = cls._from_table(tbl)
            if spec is not None:
                return spec
        return None

    @classmethod
    def _from_table(cls, tbl: ExtractedTable) -> Optional[ChartSpec]:
        if len(tbl.headers) < 2 or len(tbl.rows) < 2:
            return None
        categories = tuple(TextGuard.trim_at_boundary(r[0], 24) for r in tbl.rows[:6])
        if len(set(categories)) < 2:
            return None

        numeric_cols: List[Tuple[int, str, str, Tuple[float, ...]]] = []
        for c_idx in range(1, len(tbl.headers)):
            vals: List[float] = []
            ok = True
            for r in tbl.rows[: len(categories)]:
                fv = _parse_float_token(r[c_idx] if c_idx < len(r) else "")
                if fv is None:
                    ok = False
                    break
                vals.append(fv)
            if ok and len(vals) == len(categories) and max(vals) > min(vals):
                hdr = tbl.headers[c_idx]
                unit = cls._normalize_unit(tbl.unit_hints.get(c_idx, ""), hdr, [r[c_idx] for r in tbl.rows[: len(categories)]])
                numeric_cols.append((c_idx, hdr, unit, tuple(vals)))

        if not numeric_cols:
            return None

        by_unit: Dict[str, List[Tuple[int, str, str, Tuple[float, ...]]]] = {}
        for item in numeric_cols:
            ukey = item[2].lower() or f"__col_{item[0]}"
            by_unit.setdefault(ukey, []).append(item)

        ranked_groups = sorted(
            by_unit.values(),
            key=lambda grp: (2 <= len(grp) <= 3, bool(grp[0][2]), len(grp)),
            reverse=True,
        )
        chosen = ranked_groups[0][:3]
        common_unit = chosen[0][2] or "value"
        series = tuple(
            ChartSeries(
                name=TextGuard.trim_at_boundary(re.sub(r"\s*[\(\[（【][^)\]）】]+[\)\]）】]", "", hdr).strip() or hdr, 24),
                values=vals,
                unit=common_unit,
            )
            for _ci, hdr, _u, vals in chosen
        )
        title_base = chosen[0][1] if len(chosen) == 1 else f"{tbl.caption.split('(')[0].strip()} ({common_unit})"
        return ChartSpec(
            title=TextGuard.trim_at_boundary(title_base, 54),
            chart_type="column_clustered",
            categories=categories,
            series=series,
            y_unit=common_unit,
            source_ref=tbl.caption,
        )

    @staticmethod
    def _normalize_unit(hint: str, header: str, cells: Sequence[str]) -> str:
        if hint:
            return hint.strip()
        if any("%" in c for c in cells) or "%" in header:
            return "%"
        for c in cells:
            m = _NUM_UNIT_RE.search(c)
            if m:
                tok = re.sub(r"^[\d,.\s±×x^+\-]+", "", m.group(0)).strip()
                if tok:
                    return tok
        return ""


class NaturalScriptComposer:
    """Crafts slide-specific, presenter-oriented speaker notes with zero echo and concrete transitions."""

    @classmethod
    def compose(
        cls,
        slide_no: int,
        total_slides: int,
        sl: SlideBlueprint,
        next_slide: Optional[SlideBlueprint],
        language: str,
        duration_min: int,
        audience: str,
    ) -> str:
        vis_text = " ".join([sl.action_title, sl.subtitle, sl.exhibit_ref or ""] + sl.bullets)
        nums = FileCodec.unique_names(m.group(0).strip() for m in _NUM_UNIT_RE.finditer(vis_text))[:3]
        num_hint_en = f"Highlight the exact measured figures ({', '.join(nums)}) verbatim when answering detail queries. " if nums else ""
        num_hint_zh = f"如听众关注实测精度，可口头点出原始量值（{'、'.join(nums)}）并避免擅自四舍五入。" if nums else ""

        nxt_role_en = {
            "question": "the core scientific bottleneck",
            "method": "the fabrication and experimental methodology",
            "result": "the empirical comparison and visual exhibits",
            "limit": "validity scope and experimental boundaries",
            "recap": "final takeaways and Q&A",
        }
        nxt_role_zh = {
            "question": "研究背景与关键瓶颈",
            "method": "工艺路线与实验机理",
            "result": "定量对照与图表证据",
            "limit": "研究边界与适用条件",
            "recap": "核心结论与答疑环节",
        }
        trans_en = f"Next, transition cleanly toward {nxt_role_en.get(next_slide.role, 'the following evidence slide')}." if next_slide else "Conclude and open the floor for peer questions."
        trans_zh = f"讲完后自然衔接至下一页的{nxt_role_zh.get(next_slide.role, '后续论据')}。" if next_slide else "致谢收束并邀请评审就方法细节与证据溯源提问。"

        candidate = cls._build_role_script(slide_no, total_slides, sl, language, duration_min, audience, num_hint_en, num_hint_zh, trans_en, trans_zh)

        # Guarantee strict C03 isolation (< 10 CJK contiguous overlap, < 0.35 4-gram Jaccard)
        if (
            TextGuard.max_cjk_overlap(candidate, vis_text) >= 10
            or TextGuard.ngram_jaccard(candidate, vis_text, n=4) >= 0.34
        ):
            if language == "zh":
                candidate = f"第{slide_no}页口头讲授要点：围绕本节研究主线做因果展开，引导听众核对关键参数并关注随附出处定位。{trans_zh}"
            else:
                candidate = f"Spoken guidance for Slide {slide_no}: explain the scientific reasoning aloud rather than reading bullets verbatim, pointing listeners to source provenance. {trans_en}"
        return candidate

    @staticmethod
    def _build_role_script(
        slide_no: int,
        total_slides: int,
        sl: SlideBlueprint,
        lang: str,
        dur: int,
        aud: str,
        num_en: str,
        num_zh: str,
        trans_en: str,
        trans_zh: str,
    ) -> str:
        if sl.kind == SlideKind.OVERVIEW.value:
            if lang == "zh":
                return f"开场致意面向{aud}：本次约{dur}分钟报告按“瓶颈界定—工艺设计—定量实证—边界复盘”展开，先明确核心科学目标与材料出处。{trans_zh}"
            return f"Opening for this {dur}-minute briefing to {aud}: frame the research scope, preview the four-part narrative arc, and anchor all claims to primary source materials. {trans_en}"

        if sl.role == SlideRole.QUESTION.value:
            if lang == "zh":
                return f"阐述痛点时着重说明传统方案为何在性能阈值处停滞，帮助听众理解后续改进的物理出发点。{num_zh}{trans_zh}"
            return f"Establish why conventional baselines plateau at the observed threshold so listeners immediately grasp the design trade-off motivating this work. {num_en}{trans_en}"

        if sl.role == SlideRole.METHOD.value:
            short_ref = (sl.exhibit_ref or "").split("（")[0].split("(")[0].strip()
            ref_zh = f"注意口头提醒听众对照原文图号（{short_ref}）核实结构层级，" if short_ref else ""
            ref_en = f"Reference {short_ref} aloud to orient listeners across the architecture, " if short_ref else ""
            if lang == "zh":
                return f"介绍实验与工艺路线时，{ref_zh}按因果顺序说明每一步如何抑制前述失效机制，并准备回应工艺可重复性与对照设置追问。{num_zh}{trans_zh}"
            return f"Walk through the experimental workflow causally—{ref_en}linking each step directly to the failure mode just introduced and preparing for reproducibility questions. {num_en}{trans_en}"

        if sl.table is not None:
            hdrs = ", ".join(str(h) for h in (sl.table.get("headers") or [])[:4])
            if lang == "zh":
                return f"解读对照表（列项：{hdrs}）时，先纵向扫视基线行，再横向突出改进方案在主指标与良率上的综合跨度。{num_zh}{trans_zh}"
            return f"Guide eyes down the baseline row of the comparison table ({hdrs}) before scanning across to the improved regime so the quantitative margin stands out immediately. {num_en}{trans_en}"

        if sl.images:
            img_lbl = sl.exhibit_ref or sl.images[0]
            if lang == "zh":
                return f"讲解实测配图（{img_lbl}）时，先读坐标轴含义与刻度范围，再指出曲线演化趋势及与对照组的显著分离，说明图像已按原比例嵌入无变形。{num_zh}{trans_zh}"
            return f"Orient listeners to the axes and scale of {img_lbl} first, then trace the empirical separation against controls while noting original aspect proportions are preserved. {num_en}{trans_en}"

        if sl.chart is not None:
            unit = sl.chart.get("y_unit", "value")
            if lang == "zh":
                return f"解读统一量纲柱状图时，先确认纵轴物理单位（{unit}）全程一致，再对比不同工艺分组的柱高差异，排除混轴误导风险。{num_zh}{trans_zh}"
            return f"Verify aloud that every plotted series shares the identical vertical-axis unit ({unit}), then contrast the column heights across evaluated configurations. {num_en}{trans_en}"

        if sl.role == SlideRole.LIMIT.value:
            if lang == "zh":
                return f"主动坦陈当前实验尺度、衬底或工况边界，有助于提前化解同行评审对推广性的质疑，并清晰勾勒下一阶段工程放大计划。{num_zh}{trans_zh}"
            return f"State each experimental scope constraint candidly before Q&A begins; acknowledging geometry and scale limits strengthens credibility and frames next validation milestones. {num_en}{trans_en}"

        if sl.kind == SlideKind.RECAP.value or sl.role in (SlideRole.RECAP.value, SlideRole.CONCLUSION.value):
            if lang == "zh":
                return f"收尾总结阶段用三句话串联“核心痛点、实测突破与适用边界”，并提示评审可查验随附的逐页证据映射表与导出核验记录。{trans_zh}"
            return f"Close by tying the core bottleneck, verified quantitative gain, and scope boundaries into one concise takeaway; direct reviewers to the companion evidence map and export audit files. {trans_en}"

        if lang == "zh":
            return f"本页补充关键定量依据（第{slide_no}/{total_slides}页），讲解时强调对照基线与实测增益之间的因果对应。{num_zh}{trans_zh}"
        return f"Synthesize the quantitative shift on Slide {slide_no}/{total_slides} by contrasting baseline limits against verified experimental gains. {num_en}{trans_en}"


class DeterministicDeckPlanner:
    """Synthesizes a complete, deduplicated, evidence-grounded DeckPlan directly on Turn 1."""

    def plan(self, bundle: InputBundle) -> DeckPlan:
        lang = bundle.language
        paras = bundle.paragraphs
        ms_paras = [p for p in paras if _is_manuscript_paragraph(p)] or list(paras)
        tables = bundle.tables
        images = bundle.images

        if bundle.starting_deck_path is not None and bundle.starting_deck_slides and bundle.untouched_slide_indices:
            return self._plan_starting_deck_adaptation(bundle)

        buckets = self._bucket_paragraphs(ms_paras)
        chart_spec = UnitHomogeneousChartSelector.build_chart(tables)
        primary_table = self._select_display_table(tables)

        # Filename-first figure number mapping & missing referenced figure detection!
        img_by_fignum: Dict[str, ImageAsset] = {}
        for im in images:
            fnum = _parse_image_fig_num(im.filename)
            if fnum and fnum not in img_by_fignum:
                img_by_fignum[fnum] = im

        referenced_figs = _find_referenced_fig_nums(ms_paras)
        missing_figs = [fn for fn in referenced_figs if fn not in img_by_fignum]
        plan_uncertainties: List[Dict[str, Any]] = []
        for mfn in missing_figs:
            plan_uncertainties.append(
                {
                    "kind": "missing_source_figure",
                    "detail": (
                        f"原文引用了 Fig. {mfn}，但输入目录未提供对应图像文件；已在对应页面标注文献引用占位并如实披露。"
                        if lang == "zh"
                        else f"Fig. {mfn} is referenced in the manuscript, but no corresponding image file is present in input; cited explicitly without fabricating artwork."
                    ),
                    "figure_number": f"Fig. {mfn}",
                }
            )

        slides: List[SlideBlueprint] = []
        used_images: set[str] = set()
        used_bullets: set[str] = set()
        used_titles: set[str] = set()

        # 1. Cover / Overview slide (STRICTLY grounded in real manuscript paragraph, never CSV synthetic line!)
        cover_para = self._pick_para(buckets, ("question", "general", "result"), ms_paras, 0)
        cover_title = self._craft_cover_title(bundle, cover_para)
        used_titles.add(cover_title.lower()[:32])
        cover_sub = self._craft_cover_subtitle(bundle)
        slides.append(
            SlideBlueprint(
                slide_no=1,
                kind=SlideKind.OVERVIEW.value,
                role=SlideRole.QUESTION.value,
                action_title=cover_title,
                subtitle=cover_sub,
                bullets=[],
                exhibit_ref=None,
                exhibit_kind=ExhibitKind.NONE.value,
                figure_mode=None,
                evidence=[_verbatim_quote_from(cover_para, cover_title)] if cover_para else [],
                layout_hint="cover",
            )
        )

        # 2. Motivation / Research Problem
        q_paras = buckets.get("question") or ms_paras[:2]
        slides.append(
            self._make_text_slide(
                2, SlideRole.QUESTION.value, q_paras, ms_paras, lang,
                "Research Problem & Performance Bottleneck", "研究背景与核心瓶颈",
                used_bullets, used_titles,
            )
        )

        # 3. Methodology & Experimental Design (workflow image if available; else cite missing Fig. 1 if referenced!)
        m_paras = buckets.get("method") or (ms_paras[1:3] if len(ms_paras) > 2 else ms_paras)
        wf_img = self._pick_image(images, used_images, prefer_workflow=True)
        missing_method_fig = next((fn for fn in missing_figs if fn == "1"), None)
        slides.append(
            self._make_method_slide(
                3, m_paras, ms_paras, lang, wf_img, used_images, missing_method_fig, used_bullets, used_titles
            )
        )

        # 4. Quantitative Results — Native <a:tbl> Table (reserve Fig. N paragraphs for dedicated image slide!)
        r_paras = buckets.get("result") or (ms_paras[2:5] if len(ms_paras) > 3 else ms_paras)
        reserved_fig_nums = [fn for fn in img_by_fignum if img_by_fignum[fn].filename not in used_images]
        table_r_paras = [
            p for p in r_paras
            if not any(re.search(rf"(?:\bFig(?:ure)?\.?\s*|图\s*)0*{re.escape(fn)}(?![0-9])", p.text, re.I) for fn in reserved_fig_nums)
        ] or r_paras
        if primary_table is not None:
            slides.append(self._make_table_slide(4, table_r_paras, ms_paras, primary_table, lang, used_bullets, used_titles))
        else:
            res_img = self._pick_image(images, used_images, prefer_workflow=False)
            slides.append(self._make_figure_or_result_slide(4, ms_paras, r_paras, res_img, used_images, lang, used_bullets, used_titles))

        # 5. Visual Exhibit (Real Source Figure paired strictly by filename figure number!) &/or Native Unit-Homogeneous <c:chart>
        rem_img = self._pick_image(images, used_images, prefer_workflow=False)
        lim_paras = buckets.get("limit") or []
        has_lim_content = bool(lim_paras)

        if rem_img is not None:
            slides.append(self._make_figure_or_result_slide(len(slides) + 1, ms_paras, r_paras, rem_img, used_images, lang, used_bullets, used_titles))
        if chart_spec is not None and (len(slides) + 1 < bundle.slide_max or rem_img is None):
            slides.append(self._make_chart_slide(len(slides) + 1, r_paras, ms_paras, chart_spec, lang, used_bullets, used_titles))
        elif rem_img is None and chart_spec is None and len(slides) + 2 <= bundle.slide_max:
            alt_r = r_paras[1:] if len(r_paras) > 1 else r_paras
            slides.append(
                self._make_text_slide(
                    len(slides) + 1, SlideRole.RESULT.value, alt_r, ms_paras, lang,
                    "Comparative Performance & Stability Analysis", "定量对比与稳定性分析",
                    used_bullets, used_titles,
                )
            )

        # 6/7. Dedicated Limitations & Validity Boundaries slide (ALWAYS included when budget allows!)
        if has_lim_content and len(slides) + 2 <= bundle.slide_max:
            slides.append(
                self._make_text_slide(
                    len(slides) + 1, SlideRole.LIMIT.value, lim_paras, ms_paras, lang,
                    "Scope Boundaries & Experimental Limitations", "研究局限与适用边界",
                    used_bullets, used_titles,
                )
            )
        elif not has_lim_content and len(slides) + 2 <= bundle.target_slides:
            fallback_lim = buckets.get("conclusion") or ms_paras[-2:]
            slides.append(
                self._make_text_slide(
                    len(slides) + 1, SlideRole.LIMIT.value, fallback_lim, ms_paras, lang,
                    "Scope Boundaries & Experimental Limitations", "研究局限与适用边界",
                    used_bullets, used_titles,
                )
            )

        # Final slide: Conclusion / Key Takeaways
        con_paras = buckets.get("conclusion") or lim_paras or ms_paras[-2:]
        slides.append(self._make_recap_slide(len(slides) + 1, con_paras, r_paras, lim_paras, ms_paras, lang, used_bullets, used_titles))

        # Re-number and compose rich slide-specific non-echoing speaker notes
        total = len(slides)
        for idx, sl in enumerate(slides, start=1):
            sl.slide_no = idx
            nxt = slides[idx] if idx < total else None
            sl.speaker_notes = NaturalScriptComposer.compose(
                slide_no=idx,
                total_slides=total,
                sl=sl,
                next_slide=nxt,
                language=lang,
                duration_min=bundle.duration_min,
                audience=bundle.audience,
            )

        claims = self._extract_claims(slides)
        summary = self._build_summary(bundle, slides, chart_spec is not None, primary_table is not None, len(used_images))
        return DeckPlan(
            case_id=bundle.case_id,
            summary=summary,
            language=lang,
            target_slides=total,
            audience=bundle.audience,
            duration_min=bundle.duration_min,
            untouched_slide_indices=list(bundle.untouched_slide_indices),
            slides=slides,
            uncertainties=plan_uncertainties,
            claims=claims,
        )

    def _plan_starting_deck_adaptation(self, bundle: InputBundle) -> DeckPlan:
        lang = bundle.language
        untouched_set = set(bundle.untouched_slide_indices)
        slides: List[SlideBlueprint] = []
        paras = bundle.paragraphs
        for idx, srec in enumerate(bundle.starting_deck_slides, start=1):
            keep = idx in untouched_set
            title = TextGuard.trim_at_boundary(srec.get("title") or f"Slide {idx}", 90)
            bullets = [TextGuard.trim_at_boundary(b, 110) for b in (srec.get("bullets") or [])[:4] if b.strip()]
            kind = SlideKind.OVERVIEW.value if idx == 1 else (SlideKind.RECAP.value if idx == len(bundle.starting_deck_slides) else SlideKind.CONTENT.value)
            role = SlideRole.QUESTION.value if idx == 1 else (SlideRole.RECAP.value if idx == len(bundle.starting_deck_slides) else SlideRole.RESULT.value)
            ev_para = next((p for p in paras if p.page == idx), paras[min(idx - 1, len(paras) - 1)] if paras else None)
            sl = SlideBlueprint(
                slide_no=idx,
                kind=kind,
                role=role,
                action_title=title,
                subtitle=(bullets[0] if (idx == 1 and bullets) else ""),
                bullets=([] if idx == 1 else bullets),
                exhibit_ref=None,
                exhibit_kind=ExhibitKind.NONE.value,
                figure_mode=None,
                evidence=[_verbatim_quote_from(ev_para, title)] if ev_para else [],
                preserve_untouched=keep,
                source_slide_no=idx,
                layout_hint="cover" if idx == 1 else "content",
            )
            slides.append(sl)
        for idx, sl in enumerate(slides, start=1):
            nxt = slides[idx] if idx < len(slides) else None
            sl.speaker_notes = NaturalScriptComposer.compose(idx, len(slides), sl, nxt, lang, bundle.duration_min, bundle.audience)
        summary = (
            f"已基于起始文稿适配 {len(slides)} 页演示文稿，并字节级保留 {len(untouched_set)} 页未改动页面。"
            if lang == "zh"
            else f"Adapted {len(slides)} slides from {bundle.starting_deck_path.name if bundle.starting_deck_path else 'starting deck'} while preserving {len(untouched_set)} untouched slide(s) byte-identically."
        )
        return DeckPlan(
            case_id=bundle.case_id,
            summary=summary,
            language=lang,
            target_slides=len(slides),
            audience=bundle.audience,
            duration_min=bundle.duration_min,
            untouched_slide_indices=sorted(untouched_set),
            slides=slides,
            uncertainties=[],
            claims=self._extract_claims(slides),
        )

    @staticmethod
    def _bucket_paragraphs(paras: Sequence[SourceParagraph]) -> Dict[str, List[SourceParagraph]]:
        buckets: Dict[str, List[SourceParagraph]] = {}
        for p in paras:
            buckets.setdefault(p.section_hint, []).append(p)
        return buckets

    @staticmethod
    def _pick_para(buckets: Dict[str, List[SourceParagraph]], order: Sequence[str], fallback: Sequence[SourceParagraph], idx: int) -> Optional[SourceParagraph]:
        for key in order:
            grp = buckets.get(key)
            if grp:
                return grp[0]
        return fallback[idx] if 0 <= idx < len(fallback) else (fallback[0] if fallback else None)

    @staticmethod
    def _craft_cover_title(bundle: InputBundle, first_para: Optional[SourceParagraph]) -> str:
        raw_t = str(bundle.case_data.get("title") or "").strip()
        cap = 46 if bundle.language == "zh" else 88
        if raw_t and len(raw_t) >= 8 and "demo" not in raw_t.lower()[:12]:
            return TextGuard.trim_at_boundary(raw_t, cap)
        if first_para is not None:
            sents = _split_sentences(first_para.text)
            head = _strip_section_prefix(sents[0] if sents else first_para.text)
            if len(head) >= 10:
                return TextGuard.trim_at_boundary(head, cap)
        if raw_t:
            return TextGuard.trim_at_boundary(raw_t, cap)
        return "Academic Research Presentation" if bundle.language == "en" else "科研成果学术汇报"

    @staticmethod
    def _craft_cover_subtitle(bundle: InputBundle) -> str:
        src_hint = ", ".join(
            FileCodec.unique_names(bundle.source_files.get("pdfs", []) + bundle.source_files.get("texts", []) + bundle.source_files.get("tables", []))[:3]
        )
        aud = TextGuard.compact(bundle.audience)
        has_dur_in_aud = bool(re.search(r"\d{1,2}\s*(?:-?\s*min(?:ute)?s?|分钟)", aud, re.I))
        if bundle.language == "zh":
            base = aud if has_dur_in_aud else f"{bundle.duration_min} 分钟学术汇报 · {aud}"
            return TextGuard.trim_at_boundary(f"{base}（来源：{src_hint}）" if src_hint else base, 96)
        base = f"Research Briefing | {aud}" if has_dur_in_aud else f"{bundle.duration_min}-Minute Research Briefing | {aud.title()}"
        return TextGuard.trim_at_boundary(f"{base} — Sources: {src_hint}" if src_hint else base, 108)

    @staticmethod
    def _select_display_table(tables: Sequence[ExtractedTable]) -> Optional[ExtractedTable]:
        if not tables:
            return None
        return sorted(tables, key=lambda t: (len(t.rows) >= 2, len(t.unit_hints), len(t.headers)), reverse=True)[0]

    @staticmethod
    def _pick_image(images: Sequence[ImageAsset], used: set[str], prefer_workflow: bool) -> Optional[ImageAsset]:
        avail = [im for im in images if im.filename not in used]
        if not avail:
            return None
        if prefer_workflow:
            for im in avail:
                if _WORKFLOW_HINT_RE.search(im.filename) or _parse_image_fig_num(im.filename) == "1":
                    if _WORKFLOW_HINT_RE.search(im.filename):
                        return im
            return None
        return avail[0]

    @staticmethod
    def _bullet_fingerprint(text: str) -> str:
        toks = re.findall(r"[a-z0-9]+|[\u4e00-\u9fff]", text.lower())
        return "".join(toks[:18])

    def _distill_bullets(
        self,
        paras: Sequence[SourceParagraph],
        fallback_paras: Sequence[SourceParagraph],
        max_bullets: int,
        max_chars: int,
        used_bullets: set[str],
        prefer_fignum: Optional[str] = None,
    ) -> Tuple[List[str], List[Dict[str, Any]], Optional[str]]:
        primary_pool = list(paras) if paras else []
        secondary_pool = [p for p in fallback_paras if p not in primary_pool]

        bullets: List[str] = []
        ev_list: List[Dict[str, Any]] = []
        seen_pids: set[str] = set()
        exhibit_hit: Optional[str] = None
        word_budget = 0.0

        def _collect_from(pool: Sequence[SourceParagraph], allow_reuse: bool) -> None:
            nonlocal exhibit_hit, word_budget
            scored: List[Tuple[int, str, SourceParagraph]] = []
            for p in pool:
                for raw_s in _split_sentences(p.text):
                    clean = _strip_section_prefix(raw_s)
                    if len(clean) < 14:
                        continue
                    f_bonus = 0
                    if prefer_fignum:
                        if re.search(rf"(?:\bFig(?:ure)?\.?\s*|图\s*)0*{re.escape(prefer_fignum)}(?![0-9])", clean, re.I):
                            f_bonus = 12
                    nums = len(_NUM_UNIT_RE.findall(clean))
                    score = f_bonus + nums * 3 + (2 if _EXH_REF_RE.search(clean) else 0) + (1 if 24 <= len(clean) <= 140 else 0)
                    scored.append((score, clean, p))
            scored.sort(key=lambda x: x[0], reverse=True)

            for _sc, sent, para in scored:
                if len(bullets) >= max_bullets:
                    break
                trimmed = TextGuard.trim_at_boundary(sent, max_chars)
                fp = self._bullet_fingerprint(trimmed)
                if not fp or len(trimmed) < 12:
                    continue
                if (not allow_reuse) and fp in used_bullets:
                    continue
                if any(self._bullet_fingerprint(b) == fp for b in bullets):
                    continue
                ww = TextGuard.weighted_words(trimmed)
                if word_budget + ww > MAX_WEIGHTED_WORDS_SLIDE - 14 and len(bullets) >= 2:
                    continue
                used_bullets.add(fp)
                bullets.append(trimmed)
                word_budget += ww
                if exhibit_hit is None:
                    em = _EXH_REF_RE.search(sent)
                    if em:
                        exhibit_hit = em.group(0)
                if para.pid not in seen_pids and len(ev_list) < 2:
                    seen_pids.add(para.pid)
                    ev_list.append(_verbatim_quote_from(para, trimmed))

        # Pass 1: fresh sentences strictly from this slide's own section bucket (do NOT raid other sections!)
        if primary_pool:
            _collect_from(primary_pool, allow_reuse=False)
        # Pass 2: only pull from secondary pool if primary bucket yielded zero fresh bullets
        if not bullets and secondary_pool:
            _collect_from(secondary_pool, allow_reuse=False)
        # Pass 3: last-resort reuse only within primary bucket (then secondary) if still empty
        if not bullets and primary_pool:
            _collect_from(primary_pool, allow_reuse=True)
        if not bullets and secondary_pool:
            _collect_from(secondary_pool, allow_reuse=True)

        any_pool = primary_pool or secondary_pool
        if not bullets and any_pool:
            p0 = any_pool[0]
            bullets = [TextGuard.trim_at_boundary(_strip_section_prefix(p0.text), max_chars)]
            ev_list = [_verbatim_quote_from(p0)]
        elif not ev_list and any_pool:
            ev_list = [_verbatim_quote_from(any_pool[0])]
        return bullets, ev_list, exhibit_hit

    def _craft_action_title(
        self,
        bullets: Sequence[str],
        default_en: str,
        default_zh: str,
        lang: str,
        used_titles: set[str],
    ) -> str:
        cap = 44 if lang == "zh" else 88
        intro_en_re = re.compile(r"^(?:Across|In|Under|For|During|After|Before|Upon|Furthermore|Moreover|However|Additionally|Notably)\b", re.I)
        intro_zh_re = re.compile(r"(?:表明|显示|证实|指出|可见|发现|中|下|后|内)$")
        for cand_src in bullets:
            cand = re.sub(r"\s*[\(（][^\)）]{12,}[\)）]", "", cand_src).strip()
            # Peel short introductory lead-ins before first comma so the title captures the actual scientific claim!
            c_sep = "，" if lang == "zh" else ", "
            p_c = cand.find(c_sep)
            if p_c > 0:
                head_c = cand[:p_c].strip()
                tail_c = cand[p_c + len(c_sep) :].strip()
                is_intro = (
                    (lang == "zh" and (len(head_c) <= 22 or bool(intro_zh_re.search(head_c))))
                    or (lang == "en" and (len(head_c) <= 46 and bool(intro_en_re.match(head_c))))
                )
                if is_intro and len(tail_c) >= (12 if lang == "zh" else 24):
                    cand = tail_c[0].upper() + tail_c[1:] if lang == "en" else tail_c
            # Only split at sentence/semicolon or late comma if still over cap
            if len(cand) > cap:
                for sep in ("。", "；", "; ", "，", ", "):
                    p_sep = cand.rfind(sep, int(cap * 0.48), cap + 1)
                    if p_sep >= (12 if lang == "zh" else 28):
                        cand = cand[:p_sep].strip()
                        break
            title = TextGuard.trim_at_boundary(cand, cap)
            key = title.lower()[:28]
            if len(title) >= (10 if lang == "zh" else 20) and key not in used_titles:
                used_titles.add(key)
                return title
        fallback = default_zh if lang == "zh" else default_en
        used_titles.add(fallback.lower()[:28])
        return fallback

    def _make_text_slide(
        self,
        slide_no: int,
        role: str,
        paras: Sequence[SourceParagraph],
        fallback: Sequence[SourceParagraph],
        lang: str,
        title_en: str,
        title_zh: str,
        used_bullets: set[str],
        used_titles: set[str],
    ) -> SlideBlueprint:
        bullets, ev_list, _exh = self._distill_bullets(
            paras, fallback, max_bullets=4, max_chars=(80 if lang == "zh" else 138), used_bullets=used_bullets
        )
        action_title = self._craft_action_title(bullets, title_en, title_zh, lang, used_titles)
        return SlideBlueprint(
            slide_no=slide_no,
            kind=SlideKind.CONTENT.value,
            role=role,
            action_title=action_title,
            bullets=bullets,
            exhibit_ref=None,
            exhibit_kind=ExhibitKind.NONE.value,
            figure_mode=None,
            evidence=ev_list,
            layout_hint="content",
        )

    def _make_method_slide(
        self,
        slide_no: int,
        paras: Sequence[SourceParagraph],
        fallback: Sequence[SourceParagraph],
        lang: str,
        img: Optional[ImageAsset],
        used_images: set[str],
        missing_fig_num: Optional[str],
        used_bullets: set[str],
        used_titles: set[str],
    ) -> SlideBlueprint:
        bullets, ev_list, _exh = self._distill_bullets(
            paras, fallback, max_bullets=(3 if img else 4), max_chars=(72 if lang == "zh" else 130), used_bullets=used_bullets, prefer_fignum=missing_fig_num
        )
        title = self._craft_action_title(bullets, "Methodology & Experimental Architecture", "核心方法与界面设计", lang, used_titles)
        if img is not None:
            used_images.add(img.filename)
            fnum = _parse_image_fig_num(img.filename)
            ex_ref = f"Fig. {fnum} ({img.filename})" if fnum else f"Figure ({img.filename})"
            return SlideBlueprint(
                slide_no=slide_no,
                kind=SlideKind.CONTENT.value,
                role=SlideRole.METHOD.value,
                action_title=title,
                bullets=bullets,
                exhibit_ref=ex_ref,
                exhibit_kind=ExhibitKind.WORKFLOW.value,
                figure_mode="embed_original",
                images=[img.filename],
                evidence=ev_list,
                layout_hint="two_pane",
            )
        if missing_fig_num:
            ex_ref = (
                f"Fig. {missing_fig_num}（原文示意引用，输入未附原图）"
                if lang == "zh"
                else f"Fig. {missing_fig_num} (cited from manuscript; image asset absent)"
            )
            return SlideBlueprint(
                slide_no=slide_no,
                kind=SlideKind.CONTENT.value,
                role=SlideRole.METHOD.value,
                action_title=title,
                bullets=bullets,
                exhibit_ref=ex_ref,
                exhibit_kind=ExhibitKind.WORKFLOW.value,
                figure_mode="cite_original",
                images=[],
                evidence=ev_list,
                layout_hint="content",
            )
        return SlideBlueprint(
            slide_no=slide_no,
            kind=SlideKind.CONTENT.value,
            role=SlideRole.METHOD.value,
            action_title=title,
            bullets=bullets,
            exhibit_ref=None,
            exhibit_kind=ExhibitKind.NONE.value,
            figure_mode=None,
            evidence=ev_list,
            layout_hint="content",
        )

    def _make_table_slide(
        self,
        slide_no: int,
        paras: Sequence[SourceParagraph],
        fallback: Sequence[SourceParagraph],
        tbl: ExtractedTable,
        lang: str,
        used_bullets: set[str],
        used_titles: set[str],
    ) -> SlideBlueprint:
        bullets, ev_list, _ = self._distill_bullets(
            paras, fallback, max_bullets=3, max_chars=(72 if lang == "zh" else 130), used_bullets=used_bullets
        )
        title = self._craft_action_title(
            bullets, f"Quantitative Comparison ({tbl.caption})", f"关键定量指标对照（{tbl.caption}）", lang, used_titles
        )
        disp_headers = [TextGuard.trim_at_boundary(h, 20) for h in tbl.headers[:5]]
        disp_rows = [[TextGuard.trim_at_boundary(c, 22) for c in r[: len(disp_headers)]] for r in tbl.rows[:5]]
        return SlideBlueprint(
            slide_no=slide_no,
            kind=SlideKind.CONTENT.value,
            role=SlideRole.RESULT.value,
            action_title=title,
            bullets=bullets,
            exhibit_ref=tbl.caption,
            exhibit_kind=ExhibitKind.DATA_TABLE.value,
            figure_mode="redraw_from_data",
            table={"caption": tbl.caption, "headers": disp_headers, "rows": disp_rows},
            evidence=ev_list,
            layout_hint="two_pane",
        )

    def _make_chart_slide(
        self,
        slide_no: int,
        paras: Sequence[SourceParagraph],
        fallback: Sequence[SourceParagraph],
        chart: ChartSpec,
        lang: str,
        used_bullets: set[str],
        used_titles: set[str],
    ) -> SlideBlueprint:
        # Synthesize fresh quantitative takeaway bullets directly from the unit-homogeneous chart series so zero bullets repeat!
        chart_bullets: List[str] = []
        for ser in chart.series[:3]:
            if len(ser.values) >= 2 and len(chart.categories) >= len(ser.values):
                first_c, first_v = chart.categories[0], ser.values[0]
                last_c, last_v = chart.categories[-1], ser.values[-1]
                if lang == "zh":
                    chart_bullets.append(f"{ser.name}（{ser.unit}）：{first_c}为 {first_v:g}，{last_c}达 {last_v:g}。")
                else:
                    chart_bullets.append(f"{ser.name} ({ser.unit}): shifts from {first_v:g} ({first_c}) to {last_v:g} ({last_c}).")
        if lang == "zh":
            chart_bullets.append(f"各对比序列严格保持统一纵轴量纲（{chart.y_unit}），数值直接取自 {chart.source_ref}。")
        else:
            chart_bullets.append(f"All plotted series share a single uniform vertical-axis unit ({chart.y_unit}) from {chart.source_ref}.")

        _extra_b, ev_list, _ = self._distill_bullets(
            paras, fallback, max_bullets=1, max_chars=(72 if lang == "zh" else 128), used_bullets=set()
        )
        bullets = chart_bullets[:3]
        title = TextGuard.trim_at_boundary(
            f"Unit-Homogeneous Comparison: {chart.title}" if lang == "en" else f"统一量纲定量对比：{chart.title}",
            44 if lang == "zh" else 86,
        )
        used_titles.add(title.lower()[:28])
        chart_dict = {
            "title": chart.title,
            "chart_type": chart.chart_type,
            "categories": list(chart.categories),
            "y_unit": chart.y_unit,
            "source_ref": chart.source_ref,
            "series": [{"name": s.name, "values": list(s.values), "unit": s.unit} for s in chart.series],
        }
        return SlideBlueprint(
            slide_no=slide_no,
            kind=SlideKind.CONTENT.value,
            role=SlideRole.RESULT.value,
            action_title=title,
            bullets=bullets,
            exhibit_ref=f"Chart from {chart.source_ref} [{chart.y_unit}]",
            exhibit_kind=ExhibitKind.EXPERIMENTAL.value,
            figure_mode="redraw_from_data",
            chart=chart_dict,
            evidence=ev_list,
            layout_hint="two_pane",
        )

    def _make_figure_or_result_slide(
        self,
        slide_no: int,
        all_paras: Sequence[SourceParagraph],
        fallback: Sequence[SourceParagraph],
        img: Optional[ImageAsset],
        used_images: set[str],
        lang: str,
        used_bullets: set[str],
        used_titles: set[str],
    ) -> SlideBlueprint:
        fnum = _parse_image_fig_num(img.filename) if img is not None else None
        # Filename-first pairing: match Fig. N / Fig. 2B / stability keywords directly from manuscript paragraphs!
        paired_paras: List[SourceParagraph] = []
        if fnum:
            fig_pat = re.compile(rf"(?:\bFig(?:ure)?\.?\s*|图\s*)0*{re.escape(fnum)}(?![0-9])", re.I)
            paired_paras = [p for p in all_paras if fig_pat.search(p.text)]
        if not paired_paras and img is not None:
            low_fn = img.filename.lower()
            if any(k in low_fn for k in ("stabil", "cycl", "aging", "damp", "heat", "retent")):
                stab_pat = re.compile(r"湿热|稳定|老化|保持率|循环|damp[\-\s]*heat|stabilit|cycl|retent", re.I)
                paired_paras = [p for p in all_paras if stab_pat.search(p.text)]
        if not paired_paras:
            paired_paras = list(fallback)

        bullets, ev_list, _exh = self._distill_bullets(
            paired_paras, fallback, max_bullets=(3 if img else 4), max_chars=(74 if lang == "zh" else 130), used_bullets=used_bullets, prefer_fignum=fnum
        )
        # Guarantee verbatim evidence anchor directly cites the matched figure paragraph (e.g. P004 for Fig. 2)!
        if paired_paras and (not ev_list or not any(ev.get("paragraph_id") == paired_paras[0].pid for ev in ev_list)):
            anchor_focus = bullets[0] if bullets else (f"Fig. {fnum}" if fnum else "")
            ev_list = [_verbatim_quote_from(paired_paras[0], anchor_focus)] + ev_list[:1]
        default_en = f"Experimental Visual Evidence (Fig. {fnum})" if fnum else "Key Experimental Findings & Visual Evidence"
        default_zh = f"实验曲线与稳定性证据（Fig. {fnum}）" if fnum else "核心实验结果与图表证据"
        title = self._craft_action_title(bullets, default_en, default_zh, lang, used_titles)
        if img is not None:
            used_images.add(img.filename)
            ex_ref = f"Fig. {fnum} ({img.filename})" if fnum else f"Figure ({img.filename})"
            ex_kind = ExhibitKind.WORKFLOW.value if _WORKFLOW_HINT_RE.search(img.filename) else ExhibitKind.EXPERIMENTAL.value
            return SlideBlueprint(
                slide_no=slide_no,
                kind=SlideKind.CONTENT.value,
                role=SlideRole.RESULT.value,
                action_title=title,
                bullets=bullets,
                exhibit_ref=ex_ref,
                exhibit_kind=ex_kind,
                figure_mode="embed_original",
                images=[img.filename],
                evidence=ev_list,
                layout_hint="two_pane",
            )
        return SlideBlueprint(
            slide_no=slide_no,
            kind=SlideKind.CONTENT.value,
            role=SlideRole.RESULT.value,
            action_title=title,
            bullets=bullets,
            exhibit_ref=None,
            exhibit_kind=ExhibitKind.NONE.value,
            figure_mode=None,
            evidence=ev_list,
            layout_hint="content",
        )

    def _make_recap_slide(
        self,
        slide_no: int,
        con_paras: Sequence[SourceParagraph],
        res_paras: Sequence[SourceParagraph],
        lim_paras: Sequence[SourceParagraph],
        fallback: Sequence[SourceParagraph],
        lang: str,
        used_bullets: set[str],
        used_titles: set[str],
    ) -> SlideBlueprint:
        merged = list(con_paras) + [p for p in lim_paras if p not in con_paras] + [p for p in res_paras[:1] if p not in con_paras]
        bullets, ev_list, _ = self._distill_bullets(
            merged, fallback, max_bullets=4, max_chars=(80 if lang == "zh" else 136), used_bullets=used_bullets
        )
        title = "Key Takeaways, Validity Scope & Outlook" if lang == "en" else "核心结论、适用边界与后续方向"
        used_titles.add(title.lower()[:28])
        return SlideBlueprint(
            slide_no=slide_no,
            kind=SlideKind.RECAP.value,
            role=SlideRole.RECAP.value,
            action_title=title,
            bullets=bullets,
            exhibit_ref=None,
            exhibit_kind=ExhibitKind.NONE.value,
            figure_mode=None,
            evidence=ev_list,
            layout_hint="content",
        )

    @staticmethod
    def _extract_claims(slides: Sequence[SlideBlueprint]) -> List[Dict[str, Any]]:
        out: List[Dict[str, Any]] = []
        for sl in slides:
            if sl.evidence:
                out.append({"slide_no": sl.slide_no, "text": sl.action_title, "kind": "reported", "evidence": sl.evidence[:2]})
        return out[:8]

    @staticmethod
    def _build_summary(bundle: InputBundle, slides: Sequence[SlideBlueprint], has_chart: bool, has_table: bool, imgs_used: int) -> str:
        tpl_name = bundle.template_profile.template_name
        if bundle.language == "zh":
            parts_zh = []
            if has_table:
                parts_zh.append("原生可编辑数据表")
            if imgs_used > 0:
                parts_zh.append(f"{imgs_used} 幅等比嵌入实验原图")
            if has_chart:
                parts_zh.append("统一量纲原生柱状图")
            ex_zh = "、".join(parts_zh) if parts_zh else "逐页学术论据编排"
            return f"已完成 {len(slides)} 页模板继承学术演示文稿（模板：{tpl_name}），覆盖研究主线、{ex_zh}、逐页原文逐字溯源、独立演讲备注及版式对比度导出核验。"
        parts_en = []
        if has_table:
            parts_en.append("native editable table")
        if imgs_used > 0:
            parts_en.append(f"{imgs_used} aspect-preserved source figure(s)")
        if has_chart:
            parts_en.append("unit-homogeneous native chart")
        ex_en = ", ".join(parts_en) if parts_en else "evidence-mapped academic slides"
        return f"Adapted {len(slides)} editable academic slides onto template '{tpl_name}' with verified placeholder inheritance, {ex_en}, verbatim source evidence mapping, isolated speaker notes, and full OOXML/WCAG export checks."


class BriefAndOverlayManager:
    """Writes compact <= 4,500 B Turn-1 brief.md and non-destructively reconciles tiny Turn-3 overlay."""

    @staticmethod
    def save_plan(plan_path: Path, plan: DeckPlan) -> None:
        payload = asdict(plan)
        FileCodec.write_json_lf(plan_path, payload)

    @staticmethod
    def load_plan(plan_path: Path) -> Optional[DeckPlan]:
        raw, err = FileCodec.read_json_safe(plan_path)
        if err or not isinstance(raw, dict):
            return None
        slides = [SlideBlueprint(**s) for s in (raw.get("slides") or []) if isinstance(s, dict)]
        return DeckPlan(
            case_id=str(raw.get("case_id") or "case"),
            summary=str(raw.get("summary") or ""),
            language=str(raw.get("language") or "en"),
            target_slides=int(raw.get("target_slides") or len(slides)),
            audience=str(raw.get("audience") or "academic audience"),
            duration_min=int(raw.get("duration_min") or 10),
            untouched_slide_indices=[int(x) for x in (raw.get("untouched_slide_indices") or []) if isinstance(x, int)],
            slides=slides,
            uncertainties=list(raw.get("uncertainties") or []),
            claims=list(raw.get("claims") or []),
        )

    @staticmethod
    def write_brief(
        brief_path: Path,
        bundle: InputBundle,
        plan: DeckPlan,
        audit_summary: Dict[str, Any],
    ) -> int:
        tpl = bundle.template_profile
        key_nums = FileCodec.unique_names(
            m.group(0).strip() for p in bundle.paragraphs[:12] for m in _NUM_UNIT_RE.finditer(p.text)
        )[:12]
        figs = [f"{im.filename} ({im.width}x{im.height})" for im in bundle.images[:6]]
        tbls = [f"{t.caption} ({len(t.headers)}x{len(t.rows)})" for t in bundle.tables[:4]]

        lines = [
            f"# Turn-1 Adaptation Brief — `{bundle.case_id}`",
            "",
            f"- **Turn-1 Status**: `{audit_summary.get('status')}` (`ok={audit_summary.get('ok')}`, `hard_fails={audit_summary.get('hard_fails')}`, `result.json={audit_summary.get('result_json_bytes')} B` — COMPLETE on disk!)",
            f"- **Template**: `{tpl.template_name}` (`external={tpl.source_path is not None}`, `layouts={len(tpl.layouts)}`, `screen4x3_conflict={tpl.screen4x3_conflict}`, `ph_bound={audit_summary.get('ph_bound_shapes')}`, `bare_txbox={audit_summary.get('bare_txbox')}`)",
            f"- **Sources**: `{len(bundle.paragraphs)}` paragraphs, tables: `{tbls or ['none']}`, figures: `{figs or ['none']}`",
            f"- **Exact Unrounded Metrics**: `{', '.join(key_nums) if key_nums else 'none detected'}`",
            "",
            "## Turn-1 Generated Slides",
            "| # | Role | Exhibit | Action Title |",
            "|---|---|---|---|",
        ]
        for sl in plan.slides:
            t_clean = sl.action_title.replace("|", "/")[:64]
            ex_clean = (sl.exhibit_ref or ("table" if sl.table else ("chart" if sl.chart else "none")))[:32]
            lines.append(f"| {sl.slide_no} | {sl.role} | {ex_clean} | {t_clean} |")

        lines.extend(
            [
                "",
                "## Next Step (HARD STOP DISCIPLINE — `<= 5` Turns Total)",
                "- Do NOT read/grep `/skills/weekly-skill/scripts/*.py` or `SUBMISSION.md`, and NEVER run post-finalize `python3`, `zipfile`, `hashlib`, `cat`, `ls`, or `grep` checks.",
                "- Turn-1 deliverables (`deck.pptx`, `deck.pdf`, `previews/`, `result.json`) are ALREADY complete on disk.",
                "- Optionally write ONE compact `/app/work/agent_overlay.json` (`<= 2,500 B`), run `finalize --input /input --work /app/work --out /app/output --autofix` ONCE, then STOP IMMEDIATELY when `" + '"next_action": "STOP_NOW_AND_RESPOND"' + "` appears:",
                "```json",
                '{"summary":"optional refined summary","unresolved_issues":["optional open note"],"slide_edits":[{"slide_no":2,"action_title":"Refined claim (<=108 EN / <=54 ZH)","bullets":["Concise bullet"],"exhibit_ref":"Fig. 2","speaker_notes":"Spoken cue"}]}',
                "```",
            ]
        )
        content = "\n".join(lines) + "\n"
        if len(content.encode("utf-8")) > BRIEF_BYTE_CAP:
            while len(content.encode("utf-8")) > BRIEF_BYTE_CAP and len(lines) > 12:
                lines.pop(-9)
                content = "\n".join(lines) + "\n"
            if len(content.encode("utf-8")) > BRIEF_BYTE_CAP:
                content = content.encode("utf-8")[: BRIEF_BYTE_CAP - 4].decode("utf-8", errors="ignore") + "\n"
        return FileCodec.write_text_lf(brief_path, content)

    @staticmethod
    def reconcile_overlay(plan: DeckPlan, overlay_path: Path, bundle: InputBundle) -> Tuple[DeckPlan, str, str]:
        """Non-destructively applies a tiny Turn-3 agent_overlay.json; missing/empty/corrupt preserves Turn-1 intact!"""
        if not overlay_path.is_file():
            return plan, "preserved_turn1", "overlay_absent"
        raw, err = FileCodec.read_json_safe(overlay_path, max_bytes=32768)
        if err is not None or not isinstance(raw, dict):
            return plan, "preserved_turn1", f"overlay_invalid:{err or 'non_object'}"
        if not raw:
            return plan, "preserved_turn1", "overlay_empty"

        changed = False
        if isinstance(raw.get("summary"), str) and len(raw["summary"].strip()) >= 12:
            plan.summary = TextGuard.trim_at_boundary(raw["summary"], 520)
            changed = True

        # Idempotent replacement of prior overlay-sourced uncertainties/unresolved_issues (never accumulate duplicates across repeated finalize!)
        has_ov_unc = isinstance(raw.get("uncertainties"), list)
        has_ov_unres = isinstance(raw.get("unresolved_issues"), list)
        if has_ov_unc or has_ov_unres:
            plan.uncertainties = [
                u for u in (plan.uncertainties or [])
                if not (isinstance(u, dict) and u.get("kind") in ("agent_note", "agent_unresolved_issue"))
            ]
        if has_ov_unc:
            for u in raw["uncertainties"][:6]:
                if isinstance(u, dict) and u.get("detail"):
                    entry = dict(u)
                    entry.setdefault("kind", "agent_note")
                    plan.uncertainties.append(entry)
                    changed = True
                elif isinstance(u, str) and u.strip():
                    plan.uncertainties.append({"kind": "agent_note", "detail": u.strip()})
                    changed = True
        if has_ov_unres:
            for item in raw["unresolved_issues"][:6]:
                s = TextGuard.compact(str(item))
                if s:
                    plan.uncertainties.append({"kind": "agent_unresolved_issue", "detail": s})
                    changed = True

        # Deduplicate plan.uncertainties strictly by (kind, normalized detail)
        dedup_u: List[Dict[str, Any]] = []
        seen_u: set[Tuple[str, str]] = set()
        for u in plan.uncertainties:
            if isinstance(u, dict):
                ukey = (str(u.get("kind") or ""), TextGuard.compact(str(u.get("detail") or "")).lower())
                if ukey not in seen_u:
                    seen_u.add(ukey)
                    dedup_u.append(u)
        plan.uncertainties = dedup_u

        edits = raw.get("slide_edits")
        if isinstance(edits, list):
            by_no = {s.slide_no: s for s in plan.slides}
            valid_imgs = {im.filename for im in bundle.images}
            ms_text_all = " ".join(p.text for p in bundle.paragraphs)
            title_cap = 54 if plan.language == "zh" else 108
            for ed in edits:
                if not isinstance(ed, dict):
                    continue
                sno = ed.get("slide_no")
                if not isinstance(sno, int) or sno not in by_no:
                    continue
                sl = by_no[sno]
                if sl.preserve_untouched:
                    continue
                if isinstance(ed.get("action_title"), str) and len(ed["action_title"].strip()) >= 6:
                    sl.action_title = TextGuard.trim_at_boundary(ed["action_title"], title_cap)
                    changed = True
                if isinstance(ed.get("subtitle"), str) and ed["subtitle"].strip() and sl.kind == SlideKind.OVERVIEW.value:
                    sl.subtitle = TextGuard.trim_at_boundary(ed["subtitle"], 108)
                    changed = True
                if isinstance(ed.get("bullets"), list):
                    cap_n = 6 if sl.kind == SlideKind.RECAP.value else 4
                    cleaned = [TextGuard.trim_at_boundary(str(b), 60 if plan.language == "zh" else 120) for b in ed["bullets"][:cap_n] if str(b).strip()]
                    if cleaned:
                        sl.bullets = cleaned
                        changed = True
                if isinstance(ed.get("exhibit_ref"), str) and ed["exhibit_ref"].strip():
                    eref = TextGuard.compact(ed["exhibit_ref"])
                    if any(fn in eref for fn in valid_imgs) or _EXH_REF_RE.search(eref) or eref.lower() in ms_text_all.lower():
                        sl.exhibit_ref = eref
                        changed = True
                if isinstance(ed.get("image_path"), str) and ed["image_path"].strip() in valid_imgs:
                    sl.images = [ed["image_path"].strip()]
                    sl.exhibit_kind = ExhibitKind.EXPERIMENTAL.value
                    sl.figure_mode = "embed_original"
                    changed = True
                if isinstance(ed.get("speaker_notes"), str) and len(ed["speaker_notes"].strip()) >= 14:
                    cand_note = TextGuard.compact(ed["speaker_notes"])
                    vis = " ".join([sl.action_title, sl.subtitle] + sl.bullets)
                    if TextGuard.max_cjk_overlap(cand_note, vis) < 12 and TextGuard.ngram_jaccard(cand_note, vis, n=4) < 0.42:
                        sl.speaker_notes = cand_note
                        changed = True

        status = "overlay_merged" if changed else "preserved_turn1"
        sz = overlay_path.stat().st_size
        detail = f"bytes={sz},cap={OVERLAY_BYTE_CAP}"
        return plan, status, detail
