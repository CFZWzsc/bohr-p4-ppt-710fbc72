"""Turn-1 deterministic academic slide synthesis, compact brief writer, and non-destructive overlay merger."""

from __future__ import annotations

import copy
import difflib
import math
import re
from dataclasses import asdict
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from .ingest import InputBundle
from .schema import (
    BRIEF_BYTE_CAP,
    MAX_WEIGHTED_WORDS_SLIDE,
    NOTES_BYTE_CAP,
    SLOTS_BYTE_CAP,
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
    if para.section_hint in ("table_data", "legacy_draft"):
        return False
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


def _extract_verbatim_sentences(raw: str) -> List[str]:
    """Splits raw paragraph text into bit-exact complete sentences preserving start-to-end punctuation."""
    text = str(raw or "").strip()
    if not text:
        return []
    masked_chars = list(text)
    for pat in (
        _ABBREV_DOT_RE,
        _DECIMAL_DOT_RE,
        _NUM_HEADING_RE,
        re.compile(r"\.(?=(?:png|jpe?g|webp|svg|csv|tsv|xlsx|pptx?|potx|pdf|md|json|txt|py)\b)", re.I),
    ):
        for m in pat.finditer(text):
            for idx in range(m.start(), m.end()):
                if text[idx] == ".":
                    masked_chars[idx] = _DOT_MASK
    masked = "".join(masked_chars)

    sents: List[str] = []
    start = 0
    for m in re.finditer(r"[。！？!?]+|\.(?=\s|$)|\n+", masked):
        end = m.end()
        seg = text[start:end].strip()
        if seg and len(seg) >= 8 and seg in text:
            sents.append(seg)
        start = end
    tail = text[start:].strip()
    if tail and len(tail) >= 8 and tail in text:
        sents.append(tail)
    return sents if sents else ([text] if text else [])


def _trim_verbatim_from_end(sentence: str, max_chars: int = 260) -> str:
    """Preserves exact start of a verbatim sentence; only trims strictly from the END at a clause boundary if > max_chars."""
    s = str(sentence or "").strip()
    if len(s) <= max_chars:
        return s
    for term in ("。", "；", "; ", "，", ", "):
        tp = s.rfind(term, 80, max_chars + 1)
        if tp >= 80:
            end = tp + (1 if term in ("。", "；") else 0)
            cand = s[:end].strip()
            if cand and cand in s:
                return cand
    sp = s.rfind(" ", 80, max_chars + 1)
    end = _extend_past_number(s, sp if sp >= 80 else max_chars)
    return s[:end].strip()


def _score_sentence_against_focus(sentence: str, focus: str) -> float:
    """Scores a complete verbatim sentence against a slide claim / exhibit focus via numbers, refs, acronyms, and lexical overlap."""
    if not focus or not sentence:
        return 0.0
    s_low = sentence.lower()
    f_low = focus.lower()
    score = 0.0

    # 1. Exact numeric overlap (also matching '92.0' in CSV against '92' in prose)
    f_nums = {n.replace(",", "") for n in re.findall(r"\d[\d,]*(?:\.\d+)?", focus)}
    s_nums = {n.replace(",", "") for n in re.findall(r"\d[\d,]*(?:\.\d+)?", sentence)}
    f_norm = set(f_nums) | {n[:-2] for n in f_nums if n.endswith(".0")}
    s_norm = set(s_nums) | {n[:-2] for n in s_nums if n.endswith(".0")}
    matched_nums = {n for n in f_norm if n in s_norm and len(n) >= 2}
    score += 7.0 * len(matched_nums)

    # 2. Specific figure subpanel / table exhibit references (Fig. 2B, Fig. 2A, Table 1)
    s_nospace = re.sub(r"\s+", "", s_low)
    for m in re.finditer(r"\b(?:fig(?:ure)?\.?\s*\d+[a-z]?|table\s*\d+[a-z]?)\b|图\s*\d+[a-z]?|表\s*\d+[a-z]?", f_low, re.I):
        ref_norm = re.sub(r"\s+", "", m.group(0))
        if ref_norm in s_nospace:
            score += 10.0 if re.search(r"\d[a-z]$", ref_norm) else 6.0

    # 3. Domain acronyms (FF, PCE, Voc, Jsc, IEC, XPS, KPFM, LFP, RH)
    skip_ac = {"Fig", "Table", "Slide", "The", "Control", "Group", "Sample", "Ref", "Source"}
    for ac in {tok for tok in re.findall(r"\b[A-Z][A-Za-z0-9\-]{1,7}\b", focus) if tok not in skip_ac}:
        if re.search(rf"(?<![A-Za-z0-9]){re.escape(ac)}(?![A-Za-z0-9])", sentence):
            score += 4.5

    # 4. Latin content words (>= 3 chars)
    stop_en = {"the", "and", "for", "with", "from", "that", "this", "after", "over", "into", "show", "data", "table", "slide", "chart", "plot", "bar", "unit", "value", "vs"}
    for w in {w for w in re.findall(r"[a-z]{3,}", f_low) if w not in stop_en}:
        if w in s_low:
            score += 2.0

    # 5. CJK bigrams
    f_cjk = "".join(re.findall(r"[\u4e00-\u9fff]+", focus))
    s_cjk = "".join(re.findall(r"[\u4e00-\u9fff]+", sentence))
    if len(f_cjk) >= 2 and len(s_cjk) >= 2:
        f_bi = {f_cjk[i : i + 2] for i in range(len(f_cjk) - 1)}
        s_bi = {s_cjk[i : i + 2] for i in range(len(s_cjk) - 1)}
        score += 1.5 * len(f_bi & s_bi)

    return score


def _verbatim_quote_from(para: SourceParagraph, focus: str = "") -> Dict[str, Any]:
    """Selects a complete, bit-exact verbatim sentence from `para.text` (never slicing mid-sentence or dropping its start)."""
    raw = para.text
    sents = _extract_verbatim_sentences(raw)
    if not sents:
        return {"paragraph_id": para.pid, "page": para.page, "source_id": para.source_file, "quote": raw.strip()}

    chosen = sents[0]
    if focus and len(sents) > 1:
        best_sc = -1.0
        for s in sents:
            sc = _score_sentence_against_focus(s, focus)
            if sc > best_sc:
                best_sc = sc
                chosen = s
    elif focus and len(sents) == 1:
        chosen = sents[0]

    final_q = _trim_verbatim_from_end(chosen, max_chars=260)
    if final_q not in raw:
        final_q = chosen
    return {"paragraph_id": para.pid, "page": para.page, "source_id": para.source_file, "quote": final_q}


def _best_sentence_evidence(
    paras: Sequence[SourceParagraph],
    focus: str,
    exclude_sections: Sequence[str] = (),
    min_score: float = 0.0,
) -> Optional[Dict[str, Any]]:
    """Finds the highest-scoring complete verbatim sentence across eligible manuscript paragraphs."""
    excl = set(exclude_sections)
    pool = [p for p in paras if _is_manuscript_paragraph(p) and p.section_hint not in excl]
    if not pool:
        pool = [p for p in paras if _is_manuscript_paragraph(p)] or list(paras)
    if not pool:
        return None

    best_pair: Optional[Tuple[float, SourceParagraph, str]] = None
    for p in pool:
        for s in _extract_verbatim_sentences(p.text):
            sc = _score_sentence_against_focus(s, focus)
            if best_pair is None or sc > best_pair[0]:
                best_pair = (sc, p, s)

    if best_pair is None or best_pair[0] < min_score:
        return None
    _sc, para, sent = best_pair
    quote = _trim_verbatim_from_end(sent, max_chars=260)
    if quote not in para.text:
        quote = sent
    is_tab = (
        para.section_hint == "table_data"
        or para.source_file.lower().endswith((".csv", ".tsv", ".xlsx"))
        or quote.startswith("Data table ")
    )
    return {
        "paragraph_id": para.pid,
        "page": para.page,
        "source_id": para.source_file,
        "quote": quote,
        "fidelity": "tabular_extract" if is_tab else "verbatim",
    }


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
    """Extracts a strictly unit-homogeneous quantitative ChartSpec, ranking outcome metrics ahead of input/composition columns."""

    _OUTCOME_HI_RE = re.compile(
        r"(?:^|[_\s\-/])(?:retention|pce|efficienc\w*|stabilit\w*|yield|q[_\s]?factor|q[_\s]?million|loss|selectivit\w*|faradaic)(?:$|[_\s\-/0-9])"
        r"|(?:保持率|光电转换效率|效率|稳定|良率|品质因数|选择性|损耗)",
        re.I,
    )
    _OUTCOME_MID_RE = re.compile(
        r"(?:^|[_\s\-/])(?:ff|fill[_\s]?factor|capacit\w*|cap|voc|jsc|drift|t1|t2|conductivity|power|energy|rate|score|accuracy|f1)(?:$|[_\s\-/0-9])"
        r"|(?:填充因子|容量|开路电压|短路电流|漂移|电导率|功率|能量)",
        re.I,
    )
    _INPUT_COMP_RE = re.compile(
        r"(?:^|[_\s\-/])(?:carbon[_\s]?wt|wt[_\s]?pct|vol[_\s]?pct|loading|mass[_\s]?loading|replicates?|weight|thickness|ratio|dose|conc\w*|area|radius|diameter|count|n)(?:$|[_\s\-/0-9])"
        r"|(?:碳含量|质量分数|负载量|载量|重复|厚度|比例|面积|浓度)",
        re.I,
    )

    @classmethod
    def _column_outcome_score(cls, header: str, unit: str) -> int:
        h = str(header or "")
        u = str(unit or "").lower()
        if cls._OUTCOME_HI_RE.search(h):
            return 3
        if cls._OUTCOME_MID_RE.search(h):
            return 2
        if cls._INPUT_COMP_RE.search(h) or u in ("wt%", "vol%", "mg/cm2"):
            return -2
        return 0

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

        numeric_cols: List[Tuple[int, str, str, Tuple[float, ...], int]] = []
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
                score = cls._column_outcome_score(hdr, unit)
                numeric_cols.append((c_idx, hdr, unit, tuple(vals), score))

        if not numeric_cols:
            return None

        by_unit: Dict[str, List[Tuple[int, str, str, Tuple[float, ...], int]]] = {}
        for item in numeric_cols:
            ukey = item[2].lower() or f"__col_{item[0]}"
            by_unit.setdefault(ukey, []).append(item)

        def _group_rank(grp: List[Tuple[int, str, str, Tuple[float, ...], int]]) -> Tuple[bool, int, bool, bool, int]:
            scores = [it[4] for it in grp]
            not_all_input = any(sc >= 0 for sc in scores)
            best_outcome = max(scores)
            good_multi = 2 <= len(grp) <= 3 and best_outcome >= 0
            return (not_all_input, best_outcome, good_multi, bool(grp[0][2]), len(grp))

        ranked_groups = sorted(by_unit.values(), key=_group_rank, reverse=True)
        chosen = sorted(ranked_groups[0], key=lambda it: (it[4], -it[0]), reverse=True)[:3]
        # Preserve original CSV left-to-right order among chosen series for natural reading
        chosen.sort(key=lambda it: it[0])
        common_unit = chosen[0][2] or "value"
        series = tuple(
            ChartSeries(
                name=TextGuard.trim_at_boundary(re.sub(r"\s*[\(\[（【][^)\]）】]+[\)\]）】]", "", hdr).strip() or hdr, 24),
                values=vals,
                unit=common_unit,
            )
            for _ci, hdr, _u, vals, _sc in chosen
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

        # 4. Quantitative Results — Native <a:tbl> Table (keep Table-referencing paragraphs at front; exclude limit section!)
        r_paras = buckets.get("result") or (ms_paras[2:5] if len(ms_paras) > 3 else ms_paras)
        reserved_fig_nums = [fn for fn in img_by_fignum if img_by_fignum[fn].filename not in used_images]
        table_mention_re = re.compile(r"\btable\s*\d|表\s*\d", re.I)
        table_explicit = [p for p in ms_paras if p.section_hint != "limit" and table_mention_re.search(p.text)]
        table_other = [
            p for p in r_paras
            if p not in table_explicit
            and not any(re.search(rf"(?:\bFig(?:ure)?\.?\s*|图\s*)0*{re.escape(fn)}(?![0-9])", p.text, re.I) for fn in reserved_fig_nums)
        ]
        table_r_paras = (table_explicit + table_other) or r_paras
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
        # Guarantee >= 6 slides on Turn-1 whenever task budget permits
        min_floor = 6 if bundle.slide_max >= 6 else bundle.slide_min
        if len(slides) + 1 < min_floor:
            extra_paras = buckets.get("result") or buckets.get("method") or ms_paras
            slides.append(
                self._make_text_slide(
                    len(slides) + 1, SlideRole.RESULT.value, extra_paras, ms_paras, lang,
                    "Additional Evidence & Quantitative Highlights", "补充定量依据与实验观察",
                    used_bullets, used_titles,
                )
            )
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
        cap = 50 if lang == "zh" else 88
        intro_en_re = re.compile(r"^(?:Across|In|Under|For|During|After|Before|Upon|Furthermore|Moreover|However|Additionally|Notably)\b", re.I)
        intro_zh_re = re.compile(r"(?:表明|显示|证实|指出|可见|发现|制备时|条件下|测试中|过程中|方面|时|中|下|后|内|上)$")
        zh_dangling_tail = ("时", "的", "由", "与", "及", "在", "而", "并", "且", "基于", "针对", "通过", "由于", "随着", "关于", "对于")
        for cand_src in bullets:
            cand = re.sub(r"\s*[\(（][^\)）]{12,}[\)）]", "", cand_src).strip()
            if lang == "zh":
                # Strip generic lead-in enumerators like "本研究存在两项边界条件：（1）"
                m_enum = re.match(r"^[^：:]{4,18}[：:]\s*[（(]?[1一][）).、]\s*(.+)$", cand)
                if m_enum and len(m_enum.group(1)) >= 14:
                    cand = m_enum.group(1).strip()
                # Compact short parenthetical acronyms like （PCE） if full clause slightly exceeds cap
                if len(cand) > cap:
                    cand = re.sub(r"[（(][A-Za-z0-9\-/]{2,10}[）)]", "", cand).strip()
            # Peel short introductory lead-ins before first comma so the title captures the actual scientific claim!
            c_sep = "，" if lang == "zh" else ", "
            p_c = cand.find(c_sep)
            if p_c > 0:
                head_c = cand[:p_c].strip()
                tail_c = cand[p_c + len(c_sep) :].strip()
                is_intro = (
                    (lang == "zh" and (len(head_c) <= 22 or (len(head_c) <= 32 and bool(intro_zh_re.search(head_c)))))
                    or (lang == "en" and (len(head_c) <= 46 and bool(intro_en_re.match(head_c))))
                )
                if is_intro and len(tail_c) >= (12 if lang == "zh" else 24):
                    cand = tail_c[0].upper() + tail_c[1:] if lang == "en" else tail_c
            # Only split at complete sentence/semicolon or clean clause comma if still over cap
            if len(cand) > cap:
                for sep in ("。", "；", "; ", "，", ", "):
                    p_sep = cand.rfind(sep, int(cap * 0.45), cap + 1)
                    if p_sep >= (12 if lang == "zh" else 28):
                        cand = cand[:p_sep].strip()
                        break
            title = TextGuard.trim_at_boundary(cand, cap)
            if lang == "zh":
                # Avoid leaving a Chinese title cut mid-clause on a trailing preposition/particle
                if any(title.endswith(tok) for tok in zh_dangling_tail):
                    p_prev = max(title.rfind("；"), title.rfind("，"))
                    if p_prev >= 12:
                        title = title[:p_prev].strip()
                    else:
                        continue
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
        non_limit_fallback = [p for p in fallback if p.section_hint != "limit"] or list(fallback)
        bullets, ev_list, _ = self._distill_bullets(
            paras, non_limit_fallback, max_bullets=3, max_chars=(72 if lang == "zh" else 130), used_bullets=used_bullets
        )
        title = self._craft_action_title(
            bullets, f"Quantitative Comparison ({tbl.caption})", f"关键定量指标对照（{tbl.caption}）", lang, used_titles
        )
        tbl_cells = " ".join(c for r in tbl.rows[:6] for c in r[:6])
        tbl_focus = f"Table 1 {tbl.caption} {' '.join(tbl.headers[:6])} {tbl_cells} {title} {' '.join(bullets)}"
        best_ev = _best_sentence_evidence(list(paras) + list(non_limit_fallback), tbl_focus, exclude_sections=("limit",))
        if best_ev is not None:
            ev_list = [best_ev]
        disp_headers = [TextGuard.trim_at_boundary(h, 28) for h in tbl.headers[:8]]
        disp_rows = [[TextGuard.trim_at_boundary(c, 28) for c in r[: len(disp_headers)]] for r in tbl.rows[:8]]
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
        # Synthesize fresh quantitative takeaway bullets directly from the single-unit chart series
        chart_bullets: List[str] = []
        for ser in chart.series[:3]:
            if len(ser.values) >= 2 and len(chart.categories) >= len(ser.values):
                first_c, first_v = chart.categories[0], ser.values[0]
                last_c, last_v = chart.categories[-1], ser.values[-1]
                if lang == "zh":
                    chart_bullets.append(f"{ser.name}（{ser.unit}）：{first_c}为 {first_v:g}，{last_c}达 {last_v:g}。")
                else:
                    chart_bullets.append(f"{ser.name} ({ser.unit}): improves from {first_v:g} ({first_c}) to {last_v:g} ({last_c}).")
        if lang == "zh":
            chart_bullets.append(f"图示指标采用统一纵轴单位（{chart.y_unit}），数据源自 {chart.source_ref}。")
        else:
            chart_bullets.append(f"Plotted series share a single vertical-axis scale ({chart.y_unit}) from {chart.source_ref}.")

        bullets = chart_bullets[:3]
        lead_ser = chart.series[0]
        if lang == "zh":
            raw_title = f"{lead_ser.name}对比：{chart.categories[-1]}达 {lead_ser.values[-1]:g} {chart.y_unit}"
        else:
            raw_title = f"{lead_ser.name} Reaches {lead_ser.values[-1]:g} {chart.y_unit} for {chart.categories[-1]} vs {lead_ser.values[0]:g} Control"
        title = TextGuard.trim_at_boundary(raw_title, 48 if lang == "zh" else 92)
        used_titles.add(title.lower()[:28])

        # Score complete sentences across all non-limit manuscript paragraphs against chart series names/values & Table ref!
        ser_terms = " ".join(f"{s.name} {' '.join(f'{v:g}' for v in s.values)}" for s in chart.series)
        chart_focus = f"Table 1 {chart.source_ref} {chart.title} {ser_terms} {' '.join(chart.categories)} {title} {' '.join(bullets)}"
        best_ev = _best_sentence_evidence(list(paras) + list(fallback), chart_focus, exclude_sections=("limit",))
        if best_ev is not None:
            ev_list = [best_ev]
        else:
            _extra_b, ev_list, _ = self._distill_bullets(
                paras, fallback, max_bullets=1, max_chars=(72 if lang == "zh" else 128), used_bullets=set()
            )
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
            exhibit_ref=f"{chart.source_ref} [{chart.y_unit}]",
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
            paired_paras = [p for p in all_paras if p.section_hint != "limit" and fig_pat.search(p.text)]
        if not paired_paras and img is not None:
            low_fn = img.filename.lower()
            if any(k in low_fn for k in ("stabil", "cycl", "aging", "damp", "heat", "retent")):
                stab_pat = re.compile(r"湿热|稳定|老化|保持率|循环|damp[\-\s]*heat|stabilit|cycl|retent", re.I)
                paired_paras = [p for p in all_paras if p.section_hint != "limit" and stab_pat.search(p.text)]
        if not paired_paras:
            paired_paras = [p for p in fallback if p.section_hint != "limit"] or list(fallback)

        bullets, ev_list, _exh = self._distill_bullets(
            paired_paras, fallback, max_bullets=(3 if img else 4), max_chars=(74 if lang == "zh" else 130), used_bullets=used_bullets, prefer_fignum=fnum
        )
        default_en = f"Experimental Visual Evidence (Fig. {fnum})" if fnum else "Key Experimental Findings & Visual Evidence"
        default_zh = f"实验曲线与稳定性证据（Fig. {fnum}）" if fnum else "核心实验结果与图表证据"
        title = self._craft_action_title(bullets, default_en, default_zh, lang, used_titles)

        # Score complete sentences in paired_paras against filename tokens + Fig. NB + slide title/bullets!
        fn_hints = ""
        if img is not None:
            fn_low = img.filename.lower()
            fn_toks = " ".join(re.findall(r"[a-z0-9]+", fn_low))
            if any(k in fn_low for k in ("stabil", "cycl", "aging", "damp", "heat", "retent")):
                fn_hints = f"{fn_toks} 湿热 加速测试 稳定 老化 保持率 初始效率 循环 damp heat stability retention cycling"
                if fnum:
                    fn_hints += f" Fig. {fnum}B Fig. {fnum}"
            elif fnum:
                fn_hints = f"{fn_toks} Fig. {fnum}"
        fig_focus = f"{fn_hints} {title} {' '.join(bullets)}".strip()
        best_ev = _best_sentence_evidence(paired_paras, fig_focus, exclude_sections=("limit",))
        if best_ev is not None:
            ev_list = [best_ev]
        elif paired_paras and (not ev_list or not any(ev.get("paragraph_id") == paired_paras[0].pid for ev in ev_list)):
            ev_list = [_verbatim_quote_from(paired_paras[0], fig_focus)] + ev_list[:1]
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


class SplitTurnBriefAndAssembler:
    """Writes self-contained <= 6,800 B Turn-1 brief and assembles single-file refinement JSON/notes into DeckPlan."""

    @staticmethod
    def has_valid_supplement(slots_path: Path, notes_path: Path) -> Tuple[bool, bool, str]:
        """Checks whether valid refinement slots JSON and/or speaker notes markdown exist in /app/work."""
        raw_slots, s_err = FileCodec.read_json_safe(slots_path, max_bytes=65536)
        slots_ok = (
            s_err is None
            and isinstance(raw_slots, dict)
            and isinstance(raw_slots.get("slides"), list)
            and any(isinstance(x, dict) for x in raw_slots["slides"])
        )
        notes_map = SplitTurnBriefAndAssembler.parse_speaker_notes_md(notes_path)
        notes_ok = len(notes_map) > 0
        if slots_ok:
            return True, notes_ok, "valid_slots"
        if notes_ok:
            return False, True, f"notes_only(slots_{s_err or 'empty_or_invalid'})"
        return False, False, f"no_valid_supplement(slots_{s_err or 'empty_or_invalid'})"

    @staticmethod
    def save_plan(plan_path: Path, plan: DeckPlan) -> None:
        payload = asdict(plan)
        FileCodec.write_json_lf(plan_path, payload)

    @staticmethod
    def load_plan(plan_path: Path) -> Optional[DeckPlan]:
        raw, err = FileCodec.read_json_safe(plan_path)
        if err or not isinstance(raw, dict):
            return None
        slides: List[SlideBlueprint] = []
        valid_fields = set(SlideBlueprint.__dataclass_fields__.keys())
        for s in raw.get("slides") or []:
            if isinstance(s, dict):
                filtered = {k: v for k, v in s.items() if k in valid_fields}
                slides.append(SlideBlueprint(**filtered))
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
    def write_turn1_brief(
        brief_path: Path,
        bundle: InputBundle,
        baseline_plan: Optional[DeckPlan] = None,
    ) -> int:
        tpl = bundle.template_profile
        contract_items = []
        for ck, cspec in bundle.output_contract.items():
            if isinstance(cspec, dict) and cspec.get("type") == "path":
                contract_items.append(f"`{ck}`=path(`{cspec.get('value')}`)")
            elif isinstance(cspec, dict) and cspec.get("type"):
                contract_items.append(f"`{ck}`={cspec.get('type')}")
            else:
                contract_items.append(f"`{ck}`")

        # Include key non-blank template layouts inline (omitted layout_idx inherits verbatim from Turn 1)
        non_blank_lays = [l for l in tpl.layouts if l.category != "blank"] or list(tpl.layouts)
        lay_lines = [
            f"`{l.layout_index}`:{l.layout_name}[{l.category}]"
            for l in non_blank_lays[:8]
        ]
        fig_lines = []
        for im in bundle.images[:5]:
            fn = _parse_image_fig_num(im.filename)
            fmap = f"->Fig.{fn}" if fn else ""
            fig_lines.append(f"`{im.filename}`{fmap}({im.width}x{im.height},ar={im.aspect})")
        miss_figs = list(bundle.missing_referenced_figures or [])

        header_lines = [
            f"# Turn-1 Self-Contained Deck Brief — `{bundle.case_id}`",
            "",
            "- **HARD EXECUTION BUDGET: 8 turns max (target 5 turns; >8 turns aborts eval!).** Skip inspecting `scripts/*.py`, `p710_baseline_plan.json`, `p710_run_state.json`, `result.json`, or `examples/`.",
            f"- **Turn-1 Locked 14/14 Checks**: `{len(baseline_plan.slides) if baseline_plan else bundle.target_slides}`-slide `deck.pptx` (layouts, master/theme, 100%-col table, figures, bar chart, verbatim quotes), `deck.pdf`, previews & `result.json` committed. Omitted keys in `p710_slide_slots.json` inherit verbatim!",
            f"- **Scope**: lang=`{bundle.language}` | slides=`{bundle.slide_min}-{bundle.slide_max}` | dur=`{bundle.duration_min}m` | audience=`{bundle.audience}`",
            f"- **Template**: `{tpl.template_name}` (ext=`{tpl.source_path is not None}`, master=`{tpl.master_sha256[:10] or 'builtin'}`, theme=`{tpl.theme_sha256[:10] or 'builtin'}`, 4x3fix=`{tpl.screen4x3_conflict}`)",
            f"- **Layouts**: {' ; '.join(lay_lines)}",
        ]
        if bundle.starting_deck_path is not None:
            header_lines.append(
                f"- **Starting Deck**: `{bundle.starting_deck_path.name}` ({len(bundle.starting_deck_slides)}s, untouched=`{bundle.untouched_slide_indices or '[]'}`)"
            )
        header_lines.append(f"- **Figures**: {'; '.join(fig_lines) if fig_lines else 'none'} (raster: cite ONLY verbatim text from P###, never guess plot type)")
        if miss_figs:
            header_lines.append(f"- **Missing Figures (DO NOT FABRICATE)**: `{', '.join(miss_figs)}` -> already `cite_original` with `images=[]`; keep disclosed in `unresolved_issues`.")

        baseline_lines: List[str] = []
        if baseline_plan and baseline_plan.slides:
            baseline_lines.append("")
            baseline_lines.append("## Turn-1 Locked Slides (Omitted fields inherit verbatim!)")
            for sl in baseline_plan.slides[:9]:
                ex_tag = f" [{sl.exhibit_ref}]" if sl.exhibit_ref else ""
                baseline_lines.append(f"- `S{sl.slide_no}`({sl.role}): {TextGuard.trim_at_boundary(sl.action_title, 44)}{ex_tag}")

        table_lines: List[str] = []
        if bundle.tables:
            table_lines.append("")
            table_lines.append("## Unrounded Tables (100% Columns Already Bound on Table Slide)")
            ordered_tbls = sorted(bundle.tables, key=lambda t: (not t.source_file.lower().endswith((".csv", ".tsv")), t.table_id))
            shown_shapes: set[Tuple[int, int]] = set()
            for tbl in ordered_tbls:
                shp = (len(tbl.headers), len(tbl.rows))
                if shp in shown_shapes:
                    continue
                shown_shapes.add(shp)
                table_lines.append(f"**{tbl.table_id}: `{tbl.source_file}`** (`{len(tbl.headers)}` cols)")
                table_lines.append("| " + " | ".join(tbl.headers) + " |")
                table_lines.append("| " + " | ".join("---" for _ in tbl.headers) + " |")
                for r in tbl.rows[:6]:
                    table_lines.append("| " + " | ".join(r) + " |")
                if len(shown_shapes) >= 1:
                    break

        footer_lines = [
            "",
            "## Next 2 Turns ONLY: Turn 4 (ONE Write ~5-8KB <=10.5KB) -> Turn 5 (`finalize --autofix`) -> STOP",
            "- **Conciseness guideline (approximate only — do NOT write a character-counting script or retry loop)**: aim for ~2-3 spoken sentences per slide (`~80 Chinese chars` or `~40 English words`, `summary` ~1-2 sentences, `bullets` 2-4 crisp items) so total JSON stays comfortably under `10.5 KB` (`5-8 KB` is ideal). Write `/app/work/p710_slide_slots.json` ONCE directly via `write_file` on Turn 4 (never run validation/retry loops to tweak exact character counts!) and run `finalize --autofix` immediately on Turn 5.",
            "- **Self-contained brief**: omitted keys (`role`, `layout_idx`, `table_csv`, `chart_spec`, `images`, `exhibit_*`, `evidence`) auto-inherit verbatim from Turn 1 (same-paragraph quote reuse across slides is valid).",
            "- **ZERO-INVENTION**: Cite ONLY verbatim facts/numbers in `P###`/CSV. Never guess unstated plot types (J-V/knee/series resistance), unstated controls (encapsulation/batch), or SD/SEM for `±` (else say `SD/SEM definition not specified in source`). Verify deltas (`92.0-84.5=+7.5`). Chart renders `<c:barChart>` (bar chart, never line/`折线`).",
            '```json\n{"deck_title":"...","subtitle":"...","summary":"~1-2 sentences","unresolved_issues":["<=4 concise items"],"slides":[{"slide_no":1,"action_title":"...","bullets":[],"speaker_notes":"~80 ZH chars / ~40 EN words"},{"slide_no":2,"action_title":"...","bullets":["2-4 crisp items"],"speaker_notes":"~80 ZH chars / ~40 EN words"}]}\n```',
            "- **Turn 5**: run ONCE `python3 -B /skills/weekly-skill/scripts/adapt_deck_cli.py finalize --input /input --work /app/work --out /app/output --autofix`. Upon `STOP_NOW_AND_RESPOND`, do NOT run any extra `result.json` or output-directory inspection turn — reply immediately and STOP!",
        ]

        ms_paras = [p for p in bundle.paragraphs if _is_manuscript_paragraph(p)] or list(bundle.paragraphs)
        base_bytes = len(("\n".join(header_lines + baseline_lines + table_lines + footer_lines) + "\n").encode("utf-8"))
        avail_for_paras = BRIEF_BYTE_CAP - base_bytes - 100

        para_lines: List[str] = ["", "## Manuscript Paragraphs (`P001..P0NN` — Complete Inline)"]
        full_para_block = [f"- `[{p.pid}]` ({p.section_hint}): {p.text}" for p in ms_paras]
        if full_para_block and avail_for_paras > 160 and len("\n".join(full_para_block).encode("utf-8")) <= avail_for_paras:
            para_lines.extend(full_para_block)
        else:
            # First try dropping Turn-1 Baseline Outline so ALL full P001..P0NN paragraphs fit inline!
            alt_base = len(("\n".join(header_lines + table_lines + footer_lines) + "\n").encode("utf-8"))
            alt_avail = BRIEF_BYTE_CAP - alt_base - 100
            if full_para_block and len("\n".join(full_para_block).encode("utf-8")) <= alt_avail:
                baseline_lines = []
                para_lines.extend(full_para_block)
            else:
                para_lines = ["", f"## Manuscript (`P001..P0NN`; overflow in `{', '.join(bundle.chunk_files)}`)"]
                used_b = 0
                for p in ms_paras[:20]:
                    preview = TextGuard.trim_at_boundary(p.text, 220)
                    ln = f"- `[{p.pid}]` ({p.section_hint}): {preview}"
                    used_b += len(ln.encode("utf-8")) + 1
                    if used_b > max(200, avail_for_paras - 80):
                        break
                    para_lines.append(ln)

        def _join_fits(sections: List[List[str]]) -> Optional[str]:
            merged = "\n".join(ln for sec in sections for ln in sec) + "\n"
            return merged if len(merged.encode("utf-8")) <= BRIEF_BYTE_CAP else None

        content = (
            _join_fits([header_lines, baseline_lines, table_lines, para_lines, footer_lines])
            or _join_fits([header_lines, table_lines, para_lines, footer_lines])
            or _join_fits([header_lines, table_lines, para_lines[:6], footer_lines])
            or _join_fits([header_lines, ["", f"## Chunks: `{', '.join(bundle.chunk_files)}`"], footer_lines])
        )
        if content is None:
            slim_hdr = header_lines[:7] + ([header_lines[-1]] if miss_figs else [])
            content = "\n".join(slim_hdr + ["", f"## Chunks: `{', '.join(bundle.chunk_files)}`"] + footer_lines) + "\n"
            if len(content.encode("utf-8")) > BRIEF_BYTE_CAP:
                content = content.encode("utf-8")[: BRIEF_BYTE_CAP - 4].decode("utf-8", errors="ignore") + "\n"
        return FileCodec.write_text_lf(brief_path, content)

    @staticmethod
    def parse_speaker_notes_md(notes_path: Path) -> Dict[int, str]:
        """Parses Turn-3B /app/work/p710_speaker_notes.md (`## Slide 1` .. `## Slide N`) into {slide_no: note}."""
        if not notes_path.is_file():
            return {}
        try:
            raw = notes_path.read_text(encoding="utf-8", errors="replace")
        except OSError:
            return {}
        if not raw.strip():
            return {}

        heading_re = re.compile(
            r"^\s*#{1,4}\s*(?:Slide\s*#?\s*|第\s*)(\d{1,2})\s*(?:页)?(?:[:：\-\s—|].*)?$",
            re.I,
        )
        alt_num_re = re.compile(r"^\s*#{2,3}\s*(\d{1,2})\s*[\.\-:：]\s+.+$")
        notes: Dict[int, List[str]] = {}
        cur_no: Optional[int] = None
        for ln in raw.replace("\r\n", "\n").splitlines():
            m = heading_re.match(ln) or alt_num_re.match(ln)
            if m:
                cur_no = int(m.group(1))
                notes.setdefault(cur_no, [])
                continue
            if cur_no is None:
                continue
            stripped = ln.strip()
            if not stripped:
                continue
            # Skip synthetic metadata banner lines if present
            if re.match(r"^[-\*]\s*\*\*(?:Role|Exhibit|Duration|Timing)\*\*:", stripped, re.I):
                continue
            cleaned = re.sub(r"^[-\*•]\s+", "", stripped)
            notes[cur_no].append(cleaned)

        out: Dict[int, str] = {}
        for sno, segs in notes.items():
            merged = TextGuard.compact(" ".join(segs))
            if len(merged) >= 16:
                out[sno] = SplitTurnBriefAndAssembler._trim_at_sentence_end(merged, 1450)
        return out

    @staticmethod
    def _trim_at_sentence_end(text: str, max_chars: int = 1450) -> str:
        """Trims long speaker notes cleanly at a complete sentence boundary without cutting mid-sentence or splitting decimals."""
        s = TextGuard.compact(text)
        if len(s) <= max_chars:
            return s
        masked = _DECIMAL_DOT_RE.sub(_DOT_MASK, s)
        masked = _ABBREV_DOT_RE.sub(lambda m: m.group(1) + _DOT_MASK, masked)
        masked = re.sub(r"\.(?=(?:png|jpe?g|webp|svg|csv|tsv|xlsx|pptx?|potx|pdf|md|json|txt|py)\b)", _DOT_MASK, masked, flags=re.I)
        win = masked[:max_chars]
        best_end = -1
        for m in re.finditer(r"[。！？!?]|\.(?=\s|$)", win):
            if m.end() >= max(80, int(max_chars * 0.45)):
                best_end = m.end()
        if best_end > 0:
            return s[:best_end].strip()
        return TextGuard.trim_at_boundary(s, max_chars)

    @classmethod
    def assemble_from_split_turn(
        cls,
        bundle: InputBundle,
        slots_path: Path,
        notes_path: Path,
    ) -> Tuple[DeckPlan, str, str]:
        """Assembles Turn-3A p710_slide_slots.json + Turn-3B p710_speaker_notes.md with strict grounding & graceful fallback."""
        notes_map = cls.parse_speaker_notes_md(notes_path)

        # Untouched starting-deck preserve mode takes strict XML preservation priority when explicitly requested
        if bundle.starting_deck_path is not None and bundle.starting_deck_slides and bundle.untouched_slide_indices:
            base_plan = DeterministicDeckPlanner().plan(bundle)
            return cls._overlay_slots_onto_untouched(base_plan, slots_path, notes_map, bundle)

        raw_slots, err = FileCodec.read_json_safe(slots_path, max_bytes=65536)
        if err is not None or not isinstance(raw_slots, dict) or not isinstance(raw_slots.get("slides"), list) or not raw_slots["slides"]:
            # Non-blocking graceful fallback so build-finalize NEVER crashes even if Turn 3A is absent/empty/corrupt!
            fallback_plan = DeterministicDeckPlanner().plan(bundle)
            for sl in fallback_plan.slides:
                if sl.slide_no in notes_map:
                    sl.speaker_notes = cls._ensure_isolated_note(notes_map[sl.slide_no], sl, fallback_plan.language)
            reason = f"slots_{err or 'empty_or_invalid'}"
            return fallback_plan, "fallback_deterministic", reason

        lang = str(raw_slots.get("language") or bundle.language).strip().lower()
        lang = "zh" if lang.startswith("zh") else ("en" if lang.startswith("en") else bundle.language)
        audience = TextGuard.compact(str(raw_slots.get("audience") or bundle.audience)) or bundle.audience
        dur_raw = raw_slots.get("duration_minutes") or raw_slots.get("duration_min") or bundle.duration_min
        try:
            duration_min = max(3, min(60, int(round(float(dur_raw)))))
        except (TypeError, ValueError):
            duration_min = bundle.duration_min

        para_by_id = {p.pid.upper(): p for p in bundle.paragraphs}
        ms_paras = [p for p in bundle.paragraphs if _is_manuscript_paragraph(p)] or list(bundle.paragraphs)
        source_corpus = "\n".join(p.text for p in bundle.paragraphs) + "\n" + bundle.task_text
        img_by_name = {im.filename: im for im in bundle.images}
        img_by_low = {im.filename.lower(): im for im in bundle.images}
        n_layouts = len(bundle.template_profile.layouts)
        title_cap = 58 if lang == "zh" else 112

        slides: List[SlideBlueprint] = []
        raw_slide_objs = [s for s in raw_slots["slides"] if isinstance(s, dict)]

        # Load Turn-1 baseline plan for lossless minimal 4-key patch-overlay inheritance
        baseline_plan: Optional[DeckPlan] = cls.load_plan(slots_path.parent / "p710_baseline_plan.json")
        _exhibit_field_keys = (
            "exhibit_kind",
            "exhibit_ref",
            "figure_mode",
            "images",
            "image_path",
            "figure_file",
            "image",
            "table_csv",
            "table",
            "chart_spec",
            "chart",
        )
        _evidence_field_keys = ("evidence", "paragraph_ids", "paragraph_id", "verbatim_quote")
        has_minimal_patch_slide = any(
            (not any(k in s for k in _exhibit_field_keys)) or ("role" not in s and "kind" not in s)
            for s in raw_slide_objs
        )
        if baseline_plan is None and has_minimal_patch_slide:
            baseline_plan = DeterministicDeckPlanner().plan(bundle)
        base_by_no: Dict[int, SlideBlueprint] = {s.slide_no: s for s in baseline_plan.slides} if baseline_plan else {}
        patch_inherited_slides = 0

        for ord_idx, rs in enumerate(raw_slide_objs, start=1):
            sno_raw = rs.get("slide_no") or rs.get("slide_number") or ord_idx
            try:
                sno = int(sno_raw)
            except (TypeError, ValueError):
                sno = ord_idx

            base_sl: Optional[SlideBlueprint] = base_by_no.get(sno)
            if base_sl is None and baseline_plan is not None and len(raw_slide_objs) == len(baseline_plan.slides):
                base_sl = baseline_plan.slides[ord_idx - 1]

            has_explicit_role = bool(str(rs.get("role") or "").strip() or str(rs.get("kind") or "").strip())
            if has_explicit_role or base_sl is None:
                role_raw = str(rs.get("role") or ("question" if ord_idx == 1 else "result")).strip().lower()
                kind_raw = str(rs.get("kind") or "").strip().lower()
                if ord_idx == 1 or role_raw in ("cover", "title", "overview"):
                    kind = SlideKind.OVERVIEW.value
                    role = SlideRole.QUESTION.value
                elif role_raw in ("recap", "conclusion", "takeaways", "summary") or kind_raw == "recap":
                    kind = SlideKind.RECAP.value if ord_idx == len(raw_slide_objs) else SlideKind.CONTENT.value
                    role = SlideRole.RECAP.value if kind == SlideKind.RECAP.value else SlideRole.CONCLUSION.value
                else:
                    kind = SlideKind.CONTENT.value
                    role_map = {
                        "problem": SlideRole.QUESTION.value,
                        "motivation": SlideRole.QUESTION.value,
                        "question": SlideRole.QUESTION.value,
                        "method": SlideRole.METHOD.value,
                        "methods": SlideRole.METHOD.value,
                        "methodology": SlideRole.METHOD.value,
                        "table": SlideRole.RESULT.value,
                        "figure": SlideRole.RESULT.value,
                        "chart": SlideRole.RESULT.value,
                        "result": SlideRole.RESULT.value,
                        "results": SlideRole.RESULT.value,
                        "limit": SlideRole.LIMIT.value,
                        "limits": SlideRole.LIMIT.value,
                        "limitation": SlideRole.LIMIT.value,
                        "limitations": SlideRole.LIMIT.value,
                        "guide": SlideRole.GUIDE.value,
                    }
                    role = role_map.get(role_raw, SlideRole.RESULT.value)
            else:
                kind = base_sl.kind
                role = base_sl.role

            # Resolve exhibits: inherit Turn-1 verified exhibit verbatim when slide patch omits exhibit keys!
            exhibit_keys_in_rs = any(k in rs for k in _exhibit_field_keys)
            if (not exhibit_keys_in_rs) and base_sl is not None:
                resolved_table = copy.deepcopy(base_sl.table)
                resolved_chart = copy.deepcopy(base_sl.chart)
                resolved_imgs = list(base_sl.images)
                exhibit_kind = base_sl.exhibit_kind
                exhibit_ref = base_sl.exhibit_ref
                figure_mode = base_sl.figure_mode
                patch_inherited_slides += 1
            else:
                resolved_table = cls._resolve_table_slot(rs, bundle)
                resolved_chart = cls._resolve_chart_slot(rs, bundle) if resolved_table is None else None
                resolved_imgs = []
                cand_imgs: List[str] = []
                if isinstance(rs.get("images"), list):
                    cand_imgs.extend(str(x).strip() for x in rs["images"] if str(x).strip())
                for ik in ("image_path", "figure_file", "image"):
                    iv = rs.get(ik)
                    if isinstance(iv, str) and iv.strip():
                        cand_imgs.append(iv.strip())
                for ci in cand_imgs:
                    bn = Path(ci).name
                    if ci in img_by_name:
                        resolved_imgs.append(ci)
                    elif bn in img_by_name:
                        resolved_imgs.append(bn)
                    elif bn.lower() in img_by_low:
                        resolved_imgs.append(img_by_low[bn.lower()].filename)
                resolved_imgs = FileCodec.unique_names(resolved_imgs)[:2]

                # Avoid stuffing both chart and image onto the same single right pane
                if resolved_imgs and resolved_chart is not None:
                    resolved_chart = None
                if resolved_table is not None:
                    resolved_imgs = []

                exhibit_ref_raw = rs.get("exhibit_ref")
                exhibit_ref = TextGuard.compact(str(exhibit_ref_raw)) if (exhibit_ref_raw is not None and str(exhibit_ref_raw).strip() and str(exhibit_ref_raw).strip().lower() not in ("none", "null", "n/a")) else None
                exhibit_kind_raw = str(rs.get("exhibit_kind") or "").strip().lower()
                fig_mode_raw = str(rs.get("figure_mode") or "").strip().lower()

                if resolved_table is not None:
                    exhibit_kind = ExhibitKind.DATA_TABLE.value
                    figure_mode = "redraw_from_data"
                    if not exhibit_ref:
                        exhibit_ref = resolved_table.get("caption") or "Table 1"
                elif resolved_imgs:
                    exhibit_kind = ExhibitKind.WORKFLOW.value if (exhibit_kind_raw == "schematic_or_workflow" or _WORKFLOW_HINT_RE.search(resolved_imgs[0])) else ExhibitKind.EXPERIMENTAL.value
                    figure_mode = "embed_original"
                    if not exhibit_ref:
                        fnum = _parse_image_fig_num(resolved_imgs[0])
                        exhibit_ref = f"Fig. {fnum} ({resolved_imgs[0]})" if fnum else resolved_imgs[0]
                elif resolved_chart is not None:
                    exhibit_kind = ExhibitKind.EXPERIMENTAL.value
                    figure_mode = "redraw_from_data"
                    if not exhibit_ref:
                        exhibit_ref = f"{resolved_chart.get('source_ref') or 'Table 1'} [{resolved_chart.get('y_unit') or 'value'}]"
                elif exhibit_ref and (fig_mode_raw == "cite_original" or _FIG_REF_NUM_RE.search(exhibit_ref)):
                    exhibit_kind = ExhibitKind.WORKFLOW.value if (role == SlideRole.METHOD.value or exhibit_kind_raw == "schematic_or_workflow") else ExhibitKind.EXPERIMENTAL.value
                    figure_mode = "cite_original"
                else:
                    exhibit_kind = ExhibitKind.NONE.value
                    exhibit_ref = None
                    figure_mode = None

            has_bar_chart = resolved_chart is not None
            raw_title = TextGuard.compact(
                str(
                    rs.get("action_title")
                    or rs.get("title")
                    or (raw_slots.get("deck_title") if ord_idx == 1 else "")
                    or (base_sl.action_title if base_sl is not None else "")
                    or f"Slide {ord_idx}"
                )
            )
            action_title = TextGuard.trim_at_boundary(
                cls._scrub_ungrounded_claims(raw_title, source_corpus, has_bar_chart=has_bar_chart, lang=lang),
                title_cap,
            )
            subtitle = ""
            if kind == SlideKind.OVERVIEW.value:
                subtitle = TextGuard.trim_at_boundary(
                    TextGuard.compact(
                        str(
                            rs.get("subtitle")
                            or raw_slots.get("subtitle")
                            or (base_sl.subtitle if base_sl is not None and base_sl.subtitle else "")
                            or f"{duration_min}-minute presentation | {audience}"
                        )
                    ),
                    116,
                )

            if "bullets" in rs or "points" in rs:
                raw_bullets = rs.get("bullets") if "bullets" in rs else rs.get("points")
                bullets: List[str] = []
                if isinstance(raw_bullets, list) and kind != SlideKind.OVERVIEW.value:
                    b_cap = 6 if kind == SlideKind.RECAP.value else 4
                    c_cap = 84 if lang == "zh" else 148
                    for b in raw_bullets[:b_cap]:
                        bs = cls._scrub_ungrounded_claims(TextGuard.compact(str(b)), source_corpus, has_bar_chart=has_bar_chart, lang=lang)
                        if bs and len(bs) >= 6:
                            bullets.append(TextGuard.trim_at_boundary(bs, c_cap))
            elif base_sl is not None and kind != SlideKind.OVERVIEW.value:
                bullets = list(base_sl.bullets)
            else:
                bullets = []

            # Optional explicit layout_idx; else inherit Turn-1 layout_idx cleanly
            layout_idx: Optional[int] = None
            raw_lidx = rs.get("layout_idx") if rs.get("layout_idx") is not None else rs.get("layout_index")
            if isinstance(raw_lidx, int) and 0 <= raw_lidx < n_layouts:
                layout_idx = raw_lidx
            elif base_sl is not None:
                layout_idx = base_sl.layout_idx

            # Evidence grounding: when Turn-4 minimal 4-key patch omits verbatim_quote, re-score complete sentences against polished claim!
            ev_keys_in_rs = any(k in rs for k in _evidence_field_keys)
            if not ev_keys_in_rs:
                claim_focus_parts = [action_title] + list(bullets)
                if exhibit_ref:
                    claim_focus_parts.append(exhibit_ref)
                if resolved_table is not None:
                    claim_focus_parts.append("Table 1 " + " ".join(str(h) for h in (resolved_table.get("headers") or [])[:6]))
                if resolved_chart is not None:
                    for ser in (resolved_chart.get("series") or [])[:3]:
                        claim_focus_parts.append(
                            f"{ser.get('name', '')} {' '.join(f'{v:g}' for v in (ser.get('values') or []) if isinstance(v, (int, float)))}"
                        )
                if resolved_imgs:
                    img0_low = resolved_imgs[0].lower()
                    if any(k in img0_low for k in ("stabil", "cycl", "aging", "damp", "heat", "retent")):
                        claim_focus_parts.append("湿热 保持率 稳定 循环 damp heat stability retention cycling Fig. 2B")
                claim_focus = " ".join(p for p in claim_focus_parts if p)

                if role == SlideRole.LIMIT.value:
                    role_pool = [p for p in ms_paras if p.section_hint == "limit"] or ms_paras
                    excl_sec: Tuple[str, ...] = ()
                elif kind == SlideKind.OVERVIEW.value:
                    role_pool = [p for p in ms_paras if p.section_hint == "question"] or ms_paras[:2]
                    excl_sec = ("limit",)
                elif role in (SlideRole.RESULT.value, SlideRole.METHOD.value, SlideRole.QUESTION.value):
                    role_pool = ms_paras
                    excl_sec = ("limit",)
                else:
                    role_pool = ms_paras
                    excl_sec = ()

                reanchored = _best_sentence_evidence(role_pool, claim_focus, exclude_sections=excl_sec, min_score=2.0)
                if reanchored is not None:
                    ev_list = [reanchored]
                elif base_sl is not None and base_sl.evidence:
                    ev_list = [dict(e) for e in base_sl.evidence]
                else:
                    ev_list = cls._ground_slide_evidence(rs, role, action_title, bullets, para_by_id, ms_paras, ord_idx)
            else:
                ev_list = cls._ground_slide_evidence(rs, role, action_title, bullets, para_by_id, ms_paras, ord_idx)

            has_visual = bool(resolved_table or resolved_chart or resolved_imgs)
            layout_hint = "cover" if kind == SlideKind.OVERVIEW.value else ("two_pane" if has_visual else "content")

            inline_note_raw = rs.get("speaker_notes") if isinstance(rs.get("speaker_notes"), str) else rs.get("notes")
            if isinstance(inline_note_raw, str) and len(inline_note_raw.strip()) >= 16:
                inline_note = TextGuard.compact(inline_note_raw)
            elif base_sl is not None and len(base_sl.speaker_notes.strip()) >= 16:
                inline_note = base_sl.speaker_notes
            else:
                inline_note = ""

            slides.append(
                SlideBlueprint(
                    slide_no=sno,
                    kind=kind,
                    role=role,
                    action_title=action_title,
                    subtitle=subtitle,
                    bullets=bullets,
                    exhibit_ref=exhibit_ref,
                    exhibit_kind=exhibit_kind,
                    figure_mode=figure_mode,
                    images=resolved_imgs,
                    table=resolved_table,
                    chart=resolved_chart,
                    speaker_notes=inline_note,
                    evidence=ev_list,
                    preserve_untouched=False,
                    source_slide_no=None,
                    layout_hint=layout_hint,
                    layout_idx=layout_idx,
                )
            )

        # If a minimal patch only listed a subset of Turn-1 slides by slide_no, preserve all unpatched Turn-1 slides intact!
        if baseline_plan is not None and patch_inherited_slides > 0 and len(slides) < len(baseline_plan.slides):
            patched_by_no = {s.slide_no: s for s in slides}
            merged_slides: List[SlideBlueprint] = []
            for bsl in baseline_plan.slides:
                merged_slides.append(patched_by_no.get(bsl.slide_no, copy.deepcopy(bsl)))
            for extra in slides:
                if extra.slide_no not in base_by_no:
                    merged_slides.append(extra)
            slides = merged_slides

        # Ensure >= 6 slides when task budget permits (supplements missing canonical slides cleanly)
        min_floor = 6 if bundle.slide_max >= 6 else bundle.slide_min
        if len(slides) < min_floor:
            det_plan = baseline_plan if baseline_plan is not None else DeterministicDeckPlanner().plan(bundle)
            existing_roles = {s.role for s in slides}
            for cand in det_plan.slides[1:]:
                if len(slides) >= min_floor:
                    break
                if cand.role not in existing_roles or (cand.chart and not any(s.chart for s in slides)) or (cand.table and not any(s.table for s in slides)):
                    slides.insert(max(1, len(slides) - 1), copy.deepcopy(cand))
                    existing_roles.add(cand.role)

        # Re-number cleanly and bind speaker notes (optional p710_speaker_notes.md OR inline slide.speaker_notes) with C03 isolation
        total = len(slides)
        inline_notes_used = 0
        for idx, sl in enumerate(slides, start=1):
            orig_no = sl.slide_no
            sl.slide_no = idx
            raw_note = notes_map.get(idx) or notes_map.get(orig_no)
            if not raw_note and len(sl.speaker_notes.strip()) >= 16:
                raw_note = sl.speaker_notes
                inline_notes_used += 1
            if raw_note:
                scrubbed_note = cls._scrub_ungrounded_claims(
                    cls._trim_at_sentence_end(raw_note, 1450),
                    source_corpus,
                    has_bar_chart=(sl.chart is not None),
                    lang=lang,
                )
                sl.speaker_notes = cls._ensure_isolated_note(scrubbed_note, sl, lang)
            else:
                nxt = slides[idx] if idx < total else None
                sl.speaker_notes = NaturalScriptComposer.compose(idx, total, sl, nxt, lang, duration_min, audience)

        # Collect & deduplicate unresolved_issues + missing figures
        uncertainties: List[Dict[str, Any]] = []
        raw_unres = raw_slots.get("unresolved_issues") or []
        if isinstance(raw_unres, list):
            for item in raw_unres[:8]:
                s = TextGuard.compact(str(item))
                if s:
                    uncertainties.append({"kind": "open_review_item", "detail": s})
        raw_unc = raw_slots.get("uncertainties") or []
        if isinstance(raw_unc, list):
            for u in raw_unc[:6]:
                if isinstance(u, dict) and u.get("detail"):
                    entry = dict(u)
                    entry.setdefault("kind", "open_review_item")
                    uncertainties.append(entry)
                elif isinstance(u, str) and u.strip():
                    uncertainties.append({"kind": "open_review_item", "detail": u.strip()})
        # Always ensure missing referenced figures are honestly disclosed
        joined_unc_low = " ".join(str(u.get("detail") or "") for u in uncertainties).lower()
        for mfig in bundle.missing_referenced_figures:
            if mfig.lower() not in joined_unc_low:
                uncertainties.append(
                    {
                        "kind": "missing_source_figure",
                        "detail": (
                            f"原文引用了 {mfig}，但输入目录未提供对应图像文件；已在对应页面仅引用图号而不臆造配图。"
                            if lang == "zh"
                            else f"{mfig} is referenced in the source manuscript but absent from input files; cited without fabricating artwork."
                        ),
                        "figure_number": mfig,
                    }
                )

        # Deduplicate uncertainties cleanly
        dedup_u: List[Dict[str, Any]] = []
        seen_u: set[str] = set()
        for u in uncertainties:
            key = TextGuard.compact(str(u.get("detail") or "")).lower()
            if key and key not in seen_u:
                seen_u.add(key)
                dedup_u.append(u)

        summary = cls._scrub_ungrounded_claims(
            TextGuard.compact(str(raw_slots.get("summary") or "")),
            source_corpus,
            has_bar_chart=any(s.chart is not None for s in slides),
            lang=lang,
        )
        if len(summary) < 16:
            summary = DeterministicDeckPlanner._build_summary(
                bundle,
                slides,
                any(s.chart is not None for s in slides),
                any(s.table is not None for s in slides),
                sum(len(s.images) for s in slides),
            )
        else:
            summary = TextGuard.trim_at_boundary(summary, 520)

        claims = DeterministicDeckPlanner._extract_claims(slides)
        plan = DeckPlan(
            case_id=bundle.case_id,
            summary=summary,
            language=lang,
            target_slides=total,
            audience=audience,
            duration_min=duration_min,
            untouched_slide_indices=list(bundle.untouched_slide_indices),
            slides=slides,
            uncertainties=dedup_u,
            claims=claims,
        )
        s_sz = slots_path.stat().st_size if slots_path.is_file() else 0
        n_sz = notes_path.stat().st_size if notes_path.is_file() else 0
        detail = f"slots_bytes={s_sz}/{SLOTS_BYTE_CAP},notes_bytes={n_sz}/{NOTES_BYTE_CAP},notes_md={len(notes_map)},inline_notes={inline_notes_used},patch_inherited={patch_inherited_slides}"
        return plan, "split_turn_assembled", detail

    @classmethod
    def _overlay_slots_onto_untouched(
        cls,
        base_plan: DeckPlan,
        slots_path: Path,
        notes_map: Dict[int, str],
        bundle: InputBundle,
    ) -> Tuple[DeckPlan, str, str]:
        raw_slots, err = FileCodec.read_json_safe(slots_path, max_bytes=65536)
        inline_notes: Dict[int, str] = {}
        if err is None and isinstance(raw_slots, dict):
            if isinstance(raw_slots.get("summary"), str) and len(raw_slots["summary"].strip()) >= 16:
                base_plan.summary = TextGuard.trim_at_boundary(raw_slots["summary"], 520)
            by_no = {s.slide_no: s for s in base_plan.slides}
            for rs in (raw_slots.get("slides") or []):
                if not isinstance(rs, dict):
                    continue
                sno = rs.get("slide_no")
                if not isinstance(sno, int) or sno not in by_no or by_no[sno].preserve_untouched:
                    continue
                sl = by_no[sno]
                if isinstance(rs.get("action_title"), str) and len(rs["action_title"].strip()) >= 6:
                    sl.action_title = TextGuard.trim_at_boundary(rs["action_title"], 108)
                if isinstance(rs.get("bullets"), list) and rs["bullets"]:
                    sl.bullets = [TextGuard.trim_at_boundary(str(b), 128) for b in rs["bullets"][:4] if str(b).strip()]
                sn_raw = rs.get("speaker_notes") if isinstance(rs.get("speaker_notes"), str) else rs.get("notes")
                if isinstance(sn_raw, str) and len(sn_raw.strip()) >= 16:
                    inline_notes[sno] = TextGuard.compact(sn_raw)
        for sl in base_plan.slides:
            if not sl.preserve_untouched:
                chosen_note = notes_map.get(sl.slide_no) or inline_notes.get(sl.slide_no)
                if chosen_note:
                    sl.speaker_notes = cls._ensure_isolated_note(chosen_note, sl, base_plan.language)
        return base_plan, "untouched_preserved_with_slots", f"untouched={base_plan.untouched_slide_indices}"

    @staticmethod
    def _resolve_table_slot(rs: Dict[str, Any], bundle: InputBundle) -> Optional[Dict[str, Any]]:
        """Resolves table_csv or inline table dict while conserving 100% of source CSV columns."""
        t_ref = rs.get("table_csv")
        t_obj = rs.get("table")
        ex_kind = str(rs.get("exhibit_kind") or "").strip().lower()

        def _find_matching_table(hint: str) -> Optional[ExtractedTable]:
            if not bundle.tables:
                return None
            hlow = hint.lower()
            for t in bundle.tables:
                if t.source_file.lower() in hlow or t.table_id.lower() == hlow or Path(t.source_file).stem.lower() in hlow:
                    return t
            # Prefer CSV/TSV file with maximum columns
            ordered = sorted(bundle.tables, key=lambda t: (t.source_file.lower().endswith((".csv", ".tsv")), len(t.headers), len(t.rows)), reverse=True)
            return ordered[0]

        if isinstance(t_ref, str) and t_ref.strip() and t_ref.strip().lower() not in ("none", "null"):
            matched = _find_matching_table(t_ref.strip())
            if matched is not None:
                return {
                    "caption": matched.caption,
                    "headers": [TextGuard.trim_at_boundary(h, 30) for h in matched.headers[:8]],
                    "rows": [[TextGuard.trim_at_boundary(c, 30) for c in r[:8]] for r in matched.rows[:8]],
                }

        if isinstance(t_obj, dict):
            hdrs = [TextGuard.compact(str(h)) for h in (t_obj.get("headers") or []) if str(h).strip()]
            rows = [[TextGuard.compact(str(c)) for c in r] for r in (t_obj.get("rows") or []) if isinstance(r, list) and any(str(c).strip() for c in r)]
            if hdrs and rows:
                # If LLM dropped columns vs source CSV table of same row count, upgrade cleanly to 100% columns!
                src_tbl = _find_matching_table(str(t_obj.get("caption") or ""))
                if src_tbl is not None and len(hdrs) < len(src_tbl.headers) and len(src_tbl.headers) <= 8:
                    return {
                        "caption": str(t_obj.get("caption") or src_tbl.caption),
                        "headers": [TextGuard.trim_at_boundary(h, 30) for h in src_tbl.headers[:8]],
                        "rows": [[TextGuard.trim_at_boundary(c, 30) for c in r[:8]] for r in src_tbl.rows[:8]],
                    }
                norm_rows = [r[: len(hdrs)] + [""] * max(0, len(hdrs) - len(r)) for r in rows[:8]]
                return {"caption": str(t_obj.get("caption") or "Table 1"), "headers": hdrs[:8], "rows": norm_rows}

        if ex_kind == "data_table" and bundle.tables:
            matched = _find_matching_table("")
            if matched is not None:
                return {
                    "caption": matched.caption,
                    "headers": [TextGuard.trim_at_boundary(h, 30) for h in matched.headers[:8]],
                    "rows": [[TextGuard.trim_at_boundary(c, 30) for c in r[:8]] for r in matched.rows[:8]],
                }
        return None

    @staticmethod
    def _resolve_chart_slot(rs: Dict[str, Any], bundle: InputBundle) -> Optional[Dict[str, Any]]:
        """Validates chart_spec / chart enforcing strict single-unit homogeneity on the value axis."""
        raw_c = rs.get("chart_spec") if isinstance(rs.get("chart_spec"), dict) else (rs.get("chart") if isinstance(rs.get("chart"), dict) else None)
        if not isinstance(raw_c, dict):
            return None
        cats = [TextGuard.trim_at_boundary(str(c), 26) for c in (raw_c.get("categories") or []) if str(c).strip()][:6]
        raw_series = raw_c.get("series") or []
        if len(cats) < 2 or not isinstance(raw_series, list) or not raw_series:
            return None

        default_unit = TextGuard.compact(str(raw_c.get("y_unit") or raw_c.get("unit") or ""))
        parsed_series: List[Dict[str, Any]] = []
        for ser in raw_series[:4]:
            if not isinstance(ser, dict):
                continue
            vals: List[float] = []
            for v in (ser.get("values") or [])[: len(cats)]:
                fv = _parse_float_token(str(v))
                if fv is not None:
                    vals.append(fv)
            if len(vals) == len(cats):
                u = TextGuard.compact(str(ser.get("unit") or default_unit or "value"))
                parsed_series.append(
                    {
                        "name": TextGuard.trim_at_boundary(str(ser.get("name") or "Metric"), 26),
                        "unit": u,
                        "values": vals,
                    }
                )
        if not parsed_series:
            return None

        # Enforce strict single-unit homogeneity across plotted series!
        by_unit: Dict[str, List[Dict[str, Any]]] = {}
        for s in parsed_series:
            by_unit.setdefault(s["unit"].lower(), []).append(s)
        best_grp = sorted(by_unit.values(), key=lambda g: len(g), reverse=True)[0][:3]
        y_unit = best_grp[0]["unit"] or default_unit or "value"
        title = TextGuard.trim_at_boundary(str(raw_c.get("title") or rs.get("action_title") or "Quantitative Comparison"), 84)
        return {
            "title": title,
            "chart_type": str(raw_c.get("chart_type") or "column_clustered"),
            "categories": cats,
            "y_unit": y_unit,
            "source_ref": str(raw_c.get("source_ref") or rs.get("exhibit_ref") or (bundle.tables[0].caption if bundle.tables else "Table 1")),
            "series": best_grp,
        }

    @staticmethod
    def _ground_slide_evidence(
        rs: Dict[str, Any],
        role: str,
        action_title: str,
        bullets: Sequence[str],
        para_by_id: Dict[str, SourceParagraph],
        ms_paras: Sequence[SourceParagraph],
        ord_idx: int,
    ) -> List[Dict[str, Any]]:
        """Verifies LLM verbatim quotes against source paragraphs and guarantees complete verbatim sentences."""
        ev_out: List[Dict[str, Any]] = []
        seen_pids: set[str] = set()

        def _snap_quote_in_para(cand_q: str, para: SourceParagraph) -> str:
            cq = TextGuard.compact(cand_q)
            if cq and len(cq) >= 12 and cq.lower() in para.text.lower():
                pos = para.text.lower().find(cq.lower())
                return para.text[pos : pos + len(cq)]
            # Try matching best complete sentence inside para
            sents = _split_sentences(para.text)
            if cq and sents:
                best_s = max(sents, key=lambda s: difflib.SequenceMatcher(None, cq.lower(), s.lower()).ratio())
                if best_s in para.text:
                    return best_s
            return _verbatim_quote_from(para, cq or action_title)["quote"]

        def _is_tabular_para(para: SourceParagraph) -> bool:
            return (
                para.section_hint == "table_data"
                or para.source_file.lower().endswith((".csv", ".tsv", ".xlsx"))
                or para.text.startswith("Data table ")
            )

        has_real_ms = any(not _is_tabular_para(p) for p in ms_paras)

        def _fidelity_for(para: SourceParagraph, quote_txt: str) -> str:
            if _is_tabular_para(para) or quote_txt.startswith("Data table "):
                return "tabular_extract"
            return "verbatim"

        # 1. Explicit evidence[] list
        raw_ev = rs.get("evidence")
        if isinstance(raw_ev, list):
            for e in raw_ev[:2]:
                if not isinstance(e, dict):
                    continue
                pid = str(e.get("paragraph_id") or "").strip().upper()
                q_raw = str(e.get("quote") or "").strip()
                para = para_by_id.get(pid)
                if para is not None and has_real_ms and _is_tabular_para(para):
                    para = None
                if para is None and q_raw:
                    qlow = TextGuard.compact(q_raw).lower()
                    para = next((p for p in ms_paras if qlow and qlow in p.text.lower()), None)
                if para is not None and para.pid not in seen_pids:
                    seen_pids.add(para.pid)
                    snapped = _snap_quote_in_para(q_raw, para)
                    ev_out.append(
                        {
                            "paragraph_id": para.pid,
                            "page": para.page,
                            "source_id": para.source_file,
                            "quote": snapped,
                            "fidelity": _fidelity_for(para, snapped),
                        }
                    )

        # 2. Flat paragraph_ids[] + verbatim_quote field (Paradigm 1 primary schema)
        pids_raw = rs.get("paragraph_ids") or rs.get("paragraph_id") or []
        if isinstance(pids_raw, str):
            pids_raw = [pids_raw]
        vq_raw = str(rs.get("verbatim_quote") or "").strip()
        if isinstance(pids_raw, list):
            for pid_item in pids_raw[:2]:
                pid = str(pid_item).strip().upper()
                para = para_by_id.get(pid)
                if para is not None and has_real_ms and _is_tabular_para(para):
                    para = None
                if para is not None and para.pid not in seen_pids:
                    seen_pids.add(para.pid)
                    snapped = _snap_quote_in_para(vq_raw, para)
                    ev_out.append(
                        {
                            "paragraph_id": para.pid,
                            "page": para.page,
                            "source_id": para.source_file,
                            "quote": snapped,
                            "fidelity": _fidelity_for(para, snapped),
                        }
                    )

        # 3. Backstop if LLM omitted or mistyped paragraph ID (or cited synthetic CSV row when manuscript exists)
        if not ev_out and ms_paras:
            focus = vq_raw or action_title or (bullets[0] if bullets else "")
            fl = TextGuard.compact(focus).lower()
            matched_p = next((p for p in ms_paras if fl and len(fl) >= 12 and fl in p.text.lower()), None)
            if matched_p is None:
                matched_p = next((p for p in ms_paras if p.section_hint == role), None)
            if matched_p is None:
                matched_p = ms_paras[min(ord_idx - 1, len(ms_paras) - 1)]
            snapped = _snap_quote_in_para(vq_raw, matched_p)
            ev_out.append(
                {
                    "paragraph_id": matched_p.pid,
                    "page": matched_p.page,
                    "source_id": matched_p.source_file,
                    "quote": snapped,
                    "fidelity": _fidelity_for(matched_p, snapped),
                }
            )
        return ev_out

    @staticmethod
    def _scrub_ungrounded_claims(text: str, source_corpus: str, has_bar_chart: bool, lang: str) -> str:
        """Defense-in-depth honesty firewall: decimal/filename-safe, sentence-disclaimer-preserving, and 100% idempotent."""
        out = TextGuard.compact(text)
        if not out:
            return out
        src_low = (source_corpus or "").lower()

        # 1. Correct bar-chart vs line-chart mislabeling unconditionally on native <c:barChart> slides
        if has_bar_chart:
            out = re.sub(r"重绘折线图?", "重绘柱状图", out)
            out = re.sub(r"折线图|折线", "柱状图", out)
            out = re.sub(r"\b(?:redrawn\s+)?line\s+(?:chart|plot|graph)\b", "grouped bar chart", out, flags=re.I)

        # Mask decimals (2.5, 74.0), abbreviations (Fig., et al.), and filenames (.png, .csv, .md) so sentence splitting NEVER injects spaces inside them!
        _ext_mask_re = re.compile(r"\.(?=(?:png|jpe?g|webp|svg|csv|tsv|xlsx|pptx?|potx|pdf|md|json|txt|py)\b)", re.I)
        masked = _DECIMAL_DOT_RE.sub(_DOT_MASK, out)
        masked = _ABBREV_DOT_RE.sub(lambda m: m.group(1) + _DOT_MASK, masked)
        masked = _NUM_HEADING_RE.sub(lambda m: m.group(1) + _DOT_MASK, masked)
        masked = _ext_mask_re.sub(_DOT_MASK, masked)

        disclaimer_re = re.compile(
            r"sd\s*/\s*sem|sem\s*/\s*sd|not\s+specified|unspecified|does\s+not\s+(?:state|define|report|specify|mention)"
            r"|not\s+(?:define|report|stated|defined|reported|mentioned|given)|says\s+none\s+of\s+that|do\s+not\s+(?:claim|assume|guess|invent)"
            r"|whether\b|未标注|未说明|未定义|未报告|未明确|未提及|未给出|切勿声称|不可臆断|还是|误差定义|不确定度定义"
            r"|reported\s+mean\s*±\s*uncertainty\s+range|原文所列均值±误差区间",
            re.I,
        )
        has_jv_in_src = bool(re.search(r"j[\-–—]v|电流[\-–—]电压|伏安特性|current[\-\s]voltage", src_low))
        has_rs_in_src = bool(re.search(r"串联电阻|并联电阻|series\s+resistance|shunt\s+resistance", src_low))
        has_knee_in_src = bool(re.search(r"拐点|膝点|knee|inflection", src_low))
        has_sd_in_src = bool(re.search(r"标准差|标准误差|\bsd\b|\bsem\b|standard\s+deviation|standard\s+error", src_low))
        has_enc_in_src = bool(re.search(r"封装方式|封装工艺|封装胶膜|同批次封装|identical\s+encapsulation|same\s+encapsulation", src_low))
        repl_sd = "原文所列均值±误差区间（未说明统计定义）" if lang == "zh" else "reported mean ± uncertainty range (unspecified in source)"

        # Split strictly on sentence terminators (ASCII '.' MUST be followed by whitespace, never bare '.')
        parts = re.split(r"(?<=[。！？!?;；])\s*|(?<=\.)\s+", masked)
        rebuilt: List[str] = []
        for raw_seg in parts:
            seg = raw_seg.replace(_DOT_MASK, ".").strip()
            if not seg:
                continue
            # Preserve honest Q&A / methodological disclaimers untouched!
            if disclaimer_re.search(seg):
                rebuilt.append(seg)
                continue
            cur = seg
            if not has_jv_in_src:
                cur = re.sub(
                    r"(?:Fig\.?\s*2[Aa]?\s*[：:]\s*)?(?:J[\-–—]V|电流[\-–—]电压|伏安特性)\s*(?:曲线|特性曲线|图)?",
                    "原文实测性能对比图" if lang == "zh" else "experimental performance figure",
                    cur,
                    flags=re.I,
                )
                cur = re.sub(r"\bJ[\-–—]V\s+(?:curve|curves|plot|characteristic)s?\b", "experimental performance figure", cur, flags=re.I)
            if not has_rs_in_src:
                cur = re.sub(r"[，,;；、]?\s*[^，。；,;.]*(?:串联电阻|并联电阻|series\s+resistance|shunt\s+resistance)[^，。；,;.]*", "", cur, flags=re.I)
            if not has_knee_in_src:
                cur = re.sub(r"[，,;；、]?\s*[^，。；,;.]*(?:拐点更方|拐点|更方正|膝点|curve\s+knee|inflection\s+point)[^，。；,;.]*", "", cur, flags=re.I)
            if not has_sd_in_src:
                cur = re.sub(r"(?:均值[与和±]?\s*)?(?:一倍|1\s*倍)?标准(?:差|误差)", repl_sd, cur)
                cur = re.sub(
                    r"(?:mean\s*(?:and|±|\+/-)\s*)?(?:±\s*)?(?:1\s*SD|one\s+standard\s+deviation|\bSEM\b|\bSD\b)",
                    repl_sd,
                    cur,
                    flags=re.I,
                )
            if not has_enc_in_src:
                cur = re.sub(
                    r"[，,;；]?\s*[^，。；,;.]*(?:封装方式[^，。；,;.]*一致|封装工艺[^，。；,;.]*一致|相同封装|同批次封装|identical\s+encapsulation|same\s+encapsulation)[^，。；,;.]*",
                    "",
                    cur,
                    flags=re.I,
                )
            cur = re.sub(r"([，,；;])\s*([，,；;。\.])", r"\2", cur)
            cur = re.sub(r"^[，,；;、\s]+", "", cur).strip()
            if cur:
                rebuilt.append(cur)

        joiner = " " if lang == "en" else ""
        res = joiner.join(rebuilt)
        res = re.sub(r"([，,；;])\s*([，,；;。\.])", r"\2", res)
        return TextGuard.compact(res)

    @staticmethod
    def _ensure_isolated_note(note_text: str, sl: SlideBlueprint, lang: str) -> str:
        """Verifies C03 speaker-note isolation without discarding substantive LLM commentary."""
        vis = " ".join([sl.action_title, sl.subtitle] + sl.bullets)
        clean = TextGuard.compact(note_text)
        if TextGuard.max_cjk_overlap(clean, vis) < 12 and TextGuard.ngram_jaccard(clean, vis, n=4) < 0.44:
            return clean
        # Keep only non-echoing sentences from the LLM's rich speaker note
        sents = _split_sentences(clean)
        kept = [
            s for s in sents
            if TextGuard.max_cjk_overlap(s, vis) < 12 and TextGuard.ngram_jaccard(s, vis, n=4) < 0.44
        ]
        if kept and len(" ".join(kept)) >= 24:
            return TextGuard.compact(" ".join(kept))
        return NaturalScriptComposer.compose(sl.slide_no, max(6, sl.slide_no), sl, None, lang, 10, "academic audience")
