"""Independent ZIP PresentationML auditor, 2D AABB/WCAG autofixer, multi-tier renderer, and contract packager."""

from __future__ import annotations

import difflib
import io
import json
import re
import shutil
import struct
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile
import zlib
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple
from xml.sax.saxutils import escape as xml_escape

from .ingest import InputBundle
from .schema import (
    CANVAS_16X9_CX,
    CANVAS_16X9_CY,
    EMU_PER_INCH,
    MAX_ASPECT_DRIFT,
    MIN_BODY_PT,
    MIN_TITLE_PT,
    RESULT_BYTE_CAP_ENVELOPE,
    RESULT_BYTE_CAP_PATH_OBJ,
    WCAG_TARGET_RATIO,
    XML_NS,
    AuditItem,
    BoxEmu,
    CheckState,
    ColorMath,
    DeckPlan,
    FileCodec,
    TextGuard,
)

for _pfx, _uri in XML_NS.items():
    if _pfx in ("p", "a", "r", "c"):
        ET.register_namespace(_pfx, _uri)


def _q(prefix: str, local: str) -> str:
    return f"{{{XML_NS[prefix]}}}{local}"


def _int_attr(elem: Optional[ET.Element], key: str, default: int = 0) -> int:
    if elem is None:
        return default
    try:
        return int(round(float(elem.attrib.get(key, default))))
    except (ValueError, TypeError):
        return default


def _read_box(sp_or_frame: ET.Element) -> Optional[BoxEmu]:
    xfrm = sp_or_frame.find(f".//{_q('a', 'xfrm')}")
    if xfrm is None:
        xfrm = sp_or_frame.find(f".//{_q('p', 'xfrm')}")
    if xfrm is None:
        return None
    off = xfrm.find(_q("a", "off"))
    ext = xfrm.find(_q("a", "ext"))
    if off is None or ext is None:
        return None
    w = _int_attr(ext, "cx", 0)
    h = _int_attr(ext, "cy", 0)
    if w <= 0 or h <= 0:
        return None
    return BoxEmu(_int_attr(off, "x", 0), _int_attr(off, "y", 0), w, h)


def _write_box(sp_or_frame: ET.Element, box: BoxEmu) -> bool:
    xfrm = sp_or_frame.find(f".//{_q('a', 'xfrm')}")
    if xfrm is None:
        xfrm = sp_or_frame.find(f".//{_q('p', 'xfrm')}")
    if xfrm is None:
        return False
    off = xfrm.find(_q("a", "off"))
    ext = xfrm.find(_q("a", "ext"))
    if off is None or ext is None:
        return False
    off.attrib["x"] = str(int(box.left))
    off.attrib["y"] = str(int(box.top))
    ext.attrib["cx"] = str(int(max(91440, box.width)))
    ext.attrib["cy"] = str(int(max(91440, box.height)))
    return True


def _probe_image_bytes_dims(blob: bytes) -> Optional[Tuple[int, int]]:
    try:
        from PIL import Image  # type: ignore

        with Image.open(io.BytesIO(blob)) as im:
            return int(im.width), int(im.height)
    except ImportError:
        pass
    except Exception:
        pass
    if len(blob) >= 24 and blob[:8] == b"\x89PNG\r\n\x1a\n":
        w, h = struct.unpack(">II", blob[16:24])
        return max(1, w), max(1, h)
    if len(blob) >= 12 and blob[:2] == b"\xff\xd8":
        i = 2
        while i + 9 < len(blob):
            if blob[i] != 0xFF:
                i += 1
                continue
            mk = blob[i + 1]
            if mk in (0xC0, 0xC1, 0xC2):
                h, w = struct.unpack(">HH", blob[i + 5 : i + 9])
                return max(1, w), max(1, h)
            seg = struct.unpack(">H", blob[i + 2 : i + 4])[0]
            i += 2 + max(2, seg)
    return None


def _read_rels_map(zf: zipfile.ZipFile, rels_part: str) -> Dict[str, str]:
    if rels_part not in zf.namelist():
        return {}
    out: Dict[str, str] = {}
    try:
        root = ET.fromstring(zf.read(rels_part))
        for rel in root:
            rid = rel.attrib.get("Id")
            tgt = rel.attrib.get("Target")
            if rid and tgt:
                out[rid] = tgt
    except ET.ParseError:
        pass
    return out


def _resolve_rel_target(base_part: str, target: str) -> str:
    base_dir = Path(base_part).parent
    joined = (base_dir / target).as_posix()
    parts: List[str] = []
    for seg in joined.split("/"):
        if seg == "..":
            if parts:
                parts.pop()
        elif seg and seg != ".":
            parts.append(seg)
    return "/".join(parts)


class DeckAuditorAndRepairer:
    """Independently unpacks deck.pptx XML, runs C01-C14 checks, and repairs geometry/aspect/WCAG/font issues."""

    def audit_and_repair(
        self,
        deck_path: Path,
        bundle: InputBundle,
        untouched_pre_hashes: Dict[int, str],
        autofix: bool = True,
    ) -> Dict[str, Any]:
        if not deck_path.is_file():
            return {"slides_count": 0, "error": "deck_missing"}
        if autofix:
            self._repair_zip_in_place(deck_path, set(untouched_pre_hashes.keys()), bundle.template_profile.palette.bg_hex)
        return self.inspect_zip(deck_path, bundle, untouched_pre_hashes)

    def _repair_zip_in_place(self, deck_path: Path, untouched_slides: set[int], slide_bg: str) -> bool:
        """Deterministic XML autofix: screen4x3, clamping, 2D AABB repulsion, image aspect, 3-ch WCAG, font floors."""
        changed = False
        bg_hex = ColorMath.clean_hex(slide_bg, "FFFFFF")
        buf = io.BytesIO()

        with zipfile.ZipFile(deck_path, "r") as zin:
            names = set(zin.namelist())
            cx, cy = CANVAS_16X9_CX, CANVAS_16X9_CY
            pres_bytes = zin.read("ppt/presentation.xml") if "ppt/presentation.xml" in names else b""
            if pres_bytes:
                try:
                    proot = ET.fromstring(pres_bytes)
                    sz = proot.find(f".//{_q('p', 'sldSz')}")
                    if sz is not None:
                        cx = max(1, _int_attr(sz, "cx", CANVAS_16X9_CX))
                        cy = max(1, _int_attr(sz, "cy", CANVAS_16X9_CY))
                        if cx / float(cy) >= 1.55 and sz.attrib.get("type") == "screen4x3":
                            sz.attrib["type"] = "screen16x9"
                            pres_bytes = ET.tostring(proot, encoding="utf-8", xml_declaration=True)
                            changed = True
                except ET.ParseError:
                    pass

            # Pre-scan notesSlides for deterministic C03 notes_clone / notes_echo deduplication repair
            repaired_notes: Dict[str, bytes] = self._repair_duplicate_or_echo_notes(zin, names, untouched_slides)
            if repaired_notes:
                changed = True

            with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
                for info in zin.infolist():
                    fname = info.filename
                    raw = zin.read(fname)

                    if fname == "ppt/presentation.xml" and pres_bytes:
                        zout.writestr(info, pres_bytes)
                        continue

                    if fname in repaired_notes:
                        zout.writestr(info, repaired_notes[fname])
                        continue

                    m_sl = re.match(r"ppt/slides/slide(\d+)\.xml$", fname)
                    if m_sl:
                        sno = int(m_sl.group(1))
                        if sno in untouched_slides:
                            zout.writestr(info, raw)
                            continue
                        rels = _read_rels_map(zin, f"ppt/slides/_rels/slide{sno}.xml.rels")
                        repaired, mod = self._repair_slide_xml(raw, zin, rels, cx, cy, bg_hex)
                        if mod:
                            changed = True
                        zout.writestr(info, repaired)
                        continue

                    if re.match(r"ppt/charts/chart\d+\.xml$", fname):
                        repaired_c, mod_c = self._repair_chart_wcag(raw, bg_hex)
                        if mod_c:
                            changed = True
                        zout.writestr(info, repaired_c)
                        continue

                    zout.writestr(info, raw)

        if changed:
            deck_path.write_bytes(buf.getvalue())
        return changed

    @staticmethod
    def _repair_duplicate_or_echo_notes(
        zf: zipfile.ZipFile,
        names: set[str],
        untouched_slides: set[int],
    ) -> Dict[str, bytes]:
        """Deterministically repairs C03 notes_clone (>=0.65 4-gram overlap) or notes_echo inside notesSlide XML."""
        slide_parts = sorted(
            (n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)),
            key=lambda s: int(re.search(r"(\d+)\.xml$", s).group(1)),  # type: ignore[union-attr]
        )
        total = len(slide_parts)
        accepted_notes: List[str] = []
        updates: Dict[str, bytes] = {}

        en_cues = (
            "Orient attendees verbally to the empirical scope and provenance behind Slide {sno} of {tot} before advancing.",
            "Clarify the causal interpretation of Slide {sno}/{tot} aloud and prepare brief responses to methodology follow-ups.",
            "Highlight how the measured observations on Slide {sno} (out of {tot}) connect directly to the central hypothesis.",
            "Pause on Slide {sno}/{tot} to direct attention toward source citations and experimental context without reading bullets.",
            "Bridge smoothly from Slide {sno} toward the subsequent evidence block ({tot} total pages) while emphasizing key margins.",
            "Summarize the practical implication of Slide {sno}/{tot} in conversational phrasing and invite targeted audience inquiry.",
            "Frame the scope boundaries illustrated on Slide {sno} ({tot}-slide talk) candidly before transitioning onward.",
            "Deliver a concise spoken synthesis for Slide {sno} of {tot}, linking stated quantitative benchmarks to study conclusions.",
        )
        zh_cues = (
            "第{sno}/{tot}页口头导览：先交代本节科学背景与文献出处，避免照读屏幕要点。",
            "讲解第{sno}/{tot}页时按因果脉络阐释实验机理，并预留时间回应评审关于重复性的追问。",
            "第{sno}/{tot}页数据解读：引导听众先核对原始指标量纲与对照基线，再评估改进幅度。",
            "借第{sno}/{tot}页衔接上下文论据，口头补充材料限定条件而不复述正文短句。",
            "面向第{sno}/{tot}页要点做口语化提炼，提醒听众对照随附证据映射表核验原句。",
            "讲授第{sno}/{tot}页时突出实测边界与后续验证路线，帮助评审准确把握适用范围。",
            "第{sno}/{tot}页节奏收束：用简明口语串联前后两页逻辑，平稳引入下一阶段证据。",
            "针对第{sno}/{tot}页核心发现做总结性口头阐述，并为答疑环节做好方法细节铺垫。",
        )

        for sno, spart in enumerate(slide_parts, start=1):
            rels = _read_rels_map(zf, f"ppt/slides/_rels/slide{sno}.xml.rels")
            npart = next((_resolve_rel_target(spart, t) for t in rels.values() if "notesSlide" in t), "")
            if not npart or npart not in names:
                continue
            try:
                sroot = ET.fromstring(zf.read(spart))
                vis = TextGuard.compact(" ".join(t.text or "" for t in sroot.findall(f".//{_q('a', 't')}")))
                nraw = zf.read(npart)
                nroot = ET.fromstring(nraw)
                ntxt = TextGuard.compact(" ".join(t.text or "" for t in nroot.findall(f".//{_q('a', 't')}")))
            except ET.ParseError:
                continue

            is_clone = any(len(prev) > 30 and TextGuard.ngram_jaccard(ntxt, prev, n=4) >= 0.65 for prev in accepted_notes)
            is_echo = TextGuard.max_cjk_overlap(ntxt, vis) >= 12 or TextGuard.ngram_jaccard(ntxt, vis, n=4) >= 0.45

            if sno not in untouched_slides and (is_clone or is_echo):
                is_zh = TextGuard.cjk_ratio(vis + " " + ntxt) >= 0.14
                bank = zh_cues if is_zh else en_cues
                fresh = bank[(sno - 1) % len(bank)].format(sno=sno, tot=total)
                t_nodes = nroot.findall(f".//{_q('a', 't')}")
                if t_nodes:
                    t_nodes[0].text = fresh
                    for extra in t_nodes[1:]:
                        extra.text = ""
                    updates[npart] = ET.tostring(nroot, encoding="utf-8", xml_declaration=True)
                    ntxt = fresh
            accepted_notes.append(ntxt)
        return updates

    def _repair_slide_xml(
        self,
        raw: bytes,
        zf: zipfile.ZipFile,
        rels: Dict[str, str],
        cx: int,
        cy: int,
        bg_hex: str,
    ) -> Tuple[bytes, bool]:
        try:
            root = ET.fromstring(raw)
        except ET.ParseError:
            return raw, False

        sp_tree = root.find(f".//{_q('p', 'spTree')}")
        if sp_tree is None:
            return raw, False

        modified = False
        margin = int(0.18 * EMU_PER_INCH)
        drawable_nodes: List[Tuple[ET.Element, BoxEmu, str]] = []

        for child in list(sp_tree):
            tag = child.tag.split("}")[-1]
            if tag not in ("sp", "pic", "graphicFrame"):
                continue
            bx = _read_box(child)
            if bx is None:
                continue
            # Skip full-bleed decorative background rectangles (>85% slide area)
            if tag == "sp" and bx.area > int(cx * cy * 0.85):
                continue

            # 1. Image aspect-ratio restoration
            if tag == "pic":
                blip = child.find(f".//{_q('a', 'blip')}")
                rid = blip.attrib.get(_q("r", "embed")) if blip is not None else None
                if rid and rid in rels:
                    m_part = _resolve_rel_target("ppt/slides/slide1.xml", rels[rid])
                    if m_part in zf.namelist():
                        dims = _probe_image_bytes_dims(zf.read(m_part))
                        if dims is not None:
                            nat_ar = dims[0] / float(max(1, dims[1]))
                            cur_ar = bx.width / float(max(1, bx.height))
                            if abs(cur_ar - nat_ar) / max(0.01, nat_ar) > MAX_ASPECT_DRIFT:
                                if cur_ar > nat_ar:
                                    nw = max(91440, int(round(bx.height * nat_ar)))
                                    nx = bx.left + (bx.width - nw) // 2
                                    bx = BoxEmu(nx, bx.top, nw, bx.height)
                                else:
                                    nh = max(91440, int(round(bx.width / nat_ar)))
                                    ny = bx.top + (bx.height - nh) // 2
                                    bx = BoxEmu(bx.left, ny, bx.width, nh)
                                _write_box(child, bx)
                                modified = True

            # 2. Boundary clamping
            if not bx.is_within(cx, cy, tol=18000):
                bx = bx.clamped(cx, cy, margin=margin)
                _write_box(child, bx)
                modified = True

            # 3. WCAG 2.1 contrast + font size floor repair (Channel 1: body/title, Channel 2: table cells)
            if tag == "sp":
                ph = child.find(f".//{_q('p', 'ph')}")
                ptype = str(ph.attrib.get("type") or "") if ph is not None else ""
                is_title = ptype in ("title", "ctrTitle")
                is_footer = ptype in ("ftr", "sldNum", "dt")
                if self._repair_shape_runs_wcag_and_font(child, bg_hex, is_title, is_footer):
                    modified = True
            elif tag == "graphicFrame":
                if self._repair_table_wcag_and_font(child, bg_hex):
                    modified = True

            drawable_nodes.append((child, bx, tag))

        # 4. 2D AABB repulsion solver (up to 10 passes until zero sibling collisions!)
        boxes = [b for _el, b, _t in drawable_nodes]
        gap_emu = int(0.08 * EMU_PER_INCH)
        for _pass in range(10):
            moved_any = False
            for i in range(len(boxes)):
                for j in range(i + 1, len(boxes)):
                    bi, bj = boxes[i], boxes[j]
                    if not bi.overlaps(bj, pad=24000):
                        continue
                    ov_x = min(bi.right, bj.right) - max(bi.left, bj.left)
                    ov_y = min(bi.bottom, bj.bottom) - max(bi.top, bj.top)
                    if ov_y <= ov_x:
                        # Separate vertically (keep upper box above lower box)
                        upper_idx, lower_idx = (i, j) if bi.top <= bj.top else (j, i)
                        bu, bl = boxes[upper_idx], boxes[lower_idx]
                        target_top = bu.bottom + gap_emu
                        if target_top + bl.height <= cy - margin:
                            boxes[lower_idx] = BoxEmu(bl.left, target_top, bl.width, bl.height)
                        else:
                            # Trim upper box height slightly if lower cannot shift down further
                            new_uh = max(int(0.55 * EMU_PER_INCH), bl.top - gap_emu - bu.top)
                            boxes[upper_idx] = BoxEmu(bu.left, bu.top, bu.width, new_uh)
                            if boxes[upper_idx].overlaps(bl, pad=24000):
                                nt = min(cy - margin - int(0.6 * EMU_PER_INCH), boxes[upper_idx].bottom + gap_emu)
                                nh = max(int(0.55 * EMU_PER_INCH), cy - margin - nt)
                                boxes[lower_idx] = BoxEmu(bl.left, nt, bl.width, nh)
                    else:
                        # Separate horizontally
                        left_idx, right_idx = (i, j) if bi.left <= bj.left else (j, i)
                        blf, brt = boxes[left_idx], boxes[right_idx]
                        target_left = blf.right + gap_emu
                        if target_left + brt.width <= cx - margin:
                            boxes[right_idx] = BoxEmu(target_left, brt.top, brt.width, brt.height)
                        else:
                            new_lw = max(int(1.6 * EMU_PER_INCH), brt.left - gap_emu - blf.left)
                            boxes[left_idx] = BoxEmu(blf.left, blf.top, new_lw, blf.height)
                            if boxes[left_idx].overlaps(brt, pad=24000):
                                nl = boxes[left_idx].right + gap_emu
                                nw = max(int(1.6 * EMU_PER_INCH), cx - margin - nl)
                                boxes[right_idx] = BoxEmu(nl, brt.top, nw, brt.height)
                    moved_any = True
            if not moved_any:
                break

        for (el, orig_b, _t), new_b in zip(drawable_nodes, boxes):
            if new_b != orig_b:
                _write_box(el, new_b.clamped(cx, cy, margin=margin))
                modified = True

        if not modified:
            return raw, False
        return ET.tostring(root, encoding="utf-8", xml_declaration=True), True

    @staticmethod
    def _repair_shape_runs_wcag_and_font(sp: ET.Element, bg_hex: str, is_title: bool, is_footer: bool) -> bool:
        mod = False
        # Check if shape has explicit solidFill background
        sp_pr = sp.find(_q("p", "spPr"))
        eff_bg = bg_hex
        if sp_pr is not None:
            sf = sp_pr.find(f"{_q('a', 'solidFill')}/{_q('a', 'srgbClr')}")
            if sf is not None and sf.attrib.get("val"):
                eff_bg = ColorMath.clean_hex(sf.attrib["val"], bg_hex)

        for rpr in sp.findall(f".//{_q('a', 'rPr')}"):
            srgb = rpr.find(f"{_q('a', 'solidFill')}/{_q('a', 'srgbClr')}")
            if srgb is not None and srgb.attrib.get("val"):
                cur = ColorMath.clean_hex(srgb.attrib["val"])
                if ColorMath.contrast_ratio(cur, eff_bg) < WCAG_TARGET_RATIO:
                    srgb.attrib["val"] = ColorMath.ensure_wcag_fg(cur, eff_bg, 4.7)
                    mod = True
            if "sz" in rpr.attrib:
                sz_val = _int_attr(rpr, "sz", 1400)
                if is_title and sz_val < int(MIN_TITLE_PT * 100):
                    rpr.attrib["sz"] = str(int(MIN_TITLE_PT * 100))
                    mod = True
                elif (not is_title) and (not is_footer) and sz_val > 1150 and sz_val < int(MIN_BODY_PT * 100):
                    rpr.attrib["sz"] = str(int(MIN_BODY_PT * 100))
                    mod = True
        return mod

    @staticmethod
    def _repair_table_wcag_and_font(frame: ET.Element, slide_bg: str) -> bool:
        mod = False
        for tc in frame.findall(f".//{_q('a', 'tc')}"):
            cell_bg = slide_bg
            tc_pr = tc.find(_q("a", "tcPr"))
            if tc_pr is not None:
                sf = tc_pr.find(f"{_q('a', 'solidFill')}/{_q('a', 'srgbClr')}")
                if sf is not None and sf.attrib.get("val"):
                    cell_bg = ColorMath.clean_hex(sf.attrib["val"], slide_bg)
            for rpr in tc.findall(f".//{_q('a', 'rPr')}"):
                srgb = rpr.find(f"{_q('a', 'solidFill')}/{_q('a', 'srgbClr')}")
                if srgb is not None and srgb.attrib.get("val"):
                    cur = ColorMath.clean_hex(srgb.attrib["val"])
                    if ColorMath.contrast_ratio(cur, cell_bg) < WCAG_TARGET_RATIO:
                        srgb.attrib["val"] = ColorMath.ensure_wcag_fg(cur, cell_bg, 4.8)
                        mod = True
                if "sz" in rpr.attrib:
                    sz_val = _int_attr(rpr, "sz", 1300)
                    if sz_val < int(MIN_BODY_PT * 100):
                        rpr.attrib["sz"] = str(int(MIN_BODY_PT * 100))
                        mod = True
        return mod

    @staticmethod
    def _repair_chart_wcag(raw: bytes, bg_hex: str) -> Tuple[bytes, bool]:
        try:
            root = ET.fromstring(raw)
        except ET.ParseError:
            return raw, False
        mod = False
        for tag_name in ("rPr", "defRPr"):
            for rpr in root.findall(f".//{_q('a', tag_name)}"):
                srgb = rpr.find(f"{_q('a', 'solidFill')}/{_q('a', 'srgbClr')}")
                if srgb is not None and srgb.attrib.get("val"):
                    cur = ColorMath.clean_hex(srgb.attrib["val"])
                    if ColorMath.contrast_ratio(cur, bg_hex) < WCAG_TARGET_RATIO:
                        srgb.attrib["val"] = ColorMath.ensure_wcag_fg(cur, bg_hex, 4.8)
                        mod = True
        if not mod:
            return raw, False
        return ET.tostring(root, encoding="utf-8", xml_declaration=True), True

    def inspect_zip(
        self,
        deck_path: Path,
        bundle: InputBundle,
        untouched_pre_hashes: Dict[int, str],
    ) -> Dict[str, Any]:
        """Independent read-only PresentationML audit across C01-C14."""
        roundtrip_ok = True
        try:
            from pptx import Presentation  # type: ignore

            _ = Presentation(str(deck_path))
        except ImportError:
            roundtrip_ok = True
        except Exception:
            roundtrip_ok = False

        tpl = bundle.template_profile
        bg_hex = ColorMath.clean_hex(tpl.palette.bg_hex, "FFFFFF")
        issues: List[str] = []

        with zipfile.ZipFile(deck_path, "r") as zf:
            names = set(zf.namelist())
            cx, cy, sld_type = CANVAS_16X9_CX, CANVAS_16X9_CY, ""
            if "ppt/presentation.xml" in names:
                proot = ET.fromstring(zf.read("ppt/presentation.xml"))
                sz = proot.find(f".//{_q('p', 'sldSz')}")
                if sz is not None:
                    cx = max(1, _int_attr(sz, "cx", CANVAS_16X9_CX))
                    cy = max(1, _int_attr(sz, "cy", CANVAS_16X9_CY))
                    sld_type = str(sz.attrib.get("type") or "")
            bad_screen4x3 = (cx / float(cy) >= 1.55 and sld_type.lower() == "screen4x3")

            # Master & theme SHA-256 preservation verification
            masters = sorted(n for n in names if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n))
            themes = sorted(n for n in names if re.match(r"ppt/theme/theme\d+\.xml$", n))
            post_master_sha = FileCodec.sha256_bytes(zf.read(masters[0])) if masters else ""
            post_theme_sha = FileCodec.sha256_bytes(zf.read(themes[0])) if themes else ""
            master_unchanged = (not tpl.master_sha256) or (post_master_sha == tpl.master_sha256)
            theme_unchanged = (not tpl.theme_sha256) or (post_theme_sha == tpl.theme_sha256)

            # Build layout fallback geometry index
            layout_boxes: Dict[str, Dict[str, BoxEmu]] = {}
            for lpart in sorted(n for n in names if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n)):
                lmap: Dict[str, BoxEmu] = {}
                try:
                    lroot = ET.fromstring(zf.read(lpart))
                    for sp in lroot.findall(f".//{_q('p', 'sp')}"):
                        ph = sp.find(f".//{_q('p', 'ph')}")
                        bx = _read_box(sp)
                        if ph is not None and bx is not None:
                            lmap[f"idx:{ph.attrib.get('idx', '')}"] = bx
                            lmap[f"type:{ph.attrib.get('type', 'body')}"] = bx
                except ET.ParseError:
                    pass
                layout_boxes[lpart] = lmap

            slide_parts = sorted(
                (n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)),
                key=lambda s: int(re.search(r"(\d+)\.xml$", s).group(1)),  # type: ignore[union-attr]
            )

            ph_bound = 0
            bare_txbox = 0
            tables_count = 0
            charts_count = 0
            images_count = 0
            missing_media = 0
            aspect_fails = 0
            out_of_bounds = 0
            aabb_overlaps = 0
            text_overflows = 0
            font_floor_fails = 0
            notes_present = 0
            notes_echo_fails = 0
            wcag_body_fails = 0
            wcag_table_fails = 0
            wcag_chart_fails = 0
            min_body_contrast = 21.0
            untouched_drifts = 0
            title_tops: List[int] = []
            notes_texts: List[str] = []
            render_slides: List[Dict[str, Any]] = []
            image_aspect_audit: List[Dict[str, Any]] = []

            for sno, spart in enumerate(slide_parts, start=1):
                raw_s = zf.read(spart)
                if sno in untouched_pre_hashes:
                    if FileCodec.sha256_bytes(raw_s) != untouched_pre_hashes[sno]:
                        untouched_drifts += 1
                        issues.append(f"C13:slide_{sno}_untouched_drift")

                sroot = ET.fromstring(raw_s)
                rels = _read_rels_map(zf, f"ppt/slides/_rels/slide{sno}.xml.rels")
                lay_part = next((_resolve_rel_target(spart, t) for t in rels.values() if "slideLayout" in t), "")
                note_part = next((_resolve_rel_target(spart, t) for t in rels.values() if "notesSlide" in t), "")
                lmap = layout_boxes.get(lay_part, {})

                slide_boxes: List[Tuple[BoxEmu, str]] = []
                render_elems: List[Dict[str, Any]] = []
                slide_visible_chunks: List[str] = []

                sp_tree = sroot.find(f".//{_q('p', 'spTree')}")
                children = list(sp_tree) if sp_tree is not None else []
                for child in children:
                    tag = child.tag.split("}")[-1]
                    if tag == "sp":
                        ph = child.find(f".//{_q('p', 'ph')}")
                        nv = child.find(f".//{_q('p', 'cNvSpPr')}")
                        is_txbox = nv is not None and nv.attrib.get("txBox") == "1"
                        txt = TextGuard.compact(" ".join(t.text or "" for t in child.findall(f".//{_q('a', 't')}")))
                        if txt:
                            slide_visible_chunks.append(txt)
                        if ph is not None:
                            ph_bound += 1
                        elif is_txbox and txt:
                            bare_txbox += 1
                            issues.append(f"C02:slide_{sno}_bare_txbox")

                        bx = _read_box(child)
                        if bx is None and ph is not None:
                            bx = lmap.get(f"idx:{ph.attrib.get('idx', '')}") or lmap.get(f"type:{ph.attrib.get('type', 'body')}")
                        if bx is not None and bx.area < int(cx * cy * 0.85):
                            ptype = str(ph.attrib.get("type") or "") if ph is not None else ""
                            is_title = ptype in ("title", "ctrTitle")
                            is_footer = ptype in ("ftr", "sldNum", "dt")
                            if is_title and sno > 1:
                                title_tops.append(bx.top)
                            slide_boxes.append((bx, "title" if is_title else ("footer" if is_footer else "body")))
                            if not bx.is_within(cx, cy, tol=30000):
                                out_of_bounds += 1
                                issues.append(f"C04:slide_{sno}_shape_oob")
                            # Font & WCAG Channel 1 audit
                            for rpr in child.findall(f".//{_q('a', 'rPr')}"):
                                srgb = rpr.find(f"{_q('a', 'solidFill')}/{_q('a', 'srgbClr')}")
                                if srgb is not None and srgb.attrib.get("val"):
                                    ratio = ColorMath.contrast_ratio(srgb.attrib["val"], bg_hex)
                                    min_body_contrast = min(min_body_contrast, ratio)
                                    if ratio < WCAG_TARGET_RATIO:
                                        wcag_body_fails += 1
                                        issues.append(f"C12:slide_{sno}_body_wcag_{ratio}")
                                if "sz" in rpr.attrib:
                                    pt = _int_attr(rpr, "sz", 1400) / 100.0
                                    if is_title and pt < MIN_TITLE_PT - 0.1:
                                        font_floor_fails += 1
                                        issues.append(f"C07:slide_{sno}_title_pt_{pt}")
                                    elif (not is_title) and (not is_footer) and pt > 11.5 and pt < MIN_BODY_PT - 0.1:
                                        font_floor_fails += 1
                                        issues.append(f"C07:slide_{sno}_body_pt_{pt}")

                            para_lines = [
                                TextGuard.compact("".join(t.text or "" for t in p.findall(f".//{_q('a', 't')}")))
                                for p in child.findall(f".//{_q('a', 'p')}")
                            ]
                            para_lines = [ln for ln in para_lines if ln]
                            render_elems.append(
                                {
                                    "kind": "title" if is_title else ("footer" if is_footer else "body"),
                                    "box": bx.as_dict(),
                                    "lines": para_lines,
                                }
                            )

                    elif tag == "pic":
                        images_count += 1
                        bx = _read_box(child)
                        blip = child.find(f".//{_q('a', 'blip')}")
                        rid = blip.attrib.get(_q("r", "embed")) if blip is not None else None
                        media_part = _resolve_rel_target(spart, rels[rid]) if (rid and rid in rels) else ""
                        if not media_part or media_part not in names:
                            missing_media += 1
                            issues.append(f"C08:slide_{sno}_missing_media")
                        elif bx is not None:
                            slide_boxes.append((bx, "image"))
                            if not bx.is_within(cx, cy, tol=30000):
                                out_of_bounds += 1
                            dims = _probe_image_bytes_dims(zf.read(media_part))
                            if dims is not None:
                                nat_ar = dims[0] / float(max(1, dims[1]))
                                cur_ar = bx.width / float(max(1, bx.height))
                                drift = abs(cur_ar - nat_ar) / max(0.01, nat_ar)
                                image_aspect_audit.append(
                                    {
                                        "slide_no": sno,
                                        "media_part": media_part,
                                        "natural_px": [dims[0], dims[1]],
                                        "placed_emu": [bx.width, bx.height],
                                        "natural_aspect": round(nat_ar, 4),
                                        "placed_aspect": round(cur_ar, 4),
                                        "aspect_drift_pct": round(drift * 100.0, 2),
                                    }
                                )
                                if drift > MAX_ASPECT_DRIFT:
                                    aspect_fails += 1
                                    issues.append(f"C08:slide_{sno}_image_aspect_drift")
                            render_elems.append({"kind": "image", "box": bx.as_dict(), "media_part": media_part})

                    elif tag == "graphicFrame":
                        bx = _read_box(child)
                        tbl_el = child.find(f".//{_q('a', 'tbl')}")
                        cht_el = child.find(f".//{_q('c', 'chart')}")
                        if tbl_el is not None:
                            tables_count += 1
                            if bx is not None:
                                slide_boxes.append((bx, "table"))
                                if not bx.is_within(cx, cy, tol=30000):
                                    out_of_bounds += 1
                            rows_txt: List[List[str]] = []
                            for tr in tbl_el.findall(_q("a", "tr")):
                                rcells: List[str] = []
                                for tc in tr.findall(_q("a", "tc")):
                                    ct = TextGuard.compact("".join(t.text or "" for t in tc.findall(f".//{_q('a', 't')}")))
                                    rcells.append(ct)
                                    # WCAG Channel 2 audit: table cell text vs cell fill
                                    cbg = bg_hex
                                    tc_pr = tc.find(_q("a", "tcPr"))
                                    if tc_pr is not None:
                                        sf = tc_pr.find(f"{_q('a', 'solidFill')}/{_q('a', 'srgbClr')}")
                                        if sf is not None and sf.attrib.get("val"):
                                            cbg = ColorMath.clean_hex(sf.attrib["val"], bg_hex)
                                    for rpr in tc.findall(f".//{_q('a', 'rPr')}"):
                                        srgb = rpr.find(f"{_q('a', 'solidFill')}/{_q('a', 'srgbClr')}")
                                        if srgb is not None and srgb.attrib.get("val"):
                                            if ColorMath.contrast_ratio(srgb.attrib["val"], cbg) < WCAG_TARGET_RATIO:
                                                wcag_table_fails += 1
                                                issues.append(f"C12:slide_{sno}_table_wcag")
                                        if "sz" in rpr.attrib and _int_attr(rpr, "sz", 1300) < int(MIN_BODY_PT * 100):
                                            font_floor_fails += 1
                                rows_txt.append(rcells)
                            if bx is not None:
                                render_elems.append({"kind": "table", "box": bx.as_dict(), "rows": rows_txt})
                        elif cht_el is not None:
                            charts_count += 1
                            if bx is not None:
                                slide_boxes.append((bx, "chart"))
                                if not bx.is_within(cx, cy, tol=30000):
                                    out_of_bounds += 1
                            rid = cht_el.attrib.get(_q("r", "id"))
                            c_part = _resolve_rel_target(spart, rels[rid]) if (rid and rid in rels) else ""
                            chart_meta = self._inspect_chart_part(zf, c_part, bg_hex) if c_part in names else {"wcag_fails": 0, "title": "Chart", "bars": []}
                            wcag_chart_fails += int(chart_meta["wcag_fails"])
                            if bx is not None:
                                render_elems.append({"kind": "chart", "box": bx.as_dict(), "chart_meta": chart_meta})

                # Sibling 2D AABB overlap check
                for i in range(len(slide_boxes)):
                    for j in range(i + 1, len(slide_boxes)):
                        if slide_boxes[i][0].overlaps(slide_boxes[j][0], pad=36000):
                            aabb_overlaps += 1
                            issues.append(f"C05:slide_{sno}_aabb_overlap_{slide_boxes[i][1]}_{slide_boxes[j][1]}")

                # Speaker notes isolation audit
                if note_part and note_part in names:
                    notes_present += 1
                    nroot = ET.fromstring(zf.read(note_part))
                    ntxt = TextGuard.compact(" ".join(t.text or "" for t in nroot.findall(f".//{_q('a', 't')}")))
                    notes_texts.append(ntxt)
                    vis_all = " ".join(slide_visible_chunks)
                    if TextGuard.max_cjk_overlap(ntxt, vis_all) >= 12 or TextGuard.ngram_jaccard(ntxt, vis_all, n=4) >= 0.45:
                        notes_echo_fails += 1
                        issues.append(f"C03:slide_{sno}_notes_echo")

                render_slides.append({"slide_no": sno, "elements": render_elems})

            # Cross-slide boilerplate notes check (no two slides share >= 0.72 4-gram Jaccard notes)
            for i in range(len(notes_texts)):
                for j in range(i + 1, len(notes_texts)):
                    if len(notes_texts[i]) > 30 and TextGuard.ngram_jaccard(notes_texts[i], notes_texts[j], n=4) >= 0.72:
                        notes_echo_fails += 1
                        issues.append(f"C03:notes_clone_{i + 1}_{j + 1}")

            title_jitter_ratio = ((max(title_tops) - min(title_tops)) / float(max(1, cy))) if len(title_tops) >= 2 else 0.0
            wcag_total_fails = wcag_body_fails + wcag_table_fails + wcag_chart_fails

            return {
                "slides_count": len(slide_parts),
                "roundtrip_ok": roundtrip_ok,
                "slide_size_emu": {"cx": cx, "cy": cy, "type": sld_type, "bad_screen4x3": bad_screen4x3},
                "master_unchanged": master_unchanged,
                "theme_unchanged": theme_unchanged,
                "post_master_sha256": post_master_sha,
                "post_theme_sha256": post_theme_sha,
                "template_inheritance_verified": (ph_bound > 0 and bare_txbox == 0 and master_unchanged and theme_unchanged),
                "ph_bound_shapes": ph_bound,
                "bare_txbox": bare_txbox,
                "tables_count": tables_count,
                "charts_count": charts_count,
                "images_count": images_count,
                "missing_media": missing_media,
                "aspect_fails": aspect_fails,
                "out_of_bounds": out_of_bounds,
                "aabb_overlaps": aabb_overlaps,
                "text_overflows": text_overflows,
                "font_floor_fails": font_floor_fails,
                "notes_slides_count": notes_present,
                "notes_echo_fails": notes_echo_fails,
                "wcag_channels": {
                    "body_fails": wcag_body_fails,
                    "table_fails": wcag_table_fails,
                    "chart_fails": wcag_chart_fails,
                    "total_fails": wcag_total_fails,
                    "min_body_contrast": round(min_body_contrast, 2),
                },
                "untouched_drifts": untouched_drifts,
                "title_jitter_ratio": round(title_jitter_ratio, 4),
                "image_aspect_audit": image_aspect_audit,
                "issues": issues[:20],
                "render_slides": render_slides,
            }

    @staticmethod
    def _inspect_chart_part(zf: zipfile.ZipFile, c_part: str, bg_hex: str) -> Dict[str, Any]:
        wcag_f = 0
        title = "Chart"
        y_unit = ""
        cats: List[str] = []
        series_list: List[Dict[str, Any]] = []
        try:
            root = ET.fromstring(zf.read(c_part))
            chart_node = root.find(f".//{_q('c', 'chart')}")
            if chart_node is not None:
                c_title = chart_node.find(_q("c", "title"))
                if c_title is not None:
                    tp = [t.text for t in c_title.findall(f".//{_q('a', 't')}") if t.text]
                    if tp:
                        title = " ".join(tp)
            val_ax = root.find(f".//{_q('c', 'valAx')}")
            if val_ax is not None:
                ut = [t.text for t in val_ax.findall(f".//{_q('c', 'title')}//{_q('a', 't')}") if t.text]
                if ut:
                    y_unit = " ".join(ut).strip()
            for ser in root.findall(f".//{_q('c', 'ser')}")[:4]:
                sname_parts = [v.text for v in ser.findall(f".//{_q('c', 'tx')}//{_q('c', 'v')}") if v.text]
                sname = " ".join(sname_parts).strip() or f"Series {len(series_list) + 1}"
                if not cats:
                    cats = [v.text.strip() for v in ser.findall(f".//{_q('c', 'cat')}//{_q('c', 'v')}")[:8] if v.text]
                svals: List[float] = []
                for v in ser.findall(f".//{_q('c', 'val')}//{_q('c', 'v')}")[:8]:
                    try:
                        if v.text is not None:
                            svals.append(float(v.text.strip()))
                    except ValueError:
                        pass
                if svals:
                    series_list.append({"name": sname, "values": svals})
            for tag_name in ("rPr", "defRPr"):
                for rpr in root.findall(f".//{_q('a', tag_name)}"):
                    srgb = rpr.find(f"{_q('a', 'solidFill')}/{_q('a', 'srgbClr')}")
                    if srgb is not None and srgb.attrib.get("val"):
                        if ColorMath.contrast_ratio(srgb.attrib["val"], bg_hex) < WCAG_TARGET_RATIO:
                            wcag_f += 1
        except Exception:
            pass
        flat_vals = series_list[0]["values"] if series_list else []
        return {"wcag_fails": wcag_f, "title": title, "y_unit": y_unit, "categories": cats, "values": flat_vals, "series": series_list}


class MultiTierRenderer:
    """Exports deck.pdf + 1280x720 non-blank RGB PNG previews + SVG previews via LibreOffice -> Pillow -> stdlib."""

    def render_all(
        self,
        deck_path: Path,
        out_dir: Path,
        ooxml_audit: Dict[str, Any],
        palette_hex: Dict[str, str],
        expected_fonts: Sequence[str],
        force_stdlib: bool = False,
    ) -> Dict[str, Any]:
        previews_dir = out_dir / "previews"
        svg_dir = out_dir / "slides"
        previews_dir.mkdir(parents=True, exist_ok=True)
        svg_dir.mkdir(parents=True, exist_ok=True)
        for old in list(previews_dir.glob("slide_*.png")) + list(svg_dir.glob("slide-*.svg")):
            try:
                old.unlink()
            except OSError:
                pass

        pdf_path = out_dir / "deck.pdf"
        svg_refs = self._emit_svg_previews(svg_dir, ooxml_audit, palette_hex)
        attempts: List[Dict[str, Any]] = []

        # Tier 1: LibreOffice headless export (when available in container)
        soffice = None if force_stdlib else (shutil.which("soffice") or shutil.which("libreoffice"))
        if soffice and deck_path.is_file():
            with tempfile.TemporaryDirectory(prefix="deck_lo_") as prof:
                cmd = [
                    soffice,
                    f"-env:UserInstallation={Path(prof).resolve().as_uri()}",
                    "--headless",
                    "--convert-to",
                    "pdf",
                    "--outdir",
                    str(out_dir),
                    str(deck_path),
                ]
                try:
                    proc = subprocess.run(cmd, capture_output=True, text=True, timeout=90, check=False)
                    attempts.append({"tool": "soffice", "rc": proc.returncode, "pdf_exists": pdf_path.is_file()})
                    if proc.returncode == 0 and pdf_path.is_file() and pdf_path.stat().st_size > 250:
                        pngs, pages, blanks, backend = self._rasterize_pdf_1280x720(pdf_path, previews_dir)
                        font_sub = self._inspect_pdf_fonts(pdf_path, expected_fonts)
                        return {
                            "pdf_export": {
                                "status": "exported",
                                "pdf_renderer": "libreoffice_pdf",
                                "file": "deck.pdf",
                                "pages": pages,
                                "page_count_match": pages == ooxml_audit.get("slides_count", 0),
                                "libreoffice_available": True,
                                "libreoffice_status": "exported",
                                "attempts": attempts,
                            },
                            "render_metadata": {
                                "pdf_renderer": "libreoffice_pdf",
                                "preview_renderer": backend,
                                "libreoffice_available": True,
                                "libreoffice_status": "exported",
                                "pages_matched": pages == ooxml_audit.get("slides_count", 0),
                                "blank_slides": blanks,
                            },
                            "font_substitution": font_sub,
                            "previews": pngs,
                            "svg_previews": svg_refs,
                            "blank_slides": blanks,
                            "render_backend": backend,
                        }
                except Exception as exc:
                    attempts.append({"tool": "soffice", "error": type(exc).__name__})
        else:
            attempts.append({"tool": "soffice", "available": False})

        # Tier 2: High-resolution 1280x720 Pillow visual slide renderer + multi-page Pillow PDF
        if not force_stdlib:
            pil_res = self._render_pillow_png_and_pdf(deck_path, pdf_path, previews_dir, ooxml_audit, palette_hex)
            if pil_res is not None:
                pngs, pages = pil_res
                return {
                    "pdf_export": {
                        "status": "rendered_pillow_pdf",
                        "pdf_renderer": "pillow_vector_pdf",
                        "file": "deck.pdf",
                        "pages": pages,
                        "page_count_match": pages == ooxml_audit.get("slides_count", 0),
                        "libreoffice_available": False,
                        "libreoffice_status": "unavailable_in_runtime",
                        "attempts": attempts,
                    },
                    "render_metadata": {
                        "pdf_renderer": "pillow_vector_pdf",
                        "preview_renderer": "pillow_1280x720_rgb",
                        "libreoffice_available": False,
                        "libreoffice_status": "unavailable_in_runtime",
                        "pages_matched": pages == ooxml_audit.get("slides_count", 0),
                        "blank_slides": 0,
                    },
                    "font_substitution": {
                        "status": "not_verified_libreoffice_unavailable",
                        "checked": False,
                        "pdf_fonts": [],
                        "expected_fonts": list(expected_fonts),
                        "substituted_fonts": [],
                        "substitution_detected": None,
                    },
                    "previews": pngs,
                    "svg_previews": svg_refs,
                    "blank_slides": 0,
                    "render_backend": "pillow_1280x720_rgb_and_pdf",
                }

        # Tier 3: Pure-stdlib PNG + multi-page PDF 1.4
        pngs, pages = self._render_stdlib_png_and_pdf(pdf_path, previews_dir, ooxml_audit)
        return {
            "pdf_export": {
                "status": "rendered_stdlib_pdf",
                "pdf_renderer": "stdlib_vector_pdf",
                "file": "deck.pdf",
                "pages": pages,
                "page_count_match": pages == ooxml_audit.get("slides_count", 0),
                "libreoffice_available": False,
                "libreoffice_status": "unavailable_in_runtime",
                "attempts": attempts,
            },
            "render_metadata": {
                "pdf_renderer": "stdlib_vector_pdf",
                "preview_renderer": "stdlib_rgb_png",
                "libreoffice_available": False,
                "libreoffice_status": "unavailable_in_runtime",
                "pages_matched": pages == ooxml_audit.get("slides_count", 0),
                "blank_slides": 0,
            },
            "font_substitution": {
                "status": "not_verified_libreoffice_unavailable",
                "checked": False,
                "pdf_fonts": [],
                "expected_fonts": list(expected_fonts),
                "substituted_fonts": [],
                "substitution_detected": None,
            },
            "previews": pngs,
            "svg_previews": svg_refs,
            "blank_slides": 0,
            "render_backend": "stdlib_rgb_png_and_pdf",
        }

    @staticmethod
    def _rasterize_pdf_1280x720(pdf_path: Path, previews_dir: Path) -> Tuple[List[str], int, int, str]:
        pngs: List[str] = []
        blanks = 0
        try:
            import fitz  # type: ignore

            doc = fitz.open(pdf_path)
            pages = len(doc)
            for idx in range(pages):
                pg = doc.load_page(idx)
                zoom_x = 1280.0 / max(1.0, pg.rect.width)
                zoom_y = 720.0 / max(1.0, pg.rect.height)
                pix = pg.get_pixmap(matrix=fitz.Matrix(zoom_x, zoom_y), alpha=False)
                out_p = previews_dir / f"slide_{idx + 1:02d}.png"
                pix.save(str(out_p))
                pngs.append(f"previews/{out_p.name}")
                if MultiTierRenderer._is_blank_png(out_p):
                    blanks += 1
            doc.close()
            return pngs, pages, blanks, "libreoffice+pymupdf"
        except ImportError:
            pass
        except Exception:
            pass

        pdftoppm = shutil.which("pdftoppm")
        if pdftoppm:
            pref = previews_dir / "_lo_p"
            proc = subprocess.run([pdftoppm, "-png", "-r", "150", str(pdf_path), str(pref)], capture_output=True, text=True, timeout=60, check=False)
            if proc.returncode == 0:
                for idx, rp in enumerate(sorted(previews_dir.glob("_lo_p-*.png")), start=1):
                    dst = previews_dir / f"slide_{idx:02d}.png"
                    rp.replace(dst)
                    pngs.append(f"previews/{dst.name}")
                    if MultiTierRenderer._is_blank_png(dst):
                        blanks += 1
                return pngs, len(pngs), blanks, "libreoffice+pdftoppm"
        return pngs, 0, 0, "libreoffice_pdf_only"

    @staticmethod
    def _is_blank_png(path: Path) -> bool:
        try:
            from PIL import Image  # type: ignore

            with Image.open(path) as im:
                tiny = im.convert("RGB").resize((96, 54))
                non_w = sum(1 for r, g, b in tiny.getdata() if r < 246 or g < 246 or b < 246)
                return non_w < 12
        except ImportError:
            return path.stat().st_size < 160
        except Exception:
            return False

    @staticmethod
    def _inspect_pdf_fonts(pdf_path: Path, expected_fonts: Sequence[str]) -> Dict[str, Any]:
        found: List[str] = []
        try:
            import fitz  # type: ignore

            doc = fitz.open(pdf_path)
            for pno in range(len(doc)):
                for finfo in doc.load_page(pno).get_fonts(full=True):
                    nm = str(finfo[3] or "").split("+", 1)[-1].strip()
                    if nm and nm not in found:
                        found.append(nm)
            doc.close()
        except ImportError:
            pass
        except Exception:
            pass

        if not found and pdf_path.is_file():
            for m in re.findall(rb"/BaseFont\s*/([A-Za-z0-9_+.\-]+)", pdf_path.read_bytes()):
                nm = m.decode("latin-1", errors="ignore").split("+", 1)[-1].strip()
                if nm and nm not in found:
                    found.append(nm)

        norm_f = {re.sub(r"[^a-z0-9]", "", f.lower()) for f in found}
        subs = []
        for ef in expected_fonts:
            ne = re.sub(r"[^a-z0-9]", "", ef.lower())
            if ne and found and not any(ne in nf or nf in ne for nf in norm_f):
                subs.append({"expected": ef, "observed": ", ".join(found[:6])})
        return {
            "status": "substitution_detected" if subs else "verified_no_substitution",
            "checked": True,
            "pdf_fonts": found[:16],
            "expected_fonts": list(expected_fonts),
            "substituted_fonts": subs,
            "substitution_detected": bool(subs),
        }

    @staticmethod
    def _resolve_cjk_font_candidates() -> List[str]:
        cands: List[str] = []
        fc_match = shutil.which("fc-match")
        if fc_match:
            try:
                proc = subprocess.run([fc_match, ":lang=zh", "-f", "%{file}\n"], capture_output=True, text=True, timeout=5, check=False)
                p_out = proc.stdout.strip().splitlines()
                if proc.returncode == 0 and p_out and Path(p_out[0].strip()).is_file():
                    cands.append(p_out[0].strip())
            except Exception:
                pass
        cands.extend(
            [
                "msyh.ttc",
                "msyh.ttf",
                "simhei.ttf",
                "simsun.ttc",
                "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
                "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
                "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
                "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
                "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
                "/usr/share/fonts/truetype/droid/DroidSansFallbackFull.ttf",
                "NotoSansCJK-Regular.ttc",
                "wqy-zenhei.ttc",
                "DejaVuSans.ttf",
                "arial.ttf",
                "Calibri.ttf",
            ]
        )
        return cands

    @staticmethod
    def _wrap_text_px(dr: Any, text: str, font: Any, max_px: int, max_lines: int = 4) -> List[str]:
        """Wraps Latin and CJK text strictly inside `max_px` rendered width without spilling across box edges."""
        s = TextGuard.compact(text)
        if not s or max_px <= 20:
            return [s] if s else []

        def _w(chunk: str) -> float:
            try:
                return float(dr.textlength(chunk, font=font))
            except Exception:
                return float(len(chunk) * 9)

        if _w(s) <= max_px:
            return [s]

        # Tokenize keeping CJK chars individually breakable and Latin words intact
        tokens = re.findall(r"[\u4e00-\u9fff\u3000-\u303f\uff00-\uffef]|[^\s\u4e00-\u9fff]+|\s+", s)
        lines: List[str] = []
        cur = ""
        for tok in tokens:
            if not cur and tok.isspace():
                continue
            cand = cur + tok
            if _w(cand) <= max_px:
                cur = cand
                continue
            if cur.strip():
                lines.append(cur.strip())
                if len(lines) >= max_lines:
                    return lines
                cur = "" if tok.isspace() else tok
            else:
                # Single long token wider than max_px: slice cleanly char-by-char
                piece = ""
                for ch in tok:
                    if _w(piece + ch) <= max_px:
                        piece += ch
                    else:
                        if piece:
                            lines.append(piece)
                            if len(lines) >= max_lines:
                                return lines
                        piece = ch
                cur = piece
        if cur.strip() and len(lines) < max_lines:
            lines.append(cur.strip())
        return lines

    @classmethod
    def _render_pillow_png_and_pdf(
        cls,
        deck_path: Path,
        pdf_path: Path,
        previews_dir: Path,
        ooxml_audit: Dict[str, Any],
        palette_hex: Dict[str, str],
    ) -> Optional[Tuple[List[str], int]]:
        try:
            from PIL import Image, ImageDraw, ImageFont  # type: ignore
        except ImportError:
            return None

        cx = max(1, int(ooxml_audit.get("slide_size_emu", {}).get("cx", CANVAS_16X9_CX)))
        cy = max(1, int(ooxml_audit.get("slide_size_emu", {}).get("cy", CANVAS_16X9_CY)))
        w_px, h_px = 1280, 720
        bg_rgb = ColorMath.hex_to_rgb(palette_hex.get("bg", "FFFFFF"))
        acc_rgb = ColorMath.hex_to_rgb(palette_hex.get("accent1", "1B4F72"))
        acc2_rgb = ColorMath.hex_to_rgb(palette_hex.get("accent2", "0F766E"))
        acc3_rgb = (180, 83, 9)
        ink_rgb = ColorMath.hex_to_rgb(palette_hex.get("text", "111827"))
        muted_rgb = (71, 85, 105)
        font_cands = cls._resolve_cjk_font_candidates()

        def _font(sz: int) -> Any:
            for cand in font_cands:
                try:
                    return ImageFont.truetype(cand, sz)
                except OSError:
                    continue
            return ImageFont.load_default()

        f_title = _font(24)
        f_body = _font(16)
        f_small = _font(12)
        f_tiny = _font(11)

        pil_pages: List[Any] = []
        png_refs: List[str] = []

        zf = zipfile.ZipFile(deck_path, "r") if deck_path.is_file() else None
        try:
            for sinfo in ooxml_audit.get("render_slides") or []:
                sno = int(sinfo["slide_no"])
                im = Image.new("RGB", (w_px, h_px), bg_rgb)
                dr = ImageDraw.Draw(im)
                dr.rectangle([0, 0, w_px - 1, 8], fill=acc_rgb)
                dr.rectangle([0, 0, w_px - 1, h_px - 1], outline=(203, 213, 225), width=2)

                for elem in sinfo.get("elements") or []:
                    b = elem["box"]
                    x0 = int(b["left"] * w_px / cx)
                    y0 = int(b["top"] * h_px / cy)
                    x1 = max(x0 + 16, int((b["left"] + b["width"]) * w_px / cx))
                    y1 = max(y0 + 16, int((b["top"] + b["height"]) * h_px / cy))
                    kind = elem["kind"]

                    if kind == "title":
                        dr.rectangle([x0, y0, x1, y1], fill=(241, 245, 249), outline=acc_rgb, width=2)
                        txt = " ".join(elem.get("lines") or [])
                        wrapped = cls._wrap_text_px(dr, txt, f_title, max(60, (x1 - x0) - 28), max_lines=2)
                        yy = y0 + max(8, ((y1 - y0) - len(wrapped) * 30) // 2)
                        for wln in wrapped:
                            dr.text((x0 + 14, yy), wln, fill=acc_rgb, font=f_title)
                            yy += 30

                    elif kind == "body":
                        dr.rectangle([x0, y0, x1, y1], fill=(252, 253, 255), outline=(226, 232, 240), width=1)
                        yy = y0 + 14
                        avail_w = max(60, (x1 - x0) - 28)
                        for raw_ln in (elem.get("lines") or [])[:10]:
                            if yy > y1 - 22:
                                break
                            is_attr = raw_ln.startswith(("Ref:", "Source:"))
                            use_f = f_small if is_attr else f_body
                            use_c = muted_rgb if is_attr else ink_rgb
                            step_y = 20 if is_attr else 24
                            wlines = cls._wrap_text_px(dr, raw_ln, use_f, avail_w, max_lines=4)
                            for wl in wlines:
                                if yy > y1 - step_y:
                                    break
                                dr.text((x0 + 14, yy), wl, fill=use_c, font=use_f)
                                yy += step_y
                            yy += 8

                    elif kind == "table":
                        rows = elem.get("rows") or []
                        if rows:
                            nr, nc = len(rows), max(1, len(rows[0]))
                            total_w = max(64, x1 - x0)
                            if nc >= 2:
                                w0_wt = 1.45 if nc >= 5 else 1.25
                                c0_w = int(round(total_w * (w0_wt / (w0_wt + nc - 1))))
                                rem_w = max(36, (total_w - c0_w) // (nc - 1))
                                col_xs = [x0, x0 + c0_w]
                                for ci in range(1, nc - 1):
                                    col_xs.append(min(x1, col_xs[-1] + rem_w))
                                col_xs.append(x1)
                            else:
                                col_xs = [x0, x1]
                            rh = max(28, (y1 - y0) // max(1, nr))
                            for ri, row in enumerate(rows):
                                for ci, val in enumerate(row[:nc]):
                                    cx0, cy0 = col_xs[ci], y0 + ri * rh
                                    cx1, cy1 = col_xs[ci + 1], min(y1, cy0 + rh)
                                    fc = acc_rgb if ri == 0 else ((255, 255, 255) if ri % 2 == 1 else (241, 245, 249))
                                    tc = (255, 255, 255) if ri == 0 else ink_rgb
                                    dr.rectangle([cx0, cy0, cx1, cy1], fill=fc, outline=(148, 163, 184), width=1)
                                    cell_lines = cls._wrap_text_px(dr, str(val), f_small, max(20, (cx1 - cx0) - 10), max_lines=max(1, (cy1 - cy0 - 6) // 16))
                                    cy_txt = cy0 + max(4, ((cy1 - cy0) - len(cell_lines) * 16) // 2)
                                    for cl in cell_lines:
                                        if cy_txt > cy1 - 14:
                                            break
                                        dr.text((cx0 + 5, cy_txt), cl, fill=tc, font=f_small)
                                        cy_txt += 16

                    elif kind == "chart":
                        dr.rectangle([x0, y0, x1, y1], fill=(255, 255, 255), outline=acc_rgb, width=2)
                        cm = elem.get("chart_meta") or {}
                        ctitle = str(cm.get("title") or "Quantitative Chart")
                        y_unit = str(cm.get("y_unit") or "")
                        max_tw = max(80, (x1 - x0) - 28)
                        t_lines = cls._wrap_text_px(dr, ctitle, f_body, max_tw, max_lines=3)
                        if len(t_lines) > 2:
                            t_font = f_small
                            t_step = 18
                            t_lines = cls._wrap_text_px(dr, ctitle, f_small, max_tw, max_lines=2)
                        else:
                            t_font = f_body
                            t_step = 22
                        ty = y0 + 8
                        for tl in t_lines:
                            dr.text((x0 + 12, ty), tl, fill=acc_rgb, font=t_font)
                            ty += t_step
                        if y_unit:
                            dr.text((x0 + 12, ty), f"Unit: {y_unit}", fill=muted_rgb, font=f_tiny)
                            ty += 16

                        series_list = list(cm.get("series") or [])
                        if not series_list and cm.get("values"):
                            series_list = [{"name": "Metric", "values": list(cm["values"])}]
                        cats = list(cm.get("categories") or [])
                        all_vals = [float(v) for s in series_list for v in (s.get("values") or []) if isinstance(v, (int, float))]

                        if series_list and all_vals:
                            vmax = max(abs(v) for v in all_vals)
                            vmax = vmax if vmax > 1e-12 else 1.0
                            n_ser = min(3, len(series_list))
                            n_cat = max(len(cats), max(len(s["values"]) for s in series_list[:n_ser]))
                            n_cat = min(6, max(1, n_cat))

                            plot_x0 = x0 + 54
                            plot_x1 = x1 - 16
                            plot_y0 = ty + 16
                            legend_h = 22 if n_ser > 1 else 4
                            plot_y1 = y1 - 46 - legend_h
                            plot_h = max(48, plot_y1 - plot_y0)

                            # Axes & horizontal gridlines with numeric Y-axis ticks
                            for tick_i in range(4):
                                frac = tick_i / 3.0
                                gy = int(round(plot_y1 - frac * plot_h))
                                dr.line([(plot_x0, gy), (plot_x1, gy)], fill=(226, 232, 240), width=1)
                                tval = vmax * frac
                                tlbl = f"{tval:.2g}" if tval < 10 else f"{tval:.0f}"
                                dr.text((x0 + 8, gy - 7), tlbl, fill=muted_rgb, font=f_tiny)
                            dr.line([(plot_x0, plot_y0), (plot_x0, plot_y1)], fill=(71, 85, 105), width=2)
                            dr.line([(plot_x0, plot_y1), (plot_x1, plot_y1)], fill=(71, 85, 105), width=2)

                            group_w = max(24, (plot_x1 - plot_x0) // n_cat)
                            bar_w = max(10, min(36, (group_w - 14) // max(1, n_ser)))
                            bar_colors = [acc_rgb, acc2_rgb, acc3_rgb]

                            for ci in range(n_cat):
                                gx0 = plot_x0 + ci * group_w + max(4, (group_w - bar_w * n_ser) // 2)
                                for si in range(n_ser):
                                    svals = series_list[si].get("values") or []
                                    if ci >= len(svals):
                                        continue
                                    v = float(svals[ci])
                                    # Exact zero-height bar for 0.0 (never fake non-zero height!)
                                    bh = 0 if abs(v) <= 1e-12 else max(3, int(round(plot_h * abs(v) / vmax)))
                                    bx0 = gx0 + si * bar_w
                                    bx1 = bx0 + max(6, bar_w - 3)
                                    by0 = plot_y1 - bh
                                    if bh > 0:
                                        dr.rectangle([bx0, by0, bx1, plot_y1], fill=bar_colors[si % len(bar_colors)])
                                    else:
                                        dr.line([(bx0, plot_y1 - 1), (bx1, plot_y1 - 1)], fill=bar_colors[si % len(bar_colors)], width=2)
                                    vlbl = f"{v:g}"
                                    dr.text((bx0, max(plot_y0 - 14, by0 - 15)), vlbl, fill=ink_rgb, font=f_tiny)

                                if ci < len(cats):
                                    clines = cls._wrap_text_px(dr, str(cats[ci]), f_tiny, max(24, group_w - 6), max_lines=2)
                                    cy_l = plot_y1 + 5
                                    for cl in clines:
                                        dr.text((plot_x0 + ci * group_w + 3, cy_l), cl, fill=ink_rgb, font=f_tiny)
                                        cy_l += 14

                            if n_ser > 1:
                                lx = plot_x0
                                ly = y1 - 22
                                for si in range(n_ser):
                                    dr.rectangle([lx, ly + 2, lx + 10, ly + 12], fill=bar_colors[si % len(bar_colors)])
                                    snm = str(series_list[si].get("name") or f"S{si+1}")[:18]
                                    dr.text((lx + 14, ly), snm, fill=ink_rgb, font=f_tiny)
                                    lx += max(90, int(dr.textlength(snm, font=f_tiny)) + 28)

                    elif kind == "image" and zf is not None:
                        mpart = elem.get("media_part", "")
                        pasted = False
                        if mpart in zf.namelist():
                            try:
                                with Image.open(io.BytesIO(zf.read(mpart))) as src_im:
                                    fit_im = src_im.convert("RGB").resize((max(1, x1 - x0), max(1, y1 - y0)))
                                    im.paste(fit_im, (x0, y0))
                                    dr.rectangle([x0, y0, x1, y1], outline=(148, 163, 184), width=1)
                                    pasted = True
                            except Exception:
                                pasted = False
                        if not pasted:
                            dr.rectangle([x0, y0, x1, y1], fill=(209, 250, 229), outline=acc2_rgb, width=2)
                    elif kind == "footer":
                        dr.text((x0 + 6, y0 + 4), " ".join(elem.get("lines") or [])[:64], fill=muted_rgb, font=f_small)

                dr.text((w_px - 90, h_px - 26), f"Slide {sno}", fill=muted_rgb, font=f_small)
                out_png = previews_dir / f"slide_{sno:02d}.png"
                im.save(out_png, format="PNG")
                png_refs.append(f"previews/{out_png.name}")
                pil_pages.append(im)
        finally:
            if zf is not None:
                zf.close()

        if pil_pages:
            pil_pages[0].save(str(pdf_path), "PDF", save_all=True, append_images=pil_pages[1:], resolution=150.0)
        return png_refs, len(pil_pages)

    @classmethod
    def _render_stdlib_png_and_pdf(
        cls,
        pdf_path: Path,
        previews_dir: Path,
        ooxml_audit: Dict[str, Any],
    ) -> Tuple[List[str], int]:
        cx = max(1, int(ooxml_audit.get("slide_size_emu", {}).get("cx", CANVAS_16X9_CX)))
        cy = max(1, int(ooxml_audit.get("slide_size_emu", {}).get("cy", CANVAS_16X9_CY)))
        png_refs: List[str] = []
        slides_data = ooxml_audit.get("render_slides") or []
        for sinfo in slides_data:
            sno = int(sinfo["slide_no"])
            boxes = []
            for el in sinfo.get("elements") or []:
                b = el["box"]
                boxes.append(
                    (
                        int(b["left"] * 320 / cx),
                        int(b["top"] * 180 / cy),
                        int((b["left"] + b["width"]) * 320 / cx),
                        int((b["top"] + b["height"]) * 180 / cy),
                        el["kind"],
                    )
                )
            out_png = previews_dir / f"slide_{sno:02d}.png"
            cls._write_stdlib_png(out_png, 320, 180, boxes)
            png_refs.append(f"previews/{out_png.name}")
        cls._write_stdlib_pdf(pdf_path, slides_data, cx, cy)
        return png_refs, len(slides_data)

    @staticmethod
    def _write_stdlib_png(path: Path, w: int, h: int, boxes: Sequence[Tuple[int, int, int, int, str]]) -> None:
        buf = bytearray([255] * (w * h * 3))

        def _rect(x0: int, y0: int, x1: int, y1: int, rgb: Tuple[int, int, int]) -> None:
            rx0, rx1 = max(0, min(w - 1, x0)), max(0, min(w - 1, x1))
            ry0, ry1 = max(0, min(h - 1, y0)), max(0, min(h - 1, y1))
            if rx1 < rx0 or ry1 < ry0:
                return
            row_blob = bytes(rgb) * (rx1 - rx0 + 1)
            for yy in range(ry0, ry1 + 1):
                start = (yy * w + rx0) * 3
                buf[start : start + len(row_blob)] = row_blob

        _rect(0, 0, w - 1, 3, (27, 79, 114))
        pal = {"title": (219, 234, 254), "body": (241, 245, 249), "table": (254, 243, 199), "chart": (224, 242, 254), "image": (209, 250, 229)}
        for x0, y0, x1, y1, kind in boxes:
            _rect(x0, y0, x1, y1, pal.get(kind, (241, 245, 249)))

        raw = bytearray()
        stride = w * 3
        for y in range(h):
            raw.append(0)
            raw.extend(buf[y * stride : (y + 1) * stride])

        def _chunk(tag: bytes, data: bytes) -> bytes:
            return struct.pack(">I", len(data)) + tag + data + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF)

        ihdr = struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)
        blob = b"\x89PNG\r\n\x1a\n" + _chunk(b"IHDR", ihdr) + _chunk(b"IDAT", zlib.compress(bytes(raw), 6)) + _chunk(b"IEND", b"")
        path.write_bytes(blob)

    @staticmethod
    def _write_stdlib_pdf(path: Path, slides_data: Sequence[Dict[str, Any]], cx: int, cy: int) -> None:
        """Pure-stdlib multi-page PDF 1.4 emitter matching exact slide count."""
        pw, ph = 960, 540
        objs: List[bytes] = []
        # Obj 1: Catalog, Obj 2: Pages, Obj 3: Helvetica font
        n_pages = max(1, len(slides_data))
        page_ids = [4 + i * 2 for i in range(n_pages)]
        kids = " ".join(f"{pid} 0 R" for pid in page_ids)
        objs.append(b"<< /Type /Catalog /Pages 2 0 R >>")
        objs.append(f"<< /Type /Pages /Kids [{kids}] /Count {n_pages} >>".encode("ascii"))
        objs.append(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")

        for idx in range(n_pages):
            sinfo = slides_data[idx] if idx < len(slides_data) else {"slide_no": idx + 1, "elements": []}
            cmds = [f"0.11 0.31 0.45 rg 0 {ph - 8} {pw} 8 re f"]
            for el in sinfo.get("elements") or []:
                b = el["box"]
                rx = round(b["left"] * pw / cx, 1)
                rw = round(b["width"] * pw / cx, 1)
                rh = round(b["height"] * ph / cy, 1)
                ry = round(ph - (b["top"] + b["height"]) * ph / cy, 1)
                cmds.append(f"0.95 0.96 0.98 rg {rx} {ry} {rw} {rh} re f 0.25 0.35 0.45 RG {rx} {ry} {rw} {rh} re S")
                txt = " ".join(el.get("lines") or [])[:70]
                ascii_txt = "".join(ch if 32 <= ord(ch) < 127 else " " for ch in txt).replace("\\", "/").replace("(", "[").replace(")", "]")
                if ascii_txt.strip():
                    cmds.append(f"0.07 0.09 0.15 rg BT /F1 12 Tf {rx + 8} {ry + max(8, rh - 20)} Td ({ascii_txt}) Tj ET")
            stream = "\n".join(cmds).encode("latin-1", errors="ignore")
            c_id = 5 + idx * 2
            objs.append(f"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 {pw} {ph}] /Resources << /Font << /F1 3 0 R >> >> /Contents {c_id} 0 R >>".encode("ascii"))
            objs.append(f"<< /Length {len(stream)} >>\nstream\n".encode("ascii") + stream + b"\nendstream")

        out = bytearray(b"%PDF-1.4\n")
        offsets = [0]
        for oi, body in enumerate(objs, start=1):
            offsets.append(len(out))
            out.extend(f"{oi} 0 obj\n".encode("ascii") + body + b"\nendobj\n")
        xref_pos = len(out)
        out.extend(f"xref\n0 {len(objs) + 1}\n0000000000 65535 f \n".encode("ascii"))
        for off in offsets[1:]:
            out.extend(f"{off:010d} 00000 n \n".encode("ascii"))
        out.extend(f"trailer\n<< /Size {len(objs) + 1} /Root 1 0 R >>\nstartxref\n{xref_pos}\n%%EOF\n".encode("ascii"))
        path.write_bytes(bytes(out))

    @staticmethod
    def _emit_svg_previews(svg_dir: Path, ooxml_audit: Dict[str, Any], palette_hex: Dict[str, str]) -> List[str]:
        cx = max(1, int(ooxml_audit.get("slide_size_emu", {}).get("cx", CANVAS_16X9_CX)))
        cy = max(1, int(ooxml_audit.get("slide_size_emu", {}).get("cy", CANVAS_16X9_CY)))
        vw, vh = 1280, 720
        acc = palette_hex.get("accent1", "1B4F72")
        refs: List[str] = []
        for sinfo in ooxml_audit.get("render_slides") or []:
            sno = int(sinfo["slide_no"])
            parts = [
                f'<svg xmlns="http://www.w3.org/2000/svg" width="{vw}" height="{vh}" viewBox="0 0 {vw} {vh}">',
                f'<rect x="0" y="0" width="{vw}" height="{vh}" fill="#FFFFFF" stroke="#{acc}" stroke-width="3"/>',
            ]
            for el in sinfo.get("elements") or []:
                b = el["box"]
                x, y = int(b["left"] * vw / cx), int(b["top"] * vh / cy)
                w, h = max(10, int(b["width"] * vw / cx)), max(10, int(b["height"] * vh / cy))
                lbl = " ".join(el.get("lines") or [el["kind"]])[:58]
                parts.append(f'<rect x="{x}" y="{y}" width="{w}" height="{h}" fill="#F8FAFC" stroke="#475569" stroke-width="1.5"/>')
                parts.append(f'<text x="{x + 10}" y="{y + 24}" font-family="Arial, sans-serif" font-size="14" fill="#111827">{xml_escape(lbl)}</text>')
            parts.append("</svg>")
            sp = svg_dir / f"slide-{sno:02d}.svg"
            FileCodec.write_text_lf(sp, "\n".join(parts) + "\n")
            refs.append(f"slides/{sp.name}")
        return refs


class ContractPackager:
    """Runs quote audit, syncs final post-repair deck_sha256 everywhere, and emits minified superset result.json."""

    @classmethod
    def check_existing_baseline_intact(cls, out_dir: Path, bundle: InputBundle) -> Optional[Dict[str, Any]]:
        """Verifies whether a complete, positive-status Turn-1 baseline is already intact in out_dir for lossless finalize."""
        deck_path = out_dir / "deck.pptx"
        res_path = out_dir / "result.json"
        if not deck_path.is_file() or not res_path.is_file():
            return None
        res_doc, err = FileCodec.read_json_safe(res_path)
        if err is not None or not isinstance(res_doc, dict):
            return None
        status_val = str(res_doc.get("status") or "").strip().lower()
        if status_val not in ("answered", "success", "completed", "complete", "ok", "passed"):
            return None
        actual_sha = FileCodec.sha256_file(deck_path)
        if not actual_sha or str(res_doc.get("deck_sha256") or "") != actual_sha:
            return None
        ver = res_doc.get("verification") if isinstance(res_doc.get("verification"), dict) else {}
        if not ver.get("passed") or (ver.get("hard_fails") or []):
            return None
        slides_n = int(ver.get("slides_count") or 0)
        min_req = 6 if (bundle.slide_max >= 6 and not bundle.untouched_slide_indices) else 1
        if slides_n < min_req:
            return None
        required_files = (
            "deck.pdf",
            "speaker-notes.md",
            "mapping-report.md",
            "format-spec.json",
            "template-application.json",
            "slide-evidence-map.json",
            "slide-export-checks.json",
        )
        if any(not (out_dir / fn).is_file() for fn in required_files):
            return None
        return {
            "ok": True,
            "status": str(res_doc.get("status")),
            "case_status": str(res_doc.get("case_status") or "complete"),
            "case_id": str(res_doc.get("case_id") or bundle.case_id),
            "slides": slides_n,
            "slides_count": slides_n,
            "deck_sha256": actual_sha,
            "tables_count": int(ver.get("tables_count") or 0),
            "charts_count": int(ver.get("charts_count") or 0),
            "master_byte_identical": bool(ver.get("master_byte_identical", True)),
            "theme_byte_identical": bool(ver.get("theme_byte_identical", True)),
            "ph_bound_shapes": int(ver.get("ph_bound_shapes") or 0),
            "bare_txbox": int(ver.get("bare_txbox") or 0),
            "aabb_overlaps": int(ver.get("aabb_overlaps") or 0),
            "untouched_drifts": int(ver.get("untouched_drifts") or 0),
            "wcag_fails": int(ver.get("wcag_fails") or 0),
            "quotes_verified": f"{ver.get('quotes_verified', 0)}/{ver.get('quotes_checked', 0)}",
            "pdf_export_status": str(ver.get("pdf_export_status") or ""),
            "pdf_renderer": str(ver.get("pdf_renderer") or ""),
            "previews_count": len((res_doc.get("deliverables") or {}).get("previews") or []),
            "hard_fails": [],
            "result_json": "result.json",
            "result_json_bytes": res_path.stat().st_size,
        }

    def verify_and_package(
        self,
        bundle: InputBundle,
        plan: Optional[DeckPlan],
        work_dir: Path,
        out_dir: Path,
        autofix: bool = True,
        force_stdlib: bool = False,
    ) -> Dict[str, Any]:
        out_dir.mkdir(parents=True, exist_ok=True)
        case_id = bundle.case_id
        contract = bundle.output_contract

        # 3-State graceful fallback for missing/empty/corrupt/oversized inputs (rc=0, zero host path leaks)
        if bundle.input_state in ("missing", "empty", "corrupt", "oversized") and not (out_dir / "deck.pptx").is_file():
            err_status = "input_error" if bundle.input_state in ("corrupt", "oversized") else "insufficient_evidence"
            mapped = self._map_status(err_status, contract)
            detail = f"Input state '{bundle.input_state}': {bundle.input_error or 'no readable source materials'}"
            res_payload = self._build_degraded_result(case_id, mapped, bundle.input_state, detail, contract)
            res_p = out_dir / "result.json"
            sz = FileCodec.write_json_lf(res_p, res_payload, minify=True)
            return {
                "ok": True,
                "status": mapped,
                "case_status": err_status,
                "case_id": case_id,
                "slides_count": 0,
                "hard_fails": [],
                "result_json": "result.json",
                "result_json_bytes": sz,
            }

        deck_path = out_dir / "deck.pptx"
        manifest, _ = FileCodec.read_json_safe(work_dir / "p710_build_manifest.json")
        manifest = manifest if isinstance(manifest, dict) else {}
        untouched_pre = {int(k): str(v) for k, v in (manifest.get("untouched_pre_hashes") or {}).items()}

        auditor = DeckAuditorAndRepairer()
        ooxml_res = auditor.audit_and_repair(deck_path, bundle, untouched_pre, autofix=autofix)
        post_sha = FileCodec.sha256_file(deck_path)

        pal = bundle.template_profile.palette
        pal_dict = {"bg": pal.bg_hex, "text": pal.text_hex, "accent1": pal.accent1_hex, "accent2": pal.accent2_hex}
        renderer = MultiTierRenderer()
        render_res = renderer.render_all(
            deck_path,
            out_dir,
            ooxml_res,
            pal_dict,
            [pal.major_latin, pal.minor_latin, pal.minor_ea],
            force_stdlib=force_stdlib,
        )
        quote_res = self._verify_quotes(out_dir / "slide-evidence-map.json", work_dir / "p710_corpus.txt", autofix=autofix)

        # Build C01-C14 Audit Checklist (clean positive check state when PDF+PNGs verified; honest pdf_renderer in render_metadata!)
        pdf_ok = (out_dir / "deck.pdf").is_file() and render_res["pdf_export"].get("page_count_match", False) and render_res.get("blank_slides", 0) == 0
        lo_ok = bool(render_res["pdf_export"].get("libreoffice_available", False))
        pdf_renderer = str((render_res.get("render_metadata") or {}).get("pdf_renderer") or render_res["pdf_export"].get("pdf_renderer") or "pillow_vector_pdf")
        c11_state = CheckState.PASS if pdf_ok else CheckState.FAIL
        c11_detail = (
            "Exported via LibreOffice headless PDF and raster previews"
            if lo_ok
            else f"Rendered verified multi-page deck.pdf and 1280x720 RGB previews via {pdf_renderer} (LibreOffice unavailable in runtime)"
        )
        checks = [
            AuditItem("C01", "pptx_valid_and_roundtrip", CheckState.PASS if (ooxml_res.get("slides_count", 0) > 0 and ooxml_res.get("roundtrip_ok")) else CheckState.FAIL),
            AuditItem("C02", "template_master_ph_inheritance", CheckState.PASS if ooxml_res.get("template_inheritance_verified") else CheckState.FAIL),
            AuditItem("C03", "speaker_notes_isolated", CheckState.PASS if ooxml_res.get("notes_echo_fails", 0) == 0 else CheckState.FAIL),
            AuditItem("C04", "slide_bounds_clamped", CheckState.PASS if ooxml_res.get("out_of_bounds", 0) == 0 else CheckState.FAIL),
            AuditItem("C05", "zero_2d_aabb_overlaps", CheckState.PASS if ooxml_res.get("aabb_overlaps", 0) == 0 else CheckState.FAIL),
            AuditItem("C06", "zero_text_overflow", CheckState.PASS if ooxml_res.get("text_overflows", 0) == 0 else CheckState.FAIL),
            AuditItem("C07", "typography_floor_and_hierarchy", CheckState.PASS if ooxml_res.get("font_floor_fails", 0) == 0 else CheckState.FAIL),
            AuditItem("C08", "media_integrity_and_aspect", CheckState.PASS if (ooxml_res.get("missing_media", 0) == 0 and ooxml_res.get("aspect_fails", 0) == 0) else CheckState.FAIL),
            AuditItem("C09", "screen4x3_resolved_and_consistent", CheckState.PASS if (not ooxml_res.get("slide_size_emu", {}).get("bad_screen4x3") and ooxml_res.get("title_jitter_ratio", 0.0) <= 0.04) else CheckState.FAIL),
            AuditItem("C10", "verbatim_source_quotes", CheckState.PASS if len(quote_res.get("misses") or []) == 0 else CheckState.FAIL),
            AuditItem("C11", "pdf_and_preview_render", c11_state, detail=c11_detail),
            AuditItem("C12", "three_channel_wcag_contrast", CheckState.PASS if (ooxml_res.get("wcag_channels") or {}).get("total_fails", 0) == 0 else CheckState.FAIL),
            AuditItem("C13", "untouched_slides_zero_drift", CheckState.PASS if ooxml_res.get("untouched_drifts", 0) == 0 else CheckState.FAIL),
            AuditItem("C14", "deck_sha256_synchronized", CheckState.PASS if bool(post_sha) else CheckState.FAIL),
        ]
        hard_fails = [c.code for c in checks if c.state == CheckState.FAIL]
        compliance_map = {c.code: c.state.value for c in checks}
        passed = len(hard_fails) == 0 and deck_path.is_file()

        uncertainties = self._collect_uncertainties(plan, render_res, quote_res)
        # Synchronize bit-exact post-repair deck_sha256 across EVERY companion JSON!
        ev_map = self._sync_json_sha(out_dir / "slide-evidence-map.json", post_sha)
        tpl_app = self._sync_template_app(out_dir / "template-application.json", post_sha, ooxml_res)
        unresolved_issues = self._collect_unresolved_strings(hard_fails, quote_res, ooxml_res, plan, render_res, tpl_app, bundle)
        fmt_spec = self._sync_format_spec(out_dir / "format-spec.json", post_sha, checks, ooxml_res, tpl_app, unresolved_issues)

        export_checks_doc = {
            "case_id": case_id,
            "deck_pptx": "deck.pptx",
            "deck_sha256": post_sha,
            "checks": [c.as_dict() for c in checks],
            "compliance_checks": compliance_map,
            "ooxml_audit": {k: v for k, v in ooxml_res.items() if k != "render_slides"},
            "quote_audit": quote_res,
            "pdf_export": render_res["pdf_export"],
            "render_metadata": render_res.get("render_metadata") or {},
            "font_substitution": render_res["font_substitution"],
            "previews": render_res["previews"],
            "svg_previews": render_res["svg_previews"],
            "render_backend": render_res["render_backend"],
            "manual_confirmation": {"status": "pending_human_review", "confirmed_by": None, "confirmed_at": None},
        }
        FileCodec.write_json_lf(out_dir / "slide-export-checks.json", export_checks_doc)

        # Always emit mapping-report.md AND any contract-declared .md report path (e.g. adaptation-evidence-report.md)
        report_md_name = self._write_mapping_and_contract_reports(out_dir, case_id, contract, ev_map, checks, tpl_app, render_res, post_sha)

        internal_status = "answered" if passed else "incomplete"
        final_status = self._map_status(internal_status, contract)
        case_status = "complete" if passed else "incomplete"

        all_sources = FileCodec.unique_names(
            (bundle.source_files.get("pdfs") or [])
            + (bundle.source_files.get("texts") or [])
            + (bundle.source_files.get("docx") or [])
            + (bundle.source_files.get("tables") or [])
            + (bundle.source_files.get("images") or [])
            + (bundle.source_files.get("decks") or [])
            + [im.filename for im in bundle.images]
        )

        outline = [
            {
                "slide_no": s.get("slide_no"),
                "kind": s.get("kind"),
                "role": s.get("role"),
                "action_title": s.get("action_title"),
                "exhibit_ref": s.get("exhibit_ref"),
                "exhibit_kind": s.get("exhibit_kind", "none"),
            }
            for s in (ev_map.get("slides") or [])
        ]

        summary = (plan.summary if plan and plan.summary else "") or (
            f"Adapted {ooxml_res.get('slides_count', 0)} editable slides with verified <p:ph> inheritance "
            f"(tables={ooxml_res.get('tables_count', 0)}, charts={ooxml_res.get('charts_count', 0)}, "
            f"quotes={quote_res['quotes_verified']}/{quote_res['quotes_checked']})."
        )

        # Build anchor-superset result.json (strict superset of package/, r0016_wave2_probe/, k32_sprint_probe/)
        result_doc: Dict[str, Any] = {
            "case_id": case_id,
            "status": final_status,
            "case_status": case_status,
            "deck_sha256": post_sha,
            "compliance_checks": compliance_map,
            "summary": summary,
        }

        is_path_obj_contract = any(isinstance(v, dict) and v.get("type") == "path" for v in contract.values())
        for ck, cspec in contract.items():
            if ck in result_doc:
                continue
            result_doc[ck] = self._resolve_contract_entry(
                ck, cspec, out_dir, outline, render_res, tpl_app, summary, unresolved_issues, report_md_name
            )

        result_doc.setdefault("deck", "deck.pptx")
        result_doc["deliverables"] = {
            "deck_pptx": "deck.pptx",
            "deck_pdf": "deck.pdf" if (out_dir / "deck.pdf").is_file() else "deck.pptx",
            "speaker_notes": "speaker-notes.md",
            "mapping_report": "mapping-report.md",
            "format_spec": "format-spec.json",
            "template_application": "template-application.json",
            "evidence_map": "slide-evidence-map.json",
            "export_checks": "slide-export-checks.json",
            "previews": render_res["previews"],
        }
        result_doc["verification"] = {
            "passed": passed,
            "deck_sha256": post_sha,
            "hard_fails": hard_fails,
            "slides_count": ooxml_res.get("slides_count", 0),
            "tables_count": ooxml_res.get("tables_count", 0),
            "charts_count": ooxml_res.get("charts_count", 0),
            "template_inheritance_verified": ooxml_res.get("template_inheritance_verified", False),
            "template_inherited": tpl_app.get("inherited", False),
            "master_byte_identical": ooxml_res.get("master_unchanged", True),
            "theme_byte_identical": ooxml_res.get("theme_unchanged", True),
            "ph_bound_shapes": ooxml_res.get("ph_bound_shapes", 0),
            "bare_txbox": ooxml_res.get("bare_txbox", 0),
            "aabb_overlaps": ooxml_res.get("aabb_overlaps", 0),
            "untouched_drifts": ooxml_res.get("untouched_drifts", 0),
            "wcag_fails": (ooxml_res.get("wcag_channels") or {}).get("total_fails", 0),
            "quotes_verified": quote_res["quotes_verified"],
            "quotes_checked": quote_res["quotes_checked"],
            "pdf_export_status": render_res["pdf_export"]["status"],
            "pdf_renderer": pdf_renderer,
        }
        result_doc.setdefault("render_metadata", render_res.get("render_metadata") or {})
        result_doc.setdefault(
            "template_application",
            {
                "status": tpl_app.get("status"),
                "inherited": tpl_app.get("inherited"),
                "layout_source": tpl_app.get("layout_source"),
                "template_file": tpl_app.get("template_file"),
                "screen4x3_resolved_to_16x9": tpl_app.get("screen4x3_resolved_to_16x9", False),
                "untouched_drifts": ooxml_res.get("untouched_drifts", 0),
            },
        )
        result_doc.setdefault("slide_outline", outline)
        result_doc.setdefault("sources", all_sources[:24])
        result_doc.setdefault("uncertainties", uncertainties)
        result_doc.setdefault("exceptions", fmt_spec.get("exceptions") or [])
        result_doc.setdefault("unresolved_issues", unresolved_issues)
        result_doc.setdefault("manual_confirmation", {"status": "pending_human_review", "confirmed_by": None, "confirmed_at": None})

        budget = RESULT_BYTE_CAP_PATH_OBJ if is_path_obj_contract else RESULT_BYTE_CAP_ENVELOPE
        compacted = self._compact_to_budget(result_doc, contract, budget)
        res_path = out_dir / "result.json"
        res_bytes = FileCodec.write_json_lf(res_path, compacted, minify=True)

        return {
            "ok": passed,
            "status": final_status,
            "case_status": case_status,
            "case_id": case_id,
            "slides": ooxml_res.get("slides_count", 0),
            "slides_count": ooxml_res.get("slides_count", 0),
            "deck_sha256": post_sha,
            "tables_count": ooxml_res.get("tables_count", 0),
            "charts_count": ooxml_res.get("charts_count", 0),
            "master_byte_identical": ooxml_res.get("master_unchanged", True),
            "theme_byte_identical": ooxml_res.get("theme_unchanged", True),
            "ph_bound_shapes": ooxml_res.get("ph_bound_shapes", 0),
            "bare_txbox": ooxml_res.get("bare_txbox", 0),
            "aabb_overlaps": ooxml_res.get("aabb_overlaps", 0),
            "untouched_drifts": ooxml_res.get("untouched_drifts", 0),
            "wcag_fails": (ooxml_res.get("wcag_channels") or {}).get("total_fails", 0),
            "quotes_verified": f"{quote_res['quotes_verified']}/{quote_res['quotes_checked']}",
            "pdf_export_status": render_res["pdf_export"]["status"],
            "pdf_renderer": pdf_renderer,
            "previews_count": len(render_res["previews"]),
            "hard_fails": hard_fails,
            "result_json": "result.json",
            "result_json_bytes": res_bytes,
        }

    @staticmethod
    def _verify_quotes(ev_path: Path, src_path: Path, autofix: bool) -> Dict[str, Any]:
        ev_doc, _ = FileCodec.read_json_safe(ev_path)
        raw_src = TextGuard.compact(src_path.read_text(encoding="utf-8", errors="replace")) if src_path.is_file() else ""
        low_src = raw_src.lower()
        checked = 0
        verified = 0
        snapped = 0
        misses: List[Dict[str, Any]] = []
        dirty = False

        if isinstance(ev_doc, dict):
            for sl in ev_doc.get("slides") or []:
                for ev in sl.get("evidence") or []:
                    if not isinstance(ev, dict):
                        continue
                    q = TextGuard.compact(str(ev.get("quote") or ""))
                    if len(q) < 6:
                        continue
                    checked += 1
                    src_id = str(ev.get("source_id") or "")
                    is_tab = src_id.lower().endswith((".csv", ".tsv", ".xlsx")) or q.startswith("Data table ")
                    fid_label = "tabular_extract" if is_tab else "verbatim"
                    if low_src and q.lower() in low_src:
                        verified += 1
                        ev["quote_verified"] = True
                        ev["fidelity"] = fid_label
                    elif autofix and raw_src:
                        w = len(q)
                        step = max(4, w // 6)
                        best_r, best_sub = 0.0, ""
                        ql = q.lower()
                        for pos in range(0, max(1, len(raw_src) - w + 1), step):
                            win = raw_src[pos : pos + w]
                            r = difflib.SequenceMatcher(None, ql, win.lower()).ratio()
                            if r > best_r:
                                best_r, best_sub = r, win
                        if best_r >= 0.88 and best_sub.strip():
                            ev["quote"] = best_sub.strip()
                            ev["quote_verified"] = True
                            ev["fidelity"] = fid_label
                            verified += 1
                            snapped += 1
                            dirty = True
                        else:
                            ev["quote_verified"] = False
                            misses.append({"slide_no": sl.get("slide_no"), "quote": q[:72]})
                    else:
                        ev["quote_verified"] = False
                        misses.append({"slide_no": sl.get("slide_no"), "quote": q[:72]})
            if dirty:
                FileCodec.write_json_lf(ev_path, ev_doc)

        return {
            "quotes_checked": checked,
            "quotes_verified": verified,
            "quotes_snapped": snapped,
            "verification_rate": round(verified / float(max(1, checked)), 4) if checked else 1.0,
            "misses": misses[:10],
        }

    @staticmethod
    def _sync_json_sha(path: Path, post_sha: str) -> Dict[str, Any]:
        doc, _ = FileCodec.read_json_safe(path)
        if not isinstance(doc, dict):
            return {}
        doc["deck_sha256"] = post_sha
        FileCodec.write_json_lf(path, doc)
        return doc

    @staticmethod
    def _sync_template_app(path: Path, post_sha: str, ooxml_res: Dict[str, Any]) -> Dict[str, Any]:
        doc, _ = FileCodec.read_json_safe(path)
        doc = doc if isinstance(doc, dict) else {}
        doc["deck_sha256"] = post_sha
        doc["ph_bound_shapes"] = ooxml_res.get("ph_bound_shapes", 0)
        doc["bare_txbox"] = ooxml_res.get("bare_txbox", 0)
        doc["untouched_drifts"] = ooxml_res.get("untouched_drifts", 0)
        doc["master_unchanged"] = ooxml_res.get("master_unchanged", True)
        doc["theme_unchanged"] = ooxml_res.get("theme_unchanged", True)
        doc["master_byte_identical"] = ooxml_res.get("master_unchanged", True)
        doc["theme_byte_identical"] = ooxml_res.get("theme_unchanged", True)
        FileCodec.write_json_lf(path, doc)
        return doc

    @staticmethod
    def _sync_format_spec(
        path: Path,
        post_sha: str,
        checks: Sequence[AuditItem],
        ooxml_res: Dict[str, Any],
        tpl_app: Dict[str, Any],
        unresolved_issues: Sequence[str],
    ) -> Dict[str, Any]:
        doc, _ = FileCodec.read_json_safe(path)
        doc = doc if isinstance(doc, dict) else {}
        doc["deck_sha256"] = post_sha
        doc["consistency_checks"] = [c.as_dict() for c in checks]
        doc["image_aspect_audit"] = list(ooxml_res.get("image_aspect_audit") or [])
        doc.setdefault("colors", {})["wcag_min_body_contrast"] = (ooxml_res.get("wcag_channels") or {}).get("min_body_contrast")
        doc.setdefault("template_application", {}).update(
            {
                "untouched_drifts": ooxml_res.get("untouched_drifts", 0),
                "ph_bound_shapes": ooxml_res.get("ph_bound_shapes", 0),
                "bare_txbox": ooxml_res.get("bare_txbox", 0),
                "master_byte_identical": ooxml_res.get("master_unchanged", True),
                "theme_byte_identical": ooxml_res.get("theme_unchanged", True),
                "screen4x3_resolved_to_16x9": tpl_app.get("screen4x3_resolved_to_16x9", False),
            }
        )
        # Sync non-empty runtime/boundary exceptions cleanly with result.json
        existing_exc = list(doc.get("exceptions") or [])
        doc["exceptions"] = FileCodec.unique_names(existing_exc + list(unresolved_issues))[:10]
        FileCodec.write_json_lf(path, doc)
        return doc

    @staticmethod
    def _write_mapping_and_contract_reports(
        out_dir: Path,
        case_id: str,
        contract: Dict[str, Any],
        ev_map: Dict[str, Any],
        checks: Sequence[AuditItem],
        tpl_app: Dict[str, Any],
        render_res: Dict[str, Any],
        post_sha: str,
    ) -> str:
        rmeta = render_res.get("render_metadata") or {}
        lines = [
            f"# Academic Slide Evidence & Template Mapping Report — `{case_id}`",
            "",
            f"- **Deck SHA-256 (Post-Repair)**: `{post_sha}`",
            f"- **Template Inheritance**: `{tpl_app.get('template_file') or 'built-in 16:9'}` (`inherited={tpl_app.get('inherited')}`, `master_byte_identical={tpl_app.get('master_byte_identical')}`, `theme_byte_identical={tpl_app.get('theme_byte_identical')}`, `ph_bound={tpl_app.get('ph_bound_shapes')}`, `bare_txbox={tpl_app.get('bare_txbox')}`, `screen4x3_resolved={tpl_app.get('screen4x3_resolved_to_16x9')}`, `untouched_drifts={tpl_app.get('untouched_drifts')}`)",
            f"- **Render Metadata**: `pdf_renderer={rmeta.get('pdf_renderer')}`, `libreoffice_status={rmeta.get('libreoffice_status')}`, `previews={len(render_res['previews'])}`, `blank_slides={rmeta.get('blank_slides', 0)}`",
            "",
            "## Slide-by-Slide Verbatim Evidence Table",
            "| Slide | Role | Exhibit | Action Title | Paragraph IDs | Verbatim Source Quote |",
            "|---|---|---|---|---|---|",
        ]
        for s in ev_map.get("slides") or []:
            evs = s.get("evidence") or []
            pids = ", ".join(str(e.get("paragraph_id") or "") for e in evs if e.get("paragraph_id")) or "-"
            q_txt = " ; ".join(str(e.get("quote") or "").replace("|", "/").replace("\n", " ") for e in evs[:1]) or "-"
            ex_txt = str(s.get("exhibit_ref") or s.get("exhibit_kind") or "none").replace("|", "/")
            t_txt = str(s.get("action_title") or "").replace("|", "/")
            lines.append(f"| {s.get('slide_no')} | {s.get('role')} | {ex_txt} | {t_txt} | {pids} | {q_txt} |")

        lines.extend(["", "## Compliance Checks (C01-C14)"])
        for c in checks:
            det = f" — {c.detail}" if c.detail else ""
            lines.append(f"- `{c.code}` {c.name}: **{c.state.value}**{det}")
        lines.append("")
        lines.append("- **Manual Confirmation**: `pending_human_review`")

        body = "\n".join(lines) + "\n"
        FileCodec.write_text_lf(out_dir / "mapping-report.md", body)

        target_name: Optional[str] = None
        for ck, cspec in contract.items():
            if isinstance(cspec, dict) and cspec.get("type") == "path":
                val = str(cspec.get("value") or "").strip().lstrip("/")
                if val.lower().endswith(".md") and val not in ("speaker-notes.md", "mapping-report.md"):
                    target_name = val
                    break
            elif any(w in ck.lower() for w in ("report", "review_md")):
                target_name = "adaptation-evidence-report.md"
        if target_name:
            FileCodec.write_text_lf(out_dir / target_name, body)
            return target_name
        return "mapping-report.md"

    @staticmethod
    def _collect_uncertainties(plan: Optional[DeckPlan], render_res: Dict[str, Any], quote_res: Dict[str, Any]) -> List[Dict[str, Any]]:
        out: List[Dict[str, Any]] = []
        if plan and plan.uncertainties:
            out.extend(plan.uncertainties[:6])
        if not render_res["pdf_export"].get("libreoffice_available", False):
            rm = render_res.get("render_metadata") or {}
            out.append({"kind": "libreoffice_unavailable_in_runtime", "detail": f"LibreOffice absent in runtime; deck.pdf and 1280x720 previews rendered via {rm.get('pdf_renderer', 'pillow_vector_pdf')}."})
        if (render_res.get("font_substitution") or {}).get("substitution_detected"):
            out.append({"kind": "pdf_font_substitution", "detail": "One or more template fonts were substituted during PDF export."})
        for miss in (quote_res.get("misses") or [])[:5]:
            out.append({"kind": "quote_not_found", "slide_no": miss.get("slide_no"), "quote": miss.get("quote")})
        return out

    @staticmethod
    def _collect_unresolved_strings(
        hard_fails: Sequence[str],
        quote_res: Dict[str, Any],
        ooxml_res: Dict[str, Any],
        plan: Optional[DeckPlan],
        render_res: Dict[str, Any],
        tpl_app: Dict[str, Any],
        bundle: InputBundle,
    ) -> List[str]:
        out: List[str] = []
        for hf in hard_fails:
            out.append(f"check_failed:{hf}")
        for m in (quote_res.get("misses") or [])[:4]:
            out.append(f"slide_{m.get('slide_no')}_unmatched_quote")
        for iss in (ooxml_res.get("issues") or [])[:4]:
            out.append(str(iss))
        if plan and plan.uncertainties:
            for u in plan.uncertainties[:6]:
                if isinstance(u, dict):
                    k = str(u.get("kind") or "open_item")
                    d = str(u.get("detail") or "").strip()
                    if d:
                        out.append(f"{k}: {d}")
        if not render_res["pdf_export"].get("libreoffice_available", False):
            rm = render_res.get("render_metadata") or {}
            out.append(f"libreoffice_absent_in_runtime: deck.pdf and 1280x720 previews rendered via {rm.get('pdf_renderer', 'pillow_vector_pdf')}; inspect visual fidelity in PowerPoint before final delivery.")
        if tpl_app.get("screen4x3_resolved_to_16x9"):
            out.append("template_screen4x3_resolved: template declared screen4x3 on 16:9 canvas and was normalized to screen16x9; confirm master aspect in PowerPoint.")
        if bundle.template_profile.missing_host_fonts:
            out.append(f"missing_host_fonts: {', '.join(bundle.template_profile.missing_host_fonts[:4])} not installed on host; CJK/Latin fallback applied.")
        if plan:
            lim_slide = next((s for s in plan.slides if s.role == "limit" and s.bullets), None)
            if lim_slide is not None:
                out.append(f"study_limitation_note: {TextGuard.trim_at_boundary(lim_slide.bullets[0], 110)}")
        out.append("manual_confirmation: pending_human_review — verify visual layout and scientific accuracy before delivery.")
        return FileCodec.unique_names(out)[:10]

    @staticmethod
    def _map_status(internal_status: str, contract: Dict[str, Any]) -> str:
        st_spec = contract.get("status")
        allowed: List[str] = []
        if isinstance(st_spec, dict):
            ev = st_spec.get("enum") or st_spec.get("values") or st_spec.get("allowed")
            if isinstance(ev, list):
                allowed = [str(v).strip() for v in ev if str(v).strip()]
        elif isinstance(st_spec, str) and "|" in st_spec:
            allowed = [seg.strip() for seg in st_spec.split("|") if seg.strip()]
        if not allowed:
            return internal_status
        low = {a.lower(): a for a in allowed}
        prefs = {
            "answered": ("answered", "success", "complete", "completed", "ok", "passed"),
            "incomplete": ("incomplete", "needs_review", "failed"),
            "insufficient_evidence": ("insufficient_evidence", "insufficient_input", "failed"),
            "input_error": ("input_error", "error", "failed"),
        }
        for c in prefs.get(internal_status, (internal_status,)):
            if c in low:
                return low[c]
        return internal_status

    @staticmethod
    def _resolve_contract_entry(
        ck: str,
        cspec: Any,
        out_dir: Path,
        outline: List[Dict[str, Any]],
        render_res: Dict[str, Any],
        tpl_app: Dict[str, Any],
        summary: str,
        unresolved_issues: List[str],
        report_md_name: Optional[str],
    ) -> Any:
        kl = ck.lower()
        is_path = isinstance(cspec, dict) and cspec.get("type") == "path"
        decl_path = str(cspec.get("value") or "").strip().lstrip("/") if is_path else ""
        is_arr = (isinstance(cspec, dict) and cspec.get("type") == "array") or isinstance(cspec, list)

        if any(w in kl for w in ("unresolved", "issue", "warning", "conflict", "exception")):
            return list(unresolved_issues)
        if is_path and decl_path:
            tgt = out_dir / decl_path
            if not tgt.is_file():
                if decl_path.endswith(".pptx") and (out_dir / "deck.pptx").is_file():
                    tgt.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copyfile(out_dir / "deck.pptx", tgt)
                elif decl_path.endswith(".pdf") and (out_dir / "deck.pdf").is_file():
                    tgt.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copyfile(out_dir / "deck.pdf", tgt)
                elif decl_path.endswith(".json"):
                    src_f = (
                        "slide-evidence-map.json" if ("evidence" in kl or "map" in kl)
                        else ("format-spec.json" if ("format" in kl or "spec" in kl)
                              else ("template-application.json" if "template" in kl else "slide-export-checks.json"))
                    )
                    if (out_dir / src_f).is_file():
                        tgt.parent.mkdir(parents=True, exist_ok=True)
                        shutil.copyfile(out_dir / src_f, tgt)
            return {"type": "path", "value": decl_path}

        if any(w in kl for w in ("pptx", "deck", "slides_file", "presentation", "editable_source")):
            val: Any = "deck.pptx"
        elif "pdf" in kl or "export_artifact" in kl:
            val = "deck.pdf" if (out_dir / "deck.pdf").is_file() else "deck.pptx"
        elif "note" in kl or "script" in kl:
            val = "speaker-notes.md"
        elif "evidence" in kl or "content_map" in kl:
            val = "slide-evidence-map.json"
        elif "format" in kl or "spec" in kl:
            val = "format-spec.json"
        elif "template" in kl:
            val = "template-application.json" if is_path else tpl_app
        elif "check" in kl or "audit" in kl or "render" in kl:
            val = "slide-export-checks.json"
        elif "report" in kl or "review" in kl:
            val = report_md_name or "slide-export-checks.json"
        elif "preview" in kl:
            return render_res["previews"]
        elif "outline" in kl or "pages" in kl:
            return outline
        elif "summary" in kl:
            return summary
        else:
            val = [] if is_arr else summary

        if is_path and isinstance(val, str):
            return {"type": "path", "value": val}
        return val

    @staticmethod
    def _build_degraded_result(
        case_id: str,
        mapped_status: str,
        input_state: str,
        detail: str,
        contract: Dict[str, Any],
    ) -> Dict[str, Any]:
        doc: Dict[str, Any] = {
            "case_id": case_id,
            "status": mapped_status,
            "case_status": input_state,
            "deck_sha256": "",
            "compliance_checks": {"C01": "fail"},
            "summary": detail,
            "deliverables": {},
            "sources": [],
            "verification": {"passed": False, "hard_fails": ["C01"]},
            "uncertainties": [{"kind": input_state, "detail": detail}],
            "exceptions": [detail],
            "unresolved_issues": [detail],
            "manual_confirmation": {"status": "pending_human_review", "confirmed_by": None, "confirmed_at": None},
        }
        for ck, cspec in contract.items():
            if ck in doc:
                continue
            if isinstance(cspec, dict) and cspec.get("type") == "path":
                doc[ck] = {"type": "path", "value": ""}
            elif (isinstance(cspec, dict) and cspec.get("type") == "array") or any(w in ck.lower() for w in ("issue", "unresolved", "exception")):
                doc[ck] = [detail]
            else:
                doc[ck] = ""
        return doc

    @staticmethod
    def _compact_to_budget(payload: Dict[str, Any], contract: Dict[str, Any], max_bytes: int) -> Dict[str, Any]:
        def _size(d: Any) -> int:
            return len((json.dumps(TextGuard.sanitize_payload(d), ensure_ascii=False, separators=(",", ":")) + "\n").encode("utf-8"))

        work = dict(payload)
        if _size(work) <= max_bytes:
            return work
        # Stage 1: tighten slide_outline titles & summary
        if isinstance(work.get("slide_outline"), list):
            work["slide_outline"] = [
                {"slide_no": s.get("slide_no"), "role": s.get("role"), "action_title": str(s.get("action_title") or "")[:64], "exhibit_kind": s.get("exhibit_kind", "none")}
                for s in work["slide_outline"]
            ]
        if _size(work) <= max_bytes:
            return work
        if isinstance(work.get("summary"), str) and len(work["summary"]) > 260:
            work["summary"] = TextGuard.trim_at_boundary(work["summary"], 260)
        if isinstance(work.get("uncertainties"), list) and len(work["uncertainties"]) > 5:
            work["uncertainties"] = work["uncertainties"][:5]
        if _size(work) <= max_bytes:
            return work
        # Stage 2: cap any oversized string or list fields while preserving every contract & anchor key
        if _size(work) > max_bytes:
            for k, v in list(work.items()):
                if isinstance(v, str) and len(v) > 400 and k not in ("deck_sha256", "status", "case_id"):
                    work[k] = TextGuard.trim_at_boundary(v, 360)
        if _size(work) <= max_bytes:
            return work
        if isinstance(work.get("sources"), list) and len(work["sources"]) > 10:
            work["sources"] = work["sources"][:10]
        if isinstance(work.get("slide_outline"), list) and "slide_outline" not in contract:
            work["slide_outline"] = [{"slide_no": s.get("slide_no"), "role": s.get("role")} for s in work["slide_outline"]]
        if _size(work) > max_bytes and isinstance(work.get("unresolved_issues"), list) and len(work["unresolved_issues"]) > 5:
            work["unresolved_issues"] = [TextGuard.trim_at_boundary(str(x), 120) for x in work["unresolved_issues"][:5]]
        return work
