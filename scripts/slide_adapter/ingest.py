"""Four-topology input discovery, OOXML template/starting-deck profiling, and multi-format corpus harvesting."""

from __future__ import annotations

import csv
import io
import re
import shutil
import struct
import subprocess
import xml.etree.ElementTree as ET
import zipfile
import zlib
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple

from .schema import (
    CANVAS_16X9_CX,
    CANVAS_16X9_CY,
    CHUNK_BYTE_CAP,
    XML_NS,
    BoxEmu,
    ColorMath,
    ExtractedTable,
    FileCodec,
    ImageAsset,
    LayoutDescriptor,
    PlaceholderSlot,
    SourceParagraph,
    TemplateProfile,
    TextGuard,
    ThemePalette,
)

_IMAGE_EXTS = {".png", ".jpg", ".jpeg", ".webp", ".svg"}
_TEXT_EXTS = {".md", ".txt", ".tex", ".rst"}
_TABLE_EXTS = {".csv", ".tsv", ".xlsx"}
_DECK_EXTS = {".pptx", ".potx"}

_SECTION_PATTERNS: Tuple[Tuple[str, re.Pattern[str]], ...] = (
    ("limit", re.compile(r"\b(?:limit\w*|caveat\w*|boundar\w*|assum\w*|future\s+work|threat\w*|shortcoming\w*|constraint\w*)|局限|限制|边界|不足", re.I)),
    ("conclusion", re.compile(r"\b(?:conclu\w*|summar\w*|takeaway\w*|outlook\w*|closing|impact\w*)|结论|总结|小结|启示|展望", re.I)),
    ("result", re.compile(r"\b(?:result\w*|experiment\w*|benchmark\w*|performanc\w*|evaluat\w*|ablat\w*|compar\w*|table\s+\d|fig\.?\s*\d|metric\w*|improv\w*|gain\w*)|实验结果|定量|性能|对比|指标|消融|表\s*\d|图\s*\d", re.I)),
    ("method", re.compile(r"\b(?:method\w*|approach\w*|architect\w*|fabricat\w*|protocol\w*|algorithm\w*|pipeline\w*|design\w*|setup\w*|synthes\w*|procedur\w*|model\w*)|方法|架构|工艺|算法|实验设计|制备|流程|工程", re.I)),
    ("question", re.compile(r"\b(?:introduc\w*|motiv\w*|problem\w*|background\w*|challeng\w*|bottleneck\w*|question\w*|objectiv\w*|gap\w*|abstract\w*)|引言|背景|研究问题|动机|痛点|摘要", re.I)),
)

_UNIT_HEADER_RE = re.compile(r"[\(\[（【]\s*([^)\]）】]{1,24})\s*[\)\]）】]")
_SUFFIX_UNIT_MAP: Tuple[Tuple[re.Pattern[str], str], ...] = (
    (re.compile(r"(?:^|_)wt_pct$", re.I), "wt%"),
    (re.compile(r"(?:^|_)vol_pct$", re.I), "vol%"),
    (re.compile(r"(?:^|_)pct$", re.I), "%"),
    (re.compile(r"(?:^|_)mA_cm2$", re.I), "mA/cm2"),
    (re.compile(r"(?:^|_)mg_cm2$", re.I), "mg/cm2"),
    (re.compile(r"(?:^|_)mAh_g$", re.I), "mAh/g"),
    (re.compile(r"(?:^|_)dB_m$", re.I), "dB/m"),
    (re.compile(r"(?:^|_)dB_cm$", re.I), "dB/cm"),
    (re.compile(r"(?:^|_)nm_K$", re.I), "nm/K"),
    (re.compile(r"(?:^|_)mV$", re.I), "mV"),
    (re.compile(r"(?:^|_)V$"), "V"),
    (re.compile(r"(?:^|_)eV$"), "eV"),
    (re.compile(r"(?:^|_)nm$", re.I), "nm"),
    (re.compile(r"(?:^|_)um$", re.I), "um"),
    (re.compile(r"(?:^|_)GHz$", re.I), "GHz"),
    (re.compile(r"(?:^|_)K$"), "K"),
    (re.compile(r"(?:^|_)h$"), "h"),
)
_FIG_CITE_RE = re.compile(r"(?:\bFig(?:ure)?\.?\s*|图\s*)0*(\d+)", re.I)
_IMG_NUM_RE = re.compile(r"(?:fig(?:ure)?|图)[_\-\s]*0*(\d+)", re.I)
_SLIDE_RANGE_RE = re.compile(r"(\d{1,2})\s*(?:[-–—~到至]\s*(\d{1,2}))?\s*(?:slides?|pages?|页|张)", re.I)
_DURATION_RE = re.compile(r"(\d{1,2})\s*(?:-?\s*min(?:ute)?s?|分钟)", re.I)
_UNTOUCHED_RE = re.compile(
    r"(?:keep|preserve|lock|leave)\s+slides?\s+([\d,\s&and]+?)\s+(?:unchanged|untouched|as[- ]is|intact)"
    r"|(?:保留|保持)\s*第?\s*([\d,、，\s和与]+?)\s*页(?:不变|原样|未改)",
    re.I,
)


@dataclass
class InputBundle:
    topology: str
    input_state: str
    input_error: Optional[str]
    case_path: Optional[Path]
    input_root: Optional[Path]
    case_id: str
    case_data: Dict[str, Any]
    output_contract: Dict[str, Any]
    task_text: str
    language: str
    target_slides: int
    slide_min: int
    slide_max: int
    duration_min: int
    audience: str
    untouched_slide_indices: List[int]
    template_profile: TemplateProfile
    starting_deck_path: Optional[Path]
    starting_deck_slides: List[Dict[str, Any]]
    paragraphs: List[SourceParagraph]
    tables: List[ExtractedTable]
    images: List[ImageAsset]
    source_files: Dict[str, List[str]] = field(default_factory=dict)
    diagnostics: List[str] = field(default_factory=list)
    chunk_files: List[str] = field(default_factory=list)
    missing_referenced_figures: List[str] = field(default_factory=list)


def _xml_tag(prefix: str, local: str) -> str:
    return f"{{{XML_NS[prefix]}}}{local}"


def _parse_int(val: Any, default: int = 0) -> int:
    try:
        return int(round(float(str(val).strip())))
    except (ValueError, TypeError):
        return default


def _extract_xfrm(elem: Optional[ET.Element]) -> Optional[BoxEmu]:
    if elem is None:
        return None
    xfrm = elem.find(f".//{_xml_tag('a', 'xfrm')}")
    if xfrm is None:
        return None
    off = xfrm.find(_xml_tag("a", "off"))
    ext = xfrm.find(_xml_tag("a", "ext"))
    if off is None or ext is None:
        return None
    w = _parse_int(ext.attrib.get("cx"), 0)
    h = _parse_int(ext.attrib.get("cy"), 0)
    if w <= 0 or h <= 0:
        return None
    return BoxEmu(_parse_int(off.attrib.get("x"), 0), _parse_int(off.attrib.get("y"), 0), w, h)


def _detect_section_hint(text: str) -> str:
    head = text[:260]
    for label, pat in _SECTION_PATTERNS:
        if pat.search(head):
            return label
    for label, pat in _SECTION_PATTERNS:
        if pat.search(text):
            return label
    return "general"


class TopologyResolver:
    """Resolves input files cleanly across all 4 Harbor / Wenyon / CLI topologies."""

    @staticmethod
    def _inspect_dir_candidate(d: Path, label: str) -> Optional[Tuple[str, Optional[Path], Path, Optional[str]]]:
        if not d.is_dir():
            return None
        for cand in ("case.json", "input.json", "input_manifest.json"):
            cf = d / cand
            if cf.is_file():
                return f"{label}:{cand}", cf, d, None
        if any(d.iterdir()):
            return f"{label}:dir_only", None, d, None
        return None

    @classmethod
    def locate(
        cls,
        case_arg: Optional[Path],
        input_arg: Optional[Path],
        work_dir: Optional[Path] = None,
    ) -> Tuple[str, Optional[Path], Optional[Path], Optional[str]]:
        # Topology 4: explicit --case / --input CLI argument
        for flag_label, arg in (("cli_case", case_arg), ("cli_input", input_arg)):
            if arg is None:
                continue
            p = Path(arg)
            if p.is_file():
                return flag_label, p, p.parent, None
            if p.is_dir():
                hit = cls._inspect_dir_candidate(p, flag_label)
                if hit is not None:
                    return hit
                # Empty directory: if default /input is empty, still probe sandbox sibling input/
                if str(arg).replace("\\", "/").rstrip("/") != "/input":
                    return f"{flag_label}:dir_empty", None, p, "empty"
            else:
                # Non-default explicit missing path must honestly return missing (3-state safety)
                if str(arg).replace("\\", "/").rstrip("/") != "/input":
                    return flag_label, p, p.parent, "missing"

        # Sandbox-relative input directory discovery (supports local harness replay where /app/work sits beside /input)
        if work_dir is not None:
            wd = Path(work_dir).resolve()
            for rel_label, cand_dir in (
                ("sandbox_grandparent_input", wd.parent.parent / "input"),
                ("sandbox_parent_input", wd.parent / "input"),
            ):
                hit = cls._inspect_dir_candidate(cand_dir, rel_label)
                if hit is not None:
                    return hit

        # Topology 1: /input/case.json
        p_case = Path("/input/case.json")
        if p_case.is_file():
            return "harbor_case_json", p_case, p_case.parent, None

        # Topology 2: /input/input.json
        p_in = Path("/input/input.json")
        if p_in.is_file():
            return "harbor_input_json", p_in, p_in.parent, None

        # Topology 3: Wenyon environment/cases/C01/input.json (or /input/environment/...)
        wenyon_candidates = [
            Path("environment/cases/C01/input.json"),
            Path("/input/environment/cases/C01/input.json"),
        ]
        env_cases_dir = Path("environment/cases")
        if env_cases_dir.is_dir():
            for child in sorted(env_cases_dir.iterdir()):
                cand = child / "input.json"
                if cand.is_file() and cand not in wenyon_candidates:
                    wenyon_candidates.append(cand)
        for wc in wenyon_candidates:
            if wc.is_file():
                return "wenyon_cases_json", wc, wc.parent, None

        # Topology 3b: /input directory without case.json (e.g. original.png + task.md or raw PDF/MD)
        p_dir = Path("/input")
        if p_dir.is_dir():
            has_any = any(p_dir.iterdir())
            return ("harbor_dir_only" if has_any else "harbor_dir_empty"), None, p_dir, (None if has_any else "empty")

        return "unresolved", None, None, "missing"


class TemplateProfiler:
    """Pure-stdlib PresentationML profiler for .pptx/.potx master, theme, layouts, and screen4x3 checks."""

    @classmethod
    def default_profile(cls) -> TemplateProfile:
        cover_slots = (
            PlaceholderSlot(0, "ctrTitle", "Title 1", BoxEmu(914400, 1524000, 10363200, 1600200)),
            PlaceholderSlot(1, "subTitle", "Subtitle 2", BoxEmu(1143000, 3429000, 9906000, 1371600)),
        )
        content_slots = (
            PlaceholderSlot(0, "title", "Title 1", BoxEmu(548640, 274320, 11094720, 868680)),
            PlaceholderSlot(1, "body", "Content Placeholder 2", BoxEmu(548640, 1280160, 11094720, 4846320)),
        )
        two_pane_slots = (
            PlaceholderSlot(0, "title", "Title 1", BoxEmu(548640, 274320, 11094720, 868680)),
            PlaceholderSlot(1, "body", "Left Content 2", BoxEmu(548640, 1280160, 5303520, 4846320)),
            PlaceholderSlot(2, "obj", "Right Exhibit 3", BoxEmu(6126480, 1280160, 5516880, 4846320)),
        )
        layouts = [
            LayoutDescriptor(0, "built_in/slideLayout1.xml", "Title Slide", "cover", cover_slots),
            LayoutDescriptor(1, "built_in/slideLayout2.xml", "Title and Content", "content", content_slots),
            LayoutDescriptor(2, "built_in/slideLayout3.xml", "Two Content", "two_pane", two_pane_slots),
        ]
        return TemplateProfile(
            source_path=None,
            template_name="built_in_16x9_academic",
            sha256="",
            master_sha256="",
            theme_sha256="",
            is_potx=False,
            canvas_cx=CANVAS_16X9_CX,
            canvas_cy=CANVAS_16X9_CY,
            sldsz_type="screen16x9",
            screen4x3_conflict=False,
            layouts=layouts,
            palette=ThemePalette(),
        )

    @classmethod
    def inspect(cls, tpl_path: Optional[Path]) -> TemplateProfile:
        if tpl_path is None or not tpl_path.is_file():
            return cls.default_profile()
        try:
            zf = zipfile.ZipFile(tpl_path, "r")
        except (zipfile.BadZipFile, OSError):
            return cls.default_profile()

        with zf:
            names = set(zf.namelist())
            cx, cy, sld_type = cls._read_slide_size(zf, names)
            ratio = cx / float(max(1, cy))
            screen4x3_conflict = (ratio >= 1.55 and sld_type.lower() == "screen4x3") or (ratio < 1.45 and sld_type.lower() == "screen4x3")

            master_part = sorted(n for n in names if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n))
            theme_part = sorted(n for n in names if re.match(r"ppt/theme/theme\d+\.xml$", n))
            master_bytes = zf.read(master_part[0]) if master_part else b""
            theme_bytes = zf.read(theme_part[0]) if theme_part else b""

            master_boxes = cls._read_master_ph_boxes(master_bytes)
            palette = cls._parse_theme_palette(theme_bytes)
            layouts = cls._parse_layouts(zf, names, master_boxes, cx, cy)
            missing_fonts, checked = cls._probe_host_fonts([palette.major_latin, palette.minor_latin, palette.minor_ea])

            return TemplateProfile(
                source_path=tpl_path,
                template_name=tpl_path.name,
                sha256=FileCodec.sha256_file(tpl_path),
                master_sha256=FileCodec.sha256_bytes(master_bytes) if master_bytes else "",
                theme_sha256=FileCodec.sha256_bytes(theme_bytes) if theme_bytes else "",
                is_potx=tpl_path.suffix.lower() == ".potx",
                canvas_cx=cx,
                canvas_cy=cy,
                sldsz_type=sld_type,
                screen4x3_conflict=screen4x3_conflict,
                layouts=layouts or cls.default_profile().layouts,
                palette=palette,
                missing_host_fonts=missing_fonts,
                host_fonts_checked=checked,
            )

    @staticmethod
    def _read_slide_size(zf: zipfile.ZipFile, names: set[str]) -> Tuple[int, int, str]:
        if "ppt/presentation.xml" not in names:
            return CANVAS_16X9_CX, CANVAS_16X9_CY, ""
        try:
            root = ET.fromstring(zf.read("ppt/presentation.xml"))
            sz = root.find(f".//{_xml_tag('p', 'sldSz')}")
            if sz is not None:
                cx = _parse_int(sz.attrib.get("cx"), CANVAS_16X9_CX)
                cy = _parse_int(sz.attrib.get("cy"), CANVAS_16X9_CY)
                return max(1, cx), max(1, cy), str(sz.attrib.get("type") or "")
        except ET.ParseError:
            pass
        return CANVAS_16X9_CX, CANVAS_16X9_CY, ""

    @staticmethod
    def _read_master_ph_boxes(master_bytes: bytes) -> Dict[str, BoxEmu]:
        boxes: Dict[str, BoxEmu] = {}
        if not master_bytes:
            return boxes
        try:
            root = ET.fromstring(master_bytes)
        except ET.ParseError:
            return boxes
        for sp in root.findall(f".//{_xml_tag('p', 'sp')}"):
            ph = sp.find(f".//{_xml_tag('p', 'ph')}")
            if ph is None:
                continue
            ptype = str(ph.attrib.get("type") or "body")
            idx = str(ph.attrib.get("idx") or "")
            bx = _extract_xfrm(sp.find(_xml_tag("p", "spPr")))
            if bx is not None:
                boxes[f"type:{ptype}"] = bx
                if idx:
                    boxes[f"idx:{idx}"] = bx
        return boxes

    @staticmethod
    def _parse_theme_palette(theme_bytes: bytes) -> ThemePalette:
        if not theme_bytes:
            return ThemePalette()
        try:
            root = ET.fromstring(theme_bytes)
        except ET.ParseError:
            return ThemePalette()

        scheme: Dict[str, str] = {}
        clr_scheme = root.find(f".//{_xml_tag('a', 'clrScheme')}")
        if clr_scheme is not None:
            for child in list(clr_scheme):
                slot_name = child.tag.split("}")[-1]
                srgb = child.find(_xml_tag("a", "srgbClr"))
                sysc = child.find(_xml_tag("a", "sysClr"))
                if srgb is not None and srgb.attrib.get("val"):
                    scheme[slot_name] = ColorMath.clean_hex(srgb.attrib["val"])
                elif sysc is not None and sysc.attrib.get("lastClr"):
                    scheme[slot_name] = ColorMath.clean_hex(sysc.attrib["lastClr"])

        def _font_from(parent_tag: str, sub_tag: str, default: str) -> str:
            node = root.find(f".//{_xml_tag('a', parent_tag)}/{_xml_tag('a', sub_tag)}")
            if node is not None and node.attrib.get("typeface"):
                tf = node.attrib["typeface"].strip()
                if tf:
                    return tf
            return default

        bg = scheme.get("lt1", "FFFFFF")
        txt = ColorMath.ensure_wcag_fg(scheme.get("dk1", "111827"), bg, 4.5)
        acc1 = ColorMath.ensure_dark_accent(scheme.get("accent1", "1B4F72"))
        acc2 = ColorMath.ensure_dark_accent(scheme.get("accent2", "0F766E"))
        muted = ColorMath.ensure_wcag_fg(scheme.get("dk2", "475569"), bg, 4.5)
        return ThemePalette(
            bg_hex=bg,
            text_hex=txt,
            accent1_hex=acc1,
            accent2_hex=acc2,
            muted_hex=muted,
            major_latin=_font_from("majorFont", "latin", "Calibri"),
            minor_latin=_font_from("minorFont", "latin", "Calibri"),
            major_ea=_font_from("majorFont", "ea", "Noto Sans CJK SC"),
            minor_ea=_font_from("minorFont", "ea", "Noto Sans CJK SC"),
            scheme_map=scheme,
        )

    @classmethod
    def _parse_layouts(
        cls,
        zf: zipfile.ZipFile,
        names: set[str],
        master_boxes: Dict[str, BoxEmu],
        cx: int,
        cy: int,
    ) -> List[LayoutDescriptor]:
        layout_parts = sorted(
            (n for n in names if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", n)),
            key=lambda p: _parse_int(re.search(r"(\d+)\.xml$", p).group(1), 0),  # type: ignore[union-attr]
        )
        out: List[LayoutDescriptor] = []
        for idx_ord, part in enumerate(layout_parts):
            try:
                root = ET.fromstring(zf.read(part))
            except ET.ParseError:
                continue
            csld = root.find(_xml_tag("p", "cSld"))
            lname = str(csld.attrib.get("name") or f"Layout {idx_ord + 1}") if csld is not None else f"Layout {idx_ord + 1}"
            slots: List[PlaceholderSlot] = []
            for sp in root.findall(f".//{_xml_tag('p', 'sp')}"):
                ph = sp.find(f".//{_xml_tag('p', 'ph')}")
                if ph is None:
                    continue
                ptype = str(ph.attrib.get("type") or "body")
                ph_idx = _parse_int(ph.attrib.get("idx"), 0 if ptype in ("title", "ctrTitle") else 1)
                c_nv = sp.find(f".//{_xml_tag('p', 'cNvPr')}")
                sname = str(c_nv.attrib.get("name") or f"ph_{ph_idx}") if c_nv is not None else f"ph_{ph_idx}"
                bx = _extract_xfrm(sp.find(_xml_tag("p", "spPr")))
                if bx is None:
                    bx = master_boxes.get(f"idx:{ph_idx}") or master_boxes.get(f"type:{ptype}")
                if bx is None:
                    bx = cls._fallback_slot_box(ptype, cx, cy)
                slots.append(PlaceholderSlot(idx=ph_idx, ph_type=ptype, name=sname, box=bx))
            category = cls._classify_layout(lname, slots)
            out.append(LayoutDescriptor(idx_ord, part, lname, category, tuple(slots)))
        return out

    @staticmethod
    def _fallback_slot_box(ptype: str, cx: int, cy: int) -> BoxEmu:
        if ptype in ("ctrTitle", "title"):
            return BoxEmu(int(cx * 0.05), int(cy * 0.04), int(cx * 0.90), int(cy * 0.13))
        if ptype == "subTitle":
            return BoxEmu(int(cx * 0.08), int(cy * 0.48), int(cx * 0.84), int(cy * 0.22))
        if ptype in ("ftr", "sldNum", "dt"):
            return BoxEmu(int(cx * 0.05), int(cy * 0.92), int(cx * 0.90), int(cy * 0.06))
        return BoxEmu(int(cx * 0.05), int(cy * 0.19), int(cx * 0.90), int(cy * 0.70))

    @staticmethod
    def _classify_layout(layout_name: str, slots: Sequence[PlaceholderSlot]) -> str:
        low = layout_name.lower()
        types = [s.ph_type for s in slots]
        body_like = [s for s in slots if s.ph_type in ("body", "obj", "tbl", "chart", "pic")]
        if "ctrTitle" in types or "subTitle" in types or ("title slide" in low and "content" not in low):
            return "cover"
        if "section" in low and len(body_like) <= 1:
            return "section"
        if "pic" in types or "picture" in low:
            return "picture"
        if len(body_like) >= 2 or "two" in low or "comparison" in low:
            return "two_pane"
        if any(t in types for t in ("title", "ctrTitle")) and len(body_like) >= 1:
            return "content"
        if not slots or "blank" in low:
            return "blank"
        return "content"

    @staticmethod
    def _probe_host_fonts(candidates: Sequence[str]) -> Tuple[List[str], bool]:
        fc = shutil.which("fc-list")
        if not fc:
            return [], False
        try:
            proc = subprocess.run([fc, ":", "family"], capture_output=True, text=True, timeout=10, check=False)
            if proc.returncode != 0:
                return [], False
            installed = {re.sub(r"[^a-z0-9]", "", ln.lower()) for ln in proc.stdout.splitlines() if ln.strip()}
            missing: List[str] = []
            for font_name in FileCodec.unique_names(candidates):
                key = re.sub(r"[^a-z0-9]", "", font_name.lower())
                if key and not any(key in inst or inst in key for inst in installed):
                    missing.append(font_name)
            return missing, True
        except Exception:
            return [], False


class CorpusHarvester:
    """Harvests case metadata, task constraints, text paragraphs, tables, images, and starting-deck slides."""

    def harvest(self, case_arg: Optional[Path], input_arg: Optional[Path], work_dir: Path) -> InputBundle:
        work_dir.mkdir(parents=True, exist_ok=True)
        topo, case_path, input_root, loc_err = TopologyResolver.locate(case_arg, input_arg, work_dir=work_dir)
        diags: List[str] = []

        case_data: Dict[str, Any] = {}
        input_state = "ok"
        input_error: Optional[str] = loc_err

        if loc_err == "missing":
            input_state = "missing"
        elif case_path is not None:
            raw_obj, err = FileCodec.read_json_safe(case_path)
            if err is not None:
                input_state = "corrupt" if "corrupt" in err else ("oversized" if "oversized" in err else err)
                input_error = err
                diags.append(f"case_json_issue:{err}")
            elif isinstance(raw_obj, dict):
                case_data = raw_obj
            else:
                input_state = "corrupt"
                input_error = "non_object_case_json"
                diags.append("case_json_issue:non_object")

        case_id = self._resolve_case_id(case_data, input_root)
        contract = self._resolve_contract(case_data)
        task_text = self._read_task_text(case_data, input_root)

        tpl_path, start_path = self._classify_decks(case_data, input_root)
        tpl_profile = TemplateProfiler.inspect(tpl_path)

        extracted_dir = work_dir / "p710_figures"
        extracted_dir.mkdir(parents=True, exist_ok=True)

        paragraphs: List[SourceParagraph] = []
        tables: List[ExtractedTable] = []
        images: List[ImageAsset] = []
        source_files: Dict[str, List[str]] = {"pdfs": [], "texts": [], "docx": [], "tables": [], "images": [], "decks": []}
        starting_slides: List[Dict[str, Any]] = []

        if input_root is not None and input_root.is_dir():
            self._harvest_directory(
                input_root,
                case_path,
                tpl_path,
                start_path,
                extracted_dir,
                paragraphs,
                tables,
                images,
                source_files,
                starting_slides,
                diags,
            )

        # Also ingest inline material fields inside case.json if present
        self._harvest_inline_case_fields(case_data, paragraphs)

        # Optional OCR handoff file (package-unique name)
        ocr_file = work_dir / "p710_ocr_handoff.txt"
        if ocr_file.is_file():
            self._ingest_plain_text(ocr_file.read_text(encoding="utf-8", errors="replace"), "p710_ocr_handoff.txt", paragraphs, tables)

        if not paragraphs and not images and not tables and not starting_slides:
            if input_state == "ok":
                if not case_data and not task_text.strip():
                    input_state = "empty"
                    input_error = "no_readable_materials"
                elif task_text.strip():
                    # If only task.md exists with substantial prompt content, keep task lines as fallback material only if >120 chars
                    if len(task_text.strip()) >= 120:
                        self._ingest_plain_text(task_text, "task.md", paragraphs, tables)
                    else:
                        input_state = "empty"
                        input_error = "insufficient_source_text"

        combined_sample = task_text + "\n" + " ".join(p.text for p in paragraphs[:6])
        language = "zh" if TextGuard.cjk_ratio(combined_sample) >= 0.14 else "en"
        slide_min, slide_max, target_slides = self._parse_slide_budget(case_data, task_text, len(paragraphs), len(tables), len(images))
        duration_min = self._parse_duration(case_data, task_text)
        audience = self._parse_audience(case_data, task_text, language)
        untouched = self._parse_untouched_indices(case_data, task_text)
        missing_figs = self._detect_missing_figures(paragraphs, images)

        self._write_source_corpus(work_dir / "p710_corpus.txt", paragraphs, tables)
        chunk_files = self._write_manuscript_chunks(work_dir, paragraphs, tables)
        self._write_inventory(
            work_dir / "p710_master_spec.json",
            topo,
            input_state,
            case_id,
            contract,
            tpl_profile,
            start_path,
            starting_slides,
            paragraphs,
            tables,
            images,
            source_files,
            untouched,
            missing_figs,
            chunk_files,
            diags,
        )

        return InputBundle(
            topology=topo,
            input_state=input_state,
            input_error=input_error,
            case_path=case_path,
            input_root=input_root,
            case_id=case_id,
            case_data=case_data,
            output_contract=contract,
            task_text=task_text,
            language=language,
            target_slides=target_slides,
            slide_min=slide_min,
            slide_max=slide_max,
            duration_min=duration_min,
            audience=audience,
            untouched_slide_indices=untouched,
            template_profile=tpl_profile,
            starting_deck_path=start_path,
            starting_deck_slides=starting_slides,
            paragraphs=paragraphs,
            tables=tables,
            images=images,
            source_files=source_files,
            diagnostics=diags,
            chunk_files=chunk_files,
            missing_referenced_figures=missing_figs,
        )

    @staticmethod
    def _resolve_case_id(case_data: Dict[str, Any], input_root: Optional[Path]) -> str:
        for key in ("case_id", "id", "caseId", "task_id"):
            val = case_data.get(key)
            if isinstance(val, str) and val.strip():
                return val.strip()
        if input_root is not None and input_root.name not in ("", "input"):
            return input_root.name
        return "academic_slide_case"

    @staticmethod
    def _resolve_contract(case_data: Dict[str, Any]) -> Dict[str, Any]:
        for key in ("output_contract", "expected_output", "deliverables_contract", "contract"):
            val = case_data.get(key)
            if isinstance(val, dict):
                return dict(val)
        return {}

    @staticmethod
    def _read_task_text(case_data: Dict[str, Any], input_root: Optional[Path]) -> str:
        chunks: List[str] = []
        for k in ("title", "task_instruction", "instruction", "prompt", "description", "requirements"):
            v = case_data.get(k)
            if isinstance(v, str) and v.strip():
                chunks.append(v.strip())
        if input_root is not None and input_root.is_dir():
            cand_names = []
            tf = case_data.get("task_file")
            if isinstance(tf, str) and tf.strip():
                cand_names.append(tf.strip())
            cand_names.extend(["task.md", "prompt.md", "instructions.md", "README.md"])
            seen: set[str] = set()
            for cn in cand_names:
                fp = input_root / cn
                if fp.is_file() and str(fp) not in seen:
                    seen.add(str(fp))
                    try:
                        chunks.append(fp.read_text(encoding="utf-8", errors="replace").strip())
                    except OSError:
                        pass
        return "\n\n".join(c for c in chunks if c)

    @staticmethod
    def _classify_decks(case_data: Dict[str, Any], input_root: Optional[Path]) -> Tuple[Optional[Path], Optional[Path]]:
        tpl: Optional[Path] = None
        start: Optional[Path] = None

        def _resolve_ref(val: Any) -> Optional[Path]:
            if not isinstance(val, str) or not val.strip():
                return None
            p = Path(val.strip())
            if p.is_file():
                return p
            if input_root is not None:
                c = input_root / val.strip().lstrip("/")
                if c.is_file():
                    return c
            return None

        for tk in ("template", "template_file", "template_path", "target_template", "pptx_template", "potx_template"):
            hit = _resolve_ref(case_data.get(tk))
            if hit is not None:
                tpl = hit
                break
        for sk in ("starting_deck", "starting_deck_file", "source_deck", "initial_deck", "existing_deck", "draft_deck", "input_deck"):
            hit = _resolve_ref(case_data.get(sk))
            if hit is not None:
                start = hit
                break

        if input_root is not None and input_root.is_dir():
            decks = sorted(
                p for p in input_root.rglob("*")
                if p.is_file() and p.suffix.lower() in _DECK_EXTS and not p.name.startswith("~$")
            )
            for dp in decks:
                if dp == tpl or dp == start:
                    continue
                low = dp.name.lower()
                if dp.suffix.lower() == ".potx" or any(w in low for w in ("template", "master", "theme", "style", "tpl")):
                    if tpl is None:
                        tpl = dp
                        continue
                if any(w in low for w in ("start", "draft", "old", "existing", "source", "initial", "orig", "input")):
                    if start is None:
                        start = dp
                        continue
                if tpl is None:
                    tpl = dp
                elif start is None:
                    start = dp
        return tpl, start

    def _harvest_directory(
        self,
        input_root: Path,
        case_path: Optional[Path],
        tpl_path: Optional[Path],
        start_path: Optional[Path],
        extracted_dir: Path,
        paragraphs: List[SourceParagraph],
        tables: List[ExtractedTable],
        images: List[ImageAsset],
        source_files: Dict[str, List[str]],
        starting_slides: List[Dict[str, Any]],
        diags: List[str],
    ) -> None:
        skip_names = {"task.md", "prompt.md", "instructions.md", "case.json", "input.json", "input_manifest.json"}
        all_files = sorted(p for p in input_root.rglob("*") if p.is_file() and not p.name.startswith("~$"))
        if tpl_path is not None:
            source_files["decks"].append(tpl_path.name)
        if start_path is not None:
            source_files["decks"].append(start_path.name)

        table_files: List[Path] = []
        for fp in all_files:
            if case_path is not None and fp.resolve() == case_path.resolve():
                continue
            if tpl_path is not None and fp.resolve() == tpl_path.resolve():
                continue
            if start_path is not None and fp.resolve() == start_path.resolve():
                continue
            ext = fp.suffix.lower()
            if ext == ".pdf":
                source_files["pdfs"].append(fp.name)
                self._ingest_pdf(fp, extracted_dir, paragraphs, images, diags)
            elif ext in _TEXT_EXTS and fp.name.lower() not in skip_names:
                source_files["texts"].append(fp.name)
                try:
                    raw = fp.read_text(encoding="utf-8", errors="replace")
                    self._ingest_plain_text(raw, fp.name, paragraphs, tables)
                except OSError as exc:
                    diags.append(f"text_read_failed:{fp.name}:{type(exc).__name__}")
            elif ext == ".docx":
                source_files["docx"].append(fp.name)
                self._ingest_docx(fp, paragraphs, tables, diags)
            elif ext in _TABLE_EXTS:
                source_files["tables"].append(fp.name)
                table_files.append(fp)
            elif ext in _IMAGE_EXTS:
                source_files["images"].append(fp.name)
                w, h = self._probe_image_dims(fp)
                images.append(
                    ImageAsset(
                        filename=fp.name,
                        rel_path=fp.relative_to(input_root).as_posix(),
                        abs_path=fp,
                        width=w,
                        height=h,
                        source_origin="input_file",
                    )
                )

        # Ingest table files after primary manuscripts so P001..P0NN remain clean manuscript prose
        for tfp in table_files:
            self._ingest_table_file(tfp, tables, paragraphs, diags)

        # Ingest starting deck after primary manuscripts (preserving slides + embedded figures)
        if start_path is not None:
            self._ingest_starting_deck(start_path, extracted_dir, paragraphs, images, starting_slides)

    def _harvest_inline_case_fields(self, case_data: Dict[str, Any], paragraphs: List[SourceParagraph]) -> None:
        for key in ("paper_text", "manuscript", "abstract", "source_text", "content", "material"):
            val = case_data.get(key)
            if isinstance(val, str) and len(val.strip()) > 30:
                self._ingest_plain_text(val, f"case_json:{key}", paragraphs, [])
            elif isinstance(val, list):
                joined = "\n\n".join(str(x) for x in val if isinstance(x, str) and x.strip())
                if len(joined) > 30:
                    self._ingest_plain_text(joined, f"case_json:{key}", paragraphs, [])

    def _append_paragraph(self, paragraphs: List[SourceParagraph], source_file: str, page: int, text: str, forced_hint: Optional[str] = None) -> None:
        clean = TextGuard.compact(text)
        if len(clean) < 12:
            return
        pid = f"P{len(paragraphs) + 1:03d}"
        hint = forced_hint if (forced_hint and forced_hint != "general") else _detect_section_hint(clean)
        paragraphs.append(SourceParagraph(pid=pid, source_file=source_file, page=page, section_hint=hint, text=clean))

    def _ingest_plain_text(
        self,
        raw: str,
        source_file: str,
        paragraphs: List[SourceParagraph],
        tables: List[ExtractedTable],
    ) -> None:
        lines = raw.replace("\r\n", "\n").splitlines()
        # Extract Markdown pipe tables first
        i = 0
        non_table_lines: List[str] = []
        while i < len(lines):
            ln = lines[i].strip()
            if ln.startswith("|") and ln.endswith("|") and i + 1 < len(lines) and re.match(r"^\|[\s:\-|]+\|$", lines[i + 1].strip()):
                tbl_lines = [ln]
                j = i + 2
                while j < len(lines) and lines[j].strip().startswith("|") and lines[j].strip().endswith("|"):
                    tbl_lines.append(lines[j].strip())
                    j += 1
                self._parse_md_table(tbl_lines, source_file, tables)
                i = j
                continue
            non_table_lines.append(lines[i])
            i += 1

        blocks = re.split(r"\n\s*\n+", "\n".join(non_table_lines))
        heading_hint = "general"
        for blk in blocks:
            s = blk.strip()
            if not s:
                continue
            blk_lines = [ln.strip() for ln in s.splitlines() if ln.strip()]
            # Peel leading Markdown heading lines (# ...) so headings guide section_hint without polluting body sentences!
            while blk_lines and blk_lines[0].startswith("#"):
                h_txt = blk_lines.pop(0).lstrip("#").strip()
                h_det = _detect_section_hint(h_txt)
                if h_det != "general":
                    heading_hint = h_det
                elif not paragraphs and len(h_txt) >= 12:
                    # Keep document top title cleanly as P001 when present
                    self._append_paragraph(paragraphs, source_file, 1, h_txt, forced_hint="question")
            if not blk_lines:
                continue
            merged = " ".join(blk_lines)
            cur_hint = heading_hint if heading_hint != "general" else _detect_section_hint(merged)
            # Split very long paragraphs at sentence boundaries so each paragraph stays inspectable
            if len(merged) > 950:
                sents = re.split(r"(?<=[。！？.!?])\s+", merged)
                buf = ""
                for sent in sents:
                    if len(buf) + len(sent) > 680 and buf:
                        self._append_paragraph(paragraphs, source_file, 1, buf, forced_hint=cur_hint)
                        buf = sent
                    else:
                        buf = f"{buf} {sent}".strip() if buf else sent
                if buf:
                    self._append_paragraph(paragraphs, source_file, 1, buf, forced_hint=cur_hint)
            else:
                self._append_paragraph(paragraphs, source_file, 1, merged, forced_hint=cur_hint)

    def _parse_md_table(self, tbl_lines: Sequence[str], source_file: str, tables: List[ExtractedTable]) -> None:
        parsed = [[TextGuard.compact(c) for c in row.strip("|").split("|")] for row in tbl_lines]
        if len(parsed) < 2 or len(parsed[0]) < 2:
            return
        headers = tuple(parsed[0])
        rows = tuple(tuple(r[: len(headers)] + [""] * max(0, len(headers) - len(r))) for r in parsed[1:])
        unit_hints = self._detect_header_units(headers)
        tid = f"T{len(tables) + 1:02d}"
        tables.append(ExtractedTable(tid, f"Table {len(tables) + 1} ({source_file})", source_file, headers, rows, unit_hints))

    @staticmethod
    def _detect_header_units(headers: Sequence[str]) -> Dict[int, str]:
        hints: Dict[int, str] = {}
        for idx, h in enumerate(headers):
            m = _UNIT_HEADER_RE.search(h)
            if m:
                hints[idx] = m.group(1).strip()
            elif "%" in h:
                hints[idx] = "%"
            else:
                h_clean = h.strip()
                for pat, unit_lbl in _SUFFIX_UNIT_MAP:
                    if pat.search(h_clean):
                        hints[idx] = unit_lbl
                        break
        return hints

    def _ingest_pdf(
        self,
        pdf_path: Path,
        extracted_dir: Path,
        paragraphs: List[SourceParagraph],
        images: List[ImageAsset],
        diags: List[str],
    ) -> None:
        extracted_any = False
        try:
            import fitz  # type: ignore

            doc = fitz.open(pdf_path)
            for pno in range(len(doc)):
                page = doc.load_page(pno)
                txt = page.get_text("text") or ""
                for blk in re.split(r"\n\s*\n+", txt):
                    if len(TextGuard.compact(blk)) >= 14:
                        self._append_paragraph(paragraphs, pdf_path.name, pno + 1, blk)
                        extracted_any = True
                # Extract real embedded raster figures from PDF
                for img_idx, info in enumerate(page.get_images(full=True)[:6]):
                    try:
                        xref = info[0]
                        base = doc.extract_image(xref)
                        iw, ih = int(base.get("width", 0)), int(base.get("height", 0))
                        if iw >= 140 and ih >= 90 and base.get("image"):
                            ext = str(base.get("ext") or "png").lower()
                            if ext not in ("png", "jpg", "jpeg"):
                                ext = "png"
                            out_name = f"pdf_p{pno + 1:02d}_fig{img_idx + 1}.{ext}"
                            out_p = extracted_dir / out_name
                            out_p.write_bytes(base["image"])
                            images.append(ImageAsset(out_name, f"extracted/{out_name}", out_p, iw, ih, f"pdf:{pdf_path.name}:p{pno + 1}"))
                    except Exception:
                        continue
            doc.close()
            if extracted_any:
                return
        except ImportError:
            pass
        except Exception as exc:
            diags.append(f"fitz_pdf_warn:{pdf_path.name}:{type(exc).__name__}")

        try:
            import pypdf  # type: ignore

            reader = pypdf.PdfReader(str(pdf_path))
            for pno, page in enumerate(reader.pages, start=1):
                txt = page.extract_text() or ""
                for blk in re.split(r"\n\s*\n+", txt):
                    if len(TextGuard.compact(blk)) >= 14:
                        self._append_paragraph(paragraphs, pdf_path.name, pno, blk)
                        extracted_any = True
            if extracted_any:
                return
        except ImportError:
            pass
        except Exception as exc:
            diags.append(f"pypdf_warn:{pdf_path.name}:{type(exc).__name__}")

        pdftotext = shutil.which("pdftotext")
        if pdftotext:
            try:
                proc = subprocess.run([pdftotext, str(pdf_path), "-"], capture_output=True, text=True, timeout=30, check=False)
                if proc.returncode == 0 and proc.stdout.strip():
                    for pno, pg in enumerate(proc.stdout.split("\f"), start=1):
                        for blk in re.split(r"\n\s*\n+", pg):
                            self._append_paragraph(paragraphs, pdf_path.name, pno, blk)
                    return
            except Exception:
                pass

        # Pure-stdlib PDF literal text stream fallback
        self._stdlib_pdf_text_fallback(pdf_path, paragraphs)

    def _stdlib_pdf_text_fallback(self, pdf_path: Path, paragraphs: List[SourceParagraph]) -> None:
        try:
            blob = pdf_path.read_bytes()
        except OSError:
            return
        chunks: List[str] = []
        for m in re.finditer(rb"stream\r?\n(.*?)\r?\nendstream", blob, re.S):
            raw = m.group(1)
            for payload in (raw,):
                try:
                    dec = zlib.decompress(payload)
                except Exception:
                    dec = payload
                for lit in re.findall(rb"\(([^()\\]{4,300})\)\s*Tj", dec):
                    txt = lit.decode("latin-1", errors="ignore").strip()
                    if sum(ch.isalnum() for ch in txt) >= 4:
                        chunks.append(txt)
        if chunks:
            self._append_paragraph(paragraphs, pdf_path.name, 1, " ".join(chunks[:120]))

    def _ingest_docx(
        self,
        docx_path: Path,
        paragraphs: List[SourceParagraph],
        tables: List[ExtractedTable],
        diags: List[str],
    ) -> None:
        try:
            import docx  # type: ignore

            doc = docx.Document(str(docx_path))
            for p in doc.paragraphs:
                if len(TextGuard.compact(p.text)) >= 14:
                    self._append_paragraph(paragraphs, docx_path.name, 1, p.text)
            for idx, tbl in enumerate(doc.tables, start=1):
                rows_raw = [[TextGuard.compact(c.text) for c in row.cells] for row in tbl.rows]
                if len(rows_raw) >= 2 and len(rows_raw[0]) >= 2:
                    headers = tuple(rows_raw[0])
                    rows = tuple(tuple(r) for r in rows_raw[1:])
                    tables.append(ExtractedTable(f"T{len(tables) + 1:02d}", f"Table {idx} ({docx_path.name})", docx_path.name, headers, rows, self._detect_header_units(headers)))
            return
        except ImportError:
            pass
        except Exception as exc:
            diags.append(f"docx_warn:{docx_path.name}:{type(exc).__name__}")

        # Pure-stdlib DOCX zip fallback
        try:
            with zipfile.ZipFile(docx_path, "r") as zf:
                if "word/document.xml" not in zf.namelist():
                    return
                root = ET.fromstring(zf.read("word/document.xml"))
                w_ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
                for p in root.findall(f".//{w_ns}p"):
                    txt = "".join(t.text or "" for t in p.findall(f".//{w_ns}t"))
                    if len(TextGuard.compact(txt)) >= 14:
                        self._append_paragraph(paragraphs, docx_path.name, 1, txt)
        except Exception:
            pass

    def _ingest_table_file(
        self,
        fp: Path,
        tables: List[ExtractedTable],
        paragraphs: List[SourceParagraph],
        diags: List[str],
    ) -> None:
        ext = fp.suffix.lower()
        rows_raw: List[List[str]] = []
        if ext in (".csv", ".tsv"):
            delim = "\t" if ext == ".tsv" else ","
            try:
                text = fp.read_text(encoding="utf-8", errors="replace")
                reader = csv.reader(io.StringIO(text), delimiter=delim)
                rows_raw = [[TextGuard.compact(c) for c in r] for r in reader if any(c.strip() for c in r)]
            except Exception as exc:
                diags.append(f"csv_warn:{fp.name}:{type(exc).__name__}")
        elif ext == ".xlsx":
            rows_raw = self._read_xlsx_rows(fp, diags)

        if len(rows_raw) >= 2 and len(rows_raw[0]) >= 2:
            headers = tuple(rows_raw[0])
            rows = tuple(tuple(r[: len(headers)] + [""] * max(0, len(headers) - len(r))) for r in rows_raw[1:40])
            tid = f"T{len(tables) + 1:02d}"
            tables.append(ExtractedTable(tid, f"Table {len(tables) + 1} ({fp.stem})", fp.name, headers, rows, self._detect_header_units(headers)))
            # Only append raw CSV rows when no primary manuscript paragraphs exist; never synthesize "Data table ..." prose
            has_primary_ms = any(p.section_hint not in ("table_data", "legacy_draft") for p in paragraphs)
            if not has_primary_ms:
                raw_csv_lines = [",".join(headers)] + [",".join(r) for r in rows[:8]]
                self._append_paragraph(paragraphs, fp.name, 1, " | ".join(raw_csv_lines), forced_hint="table_data")

    @staticmethod
    def _read_xlsx_rows(fp: Path, diags: List[str]) -> List[List[str]]:
        try:
            import openpyxl  # type: ignore

            wb = openpyxl.load_workbook(str(fp), data_only=True, read_only=True)
            ws = wb.active
            rows = [[TextGuard.compact("" if c is None else str(c)) for c in r] for r in ws.iter_rows(values_only=True)]
            wb.close()
            return [r for r in rows if any(r)]
        except ImportError:
            pass
        except Exception as exc:
            diags.append(f"xlsx_warn:{fp.name}:{type(exc).__name__}")

        # Pure-stdlib XLSX zip parser
        try:
            with zipfile.ZipFile(fp, "r") as zf:
                shared: List[str] = []
                if "xl/sharedStrings.xml" in zf.namelist():
                    sr = ET.fromstring(zf.read("xl/sharedStrings.xml"))
                    for si in sr.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}si"):
                        shared.append("".join(t.text or "" for t in si.findall(".//{http://schemas.openxmlformats.org/spreadsheetml/2006/main}t")))
                sheets = sorted(n for n in zf.namelist() if re.match(r"xl/worksheets/sheet\d+\.xml$", n))
                if not sheets:
                    return []
                sroot = ET.fromstring(zf.read(sheets[0]))
                ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
                out: List[List[str]] = []
                for row in sroot.findall(f".//{ns}row"):
                    vals: List[str] = []
                    for c in row.findall(f"{ns}c"):
                        v_el = c.find(f"{ns}v")
                        if v_el is None or v_el.text is None:
                            vals.append("")
                        elif c.attrib.get("t") == "s":
                            idx = _parse_int(v_el.text, -1)
                            vals.append(shared[idx] if 0 <= idx < len(shared) else "")
                        else:
                            vals.append(v_el.text.strip())
                    if any(vals):
                        out.append(vals)
                return out
        except Exception:
            return []

    def _ingest_starting_deck(
        self,
        deck_path: Path,
        extracted_dir: Path,
        paragraphs: List[SourceParagraph],
        images: List[ImageAsset],
        starting_slides: List[Dict[str, Any]],
    ) -> None:
        try:
            with zipfile.ZipFile(deck_path, "r") as zf:
                names = set(zf.namelist())
                slides = sorted(
                    (n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)),
                    key=lambda p: _parse_int(re.search(r"(\d+)\.xml$", p).group(1), 0),  # type: ignore[union-attr]
                )
                for sno, sp in enumerate(slides, start=1):
                    raw_xml = zf.read(sp)
                    root = ET.fromstring(raw_xml)
                    texts = [TextGuard.compact("".join(t.text or "" for t in p.findall(f".//{_xml_tag('a', 't')}"))) for p in root.findall(f".//{_xml_tag('a', 'p')}")]
                    texts = [t for t in texts if t]
                    title = texts[0] if texts else f"Slide {sno}"
                    body_lines = texts[1:] if len(texts) > 1 else []
                    starting_slides.append(
                        {
                            "slide_no": sno,
                            "part_name": sp,
                            "xml_sha256": FileCodec.sha256_bytes(raw_xml),
                            "title": title,
                            "bullets": body_lines[:8],
                        }
                    )
                    joined = " ".join(texts)
                    if len(joined) >= 12:
                        has_ms = any(p.section_hint not in ("table_data", "legacy_draft") for p in paragraphs)
                        self._append_paragraph(paragraphs, deck_path.name, sno, joined, forced_hint=("legacy_draft" if has_ms else None))
                # Extract embedded media from starting deck
                for mpart in sorted(n for n in names if n.startswith("ppt/media/")):
                    ext = Path(mpart).suffix.lower()
                    if ext in (".png", ".jpg", ".jpeg"):
                        out_name = f"deck_{Path(mpart).name}"
                        out_p = extracted_dir / out_name
                        out_p.write_bytes(zf.read(mpart))
                        w, h = self._probe_image_dims(out_p)
                        if w >= 80 and h >= 60:
                            images.append(ImageAsset(out_name, f"extracted/{out_name}", out_p, w, h, f"starting_deck:{deck_path.name}"))
        except Exception:
            pass

    @staticmethod
    def _probe_image_dims(path: Path) -> Tuple[int, int]:
        try:
            from PIL import Image  # type: ignore

            with Image.open(path) as im:
                return int(im.width), int(im.height)
        except ImportError:
            pass
        except Exception:
            pass
        # Pure-stdlib PNG/JPEG/SVG header parser
        try:
            head = path.read_bytes()
            if path.suffix.lower() == ".png" and len(head) >= 24 and head[:8] == b"\x89PNG\r\n\x1a\n":
                w, h = struct.unpack(">II", head[16:24])
                return max(1, w), max(1, h)
            if path.suffix.lower() in (".jpg", ".jpeg") and head[:2] == b"\xff\xd8":
                idx = 2
                while idx + 9 < len(head):
                    if head[idx] != 0xFF:
                        idx += 1
                        continue
                    marker = head[idx + 1]
                    if marker in (0xC0, 0xC1, 0xC2):
                        h, w = struct.unpack(">HH", head[idx + 5 : idx + 9])
                        return max(1, w), max(1, h)
                    seg_len = struct.unpack(">H", head[idx + 2 : idx + 4])[0]
                    idx += 2 + max(2, seg_len)
            if path.suffix.lower() == ".svg":
                txt = head[:2048].decode("utf-8", errors="ignore")
                mv = re.search(r'viewBox\s*=\s*["\'][\d.\-]+\s+[\d.\-]+\s+([\d.]+)\s+([\d.]+)["\']', txt)
                if mv:
                    return max(1, _parse_int(mv.group(1), 800)), max(1, _parse_int(mv.group(2), 500))
        except Exception:
            pass
        return 800, 500

    @staticmethod
    def _parse_slide_budget(case_data: Dict[str, Any], task_text: str, para_n: int, table_n: int, img_n: int) -> Tuple[int, int, int]:
        explicit = case_data.get("target_slides") or case_data.get("slide_count")
        if isinstance(explicit, int) and 3 <= explicit <= 14:
            return explicit, explicit, explicit
        sr = case_data.get("slide_count_range")
        if isinstance(sr, list) and len(sr) >= 2:
            lo = max(3, min(12, _parse_int(sr[0], 6)))
            hi = max(lo, min(14, _parse_int(sr[1], 8)))
            wanted = 8 if (table_n > 0 and img_n > 0) else (7 if (table_n > 0 or img_n > 0 or para_n >= 6) else 6)
            ideal = min(hi, max(lo, max(6 if hi >= 6 else lo, wanted)))
            return lo, hi, ideal
        m = _SLIDE_RANGE_RE.search(task_text)
        if m:
            lo = max(3, min(12, _parse_int(m.group(1), 6)))
            hi = max(lo, min(14, _parse_int(m.group(2), lo) if m.group(2) else lo))
            wanted = 8 if (table_n > 0 and img_n > 0) else (7 if (table_n > 0 or img_n > 0 or para_n >= 7) else 6)
            ideal = min(hi, max(lo, max(6 if hi >= 6 else lo, wanted)))
            return lo, hi, ideal
        ideal = 8 if (table_n > 0 and img_n > 0) else (7 if (table_n > 0 or img_n > 0 or para_n >= 7) else 6)
        return 6, 8, ideal

    @staticmethod
    def _parse_duration(case_data: Dict[str, Any], task_text: str) -> int:
        val = case_data.get("duration_min") or case_data.get("duration_minutes")
        if isinstance(val, (int, float)) and val > 0:
            return int(val)
        aud_text = str(case_data.get("audience") or "")
        for src in (aud_text, task_text):
            m = _DURATION_RE.search(src)
            if m:
                return max(3, min(60, _parse_int(m.group(1), 10)))
        return 10

    @staticmethod
    def _parse_audience(case_data: Dict[str, Any], task_text: str, language: str) -> str:
        aud = case_data.get("audience")
        if isinstance(aud, str) and aud.strip():
            return aud.strip()
        low = task_text.lower()
        if any(w in low for w in ("defense", "committee", "答辩")):
            return "thesis defense committee" if language == "en" else "学位答辩评委"
        if any(w in low for w in ("group meeting", "lab", "组会")):
            return "research group seminar" if language == "en" else "课题组学术例会"
        return "academic conference audience" if language == "en" else "学术会议同行评审"

    @staticmethod
    def _parse_untouched_indices(case_data: Dict[str, Any], task_text: str) -> List[int]:
        out: List[int] = []
        raw = case_data.get("untouched_slide_indices") or case_data.get("preserve_slides")
        if isinstance(raw, list):
            for x in raw:
                iv = _parse_int(x, 0)
                if iv > 0 and iv not in out:
                    out.append(iv)
        for m in _UNTOUCHED_RE.finditer(task_text):
            grp = m.group(1) or m.group(2) or ""
            for num in re.findall(r"\d+", grp):
                iv = _parse_int(num, 0)
                if iv > 0 and iv not in out:
                    out.append(iv)
        return sorted(out)

    @staticmethod
    def _detect_missing_figures(paragraphs: Sequence[SourceParagraph], images: Sequence[ImageAsset]) -> List[str]:
        avail_nums: set[str] = set()
        for im in images:
            m = _IMG_NUM_RE.search(im.filename)
            if m:
                avail_nums.add(m.group(1))
        missing: List[str] = []
        for p in paragraphs:
            if p.section_hint in ("table_data", "legacy_draft"):
                continue
            for m in _FIG_CITE_RE.finditer(p.text):
                fn = m.group(1)
                lbl = f"Fig. {fn}"
                if fn not in avail_nums and lbl not in missing:
                    missing.append(lbl)
        return missing

    @staticmethod
    def _write_source_corpus(path: Path, paragraphs: Sequence[SourceParagraph], tables: Sequence[ExtractedTable]) -> None:
        lines = [f"[{p.pid} p.{p.page} {p.source_file}] {p.text}" for p in paragraphs]
        for t in tables:
            lines.append(f"[{t.table_id} {t.source_file}] " + " | ".join(t.headers))
            for r in t.rows:
                lines.append(f"[{t.table_id} row] " + " | ".join(r))
        FileCodec.write_text_lf(path, "\n".join(lines) + ("\n" if lines else ""))

    @staticmethod
    def _write_manuscript_chunks(
        work_dir: Path,
        paragraphs: Sequence[SourceParagraph],
        tables: Sequence[ExtractedTable],
    ) -> List[str]:
        """Splits extracted manuscript paragraphs & full unrounded tables into <= 5,800 B chunks preserving exact P001..P0NN IDs."""
        for old in work_dir.glob("p710_chunk_*.md"):
            try:
                old.unlink()
            except OSError:
                pass

        blocks: List[str] = []
        for p in paragraphs:
            tag = f"[{p.pid}] ({p.source_file}, p.{p.page}, role={p.section_hint})"
            blocks.append(f"### {tag}\n{p.text}\n")
        for t in tables:
            md_lines = [
                f"### [{t.table_id}] {t.caption} ({t.source_file}, {len(t.headers)} cols x {len(t.rows)} rows)",
                "| " + " | ".join(t.headers) + " |",
                "| " + " | ".join("---" for _ in t.headers) + " |",
            ]
            for r in t.rows:
                md_lines.append("| " + " | ".join(r) + " |")
            blocks.append("\n".join(md_lines) + "\n")

        if not blocks:
            c1 = work_dir / "p710_chunk_01.md"
            FileCodec.write_text_lf(c1, "# Extracted Source Chunk 01\n\n(No source paragraphs extracted.)\n")
            return ["/app/work/p710_chunk_01.md"]

        chunks: List[str] = []
        cur_parts: List[str] = []
        cur_bytes = 64
        for blk in blocks:
            b_sz = len(blk.encode("utf-8")) + 2
            if cur_parts and cur_bytes + b_sz > CHUNK_BYTE_CAP:
                c_idx = len(chunks) + 1
                fname = f"p710_chunk_{c_idx:02d}.md"
                hdr = f"# Extracted Source Chunk {c_idx:02d}\n\n"
                FileCodec.write_text_lf(work_dir / fname, hdr + "\n".join(cur_parts))
                chunks.append(f"/app/work/{fname}")
                cur_parts = [blk]
                cur_bytes = 64 + b_sz
            else:
                cur_parts.append(blk)
                cur_bytes += b_sz

        if cur_parts:
            c_idx = len(chunks) + 1
            fname = f"p710_chunk_{c_idx:02d}.md"
            hdr = f"# Extracted Source Chunk {c_idx:02d}\n\n"
            FileCodec.write_text_lf(work_dir / fname, hdr + "\n".join(cur_parts))
            chunks.append(f"/app/work/{fname}")
        return chunks

    @staticmethod
    def _write_inventory(
        path: Path,
        topology: str,
        input_state: str,
        case_id: str,
        contract: Dict[str, Any],
        tpl: TemplateProfile,
        start_path: Optional[Path],
        starting_slides: Sequence[Dict[str, Any]],
        paragraphs: Sequence[SourceParagraph],
        tables: Sequence[ExtractedTable],
        images: Sequence[ImageAsset],
        source_files: Dict[str, List[str]],
        untouched: Sequence[int],
        missing_figs: Sequence[str],
        chunk_files: Sequence[str],
        diags: Sequence[str],
    ) -> None:
        payload = {
            "topology": topology,
            "input_state": input_state,
            "case_id": case_id,
            "output_contract": contract,
            "template": {
                "name": tpl.template_name,
                "external_template": tpl.source_path is not None,
                "is_potx": tpl.is_potx,
                "sha256": tpl.sha256,
                "master_xml_sha256": tpl.master_sha256,
                "theme_xml_sha256": tpl.theme_sha256,
                "canvas_emu": {
                    "cx": tpl.canvas_cx,
                    "cy": tpl.canvas_cy,
                    "aspect_ratio": round(tpl.canvas_cx / float(max(1, tpl.canvas_cy)), 4),
                    "type": tpl.sldsz_type,
                },
                "screen4x3_conflict": tpl.screen4x3_conflict,
                "layouts_count": len(tpl.layouts),
                "layouts": [
                    {
                        "layout_idx": l.layout_index,
                        "name": l.layout_name,
                        "category": l.category,
                        "placeholders": [
                            {"idx": s.idx, "type": s.ph_type, "name": s.name, "bounds": s.box.as_dict()}
                            for s in l.slots
                        ],
                    }
                    for l in tpl.layouts
                ],
                "theme_palette": {
                    "bg": tpl.palette.bg_hex,
                    "text": tpl.palette.text_hex,
                    "accent1": tpl.palette.accent1_hex,
                    "accent2": tpl.palette.accent2_hex,
                    "muted": tpl.palette.muted_hex,
                },
                "font_hierarchy": {
                    "major_latin": tpl.palette.major_latin,
                    "minor_latin": tpl.palette.minor_latin,
                    "major_ea": tpl.palette.major_ea,
                    "minor_ea": tpl.palette.minor_ea,
                },
                "missing_host_fonts": tpl.missing_host_fonts,
            },
            "starting_deck": {
                "present": start_path is not None,
                "filename": start_path.name if start_path else None,
                "slides_count": len(starting_slides),
                "untouched_slide_indices": list(untouched),
                "slides_summary": [
                    {"slide_no": s.get("slide_no"), "title": s.get("title")} for s in starting_slides[:12]
                ],
            },
            "paragraphs_count": len(paragraphs),
            "paragraphs_index": [
                {"pid": p.pid, "source_file": p.source_file, "page": p.page, "section_hint": p.section_hint, "chars": len(p.text)}
                for p in paragraphs
            ],
            "chunk_files": list(chunk_files),
            "tables_count": len(tables),
            "tables": [
                {
                    "table_id": t.table_id,
                    "caption": t.caption,
                    "source_file": t.source_file,
                    "headers": list(t.headers),
                    "rows": [list(r) for r in t.rows],
                    "unit_hints": {str(k): v for k, v in t.unit_hints.items()},
                }
                for t in tables
            ],
            "images_count": len(images),
            "available_figures": [
                {
                    "filename": im.filename,
                    "width": im.width,
                    "height": im.height,
                    "aspect": im.aspect,
                    "mapped_fig_num": (f"Fig. {m.group(1)}" if (m := _IMG_NUM_RE.search(im.filename)) else None),
                    "origin": im.source_origin,
                }
                for im in images
            ],
            "missing_referenced_figures": list(missing_figs),
            "source_files": source_files,
            "diagnostics": list(diags),
        }
        FileCodec.write_json_lf(path, payload)
