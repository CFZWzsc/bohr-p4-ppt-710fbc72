"""Domain value objects, OOXML geometry math, WCAG contrast algebra, and safe I/O codecs."""

from __future__ import annotations

import hashlib
import json
import math
import re
from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple

EMU_PER_INCH: int = 914400
EMU_PER_PT: int = 12700
CANVAS_16X9_CX: int = 12192000
CANVAS_16X9_CY: int = 6858000

BRIEF_BYTE_CAP: int = 5480
CHUNK_BYTE_CAP: int = 5800
SLOTS_BYTE_CAP: int = 10500
NOTES_BYTE_CAP: int = 10500
RESULT_BYTE_CAP_ENVELOPE: int = 19500
RESULT_BYTE_CAP_PATH_OBJ: int = 7200

MIN_TITLE_PT: float = 20.0
MIN_SECTION_PT: float = 15.0
MIN_BODY_PT: float = 13.0
PREF_BODY_PT: float = 14.0
MIN_FOOTER_PT: float = 10.0
WCAG_TARGET_RATIO: float = 4.5
MAX_ASPECT_DRIFT: float = 0.04
MAX_WEIGHTED_WORDS_SLIDE: int = 95

XML_NS: Dict[str, str] = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
}

_HOST_PATH_PATTERNS: Tuple[re.Pattern[str], ...] = (
    re.compile(r"[A-Za-z]:\\[^\s\"'<>|]+"),
    re.compile(r"/(?:Users|home|root|mnt/[a-z])/[^\s\"'<>|]+"),
    re.compile(r"\\(?:Users|TEMP|tmp)\\[^\s\"'<>|]+", re.IGNORECASE),
    re.compile(r"\b(?:_xneon_scratch|HostWorkspace)\b", re.IGNORECASE),
)

_WS_RE = re.compile(r"\s+")
_HEX_RE = re.compile(r"^#?([0-9A-Fa-f]{6})$")
_CJK_SEQ_RE = re.compile(r"[\u4e00-\u9fff]+")
_WORD_TOK_RE = re.compile(r"[A-Za-z0-9_.\-%+]+")


class SlideKind(str, Enum):
    OVERVIEW = "overview"
    CONTENT = "content"
    RECAP = "recap"
    READING_GUIDE = "reading_guide"


class SlideRole(str, Enum):
    QUESTION = "question"
    METHOD = "method"
    RESULT = "result"
    LIMIT = "limit"
    CONCLUSION = "conclusion"
    RECAP = "recap"
    GUIDE = "guide"


class ExhibitKind(str, Enum):
    NONE = "none"
    EXPERIMENTAL = "experimental_data"
    WORKFLOW = "schematic_or_workflow"
    DATA_TABLE = "data_table"
    BASELINE = "prior_work_baseline"


class CheckState(str, Enum):
    PASS = "pass"
    VERIFIED = "verified"
    FAIL = "fail"
    NA = "n/a"


@dataclass(frozen=True)
class BoxEmu:
    left: int
    top: int
    width: int
    height: int

    @property
    def right(self) -> int:
        return self.left + max(0, self.width)

    @property
    def bottom(self) -> int:
        return self.top + max(0, self.height)

    @property
    def area(self) -> int:
        return max(0, self.width) * max(0, self.height)

    def intersection_area(self, other: "BoxEmu", pad: int = 0) -> int:
        ix0 = max(self.left + pad, other.left + pad)
        iy0 = max(self.top + pad, other.top + pad)
        ix1 = min(self.right - pad, other.right - pad)
        iy1 = min(self.bottom - pad, other.bottom - pad)
        return max(0, ix1 - ix0) * max(0, iy1 - iy0)

    def overlaps(self, other: "BoxEmu", pad: int = 36000) -> bool:
        return self.intersection_area(other, pad=pad) > 0

    def is_within(self, cx: int, cy: int, tol: int = 24000) -> bool:
        return (
            self.left >= -tol
            and self.top >= -tol
            and self.right <= cx + tol
            and self.bottom <= cy + tol
        )

    def clamped(self, cx: int, cy: int, margin: int = 180000) -> "BoxEmu":
        w = max(91440, min(self.width, cx - 2 * margin))
        h = max(91440, min(self.height, cy - 2 * margin))
        x = max(margin, min(self.left, cx - margin - w))
        y = max(margin, min(self.top, cy - margin - h))
        return BoxEmu(x, y, w, h)

    def as_dict(self) -> Dict[str, int]:
        return {"left": self.left, "top": self.top, "width": self.width, "height": self.height}


@dataclass(frozen=True)
class PlaceholderSlot:
    idx: int
    ph_type: str
    name: str
    box: BoxEmu


@dataclass(frozen=True)
class LayoutDescriptor:
    layout_index: int
    part_name: str
    layout_name: str
    category: str
    slots: Tuple[PlaceholderSlot, ...]

    def slot_for(self, role_kind: str) -> Optional[PlaceholderSlot]:
        wanted = {
            "title": ("ctrTitle", "title"),
            "subtitle": ("subTitle",),
            "body": ("body", "obj", "tbl", "chart", "pic"),
            "pic": ("pic", "obj", "body"),
            "footer": ("ftr",),
            "sldnum": ("sldNum",),
        }.get(role_kind, (role_kind,))
        for cand in wanted:
            for s in self.slots:
                if s.ph_type == cand:
                    return s
        return None


@dataclass(frozen=True)
class ThemePalette:
    bg_hex: str = "FFFFFF"
    text_hex: str = "111827"
    accent1_hex: str = "1B4F72"
    accent2_hex: str = "0F766E"
    muted_hex: str = "475569"
    major_latin: str = "Calibri"
    minor_latin: str = "Calibri"
    major_ea: str = "Noto Sans CJK SC"
    minor_ea: str = "Noto Sans CJK SC"
    scheme_map: Dict[str, str] = field(default_factory=dict)


@dataclass
class TemplateProfile:
    source_path: Optional[Path]
    template_name: str
    sha256: str
    master_sha256: str
    theme_sha256: str
    is_potx: bool
    canvas_cx: int
    canvas_cy: int
    sldsz_type: str
    screen4x3_conflict: bool
    layouts: List[LayoutDescriptor]
    palette: ThemePalette
    missing_host_fonts: List[str] = field(default_factory=list)
    host_fonts_checked: bool = False

    def pick_layout(self, category: str) -> Optional[LayoutDescriptor]:
        for lay in self.layouts:
            if lay.category == category:
                return lay
        fallback_order = {
            "cover": ("cover", "content", "two_pane"),
            "two_pane": ("two_pane", "picture", "content"),
            "picture": ("picture", "two_pane", "content"),
            "content": ("content", "two_pane", "picture"),
            "recap": ("content", "two_pane"),
        }.get(category, ("content", "two_pane"))
        for alt in fallback_order:
            for lay in self.layouts:
                if lay.category == alt:
                    return lay
        return self.layouts[0] if self.layouts else None


@dataclass(frozen=True)
class SourceParagraph:
    pid: str
    source_file: str
    page: int
    section_hint: str
    text: str


@dataclass(frozen=True)
class ExtractedTable:
    table_id: str
    caption: str
    source_file: str
    headers: Tuple[str, ...]
    rows: Tuple[Tuple[str, ...], ...]
    unit_hints: Dict[int, str] = field(default_factory=dict)


@dataclass(frozen=True)
class ImageAsset:
    filename: str
    rel_path: str
    abs_path: Path
    width: int
    height: int
    source_origin: str

    @property
    def aspect(self) -> float:
        return round(self.width / float(max(1, self.height)), 4)


@dataclass(frozen=True)
class ChartSeries:
    name: str
    values: Tuple[float, ...]
    unit: str


@dataclass(frozen=True)
class ChartSpec:
    title: str
    chart_type: str
    categories: Tuple[str, ...]
    series: Tuple[ChartSeries, ...]
    y_unit: str
    source_ref: str


@dataclass(frozen=True)
class EvidenceAnchor:
    paragraph_id: str
    page: int
    source_id: str
    quote: str


@dataclass
class SlideBlueprint:
    slide_no: int
    kind: str
    role: str
    action_title: str
    subtitle: str = ""
    bullets: List[str] = field(default_factory=list)
    exhibit_ref: Optional[str] = None
    exhibit_kind: str = ExhibitKind.NONE.value
    figure_mode: Optional[str] = None
    images: List[str] = field(default_factory=list)
    table: Optional[Dict[str, Any]] = None
    chart: Optional[Dict[str, Any]] = None
    speaker_notes: str = ""
    evidence: List[Dict[str, Any]] = field(default_factory=list)
    preserve_untouched: bool = False
    source_slide_no: Optional[int] = None
    layout_hint: str = "content"
    layout_idx: Optional[int] = None


@dataclass
class DeckPlan:
    case_id: str
    summary: str
    language: str
    target_slides: int
    audience: str
    duration_min: int
    untouched_slide_indices: List[int] = field(default_factory=list)
    slides: List[SlideBlueprint] = field(default_factory=list)
    uncertainties: List[Dict[str, Any]] = field(default_factory=list)
    claims: List[Dict[str, Any]] = field(default_factory=list)


@dataclass(frozen=True)
class AuditItem:
    code: str
    name: str
    state: CheckState
    detail: str = ""

    def as_dict(self) -> Dict[str, str]:
        out = {"id": self.code, "name": self.name, "result": self.state.value}
        if self.detail:
            out["detail"] = self.detail
        return out


class ColorMath:
    """WCAG 2.1 color contrast computation and minimal-shift foreground adjustment."""

    @staticmethod
    def clean_hex(raw: Optional[str], fallback: str = "111827") -> str:
        if not raw:
            return fallback
        m = _HEX_RE.match(raw.strip())
        return m.group(1).upper() if m else fallback

    @classmethod
    def hex_to_rgb(cls, hx: str) -> Tuple[int, int, int]:
        c = cls.clean_hex(hx)
        return (int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16))

    @staticmethod
    def rgb_to_hex(rgb: Tuple[int, int, int]) -> str:
        r, g, b = (max(0, min(255, int(v))) for v in rgb)
        return f"{r:02X}{g:02X}{b:02X}"

    @classmethod
    def luminance(cls, hx: str) -> float:
        r, g, b = cls.hex_to_rgb(hx)

        def _lin(ch: int) -> float:
            s = ch / 255.0
            return s / 12.92 if s <= 0.03928 else math.pow((s + 0.055) / 1.055, 2.4)

        return 0.2126 * _lin(r) + 0.7152 * _lin(g) + 0.0722 * _lin(b)

    @classmethod
    def contrast_ratio(cls, fg_hex: str, bg_hex: str) -> float:
        l1 = cls.luminance(fg_hex)
        l2 = cls.luminance(bg_hex)
        hi, lo = (l1, l2) if l1 >= l2 else (l2, l1)
        return round((hi + 0.05) / (lo + 0.05), 3)

    @classmethod
    def ensure_wcag_fg(cls, fg_hex: str, bg_hex: str, target: float = WCAG_TARGET_RATIO) -> str:
        fg = cls.clean_hex(fg_hex, "111827")
        bg = cls.clean_hex(bg_hex, "FFFFFF")
        if cls.contrast_ratio(fg, bg) >= target:
            return fg
        bg_lum = cls.luminance(bg)
        goal = (17, 24, 39) if bg_lum >= 0.35 else (255, 255, 255)
        r0, g0, b0 = cls.hex_to_rgb(fg)
        for step in range(1, 21):
            t = step / 20.0
            cand = cls.rgb_to_hex(
                (
                    round(r0 + (goal[0] - r0) * t),
                    round(g0 + (goal[1] - g0) * t),
                    round(b0 + (goal[2] - b0) * t),
                )
            )
            if cls.contrast_ratio(cand, bg) >= target:
                return cand
        return "111827" if bg_lum >= 0.35 else "FFFFFF"

    @classmethod
    def ensure_dark_accent(cls, accent_hex: str) -> str:
        return cls.ensure_wcag_fg(accent_hex, "FFFFFF", target=4.8)

    @classmethod
    def tint_light(cls, base_hex: str, weight_white: float = 0.90) -> str:
        r, g, b = cls.hex_to_rgb(base_hex)
        w = max(0.0, min(1.0, weight_white))
        return cls.rgb_to_hex(
            (
                round(r * (1.0 - w) + 255 * w),
                round(g * (1.0 - w) + 255 * w),
                round(b * (1.0 - w) + 255 * w),
            )
        )


class TextGuard:
    """Whitespace, boundary-safe shortening, overlap detection, and host-path sanitization."""

    @staticmethod
    def compact(text: str) -> str:
        return _WS_RE.sub(" ", str(text or "")).strip()

    @classmethod
    def weighted_words(cls, text: str) -> float:
        s = cls.compact(text)
        cjk_chars = sum(len(m.group(0)) for m in _CJK_SEQ_RE.finditer(s))
        non_cjk = _CJK_SEQ_RE.sub(" ", s)
        latin_words = len(_WORD_TOK_RE.findall(non_cjk))
        return round(latin_words + cjk_chars / 1.8, 2)

    @classmethod
    def cjk_ratio(cls, text: str) -> float:
        s = cls.compact(text)
        if not s:
            return 0.0
        cjk = sum(len(m.group(0)) for m in _CJK_SEQ_RE.finditer(s))
        return cjk / float(max(1, len(s)))

    @classmethod
    def trim_at_boundary(cls, text: str, max_chars: int) -> str:
        """Shortens text strictly at sentence/clause/word boundaries without dangling prepositions or split numbers."""
        s = cls.compact(text)
        if len(s) <= max_chars:
            return s
        window = s[: max_chars + 1]
        piece = ""
        for delim in ("。", "；", ". ", "; ", "，", ", ", ": ", " "):
            pos = window.rfind(delim)
            if pos >= max(16, int(max_chars * 0.52)):
                cand = window[:pos].rstrip(" ,;:-/(")
                if cand:
                    piece = cand
                    break
        if not piece:
            if cls.cjk_ratio(s) > 0.35:
                piece = s[:max_chars].rstrip("，、；： ")
            else:
                sp = window.rfind(" ")
                piece = window[:sp].rstrip(" ,;:-/(") if sp > 10 else window[:max_chars]

        # Strip dangling trailing function words / split numeric-unit pairs / Chinese lead-in verbs
        _dangling_en = {"a", "an", "the", "of", "to", "in", "at", "by", "for", "with", "from", "and", "or", "its", "their", "via", "on", "as", "is", "are", "was", "were", "initial", "below", "above", "near", "around", "about", "two-stage", "while", "when", "where", "which", "that", "dual", "after", "before", "without", "awaits", "remains", "using"}
        _dangling_zh = ("的", "从", "至", "在", "为", "与", "及", "将", "对", "把", "被", "约", "达")
        _dangling_zh_2 = ("表明", "显示", "证实", "指出", "包括", "达到", "保留", "提升", "降低")
        for _ in range(6):
            rem = s[len(piece) :].lstrip()
            # If we sliced right inside a number or separated a number from its unit (e.g., "0.018" | "nm/K" or "200" | "mm")
            if re.search(r"[\d.]$", piece) and rem:
                unit_m = re.match(r"^(?:[\d.%]+|(?:%|nm/K|dB/m|dB/cm|dB|mA/cm2|nm|um|μm|mm|cm|m|GHz|MHz|ms|hours?|h|K|°C|C|mV|V|eV|million|fold|x|倍|小时|天|百万)\b)", rem, re.I)
                if unit_m:
                    if len(piece) + 1 + len(unit_m.group(0)) <= max_chars + 12:
                        sep = "" if re.match(r"^[\d.%]", rem) else " "
                        piece = piece + sep + unit_m.group(0)
                        break
                    sp2 = piece.rfind(" ")
                    if sp2 > 12:
                        piece = piece[:sp2].rstrip(" ,;:-/(")
                        continue
            words = piece.split(" ")
            if len(words) >= 3 and words[-1].lower().strip(".,;:-()") in _dangling_en:
                piece = " ".join(words[:-1]).rstrip(" ,;:-/(")
                continue
            if len(piece) > 14 and piece.endswith(_dangling_zh_2):
                piece = piece[:-2].rstrip("，、；：（） ")
                continue
            if piece and piece[-1] in _dangling_zh and len(piece) > 12:
                piece = piece[:-1].rstrip("，、；： ")
                continue
            break
        # Strip any unclosed trailing parenthetical fragment so subtitles/titles always have balanced brackets
        for open_ch, close_ch in (("(", ")"), ("（", "）"), ("[", "]")):
            if piece.count(open_ch) > piece.count(close_ch):
                pos_o = piece.rfind(open_ch)
                if pos_o >= 12:
                    piece = piece[:pos_o].rstrip(" ,;:-—|·")
        return piece

    @staticmethod
    def max_cjk_overlap(text_a: str, text_b: str) -> int:
        ca = "".join(_CJK_SEQ_RE.findall(text_a or ""))
        cb = "".join(_CJK_SEQ_RE.findall(text_b or ""))
        if len(ca) < 4 or len(cb) < 4:
            return 0
        # Fast longest common contiguous substring check bounded for slide lengths
        ca, cb = ca[:600], cb[:600]
        best = 0
        prev = [0] * (len(cb) + 1)
        for ch_a in ca:
            curr = [0] * (len(cb) + 1)
            for j, ch_b in enumerate(cb, start=1):
                if ch_a == ch_b:
                    val = prev[j - 1] + 1
                    curr[j] = val
                    if val > best:
                        best = val
            prev = curr
        return best

    @staticmethod
    def ngram_jaccard(text_a: str, text_b: str, n: int = 4) -> float:
        toks_a = re.findall(r"[a-z0-9]+|[\u4e00-\u9fff]", (text_a or "").lower())
        toks_b = re.findall(r"[a-z0-9]+|[\u4e00-\u9fff]", (text_b or "").lower())
        if len(toks_a) < n or len(toks_b) < n:
            return 0.0
        ga = {tuple(toks_a[i : i + n]) for i in range(len(toks_a) - n + 1)}
        gb = {tuple(toks_b[i : i + n]) for i in range(len(toks_b) - n + 1)}
        uni = ga | gb
        return round(len(ga & gb) / float(len(uni)), 4) if uni else 0.0

    @classmethod
    def scrub_host_paths(cls, text: str) -> str:
        out = str(text or "")
        for pat in _HOST_PATH_PATTERNS:
            out = pat.sub("<redacted_path>", out)
        return out

    @classmethod
    def sanitize_payload(cls, obj: Any) -> Any:
        if isinstance(obj, str):
            return cls.scrub_host_paths(obj)
        if isinstance(obj, list):
            return [cls.sanitize_payload(v) for v in obj]
        if isinstance(obj, tuple):
            return [cls.sanitize_payload(v) for v in obj]
        if isinstance(obj, dict):
            return {str(k): cls.sanitize_payload(v) for k, v in obj.items()}
        return obj


class FileCodec:
    """Deterministic UTF-8 LF file and SHA-256 helpers."""

    @staticmethod
    def sha256_bytes(blob: bytes) -> str:
        return hashlib.sha256(blob).hexdigest()

    @staticmethod
    def sha256_file(path: Path) -> str:
        if not path.is_file():
            return ""
        h = hashlib.sha256()
        with path.open("rb") as fh:
            for chunk in iter(lambda: fh.read(65536), b""):
                h.update(chunk)
        return h.hexdigest()

    @staticmethod
    def write_text_lf(path: Path, text: str) -> int:
        path.parent.mkdir(parents=True, exist_ok=True)
        norm = text.replace("\r\n", "\n").replace("\r", "\n")
        raw = norm.encode("utf-8")
        path.write_bytes(raw)
        return len(raw)

    @classmethod
    def write_json_lf(cls, path: Path, payload: Any, minify: bool = False) -> int:
        clean = TextGuard.sanitize_payload(payload)
        if minify:
            body = json.dumps(clean, ensure_ascii=False, separators=(",", ":")) + "\n"
        else:
            body = json.dumps(clean, ensure_ascii=False, indent=2) + "\n"
        return cls.write_text_lf(path, body)

    @staticmethod
    def read_json_safe(path: Path, max_bytes: int = 20 * 1024 * 1024) -> Tuple[Optional[Any], Optional[str]]:
        if not path.is_file():
            return None, "missing"
        try:
            sz = path.stat().st_size
        except OSError as exc:
            return None, f"stat_error:{type(exc).__name__}"
        if sz == 0:
            return None, "empty"
        if sz > max_bytes:
            return None, f"oversized:{sz}"
        try:
            raw = path.read_text(encoding="utf-8", errors="replace")
            if not raw.strip():
                return None, "empty"
            return json.loads(raw), None
        except json.JSONDecodeError as exc:
            return None, f"corrupt_json:line{exc.lineno}"
        except Exception as exc:
            return None, f"read_error:{type(exc).__name__}"

    @staticmethod
    def unique_names(items: Iterable[str]) -> List[str]:
        seen: set[str] = set()
        out: List[str] = []
        for it in items:
            s = str(it).strip()
            if s and s not in seen:
                seen.add(s)
                out.append(s)
        return out
