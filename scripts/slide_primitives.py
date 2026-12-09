#!/usr/bin/env python3
"""
slide_primitives.py — Deterministic Native OOXML Layout & Visual Primitives for Academic PPTX (v4 Standard).

Zero external PPT library dependencies (uses Python stdlib xml/zipfile + Pillow + PyMuPDF for preview).
Enforces the v4 Defense & Oral Visual Standard:
  1. Flexbox/Grid-like proportional Box splitting (zero manual EMU arithmetic)
  2. Strict aspect-ratio lock for all embedded scientific figures (0.00% distortion)
  3. Authentic Defense Scale Typography:
       - Slide Action/Topic Title: 32 pt bold primary (#02549D or theme primary)
       - Capsules / Banners / Lead Statements: 18.5–22 pt
       - Body / Bullets / Academic Three-Line Tables: 16.5–20.5 pt (never < 15 pt body text)
  4. Strictly ZERO Gray/Pastel Boxes:
       - 100% #FFFFFF pure white slide & container interiors
       - Crisp #000000 (1.0 pt) rounded borders paired with either:
         * Straddling solid primary capsule (`add_ls_blue_frame`)
         * Pure #FFFFFF top-border knockout title (`add_ls_knockout_frame`)
  5. Explicit Module-to-Module Visual Guidance:
       - `add_notched_arrow` (➔), `add_plus_sign` (➕), `add_down_chevron` (⬇),
         `add_right_chevron` (➡), `add_left_chevron` (⬅)
  6. Automatic leaf-element bounding-box tracking (`SlideDeck.lint()`) for collision & overflow checks
"""
from __future__ import annotations

import base64
import hashlib
import io
import json
import math
import os
import posixpath
import re
import shutil
import subprocess
import tempfile
import zipfile
from dataclasses import dataclass, field
from html import escape
from typing import Any, Dict, List, Optional, Sequence, Tuple
import xml.etree.ElementTree as ET

from PIL import Image

EMU_PER_IN = 914400
EMU_PER_PT = 12700
SLIDE_W_IN = 13.333333
SLIDE_H_IN = 7.500000


def find_headless_browser() -> Optional[str]:
    candidates = [
        os.environ.get("CHROME_BIN"),
        shutil.which("google-chrome"),
        shutil.which("google-chrome-stable"),
        shutil.which("chromium"),
        shutil.which("chromium-browser"),
        shutil.which("microsoft-edge"),
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
        "/Applications/Chromium.app/Contents/MacOS/Chromium",
        "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    ]
    for c in candidates:
        if c and os.path.exists(c):
            return c
    return None


def find_soffice_bin() -> Optional[str]:
    candidates = [
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/opt/homebrew/bin/soffice",
        "/usr/local/bin/soffice",
        "/usr/bin/libreoffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
    ]
    for c in candidates:
        if c and os.path.exists(c):
            return c
    return None


def in_to_emu(val_in: float) -> int:
    return int(round(val_in * EMU_PER_IN))


def pt_to_emu(val_pt: float) -> int:
    return int(round(val_pt * EMU_PER_PT))


@dataclass
class Theme:
    name: str = "nsfc_blue"
    primary: str = "02549D"         # Primary academic anchor (e.g. NSFC Blue #02549D or Crimson Red #A5300F)
    accent: str = "C00000"          # Sparse semantic highlight (Academic Crimson #C00000)
    ink: str = "000000"             # Crisp pure black text & borders
    body: str = "000000"            # Crisp pure black body text
    muted: str = "333333"           # Figure captions / footnote citations
    rule: str = "7F9EC4"            # Header separator rule
    surface: str = "FFFFFF"         # Strictly pure white canvas & card interiors (ZERO gray fills!)
    font_cn: str = "Microsoft YaHei"
    font_en: str = "Arial"
    font_serif: str = "Times New Roman"
    margin_x: float = 0.48
    divider_y: float = 0.96
    content_top: float = 1.12
    footer_y: float = 6.98

    @classmethod
    def from_json(cls, json_path: str) -> "Theme":
        with open(json_path, "r", encoding="utf-8") as f:
            data = json.load(f)
        valid = {k: v for k, v in data.items() if k in cls.__dataclass_fields__}
        return cls(**valid)


@dataclass(frozen=True)
class Box:
    x: float
    y: float
    w: float
    h: float

    @property
    def right(self) -> float:
        return self.x + self.w

    @property
    def bottom(self) -> float:
        return self.y + self.h

    @property
    def cx(self) -> float:
        return self.x + self.w * 0.5

    @property
    def cy(self) -> float:
        return self.y + self.h * 0.5

    def pad(self, left: float = 0.0, top: float = 0.0, right: Optional[float] = None, bottom: Optional[float] = None) -> "Box":
        r = left if right is None else right
        b = top if bottom is None else bottom
        return Box(self.x + left, self.y + top, max(0.02, self.w - left - r), max(0.02, self.h - top - b))

    def inset(self, dx: float, dy: Optional[float] = None) -> "Box":
        dy_val = dx if dy is None else dy
        return self.pad(dx, dy_val, dx, dy_val)

    def cut_top(self, h: float, gap: float = 0.14) -> Tuple["Box", "Box"]:
        top_b = Box(self.x, self.y, self.w, h)
        rest_y = self.y + h + gap
        rest_b = Box(self.x, rest_y, self.w, max(0.02, self.bottom - rest_y))
        return top_b, rest_b

    def cut_bottom(self, h: float, gap: float = 0.14) -> Tuple["Box", "Box"]:
        bot_b = Box(self.x, self.bottom - h, self.w, h)
        rest_h = max(0.02, self.h - h - gap)
        return Box(self.x, self.y, self.w, rest_h), bot_b

    def cut_left(self, w: float, gap: float = 0.24) -> Tuple["Box", "Box"]:
        left_b = Box(self.x, self.y, w, self.h)
        rx = self.x + w + gap
        return left_b, Box(rx, self.y, max(0.02, self.right - rx), self.h)

    def split_h(self, weights: Sequence[float], gap: float = 0.30) -> List["Box"]:
        n = len(weights)
        if n == 0:
            return []
        tot_w = max(0.05, self.w - gap * (n - 1))
        s = sum(weights) or 1.0
        out = []
        cur_x = self.x
        for w in weights:
            bw = tot_w * (w / s)
            out.append(Box(cur_x, self.y, bw, self.h))
            cur_x += bw + gap
        return out

    def split_v(self, weights: Sequence[float], gap: float = 0.16) -> List["Box"]:
        n = len(weights)
        if n == 0:
            return []
        tot_h = max(0.05, self.h - gap * (n - 1))
        s = sum(weights) or 1.0
        out = []
        cur_y = self.y
        for w in weights:
            bh = tot_h * (w / s)
            out.append(Box(self.x, cur_y, self.w, bh))
            cur_y += bh + gap
        return out

    def grid(self, rows: int, cols: int, row_gap: float = 0.18, col_gap: float = 0.24,
             row_weights: Optional[Sequence[float]] = None,
             col_weights: Optional[Sequence[float]] = None) -> List[List["Box"]]:
        rw = row_weights if row_weights is not None else [1.0] * rows
        cw = col_weights if col_weights is not None else [1.0] * cols
        r_boxes = self.split_v(rw, gap=row_gap)
        return [rb.split_h(cw, gap=col_gap) for rb in r_boxes]


# Inline markup parser: **bold**, *italic*, `metric`, !!accent_bold!!, @@primary_bold@@, ^sup^, ~sub~
TOKEN_RE = re.compile(r"(\*\*.*?\*\*|!!.*?!!|@@.*?@@|`[^`]+`|\*[^*\s][^*]*?\*|\^.*?\^|~.*?~)")


def parse_inline_runs(text: str, base_color: str, theme: Theme, base_bold: bool = False, base_italic: bool = False) -> List[dict]:
    if not text:
        return [{"text": "", "color": base_color, "bold": base_bold, "italic": base_italic, "baseline": 0}]
    parts = TOKEN_RE.split(text)
    runs = []
    for p in parts:
        if not p:
            continue
        if p.startswith("**") and p.endswith("**") and len(p) > 4:
            runs.append({"text": p[2:-2], "color": base_color, "bold": True, "italic": base_italic, "baseline": 0})
        elif p.startswith("!!") and p.endswith("!!") and len(p) > 4:
            runs.append({"text": p[2:-2], "color": theme.accent, "bold": True, "italic": base_italic, "baseline": 0})
        elif p.startswith("@@") and p.endswith("@@") and len(p) > 4:
            runs.append({"text": p[2:-2], "color": theme.primary, "bold": True, "italic": base_italic, "baseline": 0})
        elif p.startswith("`") and p.endswith("`") and len(p) > 2:
            runs.append({"text": p[1:-1], "color": theme.primary, "bold": True, "italic": base_italic, "baseline": 0})
        elif p.startswith("*") and p.endswith("*") and len(p) > 2:
            runs.append({"text": p[1:-1], "color": base_color, "bold": base_bold, "italic": True, "baseline": 0})
        elif p.startswith("^") and p.endswith("^") and len(p) > 2:
            runs.append({"text": p[1:-1], "color": base_color, "bold": base_bold, "italic": base_italic, "baseline": 30000})
        elif p.startswith("~") and p.endswith("~") and len(p) > 2:
            runs.append({"text": p[1:-1], "color": base_color, "bold": base_bold, "italic": base_italic, "baseline": -25000})
        else:
            runs.append({"text": p, "color": base_color, "bold": base_bold, "italic": base_italic, "baseline": 0})
    return runs or [{"text": "", "color": base_color, "bold": base_bold, "italic": base_italic, "baseline": 0}]


def strip_markup(text: str) -> str:
    return re.sub(r"(\*\*|!!|@@|`|\*|\^|~)", "", text or "")


def visual_em_width(plain_text: str) -> float:
    """Proportional glyph width estimator calibrated to Arial / PingFang SC."""
    w = 0.0
    for ch in plain_text:
        cp = ord(ch)
        if cp > 0x2E80 or ch in "，。；：！？（）【】《》“”—…":
            w += 1.01
        elif ch in "iltfjr.,:;'|!()[]/`":
            w += 0.29
        elif ch == " ":
            w += 0.28
        elif ch in "mw":
            w += 0.76
        elif ch in "MW":
            w += 0.86
        elif ch == "I":
            w += 0.30
        elif ch.isupper():
            w += 0.64
        elif ch.isdigit():
            w += 0.54
        elif ch in "-–+":
            w += 0.38
        else:
            w += 0.50
    return w


WRAP_TOK_RE = re.compile(r"([\u2E80-\u9FFF\u3000-\u303F\uFF00-\uFFEF]|[^\s\u2E80-\u9FFF\u3000-\u303F\uFF00-\uFFEF]+|\s+)")

META_SCAFFOLDING_RE = re.compile(
    r"(回应\s*RQ|响应\s*RQ|概念曲线|示意单位|Addresses\s*RQ|Responds\s*to\s*RQ|"
    r"Illustrative\s*concept|Model\s*Rigor\s*:|Anti-Overfitting\s*:|Selection\s*Rigor\s*:|"
    r"Strict\s*Scope\s*Rule\s*:|Clean\s*Scope\s*Handover)",
    re.IGNORECASE,
)


def estimate_wrapped_lines(plain_text: str, cap_pt: float, font_pt: float) -> List[Tuple[str, float]]:
    """Simulate word/CJK greedy line-wrapping; returns [(line_text, line_width_pt), ...]."""
    if not plain_text or font_pt <= 0:
        return [("", 0.0)]
    tokens = WRAP_TOK_RE.findall(plain_text.strip())
    lines: List[Tuple[str, float]] = []
    cur_txt = ""
    cur_w = 0.0
    for tok in tokens:
        if tok.isspace():
            if cur_txt:
                cur_txt += " "
                cur_w += 0.30 * font_pt
            continue
        tw = visual_em_width(tok) * font_pt
        if cur_txt and (cur_w + tw > cap_pt):
            lines.append((cur_txt.rstrip(), cur_w))
            cur_txt = tok
            cur_w = tw
        else:
            cur_txt += tok
            cur_w += tw
    if cur_txt or not lines:
        lines.append((cur_txt.rstrip(), cur_w))
    return lines


@dataclass
class AuditItem:
    kind: str         # "text", "figure", "table", "chrome", "container"
    label: str
    box: Box
    is_leaf: bool = True
    font_pt: float = 0.0
    line_spacing: float = 1.2
    space_after_pt: float = 0.0
    paragraphs: List[str] = field(default_factory=list)
    pad_x_in: float = 0.0
    pad_y_in: float = 0.0
    aspect_drift: float = 0.0
    fill_ratio: float = 1.0
    img_aspect: float = 1.0
    slot_aspect: float = 1.0
    is_title: bool = False
    is_bullet: bool = False
    is_bold: bool = False
    has_bullet_newline: bool = False
    table_cells: List[Tuple[str, float, float]] = field(default_factory=list)


class Slide:
    def __init__(self, deck: "SlideDeck", index: int):
        self.deck = deck
        self.theme = deck.theme
        self.index = index
        self._next_id = 2
        self.xml_shapes: List[str] = []
        self.rels: List[Tuple[str, str, str]] = []  # (rId, type, target)
        self.notes_text: str = ""
        self.audit_items: List[AuditItem] = []

    def _alloc_id(self) -> int:
        i = self._next_id
        self._next_id += 1
        return i

    def _alloc_rid(self, rel_type: str, target: str) -> str:
        rid = f"rId{len(self.rels) + 2}"  # rId1 is reserved for slideLayout1.xml
        self.rels.append((rid, rel_type, target))
        return rid

    def _runs_xml(self, text: str, font_pt: float, color: str, bold: bool = False,
                  italic: bool = False, serif: bool = False) -> str:
        runs = parse_inline_runs(text, color.lstrip("#"), self.theme, base_bold=bold, base_italic=italic)
        lat_font = self.theme.font_serif if serif else self.theme.font_en
        ea_font = "SimSun" if serif else self.theme.font_cn
        sz_val = int(round(font_pt * 100))
        out = []
        for r in runs:
            b_attr = ' b="1"' if r["bold"] else ""
            i_attr = ' i="1"' if r["italic"] else ""
            bl_attr = f' baseline="{r["baseline"]}"' if r["baseline"] != 0 else ""
            out.append(
                f'<a:r><a:rPr lang="zh-CN" altLang="en-US" sz="{sz_val}"{b_attr}{i_attr}{bl_attr} dirty="0">'
                f'<a:solidFill><a:srgbClr val="{r["color"]}"/></a:solidFill>'
                f'<a:latin typeface="{escape(lat_font)}"/><a:ea typeface="{escape(ea_font)}"/>'
                f'</a:rPr><a:t>{escape(r["text"])}</a:t></a:r>'
            )
        return "".join(out)

    def add_shape(
        self,
        box: Box,
        prst: str = "rect",
        fill: Optional[str] = None,
        border: Optional[str] = None,
        border_pt: float = 1.0,
        dashed: bool = False,
        paragraphs: Optional[Sequence[str]] = None,
        font_pt: float = 18.0,
        color: Optional[str] = None,
        bold: bool = False,
        italic: bool = False,
        serif: bool = False,
        align: str = "l",
        valign: str = "t",
        line_spacing: float = 1.24,
        space_after_pt: float = 4.0,
        bullet: Optional[str] = None,
        bullet_color: Optional[str] = None,
        pad: Tuple[float, float, float, float] = (0.08, 0.05, 0.08, 0.05),
        adj_val: Optional[int] = None,
        is_container: bool = False,
        is_chrome: bool = False,
        is_title: bool = False,
        label: str = "shape",
    ):
        sid = self._alloc_id()
        x, y, cx, cy = in_to_emu(box.x), in_to_emu(box.y), in_to_emu(box.w), in_to_emu(box.h)
        av_xml = f'<a:avLst><a:gd name="adj" fmla="val {adj_val}"/></a:avLst>' if adj_val is not None else "<a:avLst/>"
        fill_xml = f'<a:solidFill><a:srgbClr val="{fill.lstrip("#")}"/></a:solidFill>' if fill else "<a:noFill/>"
        if border:
            dash_xml = '<a:prstDash val="dash"/>' if dashed else ""
            ln_xml = (
                f'<a:ln w="{pt_to_emu(border_pt)}">'
                f'<a:solidFill><a:srgbClr val="{border.lstrip("#")}"/></a:solidFill>'
                f'{dash_xml}</a:ln>'
            )
        else:
            ln_xml = "<a:ln><a:noFill/></a:ln>"

        pl, pt_in, pr, pb = pad
        anc = {"t": "t", "ctr": "ctr", "m": "ctr", "b": "b"}.get(valign, "t")
        algn = {"l": "l", "c": "ctr", "ctr": "ctr", "r": "r", "j": "just"}.get(align, "l")
        txt_clr = (color or self.theme.body).lstrip("#")

        raw_p_list = list(paragraphs) if paragraphs is not None else []
        p_list: List[str] = []
        for item in raw_p_list:
            if "\n" in item:
                p_list.extend(item.split("\n"))
            else:
                p_list.append(item)
        if not p_list:
            tx_xml = f'<p:txBody><a:bodyPr wrap="square" anchor="{anc}"/><a:lstStyle/><a:p/></p:txBody>'
        else:
            spc_pct = int(round(line_spacing * 100000))
            p_xmls = []
            for idx_p, p_txt in enumerate(p_list):
                sa_pts = int(round((space_after_pt if idx_p < len(p_list) - 1 else 0.0) * 100))
                if bullet and strip_markup(p_txt).strip():
                    bclr = (bullet_color or self.theme.primary).lstrip("#")
                    mar_l = in_to_emu(0.22)
                    ind = -in_to_emu(0.22)
                    bu_xml = (
                        f'<a:buClr><a:srgbClr val="{bclr}"/></a:buClr>'
                        f'<a:buChar char="{escape(bullet)}"/>'
                    )
                    ind_attrs = f' marL="{mar_l}" indent="{ind}"'
                else:
                    bu_xml = "<a:buNone/>"
                    ind_attrs = ""
                p_pr = (
                    f'<a:pPr algn="{algn}"{ind_attrs}>'
                    f'<a:lnSpc><a:spcPct val="{spc_pct}"/></a:lnSpc>'
                    f'<a:spcAft><a:spcPts val="{sa_pts}"/></a:spcAft>'
                    f'{bu_xml}</a:pPr>'
                )
                p_xmls.append(f"<a:p>{p_pr}{self._runs_xml(p_txt, font_pt, txt_clr, bold=bold, italic=italic, serif=serif)}</a:p>")
            tx_xml = (
                f'<p:txBody>'
                f'<a:bodyPr wrap="square" lIns="{in_to_emu(pl)}" tIns="{in_to_emu(pt_in)}" '
                f'rIns="{in_to_emu(pr)}" bIns="{in_to_emu(pb)}" anchor="{anc}"/>'
                f'<a:lstStyle/>{"".join(p_xmls)}</p:txBody>'
            )

        self.xml_shapes.append(
            f'<p:sp>'
            f'<p:nvSpPr><p:cNvPr id="{sid}" name="{escape(label)}_{sid}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
            f'<a:prstGeom prst="{prst}">{av_xml}</a:prstGeom>{fill_xml}{ln_xml}<a:effectLst/></p:spPr>'
            f'{tx_xml}</p:sp>'
        )

        plain_paras = [strip_markup(t) for t in p_list if strip_markup(t).strip()]
        has_txt = len(plain_paras) > 0
        kind = "chrome" if is_chrome else ("container" if is_container else ("text" if has_txt else "deco"))
        is_leaf = (not is_container) and (not is_chrome) and (has_txt or bool(fill))
        self.audit_items.append(AuditItem(
            kind=kind, label=label, box=box, is_leaf=is_leaf,
            font_pt=font_pt if has_txt else 0.0,
            line_spacing=line_spacing, space_after_pt=space_after_pt,
            paragraphs=plain_paras,
            pad_x_in=pl + pr + (0.22 if bullet else 0.0),
            pad_y_in=pt_in + pb,
            is_title=is_title,
            is_bullet=bool(bullet),
            is_bold=bool(bold),
        ))

    def add_line(self, x1: float, y1: float, x2: float, y2: float,
                 color: Optional[str] = None, width_pt: float = 1.4,
                 dashed: bool = False, arrow_end: bool = False, arrow_start: bool = False,
                 is_chrome: bool = False):
        sid = self._alloc_id()
        left = min(x1, x2)
        top = min(y1, y2)
        w = abs(x2 - x1)
        h = abs(y2 - y1)
        flip_h = ' flipH="1"' if x2 < x1 else ""
        flip_v = ' flipV="1"' if y2 < y1 else ""
        clr = (color or self.theme.ink).lstrip("#")
        dash_xml = '<a:prstDash val="dash"/>' if dashed else ""
        head_xml = '<a:headEnd type="triangle" w="med" len="med"/>' if arrow_start else ""
        tail_xml = '<a:tailEnd type="triangle" w="med" len="med"/>' if arrow_end else ""
        self.xml_shapes.append(
            f'<p:cxnSp>'
            f'<p:nvCxnSpPr><p:cNvPr id="{sid}" name="Connector_{sid}"/><p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr>'
            f'<p:spPr><a:xfrm{flip_h}{flip_v}><a:off x="{in_to_emu(left)}" y="{in_to_emu(top)}"/>'
            f'<a:ext cx="{in_to_emu(w)}" cy="{in_to_emu(h)}"/></a:xfrm>'
            f'<a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
            f'<a:ln w="{pt_to_emu(width_pt)}"><a:solidFill><a:srgbClr val="{clr}"/></a:solidFill>'
            f'{dash_xml}{head_xml}{tail_xml}</a:ln><a:effectLst/></p:spPr>'
            f'</p:cxnSp>'
        )

    # -------------------- Deck Chrome: Cover, TOC, Section & Content Header --------------------

    def mount_cover(
        self,
        title: str,
        subtitle: Optional[str] = None,
        speaker_lines: Sequence[str] = (),
        logo_path: Optional[str] = None,
    ):
        """Clean pure-white academic cover slide with bold primary title & top accent bar."""
        self.add_shape(Box(0.0, 0.0, SLIDE_W_IN, 0.16), fill=self.theme.primary, is_chrome=True, label="cover_top_bar")
        if logo_path and os.path.exists(logo_path):
            self.add_figure(Box(0.60, 0.52, 2.80, 0.72), logo_path, label="cover_logo")
        self.add_shape(
            Box(0.88, 2.05, SLIDE_W_IN - 1.76, 1.55),
            paragraphs=[title], font_pt=38.0, color=self.theme.primary, bold=True,
            align="c", valign="ctr", line_spacing=1.22, is_chrome=True, label="cover_title"
        )
        if subtitle:
            self.add_shape(
                Box(1.20, 3.72, SLIDE_W_IN - 2.40, 0.62),
                paragraphs=[subtitle], font_pt=22.0, color=self.theme.ink, bold=True,
                align="c", valign="ctr", is_chrome=True, label="cover_subtitle"
            )
        self.add_line(3.20, 4.55, SLIDE_W_IN - 3.20, 4.55, color=self.theme.primary, width_pt=2.0, is_chrome=True)
        if speaker_lines:
            self.add_shape(
                Box(1.80, 4.85, SLIDE_W_IN - 3.60, 1.85),
                paragraphs=list(speaker_lines), font_pt=20.0, color=self.theme.ink,
                align="c", valign="t", line_spacing=1.42, space_after_pt=6.0, is_chrome=True, label="cover_meta"
            )

    def mount_toc(self, title: str, sections: Sequence[Any], active_idx: Optional[int] = None):
        """Clean academic Outline / TOC: strictly single-line primary chapter titles (ZERO explanatory black subtext)."""
        self.mount_ls_header(title)
        cb = self.content_box()
        rows = Box(cb.x + 0.95, cb.y + 0.30, cb.w - 1.90, cb.h - 0.56).split_v([1.0] * len(sections), gap=0.22)
        for i, item in enumerate(sections, 1):
            if isinstance(item, (tuple, list)):
                sec_title = item[0]
                sec_desc = item[1] if len(item) > 1 else ""
            else:
                sec_title, sec_desc = str(item), ""
            is_act = (active_idx is None) or (active_idx == i)
            num_b, txt_b = rows[i - 1].cut_left(1.02, gap=0.28)
            self.add_shape(
                num_b, prst="roundRect", adj_val=18000,
                fill=self.theme.primary if is_act else "FFFFFF",
                border=None if is_act else "000000", border_pt=1.0,
                paragraphs=[f"0{i}"], font_pt=23.0, color="FFFFFF" if is_act else "000000",
                bold=True, align="c", valign="ctr", is_chrome=True, label=f"toc_n_{i}"
            )
            self.add_shape(
                txt_b, prst="roundRect", adj_val=6000, fill="FFFFFF", border="000000", border_pt=1.05,
                is_container=True, label=f"toc_f_{i}"
            )
            lines = [sec_title]
            if sec_desc:
                lines.append(sec_desc)
            self.add_shape(
                txt_b.pad(0.22, 0.04, 0.16, 0.04), paragraphs=lines,
                font_pt=22.5 if not sec_desc else 19.5,
                color=self.theme.primary if (is_act and not sec_desc) else "000000",
                bold=is_act and not sec_desc, valign="ctr",
                line_spacing=1.22, pad=(0, 0, 0, 0), label=f"toc_t_{i}"
            )

    def mount_ls_header(
        self,
        title: str,
        page_label: Optional[str] = None,
        refs: Optional[Sequence[str]] = None,
        logo_strip_path: Optional[str] = None,
        logo_h_in: float = 0.50,
    ):
        """Authentic Defense Header: single-line primary title locked clear of optional top-right logos + rule + page number."""
        mx = self.theme.margin_x
        max_title_w = SLIDE_W_IN - 2 * mx - 0.5
        if logo_strip_path and os.path.exists(logo_strip_path):
            media_rel, pw, ph = self.deck.register_image(logo_strip_path)
            ar = pw / float(ph)
            lw = logo_h_in * ar
            lx = SLIDE_W_IN - mx - lw
            ly = 0.27
            max_title_w = max(4.0, lx - mx - 0.16)
            sid = self._alloc_id()
            rid = self._alloc_rid("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", media_rel)
            self.xml_shapes.append(
                f'<p:pic><p:nvPicPr><p:cNvPr id="{sid}" name="logos_{sid}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
                f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
                f'<p:spPr><a:xfrm><a:off x="{in_to_emu(lx)}" y="{in_to_emu(ly)}"/><a:ext cx="{in_to_emu(lw)}" cy="{in_to_emu(logo_h_in)}"/></a:xfrm>'
                f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:effectLst/></p:spPr></p:pic>'
            )
            self.audit_items.append(AuditItem(kind="figure", label="cov_header_logos", box=Box(lx, ly, lw, logo_h_in), is_leaf=True, fill_ratio=1.0))

        has_cjk = any(ord(c) > 0x2E80 for c in title)
        if has_cjk:
            t_pt = 28.5 if len(title) >= 17 else 31.5
        else:
            t_pt = 26.5 if len(title) >= 38 else (28.0 if len(title) >= 32 else 30.0)
        self.add_shape(
            Box(mx, 0.22, max_title_w, 0.64),
            paragraphs=[title], font_pt=t_pt, color=self.theme.primary, bold=True,
            valign="ctr", line_spacing=1.05, pad=(0, 0, 0, 0),
            is_chrome=False, is_title=True, label="ls_title"
        )
        self.add_line(0.0, self.theme.divider_y, SLIDE_W_IN, self.theme.divider_y,
                      color=self.theme.rule, width_pt=1.4, is_chrome=True)
        if refs:
            ref_h = 0.24 * len(refs)
            self.add_shape(
                Box(mx, 7.00 - max(0.0, ref_h - 0.24), SLIDE_W_IN - 2 * mx - 2.0, ref_h),
                paragraphs=[f"[{i+1}] {r}" for i, r in enumerate(refs)],
                font_pt=13.0, color=self.theme.muted, serif=True,
                valign="ctr", pad=(0, 0, 0, 0), is_chrome=True, label="ls_refs"
            )
        p_txt = page_label if page_label else f"{self.index}"
        self.add_shape(
            Box(SLIDE_W_IN - mx - 1.8, self.theme.footer_y, 1.8, 0.38),
            paragraphs=[p_txt], font_pt=18.0, color=self.theme.primary,
            align="r", valign="ctr", pad=(0, 0, 0, 0), is_chrome=True, label="ls_pnum"
        )

    def content_box(self, refs_count: int = 0) -> Box:
        mx = self.theme.margin_x
        top = self.theme.content_top
        bot = 6.88 - (0.24 * refs_count if refs_count > 0 else 0.0)
        return Box(mx, top, SLIDE_W_IN - 2 * mx, max(1.0, bot - top))

    # -------------------- v4 Containers, Banners, Tables, Figures & Connectors --------------------

    def add_lead_box(self, box: Box, text: str, font_pt: float = 20.0) -> None:
        """Open pure-white lead statement (ZERO CSS left stick, ZERO gray box)."""
        self.add_shape(
            box, paragraphs=[text], font_pt=font_pt, color=self.theme.ink,
            valign="ctr", line_spacing=1.25, pad=(0, 0, 0, 0), label="lead_text"
        )

    def add_takeaway_banner(self, box: Box, text: str, solid: bool = True, font_pt: float = 18.5) -> None:
        """Bottom or top takeaway banner: solid primary bar OR pure #FFFFFF black-outlined box (NEVER gray fill!)."""
        if solid:
            self.add_shape(
                box, prst="roundRect", adj_val=10000, fill=self.theme.primary,
                paragraphs=[text], font_pt=font_pt, color="FFFFFF", bold=True,
                align="c", valign="ctr", pad=(0.16, 0.02, 0.16, 0.02), label="takeaway_banner"
            )
        else:
            self.add_shape(
                box, prst="roundRect", adj_val=6000, fill="FFFFFF", border="000000", border_pt=1.2,
                paragraphs=[text], font_pt=font_pt, color=self.theme.ink, bold=True,
                align="c", valign="ctr", pad=(0.16, 0.04, 0.16, 0.04), label="takeaway_framed"
            )

    def add_ls_knockout_frame(
        self,
        box: Box,
        title: str,
        title_color: str = "000000",
        title_pt: float = 20.5,
        border_color: str = "000000",
        border_pt: float = 1.0,
        pad_inner: Tuple[float, float, float, float] = (0.16, 0.12, 0.16, 0.12),
    ) -> Box:
        """Pure #FFFFFF rounded black frame with #FFFFFF knockout title interrupting top border (v4 Layout Standard)."""
        th_h = 0.42
        card_top = box.y + th_h * 0.50
        card_box = Box(box.x, card_top, box.w, max(0.2, box.bottom - card_top))
        self.add_shape(
            card_box, prst="roundRect", adj_val=4200,
            fill="FFFFFF", border=border_color, border_pt=border_pt,
            is_container=True, label=f"kframe_{title}"
        )
        est_w = visual_em_width(strip_markup(title)) * 1.15 * (title_pt / 72.0) + 0.48
        tw = min(box.w - 0.16, max(1.50, est_w))
        t_box = Box(box.cx - tw * 0.5, box.y, tw, th_h)
        self.add_shape(
            t_box, prst="rect", fill="FFFFFF", border=None,
            paragraphs=[title], font_pt=title_pt, color=title_color, bold=True,
            align="c", valign="ctr", pad=(0.06, 0.0, 0.06, 0.0), label=f"ktitle_{title}"
        )
        pl, pt_v, pr, pb = pad_inner
        iy = t_box.bottom + pt_v * 0.55
        return Box(box.x + pl, iy, max(0.1, box.w - pl - pr), max(0.1, box.bottom - pb - iy))

    def add_ls_blue_frame(
        self,
        box: Box,
        badge_title: str,
        badge_pt: float = 20.0,
        badge_fill: Optional[str] = None,
        border_color: str = "000000",
        border_pt: float = 1.0,
        pad_inner: Tuple[float, float, float, float] = (0.16, 0.12, 0.16, 0.12),
    ) -> Box:
        """Pure #FFFFFF rounded black frame with solid primary capsule straddling top border (v4 Layout Standard)."""
        bh = 0.46
        card_top = box.y + bh * 0.50
        card_box = Box(box.x, card_top, box.w, max(0.2, box.bottom - card_top))
        self.add_shape(
            card_box, prst="roundRect", adj_val=4200,
            fill="FFFFFF", border=border_color, border_pt=border_pt,
            is_container=True, label=f"bframe_{badge_title}"
        )
        est_w = visual_em_width(strip_markup(badge_title)) * 1.16 * (badge_pt / 72.0) + 0.58
        bw = min(box.w - 0.16, max(1.80, est_w))
        b_box = Box(box.cx - bw * 0.5, box.y, bw, bh)
        self.add_shape(
            b_box, prst="roundRect", adj_val=22000, fill=badge_fill or self.theme.primary, border=None,
            paragraphs=[badge_title], font_pt=badge_pt, color="FFFFFF", bold=True,
            align="c", valign="ctr", pad=(0.08, 0.02, 0.08, 0.02), label=f"bbadge_{badge_title}"
        )
        pl, pt_v, pr, pb = pad_inner
        iy = b_box.bottom + pt_v * 0.55
        return Box(box.x + pl, iy, max(0.1, box.w - pl - pr), max(0.1, box.bottom - pb - iy))

    def add_bullets(
        self,
        box: Box,
        items: Sequence[str],
        font_pt: float = 17.5,
        bullet: str = "•",
        bullet_color: Optional[str] = None,
        line_spacing: float = 1.26,
        space_after_pt: float = 5.0,
        valign: str = "ctr",
        label: str = "bullets",
    ):
        has_nl = any("\n" in (it or "") for it in items)
        self.add_shape(
            box, paragraphs=items, font_pt=font_pt, color=self.theme.ink,
            bullet=bullet, bullet_color=bullet_color or self.theme.primary,
            line_spacing=line_spacing, space_after_pt=space_after_pt,
            valign=valign, pad=(0.02, 0.02, 0.02, 0.02), label=label
        )
        if has_nl and self.audit_items:
            self.audit_items[-1].has_bullet_newline = True

    def add_figure(
        self,
        box: Box,
        img_path: str,
        caption: Optional[str] = None,
        caption_pt: float = 15.0,
        frame_border: Optional[str] = None,
        label: str = "figure",
    ) -> Box:
        """Aspect-locked figure insertion (0.00% distortion) with optional clean caption."""
        cap_h = 0.30 if caption else 0.0
        avail = Box(box.x, box.y, box.w, max(0.15, box.h - cap_h - (0.04 if caption else 0.0)))

        media_rel_target, px_w, px_h = self.deck.register_image(img_path)
        img_aspect = px_w / float(px_h)
        box_aspect = avail.w / float(avail.h)

        if img_aspect >= box_aspect:
            draw_w = avail.w
            draw_h = draw_w / img_aspect
        else:
            draw_h = avail.h
            draw_w = draw_h * img_aspect

        dx = avail.x + (avail.w - draw_w) * 0.5
        dy = avail.y + (avail.h - draw_h) * 0.5
        img_box = Box(dx, dy, draw_w, draw_h)

        if frame_border:
            self.add_shape(
                img_box.inset(-0.02), prst="rect", fill="FFFFFF",
                border=frame_border, border_pt=0.85, is_container=True, label=f"{label}_frame"
            )

        sid = self._alloc_id()
        rid = self._alloc_rid("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", media_rel_target)
        self.xml_shapes.append(
            f'<p:pic>'
            f'<p:nvPicPr><p:cNvPr id="{sid}" name="{escape(label)}_{sid}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
            f'<p:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
            f'<p:spPr><a:xfrm><a:off x="{in_to_emu(img_box.x)}" y="{in_to_emu(img_box.y)}"/>'
            f'<a:ext cx="{in_to_emu(img_box.w)}" cy="{in_to_emu(img_box.h)}"/></a:xfrm>'
            f'<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:effectLst/></p:spPr>'
            f'</p:pic>'
        )

        drift = abs((img_box.w / img_box.h) - img_aspect) / img_aspect
        f_ratio = (img_box.w * img_box.h) / max(0.01, avail.w * avail.h)
        self.audit_items.append(AuditItem(
            kind="figure", label=label, box=img_box, is_leaf=True,
            aspect_drift=drift, fill_ratio=f_ratio, img_aspect=img_aspect, slot_aspect=box_aspect
        ))

        if caption:
            cap_box = Box(box.x, img_box.bottom + 0.03, box.w, cap_h)
            self.add_shape(
                cap_box, paragraphs=[caption], font_pt=caption_pt, color=self.theme.ink,
                align="c", valign="t", pad=(0.02, 0.0, 0.02, 0.0), label=f"{label}_cap"
            )
        return img_box

    def add_three_line_table(
        self,
        box: Box,
        headers: Sequence[str],
        rows: Sequence[Sequence[str]],
        col_weights: Optional[Sequence[float]] = None,
        highlight_rows: Sequence[int] = (),
        font_pt: float = 16.5,
        header_pt: float = 17.5,
        align_cols: Optional[Sequence[str]] = None,
        label: str = "academic_table",
    ):
        """Standard publication-grade three-line table (pure #FFFFFF bg, crisp black rules, zero gray zebra fills)."""
        ncols = len(headers)
        nrows = len(rows) + 1
        cw = col_weights if col_weights is not None else [1.0] * ncols
        tot_w = sum(cw) or 1.0
        col_emu = [in_to_emu(box.w * (w / tot_w)) for w in cw]
        col_emu[-1] += in_to_emu(box.w) - sum(col_emu)

        hdr_h_in = min(0.52, max(0.40, box.h / (nrows + 0.25)))
        body_h_in = max(0.34, (box.h - hdr_h_in) / max(1, len(rows)))

        def bdr_xml(tag: str, w_pt: float, clr_hex: Optional[str]) -> str:
            if not clr_hex:
                return f"<a:{tag}><a:noFill/></a:{tag}>"
            return f'<a:{tag} w="{pt_to_emu(w_pt)}"><a:solidFill><a:srgbClr val="{clr_hex.lstrip("#")}"/></a:solidFill></a:{tag}>'

        grid_xml = "".join(f'<a:gridCol w="{w}"/>' for w in col_emu)
        tr_xmls = []

        h_cells = []
        for ci, h_txt in enumerate(headers):
            al = (align_cols[ci] if (align_cols and ci < len(align_cols)) else ("l" if ci == 0 else "ctr"))
            al_ooxml = {"l": "l", "c": "ctr", "ctr": "ctr", "r": "r"}.get(al, "ctr")
            tc_pr = (
                f'<a:tcPr marL="{in_to_emu(0.07)}" marR="{in_to_emu(0.07)}" marT="{in_to_emu(0.04)}" marB="{in_to_emu(0.04)}" anchor="ctr">'
                f'{bdr_xml("lnL", 0, None)}{bdr_xml("lnR", 0, None)}'
                f'{bdr_xml("lnT", 1.8, self.theme.ink)}{bdr_xml("lnB", 1.1, self.theme.ink)}'
                f'<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:tcPr>'
            )
            tx = f'<a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="{al_ooxml}"/>{self._runs_xml(h_txt, header_pt, self.theme.ink, bold=True)}</a:p></a:txBody>'
            h_cells.append(f"<a:tc>{tx}{tc_pr}</a:tc>")
        tr_xmls.append(f'<a:tr h="{in_to_emu(hdr_h_in)}">{"".join(h_cells)}</a:tr>')

        for ri, row in enumerate(rows):
            is_last = (ri == len(rows) - 1)
            is_hi = (ri in highlight_rows)
            r_cells = []
            for ci, cell_txt in enumerate(row):
                al = (align_cols[ci] if (align_cols and ci < len(align_cols)) else ("l" if ci == 0 else "ctr"))
                al_ooxml = {"l": "l", "c": "ctr", "ctr": "ctr", "r": "r"}.get(al, "ctr")
                bot_clr = self.theme.ink if is_last else "D1D5DB"
                bot_w = 1.8 if is_last else 0.50
                top_w = 1.0 if (is_hi and ri > 0) else 0
                top_clr = self.theme.primary if (is_hi and ri > 0) else None
                tc_pr = (
                    f'<a:tcPr marL="{in_to_emu(0.07)}" marR="{in_to_emu(0.07)}" marT="{in_to_emu(0.035)}" marB="{in_to_emu(0.035)}" anchor="ctr">'
                    f'{bdr_xml("lnL", 0, None)}{bdr_xml("lnR", 0, None)}'
                    f'{bdr_xml("lnT", top_w, top_clr)}{bdr_xml("lnB", bot_w, bot_clr)}'
                    f'<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:tcPr>'
                )
                base_clr = self.theme.primary if (is_hi and ci == 0) else self.theme.ink
                tx = (
                    f'<a:txBody><a:bodyPr/><a:lstStyle/>'
                    f'<a:p><a:pPr algn="{al_ooxml}"><a:lnSpc><a:spcPct val="116000"/></a:lnSpc></a:pPr>'
                    f'{self._runs_xml(cell_txt, font_pt, base_clr, bold=is_hi)}</a:p></a:txBody>'
                )
                r_cells.append(f"<a:tc>{tx}{tc_pr}</a:tc>")
            tr_xmls.append(f'<a:tr h="{in_to_emu(body_h_in)}">{"".join(r_cells)}</a:tr>')

        sid = self._alloc_id()
        self.xml_shapes.append(
            f'<p:graphicFrame>'
            f'<p:nvGraphicFramePr><p:cNvPr id="{sid}" name="{escape(label)}_{sid}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
            f'<p:xfrm><a:off x="{in_to_emu(box.x)}" y="{in_to_emu(box.y)}"/><a:ext cx="{in_to_emu(box.w)}" cy="{in_to_emu(box.h)}"/></p:xfrm>'
            f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
            f'<a:tbl><a:tblPr firstRow="0" bandRow="0"><a:tableStyleId>{{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}}</a:tableStyleId></a:tblPr>'
            f'<a:tblGrid>{grid_xml}</a:tblGrid>{"".join(tr_xmls)}</a:tbl>'
            f'</a:graphicData></a:graphic></p:graphicFrame>'
        )
        t_cells: List[Tuple[str, float, float]] = []
        for ri, row in enumerate(rows):
            for ci, cell_txt in enumerate(row):
                col_w_in = box.w * (cw[ci] / tot_w)
                usable_cell_pt = max(12.0, (col_w_in - 0.14) * 72.0)
                t_cells.append((strip_markup(cell_txt), usable_cell_pt, font_pt))
        self.audit_items.append(AuditItem(kind="table", label=label, box=box, is_leaf=True, table_cells=t_cells))

    # -------------------- Explicit Module-to-Module Visual Guidance Connectors --------------------

    def add_down_chevron(self, cx: float, y: float, w: float = 0.44, h: float = 0.30, color: Optional[str] = None):
        self.add_shape(Box(cx - w * 0.5, y, w, h), prst="downArrow", fill=color or self.theme.primary, is_chrome=True, label="down_arrow")

    def add_right_chevron(self, x: float, cy: float, w: float = 0.36, h: float = 0.34, color: Optional[str] = None):
        self.add_shape(Box(x, cy - h * 0.5, w, h), prst="rightArrow", fill=color or self.theme.primary, is_chrome=True, label="right_arrow")

    def add_left_chevron(self, x: float, cy: float, w: float = 0.38, h: float = 0.34, color: Optional[str] = None):
        self.add_shape(Box(x, cy - h * 0.5, w, h), prst="leftArrow", fill=color or self.theme.primary, is_chrome=True, label="left_arrow")

    def add_notched_arrow(self, x: float, cy: float, w: float = 0.42, h: float = 0.36, color: Optional[str] = None):
        self.add_shape(Box(x, cy - h * 0.5, w, h), prst="notchedRightArrow", fill=color or self.theme.primary, is_chrome=True, label="notched_arrow")

    def add_plus_sign(self, cx: float, cy: float, size: float = 0.40, color: Optional[str] = None):
        self.add_shape(Box(cx - size * 0.5, cy - size * 0.5, size, size), prst="plus", fill=color or self.theme.primary, is_chrome=True, label="plus_op")

    def to_xml(self) -> bytes:
        xml_str = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" showMasterSp="0">'
            '<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
            '<p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
            '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
            f'{"".join(self.xml_shapes)}'
            '</p:spTree></p:cSld>'
            '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
            '</p:sld>'
        )
        return xml_str.encode("utf-8")


class SlideDeck:
    def __init__(self, theme: Optional[Theme] = None):
        self.theme = theme or Theme()
        self.slides: List[Slide] = []
        self._media_blobs: Dict[str, Tuple[str, bytes, int, int]] = {}  # sha1 -> (media_name, bytes, w, h)

    def new_slide(self) -> Slide:
        s = Slide(self, len(self.slides) + 1)
        self.slides.append(s)
        return s

    def register_image_bytes(self, raw: bytes, ext_hint: str = ".png") -> Tuple[str, int, int]:
        im = Image.open(io.BytesIO(raw))
        px_w, px_h = im.size
        digest = hashlib.sha1(raw).hexdigest()[:12]
        if digest not in self._media_blobs:
            ext = ext_hint.lower()
            if ext not in (".png", ".jpg", ".jpeg"):
                buf = io.BytesIO()
                im.convert("RGBA").save(buf, format="PNG")
                raw = buf.getvalue()
                ext = ".png"
            mname = f"image_{len(self._media_blobs) + 1}{ext}"
            self._media_blobs[digest] = (mname, raw, px_w, px_h)
        mname, _, px_w, px_h = self._media_blobs[digest]
        return f"../media/{mname}", px_w, px_h

    def register_image(self, img_path: str) -> Tuple[str, int, int]:
        with open(img_path, "rb") as f:
            raw = f.read()
        return self.register_image_bytes(raw, os.path.splitext(img_path)[1])

    def clone_slide_from_pptx(self, src_pptx: str, slide_number: int, notes: str = "") -> Slide:
        """Clone an existing slide (e.g. template Cover / Closing slide) 100% verbatim including its layout artwork."""
        NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
        NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
        NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        ET.register_namespace("p", NS_P)
        ET.register_namespace("a", NS_A)
        ET.register_namespace("r", NS_R)

        s = self.new_slide()
        s.notes_text = notes

        with zipfile.ZipFile(src_pptx, "r") as z:
            def rmap(owner: str) -> Dict[str, str]:
                rfn = posixpath.join(posixpath.dirname(owner), "_rels", posixpath.basename(owner) + ".rels")
                if rfn not in z.namelist():
                    return {}
                return {
                    el.attrib["Id"]: posixpath.normpath(posixpath.join(posixpath.dirname(owner), el.attrib["Target"])).lstrip("/")
                    for el in ET.fromstring(z.read(rfn))
                    if el.attrib.get("TargetMode") != "External"
                }

            pres = ET.fromstring(z.read("ppt/presentation.xml"))
            pres_rels = rmap("ppt/presentation.xml")
            sld_ids = pres.find(f"{{{NS_P}}}sldIdLst").findall(f"{{{NS_P}}}sldId")
            sfn = pres_rels[sld_ids[slide_number - 1].attrib[f"{{{NS_R}}}id"]]
            s_rels = rmap(sfn)

            # Locate slideLayout for non-placeholder background artwork (e.g. cover banner & logos)
            layout_fn = None
            rfn_s = posixpath.join(posixpath.dirname(sfn), "_rels", posixpath.basename(sfn) + ".rels")
            if rfn_s in z.namelist():
                for el in ET.fromstring(z.read(rfn_s)):
                    if el.attrib.get("Type", "").endswith("/slideLayout"):
                        layout_fn = posixpath.normpath(posixpath.join(posixpath.dirname(sfn), el.attrib["Target"])).lstrip("/")
                        break

            def import_element(el: ET.Element, owner_rels: Dict[str, str]):
                el_copy = ET.fromstring(ET.tostring(el, encoding="utf-8"))
                # Re-assign unique cNvPr ids
                for cnv in el_copy.findall(f".//{{{NS_P}}}cNvPr"):
                    cnv.attrib["id"] = str(s._alloc_id())
                # Strip <p:ph> placeholder inheritance tags so explicit coordinates & styles stand alone
                for nvpr in el_copy.findall(f".//{{{NS_P}}}nvPr"):
                    for ph in list(nvpr.findall(f"{{{NS_P}}}ph")):
                        nvpr.remove(ph)
                # Strip <a:extLst> extensions that trigger strict <a:ext> validator false positives
                for parent in el_copy.iter():
                    for child in list(parent):
                        if child.tag.endswith("}extLst"):
                            parent.remove(child)
                # Remap embedded blips
                for blip in el_copy.findall(f".//{{{NS_A}}}blip"):
                    old_rid = blip.attrib.get(f"{{{NS_R}}}embed")
                    if old_rid and old_rid in owner_rels:
                        mpath = owner_rels[old_rid]
                        if mpath in z.namelist():
                            new_tgt, _, _ = self.register_image_bytes(z.read(mpath), posixpath.splitext(mpath)[1])
                            new_rid = s._alloc_rid("http://schemas.openxmlformats.org/officeDocument/2006/relationships/image", new_tgt)
                            blip.attrib[f"{{{NS_R}}}embed"] = new_rid
                s.xml_shapes.append(ET.tostring(el_copy, encoding="unicode"))

            if layout_fn and layout_fn in z.namelist():
                l_rels = rmap(layout_fn)
                l_root = ET.fromstring(z.read(layout_fn))
                l_tree = l_root.find(f".//{{{NS_P}}}spTree")
                if l_tree is not None:
                    for ch in l_tree:
                        tname = ch.tag.split("}")[-1]
                        if tname in ("nvGrpSpPr", "grpSpPr"):
                            continue
                        if ch.find(f".//{{{NS_P}}}ph") is not None:
                            continue
                        import_element(ch, l_rels)

            s_root = ET.fromstring(z.read(sfn))
            s_tree = s_root.find(f".//{{{NS_P}}}spTree")
            if s_tree is not None:
                for ch in s_tree:
                    tname = ch.tag.split("}")[-1]
                    if tname in ("nvGrpSpPr", "grpSpPr"):
                        continue
                    import_element(ch, s_rels)

        return s

    def export_speaker_script(self, md_path: str, deck_title: str = "学术汇报逐页口播串讲稿"):
        """Export all Slide.notes_text into a clean standalone Markdown script."""
        os.makedirs(os.path.dirname(os.path.abspath(md_path)), exist_ok=True)
        lines = [f"# {deck_title}\n"]
        for s in self.slides:
            titles = [it.paragraphs[0] for it in s.audit_items if it.is_title and it.paragraphs]
            stitle = titles[0] if titles else f"第 {s.index} 页"
            lines.append(f"## P{s.index:02d} | {stitle}\n")
            lines.append((s.notes_text.strip() if s.notes_text else "（本页暂无口播备注）") + "\n")
        with open(md_path, "w", encoding="utf-8") as f:
            f.write("\n".join(lines))

    def lint(self) -> Tuple[List[str], List[str]]:
        """Programmatic Layout Linter: detects bounds violations, sibling collisions, text overflow, tiny fonts, and distortion."""
        errors: List[str] = []
        warnings: List[str] = []

        for s in self.slides:
            tag = f"Slide P{s.index:02d}"
            leaves = [it for it in s.audit_items if it.is_leaf]

            for it in leaves:
                b = it.box
                if b.x < 0.10 or b.right > SLIDE_W_IN - 0.10 or b.y < 0.08 or b.bottom > SLIDE_H_IN - 0.08:
                    errors.append(f"[{tag}] Out-of-bounds element '{it.label}': ({b.x:.2f}, {b.y:.2f}, {b.right:.2f}, {b.bottom:.2f})")
                if it.kind == "figure":
                    if it.aspect_drift > 0.005:
                        errors.append(f"[{tag}] Aspect distortion on '{it.label}': {it.aspect_drift*100:.2f}%")
                    if it.fill_ratio < 0.70 and not it.label.startswith("cov_"):
                        errors.append(
                            f"[{tag}] Low figure fill ratio ({it.fill_ratio*100:.1f}% < 70%) on '{it.label}' "
                            f"(img_ar={it.img_aspect:.2f} vs slot_ar={it.slot_aspect:.2f} leaves huge empty box!)"
                        )
                if it.kind == "text" and 0 < it.font_pt < 17.0 and not it.label.endswith("_cap"):
                    warnings.append(f"[{tag}] Small body font ({it.font_pt:.1f}pt < 17.5pt) in '{it.label}' — raise to 18-21pt!")
                if it.has_bullet_newline:
                    errors.append(
                        f"[{tag}] Embedded '\\n' inside add_bullets '{it.label}' spawns a broken sub-bullet — split items or keep 1 line!"
                    )
                if it.label.startswith("toc_t_") and len(it.paragraphs) > 1:
                    warnings.append(
                        f"[{tag}] Outline/TOC item '{it.label}' includes explanatory subtext — keep strictly single-line primary chapter titles!"
                    )
                for p in it.paragraphs:
                    if META_SCAFFOLDING_RE.search(p):
                        errors.append(f"[{tag}] Forbidden outline/defensive meta-scaffolding in '{it.label}': '{p}'")
                if it.kind == "table" and it.table_cells:
                    for cell_plain, cell_w_pt, c_pt in it.table_cells:
                        w_lines = estimate_wrapped_lines(cell_plain, cell_w_pt, c_pt)
                        if len(w_lines) == 2:
                            tail_txt, tail_w = w_lines[-1]
                            if 0 < tail_w < cell_w_pt * 0.30 and tail_w <= 2.6 * c_pt:
                                warnings.append(
                                    f"[{tag}] Orphan cell wrap ('拐弯') in table '{it.label}': '{cell_plain}' drops '{tail_txt}'"
                                )
                if it.paragraphs and it.font_pt > 0:
                    usable_w_pt = max(12.0, (b.w - it.pad_x_in) * 72.0)
                    usable_h_pt = max(8.0, (b.h - it.pad_y_in) * 72.0)
                    tot_lines = 0
                    for p in it.paragraphs:
                        eff_pt = it.font_pt * (1.13 if it.is_bold else 1.0)
                        w_lines = estimate_wrapped_lines(p, usable_w_pt, eff_pt)
                        lines = max(1, len(w_lines))
                        tot_lines += lines
                        if it.is_title and lines > 1:
                            warnings.append(f"[{tag}] Slide Title wraps onto {lines} lines (keep single-line clear of logos): '{p}'")
                        elif it.label.startswith(("bbadge_", "ktitle_", "takeaway_", "lead_")) and lines > 1:
                            warnings.append(f"[{tag}] Single-line header/banner '{it.label}' wraps onto {lines} lines — shorten copy: '{p}'")
                        elif lines == 2 and (it.is_bullet or len(it.paragraphs) == 1) and not it.label.startswith(("p08_", "toc_")):
                            tail_txt, tail_w = w_lines[-1]
                            if 0 < tail_w < usable_w_pt * 0.28 and tail_w <= 2.8 * it.font_pt:
                                warnings.append(
                                    f"[{tag}] Orphan line-wrap ('拐弯') in '{it.label}': trailing '{tail_txt}' ({tail_w/usable_w_pt*100:.0f}% width) — tighten copy!"
                                )
                    est_h_pt = tot_lines * it.font_pt * it.line_spacing + max(0, len(it.paragraphs) - 1) * it.space_after_pt
                    if est_h_pt > usable_h_pt * 1.12:
                        errors.append(
                            f"[{tag}] Text overflow in '{it.label}': est {est_h_pt:.1f}pt > box {usable_h_pt:.1f}pt "
                            f"(text='{it.paragraphs[0][:32]}...')"
                        )

            for i in range(len(leaves)):
                for j in range(i + 1, len(leaves)):
                    a, b = leaves[i], leaves[j]
                    ix0 = max(a.box.x, b.box.x)
                    iy0 = max(a.box.y, b.box.y)
                    ix1 = min(a.box.right, b.box.right)
                    iy1 = min(a.box.bottom, b.box.bottom)
                    if ix1 - ix0 > 0.03 and iy1 - iy0 > 0.03:
                        area = (ix1 - ix0) * (iy1 - iy0)
                        if area > 0.006:
                            errors.append(
                                f"[{tag}] Element collision ({area:.3f} sq.in) between '{a.label}' and '{b.label}'"
                            )
        return errors, warnings

    def save(self, out_pptx: str):
        os.makedirs(os.path.dirname(os.path.abspath(out_pptx)), exist_ok=True)
        nslides = len(self.slides)
        has_any_notes = any(s.notes_text for s in self.slides)
        with zipfile.ZipFile(out_pptx, "w", compression=zipfile.ZIP_DEFLATED) as z:
            ct_overrides = [
                '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>',
                '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>',
                '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
                '<Override PartName="/ppt/presProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>',
                '<Override PartName="/ppt/viewProps.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>',
                '<Override PartName="/ppt/tableStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>',
                '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
                '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
                '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.theme+xml"/>',
            ]
            for s in self.slides:
                ct_overrides.append(
                    f'<Override PartName="/ppt/slides/slide{s.index}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
                )
                if s.notes_text:
                    ct_overrides.append(
                        f'<Override PartName="/ppt/notesSlides/notesSlide{s.index}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>'
                    )
            if has_any_notes:
                ct_overrides.append(
                    '<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>'
                )
            ct_xml = (
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                '<Default Extension="xml" ContentType="application/xml"/>'
                '<Default Extension="png" ContentType="image/png"/>'
                '<Default Extension="jpg" ContentType="image/jpeg"/>'
                '<Default Extension="jpeg" ContentType="image/jpeg"/>'
                f'{"".join(ct_overrides)}</Types>'
            )
            z.writestr("[Content_Types].xml", ct_xml)

            z.writestr(
                "_rels/.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
                '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>'
                '</Relationships>',
            )

            z.writestr(
                "docProps/core.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
                'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
                'xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
                '<dc:title>Academic Presentation</dc:title>'
                '<dc:creator>academic-ppt-craft</dc:creator>'
                '<cp:revision>1</cp:revision>'
                '</cp:coreProperties>',
            )
            z.writestr(
                "docProps/app.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
                'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
                '<Application>Microsoft Office PowerPoint</Application>'
                '<PresentationFormat>Widescreen</PresentationFormat>'
                f'<Slides>{nslides}</Slides>'
                f'<Notes>{sum(1 for s in self.slides if s.notes_text)}</Notes>'
                '<HiddenSlides>0</HiddenSlides><MMClips>0</MMClips><ScaleCrop>false</ScaleCrop>'
                '<LinksUpToDate>false</LinksUpToDate><SharedDoc>false</SharedDoc>'
                '<HyperlinksChanged>false</HyperlinksChanged><AppVersion>16.0000</AppVersion>'
                '</Properties>',
            )

            z.writestr(
                "ppt/presProps.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>',
            )
            z.writestr(
                "ppt/viewProps.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                '<p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr>'
                '<p:slideViewPr><p:cSldViewPr><p:cViewPr varScale="1"><p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr></p:cSldViewPr></p:slideViewPr>'
                '<p:gridSpacing cx="72008" cy="72008"/></p:viewPr>',
            )
            z.writestr(
                "ppt/tableStyles.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>',
            )

            z.writestr(
                "ppt/theme/theme1.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="AcademicTheme">'
                '<a:themeElements>'
                '<a:clrScheme name="Academic">'
                '<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
                f'<a:dk2><a:srgbClr val="{self.theme.primary}"/></a:dk2><a:lt2><a:srgbClr val="FFFFFF"/></a:lt2>'
                f'<a:accent1><a:srgbClr val="{self.theme.primary}"/></a:accent1>'
                f'<a:accent2><a:srgbClr val="{self.theme.accent}"/></a:accent2>'
                '<a:accent3><a:srgbClr val="0F766E"/></a:accent3><a:accent4><a:srgbClr val="4338CA"/></a:accent4>'
                '<a:accent5><a:srgbClr val="0369A1"/></a:accent5><a:accent6><a:srgbClr val="B45309"/></a:accent6>'
                f'<a:hlink><a:srgbClr val="{self.theme.primary}"/></a:hlink><a:folHlink><a:srgbClr val="333333"/></a:folHlink>'
                '</a:clrScheme>'
                '<a:fontScheme name="AcademicFonts">'
                f'<a:majorFont><a:latin typeface="{self.theme.font_en}"/><a:ea typeface="{self.theme.font_cn}"/><a:cs typeface="Arial"/></a:majorFont>'
                f'<a:minorFont><a:latin typeface="{self.theme.font_en}"/><a:ea typeface="{self.theme.font_cn}"/><a:cs typeface="Arial"/></a:minorFont>'
                '</a:fontScheme>'
                '<a:fmtScheme name="AcademicFmt">'
                '<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
                '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
                '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
                '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>'
                '</a:fmtScheme>'
                '</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>',
            )

            z.writestr(
                "ppt/slideMasters/slideMaster1.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                '<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
                '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>'
                '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
                '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>'
                '<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>'
                '</p:sldMaster>',
            )
            z.writestr(
                "ppt/slideMasters/_rels/slideMaster1.xml.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
                '</Relationships>',
            )

            z.writestr(
                "ppt/slideLayouts/slideLayout1.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">'
                '<p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>'
                '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>',
            )
            z.writestr(
                "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
                '</Relationships>',
            )

            for _, (mname, raw, _, _) in self._media_blobs.items():
                z.writestr(f"ppt/media/{mname}", raw)

            if has_any_notes:
                z.writestr(
                    "ppt/notesMasters/notesMaster1.xml",
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<p:notesMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                    '<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>'
                    '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr>'
                    '<p:spPr><a:xfrm><a:off x="685800" y="685800"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp>'
                    '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
                    '<p:spPr><a:xfrm><a:off x="685800" y="4343400"/><a:ext cx="5486400" cy="4114800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
                    '<p:txBody><a:bodyPr vert="horz" lIns="91440" tIns="45720" rIns="91440" bIns="45720" rtlCol="0"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>'
                    '</p:spTree></p:cSld>'
                    '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
                    '<p:notesStyle><a:lvl1pPr algn="l"><a:defRPr sz="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr></p:notesStyle>'
                    '</p:notesMaster>',
                )
                z.writestr(
                    "ppt/notesMasters/_rels/notesMaster1.xml.rels",
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
                    '</Relationships>',
                )

            pres_rels = [
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
                '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>',
                '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" Target="presProps.xml"/>',
                '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" Target="viewProps.xml"/>',
                '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" Target="tableStyles.xml"/>',
            ]
            next_prid = 6
            if has_any_notes:
                pres_rels.append(
                    f'<Relationship Id="rId{next_prid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="notesMasters/notesMaster1.xml"/>'
                )
                notes_master_rid = f"rId{next_prid}"
                next_prid += 1
            else:
                notes_master_rid = None

            sld_id_entries = []
            for s in self.slides:
                z.writestr(f"ppt/slides/slide{s.index}.xml", s.to_xml())
                s_rels_xml = [
                    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
                ]
                for rid, rtype, tgt in s.rels:
                    s_rels_xml.append(f'<Relationship Id="{rid}" Type="{rtype}" Target="{tgt}"/>')
                if s.notes_text:
                    n_rid = f"rId{len(s.rels) + 2}"
                    s_rels_xml.append(
                        f'<Relationship Id="{n_rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide{s.index}.xml"/>'
                    )
                    n_paras_list = []
                    for line in s.notes_text.splitlines():
                        if line:
                            n_paras_list.append(
                                f'<a:p><a:r><a:rPr lang="en-US" altLang="zh-CN" sz="1200" dirty="0"/><a:t>{escape(line)}</a:t></a:r>'
                                '<a:endParaRPr lang="en-US" altLang="zh-CN" dirty="0"/></a:p>'
                            )
                        else:
                            n_paras_list.append('<a:p><a:endParaRPr lang="en-US" altLang="zh-CN" dirty="0"/></a:p>')
                    n_paras = "".join(n_paras_list) or '<a:p><a:endParaRPr lang="en-US" altLang="zh-CN" dirty="0"/></a:p>'
                    z.writestr(
                        f"ppt/notesSlides/notesSlide{s.index}.xml",
                        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        '<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
                        '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
                        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp>'
                        '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
                        f'<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>{n_paras}</p:txBody></p:sp>'
                        '</p:spTree></p:cSld>'
                        '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
                        '</p:notes>',
                    )
                    z.writestr(
                        f"ppt/notesSlides/_rels/notesSlide{s.index}.xml.rels",
                        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="../notesMasters/notesMaster1.xml"/>'
                        f'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide{s.index}.xml"/>'
                        '</Relationships>',
                    )

                z.writestr(
                    f"ppt/slides/_rels/slide{s.index}.xml.rels",
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{"".join(s_rels_xml)}</Relationships>',
                )

                prid = f"rId{next_prid}"
                next_prid += 1
                pres_rels.append(
                    f'<Relationship Id="{prid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{s.index}.xml"/>'
                )
                sld_id_entries.append(f'<p:sldId id="{255 + s.index}" r:id="{prid}"/>')

            nm_xml = f'<p:notesMasterIdLst><p:notesMasterId r:id="{notes_master_rid}"/></p:notesMasterIdLst>' if notes_master_rid else ""
            z.writestr(
                "ppt/presentation.xml",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">'
                '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
                f'{nm_xml}'
                f'<p:sldIdLst>{"".join(sld_id_entries)}</p:sldIdLst>'
                f'<p:sldSz cx="{in_to_emu(SLIDE_W_IN)}" cy="{in_to_emu(SLIDE_H_IN)}"/>'
                '<p:notesSz cx="6858000" cy="9144000"/>'
                '<p:defaultTextStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr></p:defaultTextStyle>'
                '</p:presentation>',
            )
            z.writestr(
                "ppt/_rels/presentation.xml.rels",
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{"".join(pres_rels)}</Relationships>',
            )


def _rasterize_pdf_to_pngs(pdf_path: str, out_dir: str, dpi: int, prefix: str) -> List[str]:
    try:
        import fitz
        doc = fitz.open(pdf_path)
        mat = fitz.Matrix(dpi / 72.0, dpi / 72.0)
        saved = []
        for i in range(len(doc)):
            out_p = os.path.join(out_dir, f"{prefix}{i+1:02d}.png")
            doc[i].get_pixmap(matrix=mat, alpha=False).save(out_p)
            saved.append(out_p)
        return saved
    except ImportError:
        pdftoppm = shutil.which("pdftoppm")
        if not pdftoppm:
            raise RuntimeError("Install PyMuPDF (`pip install pymupdf`) or `poppler-utils` (`pdftoppm`) to render PNG previews.")
        tmp_pref = os.path.join(out_dir, "_ppm_page")
        subprocess.run([pdftoppm, "-png", "-r", str(dpi), pdf_path, tmp_pref], check=True)
        raw = sorted(f for f in os.listdir(out_dir) if f.startswith("_ppm_page") and f.endswith(".png"))
        saved = []
        for i, fn in enumerate(raw):
            dst = os.path.join(out_dir, f"{prefix}{i+1:02d}.png")
            os.replace(os.path.join(out_dir, fn), dst)
            saved.append(dst)
        return saved


def render_pptx_previews(pptx_path: str, out_dir: str, dpi: int = 160, prefix: str = "slide_") -> List[str]:
    """Render PPTX slides to PNGs via LibreOffice or Headless Browser + PyMuPDF/Poppler across macOS/Linux/Windows."""
    NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
    NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
    NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    os.makedirs(out_dir, exist_ok=True)

    soffice = find_soffice_bin()
    browser = find_headless_browser()
    if soffice and not browser:
        with tempfile.TemporaryDirectory(prefix="ppt_soffice_") as tmpd:
            subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", tmpd, pptx_path], check=True)
            pdfp = os.path.join(tmpd, os.path.splitext(os.path.basename(pptx_path))[0] + ".pdf")
            return _rasterize_pdf_to_pngs(pdfp, out_dir, dpi, prefix)

    with zipfile.ZipFile(pptx_path, "r") as z, tempfile.TemporaryDirectory(prefix="ppt_prev_") as tmpd:
        pres = ET.fromstring(z.read("ppt/presentation.xml"))
        sz = pres.find(f"{{{NS_P}}}sldSz")
        cx_emu, cy_emu = int(sz.attrib["cx"]), int(sz.attrib["cy"])
        sw_px = cx_emu / EMU_PER_IN * 96.0
        sh_px = cy_emu / EMU_PER_IN * 96.0
        sw_in, sh_in = cx_emu / EMU_PER_IN, cy_emu / EMU_PER_IN

        def rmap(owner):
            rfn = posixpath.join(posixpath.dirname(owner), "_rels", posixpath.basename(owner) + ".rels")
            if rfn not in z.namelist():
                return {}
            return {
                el.attrib["Id"]: posixpath.normpath(posixpath.join(posixpath.dirname(owner), el.attrib["Target"])).lstrip("/")
                for el in ET.fromstring(z.read(rfn))
                if el.attrib.get("TargetMode") != "External"
            }

        uri_cache = {}
        def img_uri(mfn):
            if mfn in uri_cache:
                return uri_cache[mfn]
            if not mfn or mfn not in z.namelist():
                return ""
            ext = posixpath.splitext(mfn)[1].lower().lstrip(".")
            mime = "image/jpeg" if ext in ("jpg", "jpeg") else "image/png"
            uri_cache[mfn] = f"data:{mime};base64," + base64.b64encode(z.read(mfn)).decode("ascii")
            return uri_cache[mfn]

        def tx_html(txb, def_clr="000000"):
            if txb is None:
                return ""
            ps = []
            for p in txb.findall(f"{{{NS_A}}}p"):
                ppr = p.find(f"{{{NS_A}}}pPr")
                al = {"l": "left", "ctr": "center", "r": "right", "just": "justify"}.get(
                    ppr.attrib.get("algn", "l") if ppr is not None else "l", "left"
                )
                mb = "0px"
                lh = "1.20"
                pl = "0px"
                ti = "0px"
                bu = ""
                if ppr is not None:
                    sa = ppr.find(f"{{{NS_A}}}spcAft/{{{NS_A}}}spcPts")
                    if sa is not None:
                        mb = f"{int(sa.attrib.get('val', '0')) / 100.0 * 1.333:.1f}px"
                    ls = ppr.find(f"{{{NS_A}}}lnSpc/{{{NS_A}}}spcPct")
                    if ls is not None:
                        lh = f"{int(ls.attrib.get('val', '120000')) / 100000.0:.2f}"
                    if "marL" in ppr.attrib:
                        pl = f"{int(ppr.attrib['marL']) / EMU_PER_IN * 96.0:.1f}px"
                    if "indent" in ppr.attrib:
                        ti = f"{int(ppr.attrib['indent']) / EMU_PER_IN * 96.0:.1f}px"
                    bc = ppr.find(f"{{{NS_A}}}buChar")
                    if bc is not None:
                        bclr_el = ppr.find(f"{{{NS_A}}}buClr/{{{NS_A}}}srgbClr")
                        bclr = bclr_el.attrib.get("val", def_clr) if bclr_el is not None else def_clr
                        bu = f'<span style="color:#{bclr};display:inline-block;width:18px;text-indent:0;">{escape(bc.attrib.get("char", "•"))}</span>'
                runs = [bu] if bu else []
                for ch in p:
                    tname = ch.tag.split("}")[-1]
                    if tname == "r":
                        rpr = ch.find(f"{{{NS_A}}}rPr")
                        t_el = ch.find(f"{{{NS_A}}}t")
                        txt = t_el.text if (t_el is not None and t_el.text) else ""
                        sz = int(rpr.attrib.get("sz", "1200")) / 100.0 if rpr is not None else 12.0
                        b = rpr is not None and rpr.attrib.get("b") == "1"
                        it = rpr is not None and rpr.attrib.get("i") == "1"
                        bl = int(rpr.attrib.get("baseline", "0")) if rpr is not None else 0
                        if bl != 0:
                            sz *= 0.68
                        sc = rpr.find(f".//{{{NS_A}}}srgbClr") if rpr is not None else None
                        clr = sc.attrib.get("val", def_clr) if sc is not None else def_clr
                        lat = rpr.find(f"{{{NS_A}}}latin") if rpr is not None else None
                        ea = rpr.find(f"{{{NS_A}}}ea") if rpr is not None else None
                        ff = []
                        for fe in (lat, ea):
                            if fe is not None and "typeface" in fe.attrib:
                                ff.append(f"'{fe.attrib['typeface']}'")
                        ff.extend(["'PingFang SC'", "sans-serif"])
                        va = "super" if bl > 0 else ("sub" if bl < 0 else "baseline")
                        runs.append(
                            f'<span style="font-size:{sz*1.333:.2f}px;color:#{clr};font-family:{",".join(ff)};'
                            f'font-weight:{"700" if b else "400"};font-style:{"italic" if it else "normal"};vertical-align:{va};">{escape(txt)}</span>'
                        )
                ps.append(f'<div style="text-align:{al};margin-bottom:{mb};line-height:{lh};padding-left:{pl};text-indent:{ti};">{"".join(runs)}</div>')
            return "".join(ps)

        pres_rels = rmap("ppt/presentation.xml")
        sld_ids = pres.find(f"{{{NS_P}}}sldIdLst").findall(f"{{{NS_P}}}sldId")
        pages_html = []

        for idx, sld_el in enumerate(sld_ids, 1):
            sfn = pres_rels[sld_el.attrib[f"{{{NS_R}}}id"]]
            srels = rmap(sfn)
            sroot = ET.fromstring(z.read(sfn))
            sp_tree = sroot.find(f".//{{{NS_P}}}spTree")
            items = []
            for el in sp_tree:
                tag = el.tag.split("}")[-1]
                xfrm = el.find(f"{{{NS_P}}}spPr/{{{NS_A}}}xfrm")
                if xfrm is None:
                    xfrm = el.find(f"{{{NS_P}}}xfrm")
                if xfrm is None:
                    continue
                off, ext = xfrm.find(f"{{{NS_A}}}off"), xfrm.find(f"{{{NS_A}}}ext")
                x = int(off.attrib["x"]) / EMU_PER_IN * 96.0
                y = int(off.attrib["y"]) / EMU_PER_IN * 96.0
                w = int(ext.attrib["cx"]) / EMU_PER_IN * 96.0
                h = int(ext.attrib["cy"]) / EMU_PER_IN * 96.0

                if tag == "sp":
                    sppr = el.find(f"{{{NS_P}}}spPr")
                    prst = sppr.find(f"{{{NS_A}}}prstGeom").attrib.get("prst", "rect")
                    sf = sppr.find(f"{{{NS_A}}}solidFill/{{{NS_A}}}srgbClr")
                    fill_hex = f"#{sf.attrib['val']}" if sf is not None else "transparent"
                    if prst in ("downArrow", "rightArrow", "leftArrow", "notchedRightArrow", "plus"):
                        if prst == "downArrow":
                            pts = f"{w*0.26:.1f},0 {w*0.74:.1f},0 {w*0.74:.1f},{h*0.54:.1f} {w:.1f},{h*0.54:.1f} {w*0.5:.1f},{h:.1f} 0,{h*0.54:.1f} {w*0.26:.1f},{h*0.54:.1f}"
                        elif prst == "rightArrow":
                            pts = f"0,{h*0.26:.1f} {w*0.54:.1f},{h*0.26:.1f} {w*0.54:.1f},0 {w:.1f},{h*0.5:.1f} {w*0.54:.1f},{h:.1f} {w*0.54:.1f},{h*0.74:.1f} 0,{h*0.74:.1f}"
                        elif prst == "leftArrow":
                            pts = f"{w:.1f},{h*0.26:.1f} {w*0.46:.1f},{h*0.26:.1f} {w*0.46:.1f},0 0,{h*0.5:.1f} {w*0.46:.1f},{h:.1f} {w*0.46:.1f},{h*0.74:.1f} {w:.1f},{h*0.74:.1f}"
                        elif prst == "notchedRightArrow":
                            pts = f"0,{h*0.22:.1f} {w*0.62:.1f},{h*0.22:.1f} {w*0.62:.1f},0 {w:.1f},{h*0.5:.1f} {w*0.62:.1f},{h:.1f} {w*0.62:.1f},{h*0.78:.1f} 0,{h*0.78:.1f} {w*0.18:.1f},{h*0.5:.1f}"
                        else:
                            pts = (
                                f"{w*0.34:.1f},0 {w*0.66:.1f},0 {w*0.66:.1f},{h*0.34:.1f} {w:.1f},{h*0.34:.1f} "
                                f"{w:.1f},{h*0.66:.1f} {w*0.66:.1f},{h*0.66:.1f} {w*0.66:.1f},{h:.1f} {w*0.34:.1f},{h:.1f} "
                                f"{w*0.34:.1f},{h*0.66:.1f} 0,{h*0.66:.1f} 0,{h*0.34:.1f} {w*0.34:.1f},{h*0.34:.1f}"
                            )
                        items.append(
                            f'<svg style="position:absolute;left:{x:.1f}px;top:{y:.1f}px;width:{w:.1f}px;height:{h:.1f}px;overflow:visible;">'
                            f'<polygon points="{pts}" fill="{fill_hex}"/></svg>'
                        )
                        continue

                    ln = sppr.find(f"{{{NS_A}}}ln")
                    bdr = "none"
                    if ln is not None and ln.find(f"{{{NS_A}}}noFill") is None:
                        lc = ln.find(f"{{{NS_A}}}solidFill/{{{NS_A}}}srgbClr")
                        if lc is not None:
                            lw = max(0.8, int(ln.attrib.get("w", "12700")) / 12700.0 * 1.333)
                            bst = "dashed" if ln.find(f"{{{NS_A}}}prstDash") is not None else "solid"
                            bdr = f"{lw:.1f}px {bst} #{lc.attrib['val']}"
                    rad = "0px"
                    if prst == "ellipse":
                        rad = "50%"
                    elif prst == "roundRect":
                        gd = sppr.find(f".//{{{NS_A}}}gd")
                        adj = int(gd.attrib["fmla"].split()[-1]) / 100000.0 if gd is not None else 0.14
                        rad = f"{min(w, h) * min(0.5, adj):.1f}px"

                    txb = el.find(f"{{{NS_P}}}txBody")
                    bpr = txb.find(f"{{{NS_A}}}bodyPr") if txb is not None else None
                    jc = {"t": "flex-start", "ctr": "center", "b": "flex-end"}.get(
                        bpr.attrib.get("anchor", "t") if bpr is not None else "t", "flex-start"
                    )
                    pl = int(bpr.attrib.get("lIns", "0")) / EMU_PER_IN * 96.0 if bpr is not None else 0
                    pr = int(bpr.attrib.get("rIns", "0")) / EMU_PER_IN * 96.0 if bpr is not None else 0
                    pt_v = int(bpr.attrib.get("tIns", "0")) / EMU_PER_IN * 96.0 if bpr is not None else 0
                    pb = int(bpr.attrib.get("bIns", "0")) / EMU_PER_IN * 96.0 if bpr is not None else 0
                    items.append(
                        f'<div style="position:absolute;left:{x:.1f}px;top:{y:.1f}px;width:{w:.1f}px;height:{h:.1f}px;'
                        f'background:{fill_hex};border:{bdr};border-radius:{rad};padding:{pt_v:.1f}px {pr:.1f}px {pb:.1f}px {pl:.1f}px;'
                        f'display:flex;flex-direction:column;justify-content:{jc};box-sizing:border-box;">{tx_html(txb)}</div>'
                    )
                elif tag == "cxnSp":
                    ln = el.find(f".//{{{NS_A}}}ln")
                    lc = ln.find(f"{{{NS_A}}}solidFill/{{{NS_A}}}srgbClr")
                    clr = f"#{lc.attrib['val']}" if lc is not None else "#000000"
                    lw = max(1.0, int(ln.attrib.get("w", "12700")) / 12700.0 * 1.333)
                    dash = 'stroke-dasharray="5,4"' if ln.find(f"{{{NS_A}}}prstDash") is not None else ""
                    fh = xfrm.attrib.get("flipH") == "1"
                    fv = xfrm.attrib.get("flipV") == "1"
                    lx1, lx2 = (w, 0.0) if fh else (0.0, w)
                    ly1, ly2 = (h, 0.0) if fv else (0.0, h)
                    has_tail = ln.find(f"{{{NS_A}}}tailEnd") is not None
                    has_head = ln.find(f"{{{NS_A}}}headEnd") is not None
                    mid = f"m_{idx}_{el.find(f'.//{{{NS_P}}}cNvPr').attrib['id']}"
                    defs = ""
                    m_end = ""
                    m_start = ""
                    if has_tail or has_head:
                        defs = (
                            f'<defs><marker id="{mid}" markerWidth="7" markerHeight="7" refX="5.5" refY="3.5" orient="auto-start-reverse">'
                            f'<path d="M0,0.5 L6.5,3.5 L0,6.5 z" fill="{clr}"/></marker></defs>'
                        )
                        if has_tail:
                            m_end = f'marker-end="url(#{mid})"'
                        if has_head:
                            m_start = f'marker-start="url(#{mid})"'
                    items.append(
                        f'<svg style="position:absolute;left:{x:.1f}px;top:{y:.1f}px;width:{max(1.0,w):.1f}px;height:{max(1.0,h):.1f}px;overflow:visible;">'
                        f'{defs}<line x1="{lx1:.1f}" y1="{ly1:.1f}" x2="{lx2:.1f}" y2="{ly2:.1f}" stroke="{clr}" stroke-width="{lw:.1f}" {dash} {m_start} {m_end}/></svg>'
                    )
                elif tag == "pic":
                    rid = el.find(f".//{{{NS_A}}}blip").attrib[f"{{{NS_R}}}embed"]
                    uri = img_uri(srels.get(rid, ""))
                    if uri:
                        items.append(f'<img src="{uri}" style="position:absolute;left:{x:.1f}px;top:{y:.1f}px;width:{w:.1f}px;height:{h:.1f}px;object-fit:contain;"/>')
                elif tag == "graphicFrame":
                    tbl = el.find(f".//{{{NS_A}}}tbl")
                    if tbl is not None:
                        cols = [int(c.attrib["w"]) / EMU_PER_IN * 96.0 for c in tbl.findall(f"{{{NS_A}}}tblGrid/{{{NS_A}}}gridCol")]
                        trs = []
                        for tr in tbl.findall(f"{{{NS_A}}}tr"):
                            rh = int(tr.attrib["h"]) / EMU_PER_IN * 96.0
                            tds = []
                            for ci, tc in enumerate(tr.findall(f"{{{NS_A}}}tc")):
                                tcpr = tc.find(f"{{{NS_A}}}tcPr")
                                sf = tcpr.find(f"{{{NS_A}}}solidFill/{{{NS_A}}}srgbClr")
                                bg = f"#{sf.attrib['val']}" if sf is not None else "#FFFFFF"
                                bdrs = []
                                for s_tag, css_k in (("lnT", "border-top"), ("lnB", "border-bottom"), ("lnL", "border-left"), ("lnR", "border-right")):
                                    le = tcpr.find(f"{{{NS_A}}}{s_tag}")
                                    if le is not None and le.find(f"{{{NS_A}}}noFill") is None:
                                        sc = le.find(f".//{{{NS_A}}}srgbClr")
                                        lw = max(0.8, int(le.attrib.get("w", "12700")) / 12700.0 * 1.333)
                                        bdrs.append(f"{css_k}:{lw:.1f}px solid #{sc.attrib['val']}")
                                    else:
                                        bdrs.append(f"{css_k}:none")
                                tds.append(
                                    f'<td style="width:{cols[ci]:.1f}px;height:{rh:.1f}px;background:{bg};{";".join(bdrs)};'
                                    f'padding:3px 7px;vertical-align:middle;box-sizing:border-box;">{tx_html(tc.find(f"{{{NS_A}}}txBody"))}</td>'
                                )
                            trs.append(f"<tr>{''.join(tds)}</tr>")
                        items.append(f'<table style="position:absolute;left:{x:.1f}px;top:{y:.1f}px;width:{w:.1f}px;border-collapse:collapse;">{"".join(trs)}</table>')
            pages_html.append(f'<div class="slide">{"".join(items)}</div>')

        html = (
            f'<!DOCTYPE html><html><head><meta charset="utf-8"><style>'
            f'@page {{ size: {sw_in:.4f}in {sh_in:.4f}in; margin: 0; }}'
            f'* {{ box-sizing: border-box; margin: 0; padding: 0; -webkit-print-color-adjust: exact; print-color-adjust: exact; }}'
            f'html, body {{ background: #FFFFFF; }}'
            f'.slide {{ position: relative; width: {sw_px:.1f}px; height: {sh_px:.1f}px; background: #FFFFFF; overflow: hidden; page-break-after: always; break-after: page; }}'
            f'</style></head><body>{"".join(pages_html)}</body></html>'
        )
        hp = os.path.join(tmpd, "slides.html")
        pdfp = os.path.join(tmpd, "slides.pdf")
        with open(hp, "w", encoding="utf-8") as f:
            f.write(html)
        if not browser:
            if soffice:
                subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", tmpd, pptx_path], check=True)
                pdfp = os.path.join(tmpd, os.path.splitext(os.path.basename(pptx_path))[0] + ".pdf")
                return _rasterize_pdf_to_pngs(pdfp, out_dir, dpi, prefix)
            raise RuntimeError("No headless browser (Chrome/Chromium/Edge) or LibreOffice (`soffice`) found for preview rendering.")
        prof_dir = os.path.join(tmpd, "chrome_profile")
        subprocess.run([
            browser, "--headless=new", f"--user-data-dir={prof_dir}",
            "--no-sandbox", "--disable-gpu", f"--print-to-pdf={pdfp}", "--no-pdf-header-footer",
            "file:///" + hp.lstrip("/").replace("\\", "/")
        ], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        return _rasterize_pdf_to_pngs(pdfp, out_dir, dpi, prefix)
