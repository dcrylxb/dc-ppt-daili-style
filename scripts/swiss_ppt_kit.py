# -*- coding: utf-8 -*-
"""
Swiss Institutional Research PPTX Toolkit (Direction B · JLL × Savills × Goldman Sachs).
Project-agnostic, 100% native editable PowerPoint vector engine with:
  - Multi-theme support (4 curated institutional presets + WCAG custom brand JSON)
  - Locked L01-L16 layout tagging for automated pacing & anti-repetition validation
  - Structured native PowerPoint Presenter View speaker notes (with CFO Q&A Defense)

Usage:
    import sys
    sys.path.insert(0, "/path/to/dc-ppt-daili-style/scripts")
    import swiss_ppt_kit as sk
    sk.set_theme("jll-crimson")   # or "cbre-emerald", "knight-bronze", "goldman-cobalt", or custom JSON
"""
from __future__ import annotations
import os
import re
import hashlib
import tempfile
from typing import Optional, Sequence, List, Dict, Any
from PIL import Image, ImageOps
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.xmlchemy import OxmlElement

import swiss_theme as _st

# ── Slide Geometry (16:9 Swiss Grid) ─────────────────────────────────────────
SLIDE_W   = 13.333
SLIDE_H   = 7.500
MARGIN_L  = 0.65
MARGIN_R  = 0.65
CONTENT_W = SLIDE_W - MARGIN_L - MARGIN_R  # 12.033"
FONT_CN   = "Microsoft YaHei"

_CROP_CACHE = os.path.join(tempfile.gettempdir(), "swiss_institutional_ppt_crop_cache")
os.makedirs(_CROP_CACHE, exist_ok=True)

# ── Registered Layout Registry (L01-L16) ─────────────────────────────────────
REGISTERED_LAYOUTS: Dict[str, str] = {
    "L01": "Asymmetric Split Dark Cover",
    "L02": "Swiss 2x3 Editorial TOC",
    "L03": "Obsidian Dark Chapter Divider",
    "L04": "North Star Flagship Data Spread (KPI + Chart + IB Table + Verdict)",
    "L05": "Twin Data Spread (Dual Charts or 50/50 Twin IB Tables)",
    "L06": "Unboxed Hairline Multi-Column / Quadrant Summary",
    "L07": "Native Vector 5-Dot Visual Scorecard Matrix",
    "L08": "Native Vector Multi-Tower Architectural Elevation Cutaway",
    "L09": "Compliance & Technical Gate Checklist",
    "L10": "Waterfall Bridge + Dark Navy Summary Tower",
    "L11": "Magazine Sharp-Corner Photo Gallery + Engineering Spec",
    "L12": "Editorial KPI/Table + Full-Height Right Hero Visual",
    "L13": "Connected Multi-Stage Execution Roadmap / Stop-Loss Stepper",
    "L14": "Proportional Vector Allocation Bar + Executive Notes",
    "L15": "Dark Obsidian 3-Column Boardroom Final Verdict",
    "L16": "Obsidian Dark Executive Closing",
}

# ── Active Theme State & Module-Level Color Tokens ───────────────────────────
ACTIVE_THEME_ID: str = _st.DEFAULT_THEME_ID
_HEX: Dict[str, str] = {}

BG_WHITE        = RGBColor(0xFF, 0xFF, 0xFF)
BG_TINT         = RGBColor(0xF5, 0xF7, 0xFA)
BG_CRIMSON_TINT = RGBColor(0xFD, 0xF3, 0xF3)
BG_EMERALD_TINT = RGBColor(0xEE, 0xF6, 0xF4)
BG_BRONZE_TINT  = RGBColor(0xFB, 0xF5, 0xEE)

NAVY            = RGBColor(0x0E, 0x1E, 0x36)
NAVY_CARD       = RGBColor(0x16, 0x29, 0x45)
NAVY_RULE       = RGBColor(0x28, 0x3E, 0x5E)
STEEL           = RGBColor(0x34, 0x54, 0x7A)
MIDBLUE         = RGBColor(0x5B, 0x7C, 0x9F)
SLATE_LIGHT     = RGBColor(0x94, 0xA3, 0xB8)
RULE_LIGHT      = RGBColor(0xDC, 0xE2, 0xEA)

INK_BODY        = RGBColor(0x33, 0x41, 0x55)
INK_MUTED       = RGBColor(0x64, 0x74, 0x8B)
INK_WHITE       = RGBColor(0xF8, 0xFA, 0xFC)
INK_DARK_MUTED  = RGBColor(0xA6, 0xB5, 0xC9)

CRIMSON         = RGBColor(0xB9, 0x2B, 0x27)
CRIMSON_LIGHT   = RGBColor(0xE0, 0x5A, 0x52)
EMERALD         = RGBColor(0x1B, 0x5E, 0x53)
BRONZE          = RGBColor(0xA8, 0x76, 0x3E)
CHAMPAGNE       = RGBColor(0xD6, 0xB2, 0x78)

_COLOR_TOKEN_NAMES = [
    "BG_WHITE", "BG_TINT", "BG_CRIMSON_TINT", "BG_EMERALD_TINT", "BG_BRONZE_TINT",
    "NAVY", "NAVY_CARD", "NAVY_RULE", "STEEL", "MIDBLUE", "SLATE_LIGHT", "RULE_LIGHT",
    "INK_BODY", "INK_MUTED", "INK_WHITE", "INK_DARK_MUTED",
    "CRIMSON", "CRIMSON_LIGHT", "EMERALD", "BRONZE", "CHAMPAGNE",
]


def set_theme(theme_ref: str | Dict[str, Any], sync_charts: bool = True) -> str:
    """Switch active institutional palette (preset ID, JSON path, or dict)."""
    global ACTIVE_THEME_ID, _HEX
    theme = _st.load_theme(theme_ref)
    tokens = theme["tokens"]
    ACTIVE_THEME_ID = theme.get("id", "custom")
    _HEX = {k: _st.normalize_hex(v)[1:] for k, v in tokens.items()}
    g = globals()
    for name in _COLOR_TOKEN_NAMES:
        if name in tokens:
            r, gr, b = _st.hex_to_rgb255(tokens[name])
            g[name] = RGBColor(r, gr, b)
    if sync_charts:
        try:
            import swiss_chart_kit as sc
            sc.set_theme(theme)
        except Exception:
            pass
    return ACTIVE_THEME_ID


# Initialize default theme immediately on import
set_theme(_st.DEFAULT_THEME_ID, sync_charts=False)


# ── Slide Metadata & Native PowerPoint Presenter Notes ───────────────────────
_META_LINE_RE = re.compile(r"^\[SWISS-META[^\]]*\]$", re.MULTILINE)


def _format_meta_line(layout_id: str, slide_id: str = "", tone: str = "light",
                      minutes: Optional[float] = None, theme_id: str = "") -> str:
    parts = [f"layout={layout_id}"]
    if slide_id:
        parts.append(f"id={slide_id}")
    if tone:
        parts.append(f"tone={tone}")
    if minutes is not None:
        parts.append(f"minutes={minutes:.1f}")
    parts.append(f"theme={theme_id or ACTIVE_THEME_ID}")
    return "[SWISS-META | " + " | ".join(parts) + "]"


def _read_notes_text(slide) -> str:
    try:
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            return slide.notes_slide.notes_text_frame.text or ""
    except Exception:
        pass
    return ""


def tag_slide_layout(slide, layout_id: str, slide_id: str = "", tone: str = "light",
                     minutes: Optional[float] = None):
    """Attach locked L01-L16 layout metadata to a slide's native notes block."""
    if layout_id not in REGISTERED_LAYOUTS:
        raise ValueError(f"Unregistered layout_id {layout_id!r}. Valid IDs: {sorted(REGISTERED_LAYOUTS.keys())}")
    meta_line = _format_meta_line(layout_id, slide_id=slide_id, tone=tone, minutes=minutes)
    existing = _read_notes_text(slide).strip()
    if _META_LINE_RE.search(existing):
        updated = _META_LINE_RE.sub(meta_line, existing)
    elif existing:
        updated = f"{existing}\n\n---\n{meta_line}"
    else:
        updated = meta_line
    tf = slide.notes_slide.notes_text_frame
    tf.text = updated
    return slide


def add_speaker_notes(slide,
                      purpose: str,
                      talking_points: Sequence[str],
                      transition: str = "",
                      minutes: Optional[float] = None,
                      qna_defense: str = "",
                      layout_id: str = "",
                      slide_id: str = "",
                      tone: str = ""):
    """Write structured boardroom Presenter View notes into PowerPoint's native notes pane."""
    existing = _read_notes_text(slide)
    old_meta = _META_LINE_RE.search(existing)
    inferred_layout = layout_id
    inferred_id = slide_id
    inferred_tone = tone
    if old_meta:
        mtxt = old_meta.group(0)
        if not inferred_layout:
            m = re.search(r"layout=([A-Z0-9]+)", mtxt)
            inferred_layout = m.group(1) if m else ""
        if not inferred_id:
            m = re.search(r"id=([^|\]]+)", mtxt)
            inferred_id = m.group(1).strip() if m else ""
        if not inferred_tone:
            m = re.search(r"tone=([^|\]]+)", mtxt)
            inferred_tone = m.group(1).strip() if m else "light"

    lines: List[str] = []
    if purpose:
        lines.append(f"【本页目的】{purpose}")
    if minutes is not None:
        lines.append(f"【建议时长】{minutes:.1f} 分钟")
    if talking_points:
        lines.append("【核心讲述要点】")
        for idx, pt in enumerate(talking_points, 1):
            lines.append(f"  {idx}. {pt}")
    if transition:
        lines.append(f"【衔接下一页】{transition}")
    if qna_defense:
        lines.append(f"【股东会 / CFO 追问预案】{qna_defense}")

    if inferred_layout:
        meta_line = _format_meta_line(
            inferred_layout, slide_id=inferred_id,
            tone=inferred_tone or "light", minutes=minutes
        )
        lines.append("---")
        lines.append(meta_line)

    tf = slide.notes_slide.notes_text_frame
    tf.text = "\n".join(lines)
    return slide


# ── Low-Level Primitives (Dynamic Active-Theme Resolution) ───────────────────
def new_swiss_prs() -> Presentation:
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    return prs


def add_swiss_slide(prs: Presentation, bg_color: Optional[RGBColor] = None,
                    layout_id: str = "", slide_id: str = "", tone: str = ""):
    bg = BG_WHITE if bg_color is None else bg_color
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = bg
    inferred_tone = tone or ("dark" if bg == NAVY else "light")
    if layout_id:
        tag_slide_layout(slide, layout_id, slide_id=slide_id, tone=inferred_tone)
    return slide


def add_rect(slide, x, y, w, h, fill_color=None, line_color=None, line_pt=0.75):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill_color is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill_color
    else:
        sh.fill.background()
    if line_color is not None:
        sh.line.color.rgb = line_color
        sh.line.width = Pt(line_pt)
    else:
        sh.line.fill.background()
    sh.shadow.inherit = False
    return sh


def add_oval(slide, x, y, w, h, fill_color=None, line_color=None, line_pt=1.0):
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill_color is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill_color
    else:
        sh.fill.background()
    if line_color is not None:
        sh.line.color.rgb = line_color
        sh.line.width = Pt(line_pt)
    else:
        sh.line.fill.background()
    sh.shadow.inherit = False
    return sh


def add_hline(slide, x, y, w, color=None, pt=0.6):
    return add_rect(slide, x, y, w, max(0.008, pt / 72.0), fill_color=RULE_LIGHT if color is None else color)


def add_vline(slide, x, y, h, color=None, pt=0.6):
    return add_rect(slide, x, y, max(0.008, pt / 72.0), h, fill_color=RULE_LIGHT if color is None else color)


def add_textbox(slide, x, y, w, h, text, size_pt=10.0, color=None,
                bold=False, align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP,
                line_spacing=1.22, font_name=FONT_CN):
    col = INK_BODY if color is None else color
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0.0)
    for idx, ln in enumerate(str(text).split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = ln
        r.font.name = font_name
        r.font.size = Pt(size_pt)
        r.font.bold = bold
        r.font.color.rgb = col
    return tb


def add_rich_paragraph(slide, x, y, w, h, segments, valign=MSO_ANCHOR.MIDDLE,
                       align=PP_ALIGN.LEFT, line_spacing=1.32):
    """segments: list of (text, size_pt, color, bold)"""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = valign
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0.0)
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = line_spacing
    for txt, sz, col, bld in segments:
        r = p.add_run()
        r.text = txt
        r.font.name = FONT_CN
        r.font.size = Pt(sz)
        r.font.color.rgb = col
        r.font.bold = bld
    return tb


def _set_cell_border(cell, side, color_hex=None, pt=0.6):
    tcPr = cell._tc.get_or_add_tcPr()
    for child in list(tcPr):
        if child.tag.endswith(f"}}{side}"):
            tcPr.remove(child)
    ln = OxmlElement(f"a:{side}")
    if color_hex is None:
        ln.append(OxmlElement("a:noFill"))
    else:
        ln.set("w", str(int(pt * 12700)))
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        sf = OxmlElement("a:solidFill")
        clr = OxmlElement("a:srgbClr")
        clr.set("val", color_hex)
        sf.append(clr)
        ln.append(sf)
    tcPr.append(ln)


def _crop_cover_image(src_path: str, target_w: float, target_h: float,
                      centering=(0.5, 0.5)) -> str:
    if not os.path.exists(src_path):
        return src_path
    hkey = hashlib.md5(
        f"{os.path.abspath(src_path)}_{os.path.getmtime(src_path)}_{target_w:.2f}x{target_h:.2f}_{centering}".encode()
    ).hexdigest()[:14]
    out_p = os.path.join(_CROP_CACHE, f"{hkey}.jpg")
    if os.path.exists(out_p):
        return out_p
    with Image.open(src_path) as im:
        im = im.convert("RGB")
        px_w = max(400, int(target_w * 200))
        px_h = max(240, int(target_h * 200))
        fitted = ImageOps.fit(im, (px_w, px_h), method=Image.Resampling.LANCZOS, centering=centering)
        fitted.save(out_p, "JPEG", quality=92)
    return out_p


# ==============================================================================
# 1. HEADER & FOOTNOTE
# ==============================================================================
def add_swiss_header(slide, kicker: str, title: str,
                     wordmark: str = "专项市场研究报告", dark: bool = False):
    add_rect(slide, MARGIN_L, 0.42, 0.36, 0.06, fill_color=CHAMPAGNE if dark else CRIMSON)
    add_textbox(slide, MARGIN_L + 0.48, 0.34, 8.2, 0.24, kicker,
                size_pt=9.2, color=INK_DARK_MUTED if dark else INK_MUTED, valign=MSO_ANCHOR.MIDDLE)
    add_textbox(slide, SLIDE_W - MARGIN_R - 3.8, 0.34, 3.8, 0.24, wordmark,
                size_pt=8.8, color=INK_DARK_MUTED if dark else INK_MUTED, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE)
    t_sz = 18.8 if len(title) > 36 else (19.5 if len(title) > 33 else 20.5)
    add_textbox(slide, MARGIN_L, 0.66, CONTENT_W, 0.48, title,
                size_pt=t_sz, color=INK_WHITE if dark else NAVY, bold=True, valign=MSO_ANCHOR.MIDDLE)
    add_hline(slide, MARGIN_L, 1.22, CONTENT_W, color=NAVY_RULE if dark else RULE_LIGHT, pt=0.6)


def add_swiss_footnote(slide, text: str, dark: bool = False):
    add_hline(slide, MARGIN_L, 6.96, CONTENT_W, color=NAVY_RULE if dark else RULE_LIGHT, pt=0.5)
    add_textbox(slide, MARGIN_L, 7.03, CONTENT_W, 0.26, text,
                size_pt=7.8, color=INK_DARK_MUTED if dark else INK_MUTED, valign=MSO_ANCHOR.MIDDLE)


# ==============================================================================
# 2. WIDTH-AWARE OPEN KPI STRIP (ZERO BOXES, ZERO WRAPPING)
# ==============================================================================
def add_open_kpi_strip(slide, items, y: float = 1.38, h: float = 0.94,
                       x: float = MARGIN_L, w: float = CONTENT_W, bottom_rule: bool = True):
    """items: list of (big_val, label, is_accent)"""
    n = len(items)
    cw = w / float(n)
    for i, (val, lbl, is_red) in enumerate(items):
        cx = x + i * cw
        if i > 0:
            add_vline(slide, cx, y + 0.08, h - 0.16, color=RULE_LIGHT, pt=0.65)
        pad_l = 0.0 if i == 0 else (0.18 if cw < 2.5 else 0.28)
        avail_w = max(0.8, cw - pad_l - 0.12)
        sval = str(val)
        v_chars = sum(1.02 if ord(c) > 127 else 0.58 for c in sval)
        fit_pt = (avail_w * 72.0) / max(1.0, v_chars * 1.10)
        vsz = round(min(27.0, max(13.5, fit_pt)), 1)
        add_textbox(slide, cx + pad_l, y + 0.02, avail_w, 0.48, sval,
                    size_pt=vsz, color=CRIMSON if is_red else NAVY, bold=True, valign=MSO_ANCHOR.BOTTOM)
        add_textbox(slide, cx + pad_l, y + 0.56, avail_w, max(0.36, h - 0.56), lbl,
                    size_pt=8.4 if cw < 2.5 else 9.0, color=INK_MUTED, line_spacing=1.18)
    if bottom_rule:
        add_hline(slide, x, y + h + 0.06, w, color=RULE_LIGHT, pt=0.6)


# ==============================================================================
# 3. GOLDMAN SACHS / JLL 3-LINE INVESTMENT BANKING TABLE (ZERO VERTICAL LINES)
# ==============================================================================
def add_ib_table(slide, x: float, y: float, w: float, h: float,
                 headers, rows, col_widths,
                 highlight_rows=None, right_cols=None, crimson_cells=None,
                 font_size: float = 8.6, header_size: float = 8.9, title: str | None = None):
    highlight_rows = set(highlight_rows or [])
    right_cols     = set(right_cols or [])
    crimson_cells  = set(crimson_cells or [])
    navy_hex = _HEX.get("NAVY", "0E1E36")
    rule_hex = _HEX.get("RULE_LIGHT", "DCE2EA")
    ty, th = y, h
    if title:
        add_textbox(slide, x, y, w, 0.30, title, size_pt=11.5, color=NAVY, bold=True, valign=MSO_ANCHOR.MIDDLE)
        ty = y + 0.36
        th = max(0.8, h - 0.36)

    nrows, ncols = len(rows) + 1, len(headers)
    shape = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(ty), Inches(w), Inches(th))
    tbl = shape.table
    sw = sum(col_widths)
    for c_idx, cw in enumerate(col_widths):
        tbl.columns[c_idx].width = Inches(w * (cw / sw))

    hdr_h = min(0.42, max(0.32, th / (nrows + 0.25)))
    body_h = (th - hdr_h) / max(1, len(rows))
    tbl.rows[0].height = Inches(hdr_h)
    for r_i in range(len(rows)):
        tbl.rows[r_i + 1].height = Inches(body_h)

    for c_idx, htxt in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid(); cell.fill.fore_color.rgb = BG_WHITE
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = cell.margin_right = Inches(0.08)
        cell.margin_top = cell.margin_bottom = Inches(0.04)
        _set_cell_border(cell, "lnT", navy_hex, 1.5)
        _set_cell_border(cell, "lnB", navy_hex, 0.85)
        _set_cell_border(cell, "lnL", None)
        _set_cell_border(cell, "lnR", None)
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.RIGHT if c_idx in right_cols else PP_ALIGN.LEFT
        r = p.add_run()
        r.text = str(htxt); r.font.name = FONT_CN; r.font.size = Pt(header_size)
        r.font.bold = True; r.font.color.rgb = NAVY

    last_idx = len(rows) - 1
    for r_idx, row in enumerate(rows):
        is_hl = r_idx in highlight_rows
        is_last = (r_idx == last_idx)
        for c_idx, val in enumerate(row):
            cell = tbl.cell(r_idx + 1, c_idx)
            cell.fill.solid(); cell.fill.fore_color.rgb = BG_TINT if is_hl else BG_WHITE
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = cell.margin_right = Inches(0.08)
            cell.margin_top = cell.margin_bottom = Inches(0.03)
            _set_cell_border(cell, "lnT", None)
            _set_cell_border(cell, "lnL", None)
            _set_cell_border(cell, "lnR", None)
            _set_cell_border(cell, "lnB", navy_hex if is_last else rule_hex, 1.25 if is_last else 0.5)
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT if c_idx in right_cols else PP_ALIGN.LEFT
            p.line_spacing = 1.15
            r = p.add_run()
            r.text = str(val); r.font.name = FONT_CN; r.font.size = Pt(font_size)
            is_red_cell = (r_idx, c_idx) in crimson_cells
            r.font.bold = True if (is_red_cell or (is_hl and c_idx == 0) or (c_idx == 0 and is_last and "合计" in str(val))) else False
            r.font.color.rgb = CRIMSON if is_red_cell else (NAVY if (is_hl or c_idx == 0) else INK_BODY)
    return shape


# ==============================================================================
# 4. EDITORIAL VERDICT, HAIRLINE NOTES, SEAMLESS CHART, PHOTO & STEPPER
# ==============================================================================
def add_editorial_verdict(slide, x: float, y: float, w: float, h: float,
                          lead: str, body: str, accent: Optional[RGBColor] = None, font_size: float = 9.2):
    acc = CRIMSON if accent is None else accent
    add_rect(slide, x, y, w, h, fill_color=BG_TINT)
    add_rect(slide, x, y, 0.055, h, fill_color=acc)
    add_rich_paragraph(
        slide, x + 0.18, y + 0.08, w - 0.30, h - 0.16,
        [(f"{lead}：", font_size, NAVY, True), (body, font_size, INK_BODY, False)],
        valign=MSO_ANCHOR.MIDDLE, line_spacing=1.34
    )


def add_editorial_notes_stack(slide, x: float, y: float, w: float, h: float, items, num_prefix: bool = False):
    """items: list of (kicker_or_num, headline, body, is_accent)"""
    n = len(items)
    gap = 0.16
    slot_h = (h - gap * (n - 1)) / float(n)
    for i, (kicker, head, body, is_acc) in enumerate(items):
        cy = y + i * (slot_h + gap)
        if i > 0:
            add_hline(slide, x, cy - gap / 2.0, w, color=RULE_LIGHT, pt=0.6)
        col_k = CRIMSON if is_acc else STEEL
        if num_prefix:
            add_textbox(slide, x, cy + 0.02, w, 0.28, f"{kicker}  {head}",
                        size_pt=10.8, color=col_k if is_acc else NAVY, bold=True)
            add_textbox(slide, x, cy + 0.34, w, slot_h - 0.36, body,
                        size_pt=9.1, color=INK_BODY, line_spacing=1.30)
        else:
            add_textbox(slide, x, cy + 0.02, w, 0.22, kicker, size_pt=8.4, color=col_k, bold=True)
            add_textbox(slide, x, cy + 0.24, w, 0.28, head, size_pt=10.5, color=NAVY, bold=True)
            add_textbox(slide, x, cy + 0.54, w, slot_h - 0.56, body, size_pt=9.0, color=INK_BODY, line_spacing=1.28)


def add_seamless_chart(slide, x: float, y: float, w: float, h: float,
                       img_path: str, title: str | None = None):
    cy, ch_h = y, h
    if title:
        add_textbox(slide, x, y, w, 0.30, title, size_pt=11.5, color=NAVY, bold=True, valign=MSO_ANCHOR.MIDDLE)
        cy = y + 0.34
        ch_h = max(0.8, h - 0.34)
    if not os.path.exists(img_path):
        return
    with Image.open(img_path) as im:
        iw, ih = im.size
    iar = iw / max(1.0, float(ih))
    bar = w / max(0.1, ch_h)
    pw, ph = (w, w / iar) if iar > bar else (ch_h * iar, ch_h)
    slide.shapes.add_picture(img_path, Inches(x + (w - pw) / 2.0), Inches(cy + (ch_h - ph) / 2.0),
                             width=Inches(pw), height=Inches(ph))


def add_editorial_photo(slide, x: float, y: float, w: float, h: float,
                        img_path: str, caption: str = "", tag: str = "",
                        accent_crimson: bool = False, centering=(0.5, 0.42)):
    cap_h = 0.28 if caption else 0.0
    ph = max(0.5, h - cap_h)
    if img_path and os.path.exists(img_path):
        slide.shapes.add_picture(_crop_cover_image(img_path, w, ph, centering=centering),
                                 Inches(x), Inches(y), width=Inches(w), height=Inches(ph))
    else:
        add_rect(slide, x, y, w, ph, fill_color=BG_TINT, line_color=RULE_LIGHT, line_pt=0.6)
    if tag:
        tw = min(w - 0.16, max(1.05, len(tag) * 0.135 + 0.28))
        add_rect(slide, x, y, tw, 0.26, fill_color=CRIMSON if accent_crimson else NAVY)
        add_textbox(slide, x + 0.08, y, tw - 0.16, 0.26, tag, size_pt=8.0, color=INK_WHITE, bold=True, valign=MSO_ANCHOR.MIDDLE)
    if caption:
        add_textbox(slide, x, y + ph + 0.04, w, 0.24, caption, size_pt=8.2, color=INK_MUTED, valign=MSO_ANCHOR.MIDDLE)


def add_proportional_split_bar(slide, x: float, y: float, w: float, h: float,
                               segments, title: str | None = None):
    """Native vector flush horizontal split bar. segments: [(label, value, RGBColor), ...]"""
    by, bh = y, h
    if title:
        add_hline(slide, x, y, w, color=NAVY, pt=1.2)
        add_textbox(slide, x, y + 0.08, w, 0.24, title, size_pt=8.5, color=NAVY, bold=True)
        by, bh = y + 0.36, max(0.42, h - 0.36)
    tot = sum(s[1] for s in segments)
    gap = 0.03
    avail = w - gap * (len(segments) - 1)
    sx = x
    for lb, val, col in segments:
        sw = avail * (val / max(1e-9, tot))
        add_rect(slide, sx, by, sw, bh, fill_color=col)
        add_textbox(slide, sx + 0.02, by, sw - 0.04, bh, lb,
                    size_pt=7.8, color=INK_WHITE, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.12)
        sx += sw + gap


def add_stage_stepper(slide, x: float, y: float, w: float, h: float, stages):
    """L13 Connected Multi-Stage Execution Roadmap / Stop-Loss Stepper.
    stages: list of dict:
      {"phase": "PHASE 01 · D1-D30", "title": str, "hero_metric": str,
       "bullets": [str, ...], "gate": str, "is_accent": bool}
    """
    n = len(stages)
    arrow_w = 0.26
    cw = (w - arrow_w * (n - 1)) / float(n)
    gate_h = 0.62
    for i, st in enumerate(stages):
        cx = x + i * (cw + arrow_w)
        is_acc = bool(st.get("is_accent"))
        hdr_col = CRIMSON if is_acc else NAVY
        add_rect(slide, cx, y, cw, 0.065, fill_color=hdr_col)
        add_textbox(slide, cx, y + 0.14, cw, 0.24, st["phase"], size_pt=8.4, color=hdr_col, bold=True)
        add_textbox(slide, cx, y + 0.38, cw, 0.34, st["title"], size_pt=11.5, color=NAVY, bold=True)
        if st.get("hero_metric"):
            add_textbox(slide, cx, y + 0.78, cw, 0.44, st["hero_metric"], size_pt=18.5,
                        color=CRIMSON if is_acc else STEEL, bold=True, valign=MSO_ANCHOR.MIDDLE)
            body_y = y + 1.30
        else:
            body_y = y + 0.84
        add_hline(slide, cx, body_y, cw, color=RULE_LIGHT, pt=0.65)
        bullets = st.get("bullets", [])
        body_h = h - (body_y - y) - gate_h - 0.24
        b_step = body_h / max(1, len(bullets))
        for j, btxt in enumerate(bullets):
            by = body_y + 0.10 + j * b_step
            if j > 0:
                add_hline(slide, cx, by - 0.04, cw, color=RULE_LIGHT, pt=0.45)
            add_textbox(slide, cx, by, cw, max(0.32, b_step - 0.08), f"· {btxt}",
                        size_pt=8.7, color=INK_BODY, line_spacing=1.24)
        if st.get("gate"):
            gy = y + h - gate_h
            add_rect(slide, cx, gy, cw, gate_h, fill_color=BG_CRIMSON_TINT if is_acc else BG_TINT)
            add_rect(slide, cx, gy, 0.05, gate_h, fill_color=hdr_col)
            add_textbox(slide, cx + 0.14, gy + 0.06, cw - 0.20, gate_h - 0.12, st["gate"],
                        size_pt=8.2, color=NAVY, bold=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.20)
        if i < n - 1:
            add_textbox(slide, cx + cw, y + 0.34, arrow_w, 0.42, "→", size_pt=14.0,
                        color=SLATE_LIGHT, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)


# ==============================================================================
# 5. DE-TABLIFICATION VISUAL ENGINES (SCORECARD / COMPLIANCE / ELEVATION / TOWERS)
# ==============================================================================
def add_visual_scorecard(slide, x: float, y: float, w: float, h: float,
                         col_headers, groups, max_bar_val: float = 6.5):
    """L07 Native Vector Dot-Scorecard + Proportional Horizontal Mini-Bars."""
    cx_grp, w_grp = x, 0.62
    cx_name, w_name = x + 0.72, 1.62
    cx_dem,  w_dem  = cx_name + w_name + 0.06, 1.05
    cx_hw,   w_hw   = cx_dem + w_dem + 0.08, 1.05
    cx_bar,  w_bar  = cx_hw + w_hw + 0.10, 1.56
    cx_fnd,  w_fnd  = cx_bar + w_bar + 0.08, 1.02
    cx_slt          = cx_fnd + w_fnd + 0.06
    w_slt           = max(1.10, (x + w) - cx_slt)

    for hx, hw, ht in [(cx_name, w_name, col_headers[0]), (cx_dem, w_dem, col_headers[1]),
                       (cx_hw, w_hw, col_headers[2]), (cx_bar, w_bar, col_headers[3]),
                       (cx_fnd, w_fnd, col_headers[4]), (cx_slt, w_slt, col_headers[5])]:
        add_textbox(slide, hx, y, hw, 0.28, ht, size_pt=8.4, color=INK_MUTED, bold=True, valign=MSO_ANCHOR.MIDDLE)
    add_hline(slide, x, y + 0.30, w, color=NAVY, pt=1.25)

    total_rows = sum(len(g["rows"]) for g in groups)
    grp_gap = 0.14
    row_h = (h - 0.38 - max(0, len(groups) - 1) * grp_gap) / max(1, total_rows)
    cur_y, dot_d, dot_sp = y + 0.36, 0.115, 0.165

    for g_idx, g in enumerate(groups):
        g_rows, g_col, g_tint = g["rows"], g["color"], g["tint"]
        gh = len(g_rows) * row_h
        add_rect(slide, cx_grp, cur_y + 0.04, 0.055, gh - 0.08, fill_color=g_col)
        add_textbox(slide, cx_grp + 0.10, cur_y, w_grp - 0.12, gh, g["label"],
                    size_pt=8.2, color=g_col, bold=True, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.18)
        for r_i, (name, d_cnt, h_cnt, pb_val, pb_txt, funder, slot_txt) in enumerate(g_rows):
            ry = cur_y + r_i * row_h
            if r_i > 0:
                add_hline(slide, cx_name, ry, (x + w) - cx_name, color=RULE_LIGHT, pt=0.5)
            add_textbox(slide, cx_name, ry, w_name, row_h, name, size_pt=8.9, color=NAVY, bold=True, valign=MSO_ANCHOR.MIDDLE)
            dy = ry + (row_h - dot_d) / 2.0
            for k in range(5):
                add_oval(slide, cx_dem + k * dot_sp, dy, dot_d, dot_d,
                         fill_color=g_col if k < d_cnt else BG_WHITE,
                         line_color=None if k < d_cnt else g_col, line_pt=0.85)
                add_oval(slide, cx_hw + k * dot_sp, dy, dot_d, dot_d,
                         fill_color=g_col if k < h_cnt else BG_WHITE,
                         line_color=None if k < h_cnt else g_col, line_pt=0.85)
            if pb_val is not None:
                bar_track_w, bar_h = 0.72, 0.105
                by = ry + (row_h - bar_h) / 2.0
                add_rect(slide, cx_bar, by, bar_track_w, bar_h, fill_color=BG_TINT)
                add_rect(slide, cx_bar, by, max(0.14, min(bar_track_w, bar_track_w * (pb_val / max_bar_val))), bar_h, fill_color=g_col)
                add_textbox(slide, cx_bar + bar_track_w + 0.08, ry, w_bar - bar_track_w - 0.08, row_h, pb_txt, size_pt=8.3, color=INK_BODY, valign=MSO_ANCHOR.MIDDLE)
                add_textbox(slide, cx_fnd, ry, w_fnd, row_h, funder, size_pt=8.3, color=INK_BODY, valign=MSO_ANCHOR.MIDDLE)
                tag_h = min(0.28, row_h - 0.10)
                add_rect(slide, cx_slt, ry + (row_h - tag_h) / 2.0, w_slt, tag_h, fill_color=g_tint)
                add_textbox(slide, cx_slt + 0.06, ry, w_slt - 0.12, row_h, slot_txt, size_pt=8.1, color=g_col, bold=True, valign=MSO_ANCHOR.MIDDLE)
            else:
                add_textbox(slide, cx_bar, ry, (x + w) - cx_bar, row_h, slot_txt, size_pt=8.5, color=g_col, bold=True, valign=MSO_ANCHOR.MIDDLE)
        cur_y += gh
        if g_idx < len(groups) - 1:
            add_hline(slide, x, cur_y + grp_gap / 2.0, w, color=RULE_LIGHT, pt=0.85)
            cur_y += grp_gap
    add_hline(slide, x, cur_y + 0.04, w, color=NAVY, pt=1.15)


def add_compliance_gates(slide, x: float, y: float, w: float, h: float, gates, col_headers=None):
    """L09 gates: [(num, title, req, current, status_txt, status_col, status_tint), ...]"""
    gy, gh = y, h
    if col_headers:
        add_textbox(slide, x + 0.56, y, 1.48, 0.24, col_headers[0], size_pt=8.4, color=INK_MUTED, bold=True)
        add_textbox(slide, x + 2.12, y, 3.92, 0.24, col_headers[1], size_pt=8.4, color=INK_MUTED, bold=True)
        add_textbox(slide, x + 6.18, y, 4.42, 0.24, col_headers[2], size_pt=8.4, color=INK_MUTED, bold=True)
        add_textbox(slide, x + w - 1.32, y, 1.24, 0.24, col_headers[3], size_pt=8.4, color=INK_MUTED, bold=True, align=PP_ALIGN.CENTER)
        add_hline(slide, x, y + 0.28, w, color=NAVY, pt=1.25)
        gy, gh = y + 0.36, h - 0.36

    n, gap = len(gates), 0.08
    rh = (gh - gap * (n - 1)) / float(n)
    for i, (num, ttl, req, cur, st_txt, st_col, st_tint) in enumerate(gates):
        ry = gy + i * (rh + gap)
        add_rect(slide, x, ry, w, rh, fill_color=BG_TINT if i % 2 == 1 else BG_WHITE)
        add_hline(slide, x, ry + rh, w, color=RULE_LIGHT, pt=0.5)
        add_rect(slide, x, ry, 0.055, rh, fill_color=st_col)
        add_textbox(slide, x + 0.14, ry, 0.42, rh, num, size_pt=11.0, color=st_col, bold=True, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(slide, x + 0.56, ry, 1.48, rh, ttl, size_pt=9.4, color=NAVY, bold=True, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(slide, x + 2.12, ry, 3.92, rh, req, size_pt=8.5, color=INK_MUTED, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.16)
        add_textbox(slide, x + 6.18, ry, 4.42, rh, cur, size_pt=8.6, color=INK_BODY, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.16)
        bw, bh = 1.24, min(0.32, rh - 0.14)
        add_rect(slide, x + w - bw - 0.08, ry + (rh - bh) / 2.0, bw, bh, fill_color=st_tint)
        add_textbox(slide, x + w - bw - 0.08, ry, bw, rh, st_txt, size_pt=8.3, color=st_col, bold=True,
                    align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)


def add_navy_summary_tower(slide, x: float, y: float, w: float, h: float,
                           kicker: str, hero_val: str, rows, footer_note: str):
    """L10 Full-height Dark Summary Tower paired beside a Waterfall chart."""
    add_rect(slide, x, y, w, h, fill_color=NAVY)
    add_rect(slide, x, y, w, 0.065, fill_color=CRIMSON)
    add_textbox(slide, x + 0.24, y + 0.16, w - 0.48, 0.22, kicker, size_pt=8.4, color=CHAMPAGNE, bold=True)
    add_textbox(slide, x + 0.24, y + 0.40, w - 0.48, 0.54, hero_val, size_pt=25.5, color=INK_WHITE, bold=True)
    add_hline(slide, x + 0.24, y + 1.02, w - 0.48, color=NAVY_RULE, pt=0.6)

    list_top = y + 1.12
    list_h = h - 1.12 - 0.96
    step = list_h / max(1, len(rows))
    for i, (mn, mv, ms, is_gold) in enumerate(rows):
        my = list_top + i * step
        if i > 0:
            add_hline(slide, x + 0.24, my - 0.03, w - 0.48, color=NAVY_RULE, pt=0.45)
        add_textbox(slide, x + 0.24, my, w - 1.85, 0.22, mn, size_pt=8.4, color=INK_WHITE, bold=True)
        v_col = CHAMPAGNE if is_gold else (INK_DARK_MUTED if str(mv).startswith("-") else INK_WHITE)
        add_textbox(slide, x + w - 1.56, my, 1.32, 0.22, mv, size_pt=8.8, color=v_col, bold=True, align=PP_ALIGN.RIGHT)
        add_textbox(slide, x + 0.24, my + 0.21, w - 0.48, max(0.18, step - 0.23), ms, size_pt=7.5, color=INK_DARK_MUTED)

    add_hline(slide, x + 0.24, y + h - 0.90, w - 0.48, color=CHAMPAGNE, pt=0.75)
    add_textbox(slide, x + 0.24, y + h - 0.80, w - 0.48, 0.72, footer_note,
                size_pt=8.2, color=CHAMPAGNE, bold=True, line_spacing=1.28)


def add_dark_verdict_columns(slide, columns, resolution_lead: str, resolution_body: str):
    """L15 Dark Obsidian 3-Column Boardroom Final Verdict."""
    n = len(columns)
    gap = 0.28
    vcw = (CONTENT_W - gap * (n - 1)) / float(n)
    for i, (ct, tag, big, sub, is_win, rows) in enumerate(columns):
        cx = MARGIN_L + i * (vcw + gap)
        add_rect(slide, cx, 1.48, vcw, 4.72, fill_color=NAVY_CARD,
                 line_color=CHAMPAGNE if is_win else NAVY_RULE, line_pt=1.35 if is_win else 0.7)
        if is_win:
            add_rect(slide, cx, 1.48, vcw, 0.065, fill_color=CHAMPAGNE)
        add_textbox(slide, cx + 0.20, 1.66, vcw - 1.32, 0.30, ct, size_pt=10.2, color=INK_WHITE, bold=True, valign=MSO_ANCHOR.MIDDLE)
        add_rect(slide, cx + vcw - 1.04, 1.68, 0.86, 0.26, fill_color=CHAMPAGNE if is_win else NAVY_RULE)
        add_textbox(slide, cx + vcw - 1.04, 1.68, 0.86, 0.26, tag, size_pt=8.0,
                    color=NAVY if is_win else INK_DARK_MUTED, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        add_hline(slide, cx + 0.20, 2.06, vcw - 0.40, color=NAVY_RULE, pt=0.55)
        add_textbox(slide, cx + 0.20, 2.18, vcw - 0.40, 0.66, big, size_pt=34.0,
                    color=CHAMPAGNE if is_win else CRIMSON_LIGHT, bold=True, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(slide, cx + 0.20, 2.86, vcw - 0.40, 0.28, sub, size_pt=8.8,
                    color=INK_WHITE if is_win else INK_DARK_MUTED, bold=is_win)
        row_step = 2.82 / max(1, len(rows))
        for j, (rk, rv) in enumerate(rows):
            ry = 3.26 + j * row_step
            add_hline(slide, cx + 0.20, ry, vcw - 0.40, color=NAVY_RULE, pt=0.5)
            add_rich_paragraph(
                slide, cx + 0.20, ry + 0.06, vcw - 0.40, row_step - 0.10,
                [(f"{rk}：", 8.5, CHAMPAGNE if is_win else INK_WHITE, True),
                 (rv, 8.5, INK_WHITE if is_win else INK_DARK_MUTED, False)],
                valign=MSO_ANCHOR.MIDDLE, line_spacing=1.24
            )
    add_hline(slide, MARGIN_L, 6.42, CONTENT_W, color=CHAMPAGNE, pt=1.25)
    add_rich_paragraph(
        slide, MARGIN_L, 6.52, CONTENT_W, 0.56,
        [(f"{resolution_lead}：", 10.2, CHAMPAGNE, True), (resolution_body, 10.2, INK_WHITE, False)],
        valign=MSO_ANCHOR.MIDDLE
    )


def add_elevation_diagram(slide, max_floors: int, ticks, buildings, base_layers, axis_zones):
    """L08 Generalized Native Vector Multi-Building Architectural Floor Cutaway Builder."""
    base_y, top_y = 5.42, 1.98
    fh = (base_y - top_y) / float(max_floors)
    scale_x = MARGIN_L + 0.36
    add_vline(slide, scale_x, top_y, base_y - top_y, color=SLATE_LIGHT, pt=0.75)
    for fl in ticks:
        fy = base_y - fl * fh
        add_hline(slide, scale_x - 0.06, fy, 0.12, color=SLATE_LIGHT, pt=0.75)
        add_textbox(slide, MARGIN_L - 0.05, fy - 0.10, 0.34, 0.20, f"{fl}F",
                    size_pt=7.6, color=INK_MUTED, align=PP_ALIGN.RIGHT, valign=MSO_ANCHOR.MIDDLE)

    bx = MARGIN_L + 0.62
    avail_w = CONTENT_W - 0.62
    gap = 0.28
    tot_ratio = sum(b["width_ratio"] for b in buildings)
    net_w = avail_w - gap * (len(buildings) - 1)
    cx = bx
    for b in buildings:
        bw = net_w * (b["width_ratio"] / tot_ratio)
        bh = b["floors"] * fh
        by = base_y - bh
        if b.get("lowrise_label_above"):
            add_textbox(slide, cx + 0.04, by - 0.88, bw - 0.08, 0.82, b["lowrise_label_above"],
                        size_pt=8.2, color=NAVY, bold=True, align=PP_ALIGN.CENTER, line_spacing=1.22, valign=MSO_ANCHOR.BOTTOM)
        else:
            add_rect(slide, cx, by, bw, bh, fill_color=BG_WHITE, line_color=NAVY, line_pt=1.15)
            add_textbox(slide, cx, by - 0.44, bw, 0.38, b["title"], size_pt=10.0,
                        color=CRIMSON if b.get("title_crimson") else NAVY, bold=True,
                        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.BOTTOM)
        cur_y = by + (0.0 if b.get("lowrise_label_above") else 0.06)
        tot_span = sum(x[0] for x in b["bands"])
        inner_h = bh - (0.0 if b.get("lowrise_label_above") else 0.12)
        pad_x = 0.0 if b.get("lowrise_label_above") else 0.06
        for idx_b, (span, txt, fcol, tcol, bcol) in enumerate(b["bands"]):
            seg_h = inner_h * (span / tot_span) - (0.04 if idx_b < len(b["bands"]) - 1 else 0.0)
            add_rect(slide, cx + pad_x, cur_y, bw - 2 * pad_x, seg_h, fill_color=fcol,
                     line_color=bcol, line_pt=0.9 if bcol else 0.0)
            if b.get("lowrise_label_above") and bcol:
                add_rect(slide, cx, cur_y, bw, 0.06, fill_color=bcol)
            add_textbox(slide, cx + pad_x + 0.08, cur_y + 0.04, bw - 2 * pad_x - 0.16, seg_h - 0.08, txt,
                        size_pt=8.2 if len(b["bands"]) >= 3 else 8.8, color=tcol, bold=True,
                        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.20)
            cur_y += seg_h + 0.04
        cx += bw + gap

    add_hline(slide, bx - 0.10, base_y, avail_w + 0.20, color=NAVY, pt=1.5)
    for idx_l, (tag_t, tag_col, body_t, row_bg) in enumerate(base_layers):
        ly = base_y + 0.06 + idx_l * 0.48
        add_rect(slide, bx, ly, avail_w, 0.42, fill_color=row_bg, line_color=RULE_LIGHT, line_pt=0.75)
        add_rect(slide, bx, ly, 1.25, 0.42, fill_color=tag_col)
        add_textbox(slide, bx, ly, 1.25, 0.42, tag_t, size_pt=8.8, color=INK_WHITE, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        add_textbox(slide, bx + 1.40, ly, avail_w - 1.50, 0.42, body_t, size_pt=8.5, color=NAVY if idx_l == 0 else INK_BODY,
                    bold=(idx_l == 0), valign=MSO_ANCHOR.MIDDLE)

    if axis_zones:
        ax_y = base_y + 0.06 + len(base_layers) * 0.48 + 0.10
        add_hline(slide, bx, ax_y + 0.12, avail_w, color=SLATE_LIGHT, pt=0.75)
        zw = avail_w / float(len(axis_zones))
        for i, zt in enumerate(axis_zones):
            zx = bx + i * zw + 0.12
            add_rect(slide, zx, ax_y, zw - 0.24, 0.25, fill_color=BG_WHITE)
            add_textbox(slide, zx, ax_y, zw - 0.24, 0.25, zt, size_pt=8.4, color=STEEL, bold=True,
                        align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)


# ==============================================================================
# 6. COVER, TOC, SECTION DIVIDER & CLOSING (AUTO-TAGGED L01 / L02 / L03 / L16)
# ==============================================================================
def add_swiss_cover(prs: Presentation, org_kicker: str, part_tag: str, title_lines: str,
                    subtitle: str, kpis, footer_meta: str, hero_photo: str = "", photo_caption: str = "",
                    slide_id: str = "S01"):
    """L01 Asymmetric Split Dark Cover."""
    s = add_swiss_slide(prs, bg_color=NAVY, layout_id="L01", slide_id=slide_id, tone="dark")
    add_rect(s, 0.0, 0.0, 0.16, SLIDE_H, fill_color=CRIMSON)
    split_x = 7.42
    if hero_photo and os.path.exists(hero_photo):
        add_editorial_photo(s, split_x, 0.0, SLIDE_W - split_x, SLIDE_H, hero_photo)
        if photo_caption:
            add_rect(s, split_x, SLIDE_H - 0.62, SLIDE_W - split_x, 0.62, fill_color=NAVY)
            add_textbox(s, split_x + 0.28, SLIDE_H - 0.56, SLIDE_W - split_x - 0.46, 0.50,
                        photo_caption, size_pt=8.6, color=INK_DARK_MUTED, valign=MSO_ANCHOR.MIDDLE)
    else:
        add_rect(s, split_x, 0.0, SLIDE_W - split_x, SLIDE_H, fill_color=NAVY_CARD)

    add_rect(s, MARGIN_L, 0.78, 0.44, 0.065, fill_color=CRIMSON)
    add_textbox(s, MARGIN_L + 0.58, 0.68, 5.8, 0.28, org_kicker, size_pt=9.6, color=INK_DARK_MUTED, valign=MSO_ANCHOR.MIDDLE)
    add_textbox(s, MARGIN_L, 1.46, 6.2, 0.30, part_tag, size_pt=11.0, color=CHAMPAGNE, bold=True)
    add_textbox(s, MARGIN_L, 1.88, 6.45, 2.05, title_lines, size_pt=32.0, color=INK_WHITE, bold=True, line_spacing=1.22)
    add_hline(s, MARGIN_L, 4.18, 6.25, color=NAVY_RULE, pt=0.75)
    add_textbox(s, MARGIN_L, 4.34, 6.25, 0.72, subtitle, size_pt=10.2, color=INK_DARK_MUTED, line_spacing=1.42)
    add_hline(s, MARGIN_L, 5.38, 6.25, color=NAVY_RULE, pt=0.75)

    kw = 6.25 / max(1, len(kpis))
    for i, (kv, kl) in enumerate(kpis):
        kx = MARGIN_L + i * kw
        if i > 0:
            add_vline(s, kx, 5.52, 0.96, color=NAVY_RULE, pt=0.6)
        pl = 0.0 if i == 0 else 0.16
        add_textbox(s, kx + pl, 5.54, kw - pl - 0.08, 0.42, kv, size_pt=17.5,
                    color=CHAMPAGNE if i >= len(kpis) - 2 else INK_WHITE, bold=True)
        add_textbox(s, kx + pl, 6.00, kw - pl - 0.08, 0.42, kl, size_pt=8.4, color=INK_DARK_MUTED)
    add_textbox(s, MARGIN_L, 6.92, 6.25, 0.28, footer_meta, size_pt=8.0, color=INK_DARK_MUTED)
    return s


def add_swiss_toc(prs: Presentation, title: str, parts, verdict_body: str,
                  footnote: str, wordmark: str = "专项市场研究报告",
                  highlight_indices=(2, 4), slide_id: str = "S02"):
    """L02 2x3 Swiss Editorial TOC."""
    s = add_swiss_slide(prs, bg_color=BG_WHITE, layout_id="L02", slide_id=slide_id, tone="light")
    add_swiss_header(s, "CONTENTS  /  报告目录与研究脉络", title, wordmark=wordmark)
    cw, rh = (CONTENT_W - 0.60) / 3.0, 2.02
    for idx, (num, pttl, sub, desc) in enumerate(parts):
        r, c = divmod(idx, 3)
        cx, cy = MARGIN_L + c * (cw + 0.30), 1.56 + r * (rh + 0.34)
        hl = idx in highlight_indices
        add_hline(s, cx, cy, cw, color=CRIMSON if hl else NAVY, pt=1.5)
        add_textbox(s, cx, cy + 0.12, 0.72, 0.50, num, size_pt=26.0, color=CRIMSON if hl else NAVY, bold=True)
        add_textbox(s, cx + 0.72, cy + 0.14, cw - 0.72, 0.24, sub, size_pt=8.4, color=INK_MUTED, bold=True)
        add_textbox(s, cx + 0.72, cy + 0.38, cw - 0.72, 0.28, pttl, size_pt=11.4, color=NAVY, bold=True)
        add_textbox(s, cx, cy + 0.76, cw, 1.18, desc, size_pt=9.1, color=INK_BODY, line_spacing=1.36)
    add_editorial_verdict(s, MARGIN_L, 6.12, CONTENT_W, 0.68, "报告核心判断", verdict_body, accent=CRIMSON, font_size=9.6)
    add_swiss_footnote(s, footnote)
    return s


def add_swiss_divider(prs: Presentation, num: str, title: str, subtitle: str,
                      items, bottom_note: str, wordmark: str = "专项市场研究报告", slide_id: str = ""):
    """L03 Obsidian Dark Chapter Divider."""
    s = add_swiss_slide(prs, bg_color=NAVY, layout_id="L03", slide_id=slide_id, tone="dark")
    add_rect(s, 0.0, 0.0, 0.14, SLIDE_H, fill_color=CRIMSON)
    add_textbox(s, SLIDE_W - MARGIN_R - 3.8, 0.40, 3.8, 0.24, wordmark, size_pt=8.8, color=INK_DARK_MUTED, align=PP_ALIGN.RIGHT)
    add_textbox(s, MARGIN_L, 1.05, 2.0, 1.10, num, size_pt=64.0, color=CRIMSON_LIGHT, bold=True)
    add_rect(s, MARGIN_L, 2.22, 0.85, 0.055, fill_color=CRIMSON_LIGHT)
    add_textbox(s, MARGIN_L, 2.42, 11.2, 0.68, title, size_pt=30.0, color=INK_WHITE, bold=True)
    add_textbox(s, MARGIN_L, 3.16, 10.6, 0.44, subtitle, size_pt=12.0, color=INK_DARK_MUTED)
    add_hline(s, MARGIN_L, 3.88, CONTENT_W, color=NAVY_RULE, pt=0.75)

    cw = CONTENT_W / max(1, len(items))
    for i, (it_t, it_d) in enumerate(items):
        cx = MARGIN_L + i * cw
        if i > 0:
            add_vline(s, cx, 4.10, 1.95, color=NAVY_RULE, pt=0.6)
        pl = 0.0 if i == 0 else 0.24
        add_textbox(s, cx + pl, 4.12, cw - pl - 0.18, 0.34, it_t, size_pt=11.0, color=INK_WHITE, bold=True)
        add_textbox(s, cx + pl, 4.54, cw - pl - 0.18, 1.48, it_d, size_pt=9.3, color=INK_DARK_MUTED, line_spacing=1.40)
    add_hline(s, MARGIN_L, 6.46, CONTENT_W, color=NAVY_RULE, pt=0.6)
    add_textbox(s, MARGIN_L, 6.58, CONTENT_W, 0.42, bottom_note, size_pt=8.8, color=INK_DARK_MUTED, valign=MSO_ANCHOR.MIDDLE)
    return s


def add_swiss_closing(prs: Presentation, report_title: str, summary_lines: str,
                      presenter_footer: str, headline: str = "THANK YOU", slide_id: str = ""):
    """L16 Obsidian Dark Executive Closing."""
    s = add_swiss_slide(prs, bg_color=NAVY, layout_id="L16", slide_id=slide_id, tone="dark")
    add_rect(s, 0.0, 0.0, 0.16, SLIDE_H, fill_color=CRIMSON)
    add_hline(s, MARGIN_L, 2.15, CONTENT_W, color=NAVY_RULE, pt=0.6)
    add_textbox(s, MARGIN_L, 2.42, CONTENT_W, 0.96, headline, size_pt=46.0, color=INK_WHITE, bold=True, align=PP_ALIGN.CENTER)
    add_rect(s, (SLIDE_W - 0.90) / 2.0, 3.48, 0.90, 0.055, fill_color=CRIMSON)
    add_textbox(s, MARGIN_L, 3.74, CONTENT_W, 0.44, report_title, size_pt=15.0, color=CHAMPAGNE, bold=True, align=PP_ALIGN.CENTER)
    add_textbox(s, MARGIN_L, 4.38, CONTENT_W, 0.76, summary_lines, size_pt=10.2, color=INK_DARK_MUTED, align=PP_ALIGN.CENTER, line_spacing=1.48)
    add_hline(s, MARGIN_L, 5.56, CONTENT_W, color=NAVY_RULE, pt=0.6)
    add_textbox(s, MARGIN_L, 6.66, CONTENT_W, 0.34, presenter_footer, size_pt=9.2, color=INK_DARK_MUTED, align=PP_ALIGN.CENTER)
    return s
