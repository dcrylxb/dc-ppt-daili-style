# -*- coding: utf-8 -*-
"""
Swiss Institutional PPT — Multi-Theme & WCAG-Verified Brand Color Engine (MIT).

Provides 4 curated institutional themes plus a constrained brand-color generator
that keeps custom corporate hex colors within restrained institutional lightness,
chroma, and WCAG 2.1 contrast boundaries.

CLI Usage:
    python scripts/swiss_theme.py list
    python scripts/swiss_theme.py show jll-crimson
    python scripts/swiss_theme.py brand "#1E40AF" --id client-blue --out output/client_theme.json
"""
from __future__ import annotations
import argparse
import colorsys
import json
import math
import os
import re
import sys
from typing import Dict, Any, Tuple

# ── Color Math & WCAG 2.1 Contrast Utilities ─────────────────────────────────
_HEX_RE = re.compile(r"^#?([0-9a-fA-F]{3}|[0-9a-fA-F]{6})$")


def normalize_hex(hex_str: str) -> str:
    m = _HEX_RE.match(str(hex_str).strip())
    if not m:
        raise ValueError(f"Invalid hex color: {hex_str!r}")
    h = m.group(1)
    if len(h) == 3:
        h = "".join(ch * 2 for ch in h)
    return f"#{h.upper()}"


def hex_to_rgb01(hex_str: str) -> Tuple[float, float, float]:
    h = normalize_hex(hex_str)[1:]
    return (int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0)


def hex_to_rgb255(hex_str: str) -> Tuple[int, int, int]:
    h = normalize_hex(hex_str)[1:]
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def rgb01_to_hex(r: float, g: float, b: float) -> str:
    clamp = lambda v: max(0, min(255, int(round(v * 255.0))))
    return f"#{clamp(r):02X}{clamp(g):02X}{clamp(b):02X}"


def _srgb_to_linear(c: float) -> float:
    return c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4


def relative_luminance(hex_str: str) -> float:
    r, g, b = (_srgb_to_linear(c) for c in hex_to_rgb01(hex_str))
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def contrast_ratio(fg_hex: str, bg_hex: str) -> float:
    l1 = relative_luminance(fg_hex)
    l2 = relative_luminance(bg_hex)
    hi, lo = (l1, l2) if l1 >= l2 else (l2, l1)
    return (hi + 0.05) / (lo + 0.05)


def mix_hex(hex_a: str, hex_b: str, t: float) -> str:
    """Linear RGB blend: t=0 -> hex_a, t=1 -> hex_b."""
    a = hex_to_rgb01(hex_a)
    b = hex_to_rgb01(hex_b)
    return rgb01_to_hex(
        a[0] + (b[0] - a[0]) * t,
        a[1] + (b[1] - a[1]) * t,
        a[2] + (b[2] - a[2]) * t,
    )


def _adjust_lightness_for_contrast(base_hex: str, bg_hex: str, min_ratio: float,
                                   prefer_darker: bool = True, max_sat: float = 0.72) -> str:
    r, g, b = hex_to_rgb01(base_hex)
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    s = min(s, max_sat)
    cand = rgb01_to_hex(*colorsys.hls_to_rgb(h, l, s))
    if contrast_ratio(cand, bg_hex) >= min_ratio:
        return cand
    step = -0.015 if prefer_darker else 0.015
    for _ in range(70):
        l = max(0.06, min(0.94, l + step))
        cand = rgb01_to_hex(*colorsys.hls_to_rgb(h, l, s))
        if contrast_ratio(cand, bg_hex) >= min_ratio:
            return cand
    return "#111827" if prefer_darker else "#F8FAFC"


# ── 4 Curated Institutional Presets ──────────────────────────────────────────
PRESET_THEMES: Dict[str, Dict[str, Any]] = {
    "jll-crimson": {
        "id": "jll-crimson",
        "name": "Direction B · JLL × Savills × Goldman (Default)",
        "name_zh": "方向 B · 仲量联行瑞士投行研报风（默认）",
        "best_for": "Commercial real estate research, boardroom turnaround memos, financial underwriting",
        "tokens": {
            "BG_WHITE":        "#FFFFFF",
            "BG_TINT":         "#F5F7FA",
            "BG_CRIMSON_TINT": "#FDF3F3",
            "BG_EMERALD_TINT": "#EEF6F4",
            "BG_BRONZE_TINT":  "#FBF5EE",
            "NAVY":            "#0E1E36",
            "NAVY_CARD":       "#162945",
            "NAVY_RULE":       "#283E5E",
            "STEEL":           "#34547A",
            "MIDBLUE":         "#5B7C9F",
            "SLATE_LIGHT":     "#94A3B8",
            "RULE_LIGHT":      "#DCE2EA",
            "INK_BODY":        "#334155",
            "INK_MUTED":       "#64748B",
            "INK_WHITE":       "#F8FAFC",
            "INK_DARK_MUTED":  "#A6B5C9",
            "CRIMSON":         "#B92B27",
            "CRIMSON_LIGHT":   "#E05A52",
            "EMERALD":         "#1B5E53",
            "BRONZE":          "#A8763E",
            "CHAMPAGNE":       "#D6B278",
            "GRID":            "#E8EDF3",
            "SPINE":           "#CBD5E1",
        },
    },
    "cbre-emerald": {
        "id": "cbre-emerald",
        "name": "CBRE · Institutional Pine & Muted Amber",
        "name_zh": "世邦魏理仕 · 深松柏资管与克制琥珀金",
        "best_for": "ESG / green building, long-term rental asset ops, Greentown/state-owned asset proposals",
        "tokens": {
            "BG_WHITE":        "#FFFFFF",
            "BG_TINT":         "#F3F7F5",
            "BG_CRIMSON_TINT": "#FDF3F2",
            "BG_EMERALD_TINT": "#EAF5F0",
            "BG_BRONZE_TINT":  "#FBF5EC",
            "NAVY":            "#0C2D27",
            "NAVY_CARD":       "#133D35",
            "NAVY_RULE":       "#25564C",
            "STEEL":           "#2B5E53",
            "MIDBLUE":         "#548278",
            "SLATE_LIGHT":     "#8FA8A2",
            "RULE_LIGHT":      "#D7E3DF",
            "INK_BODY":        "#2B3E3A",
            "INK_MUTED":       "#5B726D",
            "INK_WHITE":       "#F6FAF8",
            "INK_DARK_MUTED":  "#A3BEB8",
            "CRIMSON":         "#9B5616",
            "CRIMSON_LIGHT":   "#E39B4F",
            "EMERALD":         "#146B54",
            "BRONZE":          "#9E6B38",
            "CHAMPAGNE":       "#DEC089",
            "GRID":            "#E6EFEA",
            "SPINE":           "#C5D6D0",
        },
    },
    "knight-bronze": {
        "id": "knight-bronze",
        "name": "Knight Frank · Warm Architectural Monograph",
        "name_zh": "莱坊 · 温润纸感建筑专刊与拉丝青铜",
        "best_for": "Luxury residential/commercial branding, urban renewal, architectural masterplans",
        "tokens": {
            "BG_WHITE":        "#FAF8F4",
            "BG_TINT":         "#F2EFE8",
            "BG_CRIMSON_TINT": "#FBF0EE",
            "BG_EMERALD_TINT": "#EDF4F1",
            "BG_BRONZE_TINT":  "#F7EFE4",
            "NAVY":            "#1E1D1B",
            "NAVY_CARD":       "#2C2A27",
            "NAVY_RULE":       "#45413C",
            "STEEL":           "#524B42",
            "MIDBLUE":         "#7D7366",
            "SLATE_LIGHT":     "#A89F93",
            "RULE_LIGHT":      "#DFDAD0",
            "INK_BODY":        "#38342F",
            "INK_MUTED":       "#6F685F",
            "INK_WHITE":       "#FAF8F4",
            "INK_DARK_MUTED":  "#B9B1A5",
            "CRIMSON":         "#9C5A2D",
            "CRIMSON_LIGHT":   "#DB9665",
            "EMERALD":         "#2B5E52",
            "BRONZE":          "#8C6239",
            "CHAMPAGNE":       "#D9BA82",
            "GRID":            "#EAE5DC",
            "SPINE":           "#D1C9BC",
        },
    },
    "goldman-cobalt": {
        "id": "goldman-cobalt",
        "name": "Goldman Capital Markets · Slate Ink & Cobalt",
        "name_zh": "高盛资本市场 · 冷静石板墨蓝与机构钴蓝",
        "best_for": "REITs underwriting, M&A pitchbooks, macro-financial research, institutional fundraises",
        "tokens": {
            "BG_WHITE":        "#FFFFFF",
            "BG_TINT":         "#F4F7FB",
            "BG_CRIMSON_TINT": "#FEF2F2",
            "BG_EMERALD_TINT": "#ECFDF5",
            "BG_BRONZE_TINT":  "#FFFBEB",
            "NAVY":            "#0F172A",
            "NAVY_CARD":       "#1E293B",
            "NAVY_RULE":       "#334155",
            "STEEL":           "#1D4ED8",
            "MIDBLUE":         "#4F74C9",
            "SLATE_LIGHT":     "#94A3B8",
            "RULE_LIGHT":      "#DCE3EE",
            "INK_BODY":        "#334155",
            "INK_MUTED":       "#64748B",
            "INK_WHITE":       "#F8FAFC",
            "INK_DARK_MUTED":  "#94A3B8",
            "CRIMSON":         "#BE2525",
            "CRIMSON_LIGHT":   "#F06868",
            "EMERALD":         "#0F6E56",
            "BRONZE":          "#A16207",
            "CHAMPAGNE":       "#93C5FD",
            "GRID":            "#E9EEF5",
            "SPINE":           "#CBD5E1",
        },
    },
}

DEFAULT_THEME_ID = "jll-crimson"


def audit_theme_contrast(tokens: Dict[str, str]) -> Dict[str, Any]:
    """Validate WCAG 2.1 contrast thresholds for a Swiss institutional token set."""
    bg = tokens["BG_WHITE"]
    tint = tokens["BG_TINT"]
    dark = tokens["NAVY"]
    dark_card = tokens["NAVY_CARD"]

    checks = [
        ("Primary Ink on Paper (NAVY / BG_WHITE)",          tokens["NAVY"],          bg,        7.0),
        ("Body Ink on Paper (INK_BODY / BG_WHITE)",         tokens["INK_BODY"],      bg,        7.0),
        ("Muted Ink on Paper (INK_MUTED / BG_WHITE)",       tokens["INK_MUTED"],     bg,        4.5),
        ("Accent on Paper (CRIMSON / BG_WHITE)",            tokens["CRIMSON"],       bg,        4.5),
        ("Accent on Row Tint (CRIMSON / BG_TINT)",          tokens["CRIMSON"],       tint,      4.2),
        ("White Text on Dark (INK_WHITE / NAVY)",           tokens["INK_WHITE"],     dark,      7.0),
        ("Dark Muted on Dark (INK_DARK_MUTED / NAVY_CARD)", tokens["INK_DARK_MUTED"],dark_card, 4.5),
        ("Dark Accent on Card (CRIMSON_LIGHT / NAVY_CARD)", tokens["CRIMSON_LIGHT"], dark_card, 4.0),
        ("Highlight on Dark Card (CHAMPAGNE / NAVY_CARD)",  tokens["CHAMPAGNE"],     dark_card, 4.5),
    ]
    results = []
    passed_all = True
    for label, fg, bg_c, floor in checks:
        ratio = round(contrast_ratio(fg, bg_c), 2)
        ok = ratio >= floor
        if not ok:
            passed_all = False
        results.append({"check": label, "fg": fg, "bg": bg_c, "ratio": ratio, "floor": floor, "pass": ok})
    return {"passed": passed_all, "checks": results}


def build_brand_theme(accent_hex: str, dark_hex: str | None = None,
                      theme_id: str = "custom-brand", paper_hex: str = "#FFFFFF") -> Dict[str, Any]:
    """Generate a WCAG-verified institutional theme from any corporate accent hex."""
    accent_in = normalize_hex(accent_hex)
    paper = normalize_hex(paper_hex)

    # Derive restrained dark ink from accent hue unless explicitly supplied
    r, g, b = hex_to_rgb01(accent_in)
    h, _, s = colorsys.rgb_to_hls(r, g, b)
    if dark_hex:
        navy = _adjust_lightness_for_contrast(normalize_hex(dark_hex), paper, min_ratio=10.5, prefer_darker=True, max_sat=0.58)
    else:
        # Deep institutional ink harmonizing with brand hue (dark, low-moderate saturation)
        navy_raw = rgb01_to_hex(*colorsys.hls_to_rgb(h, 0.13, min(0.45, max(0.18, s * 0.55))))
        navy = _adjust_lightness_for_contrast(navy_raw, paper, min_ratio=11.0, prefer_darker=True, max_sat=0.50)

    # Secondary structural hues derived from navy
    nr, ng, nb = hex_to_rgb01(navy)
    nh, nl, ns = colorsys.rgb_to_hls(nr, ng, nb)
    navy_card = rgb01_to_hex(*colorsys.hls_to_rgb(nh, min(0.24, nl + 0.06), min(0.50, ns)))
    navy_rule = rgb01_to_hex(*colorsys.hls_to_rgb(nh, min(0.34, nl + 0.14), min(0.42, ns)))
    steel     = _adjust_lightness_for_contrast(rgb01_to_hex(*colorsys.hls_to_rgb(nh, 0.34, min(0.42, max(0.20, ns)))), paper, 5.5)
    midblue   = mix_hex(steel, paper, 0.30)
    slate_lt  = mix_hex(navy, paper, 0.62)
    bg_tint   = mix_hex(navy, paper, 0.945)
    rule_lt   = mix_hex(navy, paper, 0.86)
    grid_c    = mix_hex(navy, paper, 0.91)
    spine_c   = mix_hex(navy, paper, 0.78)

    ink_body  = _adjust_lightness_for_contrast(mix_hex(navy, "#334155", 0.5), paper, 8.5, prefer_darker=True, max_sat=0.25)
    ink_muted = _adjust_lightness_for_contrast(mix_hex(navy, "#64748B", 0.5), paper, 4.6, prefer_darker=True, max_sat=0.22)
    ink_white = "#F8FAFC"
    ink_dark_muted = _adjust_lightness_for_contrast(mix_hex(ink_white, navy_card, 0.35), navy_card, 5.2, prefer_darker=False, max_sat=0.24)

    # Clamp brand accent into text-safe institutional contrast on BOTH paper and row tint
    accent_safe = _adjust_lightness_for_contrast(accent_in, bg_tint, min_ratio=4.6, prefer_darker=True, max_sat=0.72)
    accent_dark_light = _adjust_lightness_for_contrast(accent_in, navy_card, min_ratio=4.6, prefer_darker=False, max_sat=0.72)
    champagne = _adjust_lightness_for_contrast("#D6B278", navy_card, min_ratio=6.5, prefer_darker=False, max_sat=0.60)

    tokens = {
        "BG_WHITE":        paper,
        "BG_TINT":         bg_tint,
        "BG_CRIMSON_TINT": mix_hex(accent_safe, paper, 0.93),
        "BG_EMERALD_TINT": "#EEF6F4",
        "BG_BRONZE_TINT":  "#FBF5EE",
        "NAVY":            navy,
        "NAVY_CARD":       navy_card,
        "NAVY_RULE":       navy_rule,
        "STEEL":           steel,
        "MIDBLUE":         midblue,
        "SLATE_LIGHT":     slate_lt,
        "RULE_LIGHT":      rule_lt,
        "INK_BODY":        ink_body,
        "INK_MUTED":       ink_muted,
        "INK_WHITE":       ink_white,
        "INK_DARK_MUTED":  ink_dark_muted,
        "CRIMSON":         accent_safe,
        "CRIMSON_LIGHT":   accent_dark_light,
        "EMERALD":         "#1B5E53",
        "BRONZE":          "#A8763E",
        "CHAMPAGNE":       champagne,
        "GRID":            grid_c,
        "SPINE":           spine_c,
    }
    audit = audit_theme_contrast(tokens)
    return {
        "id": theme_id,
        "name": f"Custom Institutional Brand ({accent_in} -> {accent_safe})",
        "name_zh": f"定制企业品牌主题（源色 {accent_in} → 机构安全色 {accent_safe}）",
        "source_accent": accent_in,
        "tokens": tokens,
        "contrast_audit": audit,
    }


def load_theme(theme_ref: str | Dict[str, Any]) -> Dict[str, Any]:
    """Load a theme by preset ID, JSON file path, or raw dict."""
    if isinstance(theme_ref, dict):
        return theme_ref
    key = str(theme_ref).strip()
    if key in PRESET_THEMES:
        return PRESET_THEMES[key]
    if os.path.isfile(key):
        with open(key, "r", encoding="utf-8") as f:
            data = json.load(f)
        if "tokens" not in data:
            raise ValueError(f"Theme JSON missing 'tokens' object: {key}")
        return data
    raise KeyError(f"Unknown theme preset or file: {theme_ref!r}. Available presets: {list(PRESET_THEMES.keys())}")


# ── CLI Entrypoint ───────────────────────────────────────────────────────────
def main():
    parser = argparse.ArgumentParser(description="Swiss Institutional PPT Multi-Theme & Brand Color CLI")
    sub = parser.add_subparsers(dest="cmd", required=True)

    sub.add_parser("list", help="List all 4 curated institutional theme presets + contrast audit status")

    p_show = sub.add_parser("show", help="Show full tokens and WCAG contrast ratios for a preset")
    p_show.add_argument("preset", help="Preset ID (jll-crimson | cbre-emerald | knight-bronze | goldman-cobalt)")

    p_brand = sub.add_parser("brand", help="Generate a WCAG-verified institutional theme from a brand hex color")
    p_brand.add_argument("accent", help="Brand primary/accent hex color, e.g. '#1E40AF'")
    p_brand.add_argument("--dark", default=None, help="Optional custom dark navy/ink hex color")
    p_brand.add_argument("--paper", default="#FFFFFF", help="Paper background hex (default: #FFFFFF)")
    p_brand.add_argument("--id", default="custom-brand", help="Theme ID string")
    p_brand.add_argument("--out", default="", help="Optional output path to save theme JSON")

    args = parser.parse_args()

    if args.cmd == "list":
        print("=" * 84)
        print("Swiss Institutional PPT — Curated Theme Presets")
        print("=" * 84)
        for tid, t in PRESET_THEMES.items():
            aud = audit_theme_contrast(t["tokens"])
            status = "PASS (WCAG AA/AAA)" if aud["passed"] else "FAIL"
            tok = t["tokens"]
            print(f"  [{tid:<15}]  {t['name_zh']}")
            print(f"    Paper: {tok['BG_WHITE']} | Dark: {tok['NAVY']} | Accent: {tok['CRIMSON']} | Highlight: {tok['CHAMPAGNE']} | Audit: {status}")
            print(f"    Best for: {t['best_for']}\n")
        return

    if args.cmd == "show":
        t = load_theme(args.preset)
        aud = audit_theme_contrast(t["tokens"])
        print(f"Theme: {t['id']} — {t.get('name_zh', t.get('name', ''))}")
        print("\nTokens:")
        for k, v in t["tokens"].items():
            print(f"  {k:<16} = {v}")
        print(f"\nWCAG 2.1 Contrast Audit: {'PASS' if aud['passed'] else 'FAIL'}")
        for c in aud["checks"]:
            mark = "OK  " if c["pass"] else "FAIL"
            print(f"  [{mark}] {c['ratio']:5.2f}:1 (min {c['floor']:.1f})  {c['check']} ({c['fg']} on {c['bg']})")
        sys.exit(0 if aud["passed"] else 1)

    if args.cmd == "brand":
        theme = build_brand_theme(args.accent, dark_hex=args.dark, theme_id=args.id, paper_hex=args.paper)
        aud = theme["contrast_audit"]
        print(f"Generated Brand Theme: {theme['id']} (source {args.accent} -> safe accent {theme['tokens']['CRIMSON']}, ink {theme['tokens']['NAVY']})")
        print(f"WCAG 2.1 Contrast Audit: {'PASS' if aud['passed'] else 'FAIL'}")
        for c in aud["checks"]:
            mark = "OK  " if c["pass"] else "FAIL"
            print(f"  [{mark}] {c['ratio']:5.2f}:1 (min {c['floor']:.1f})  {c['check']} ({c['fg']} on {c['bg']})")
        if not aud["passed"]:
            print("ERROR: Brand theme failed contrast floor; refusing to emit unsafe theme.", file=sys.stderr)
            sys.exit(1)
        if args.out:
            os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
            with open(args.out, "w", encoding="utf-8") as f:
                json.dump(theme, f, ensure_ascii=False, indent=2)
            print(f"Saved theme JSON -> {args.out}")
        else:
            print(json.dumps(theme["tokens"], ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
