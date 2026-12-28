# -*- coding: utf-8 -*-
"""
Swiss Institutional PPT — Seamless 300-DPI Matplotlib Chart Primitives (MIT).
Auto-syncs palette & paper background color with `swiss_theme.py` / `swiss_ppt_kit.py`
so every chart blends invisibly into the slide canvas (white or warm paper).
"""
from __future__ import annotations
import os
import math
from typing import Dict, Any
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from PIL import Image

import swiss_theme as _st

plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "PingFang SC", "Noto Sans CJK SC", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

C_BG      = "#FFFFFF"
C_NAVY    = "#0E1E36"
C_STEEL   = "#34547A"
C_MIDBLUE = "#5B7C9F"
C_SLATE   = "#94A3B8"
C_PALE    = "#CBD5E1"
C_CRIMSON = "#B92B27"
C_EMERALD = "#1B5E53"
C_BRONZE  = "#A8763E"
C_INK     = "#334155"
C_MUTED   = "#64748B"
C_GRID    = "#E8EDF3"
C_SPINE   = "#CBD5E1"


def set_theme(theme_ref: str | Dict[str, Any]) -> str:
    """Sync chart colors and canvas facecolor with an institutional theme."""
    global C_BG, C_NAVY, C_STEEL, C_MIDBLUE, C_SLATE, C_PALE, C_CRIMSON
    global C_EMERALD, C_BRONZE, C_INK, C_MUTED, C_GRID, C_SPINE
    theme = _st.load_theme(theme_ref)
    t = theme["tokens"]
    C_BG      = t["BG_WHITE"]
    C_NAVY    = t["NAVY"]
    C_STEEL   = t["STEEL"]
    C_MIDBLUE = t["MIDBLUE"]
    C_SLATE   = t["SLATE_LIGHT"]
    C_PALE    = t.get("SPINE", "#CBD5E1")
    C_CRIMSON = t["CRIMSON"]
    C_EMERALD = t["EMERALD"]
    C_BRONZE  = t["BRONZE"]
    C_INK     = t["INK_BODY"]
    C_MUTED   = t["INK_MUTED"]
    C_GRID    = t.get("GRID", "#E8EDF3")
    C_SPINE   = t.get("SPINE", "#CBD5E1")
    plt.rcParams["figure.facecolor"]  = C_BG
    plt.rcParams["axes.facecolor"]    = C_BG
    plt.rcParams["savefig.facecolor"] = C_BG
    return theme.get("id", "custom")


set_theme(_st.DEFAULT_THEME_ID)


def swiss_ax(ax, grid_axis="y", left_spine=False, bottom_spine=True):
    ax.set_facecolor(C_BG)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(left_spine)
    ax.spines["bottom"].set_visible(bottom_spine)
    for sp in ("left", "bottom"):
        ax.spines[sp].set_color(C_SPINE)
        ax.spines[sp].set_linewidth(0.8)
    ax.tick_params(colors=C_MUTED, labelsize=9.0, length=0, pad=6)
    ax.set_axisbelow(True)
    if grid_axis:
        ax.grid(axis=grid_axis, color=C_GRID, linestyle="-", linewidth=0.7, zorder=0)
    else:
        ax.grid(False)


def save_fig(fig, out_path: str) -> str:
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    fig.savefig(out_path, dpi=300, bbox_inches="tight", pad_inches=0.06, facecolor=C_BG)
    plt.close(fig)
    return out_path


def plot_waterfall_bridge(out_path: str, labels, deltas, ylabel: str = "金额（万元）",
                          highlight_idx: int = 1, unit: str = "", figsize=(7.6, 3.55)):
    """Draws a Goldman/JLL financial waterfall bridge where the final item is the total bar."""
    fig, ax = plt.subplots(figsize=figsize)
    x = np.arange(len(labels))
    running = 0.0
    bottoms, heights, cols = [], [], []
    for i, d in enumerate(deltas):
        if i == len(deltas) - 1:
            bottoms.append(0.0); heights.append(d); cols.append(C_CRIMSON)
        else:
            if d >= 0:
                bottoms.append(running); heights.append(d)
                cols.append(C_NAVY if i == highlight_idx else C_STEEL)
            else:
                bottoms.append(running + d); heights.append(-d); cols.append(C_SLATE)
            running += d

    ax.bar(x, heights, bottom=bottoms, width=0.54, color=cols, zorder=3)
    cum = 0.0
    for i in range(len(deltas) - 1):
        cum += deltas[i]
        ax.plot([i + 0.27, i + 0.73], [cum, cum], color=C_SPINE, linestyle="--", linewidth=0.8, zorder=2)

    ax.axhline(0, color=C_NAVY, linewidth=0.85, zorder=2)
    span = max(max(bottoms[i] + heights[i] for i in range(len(deltas))) - min(bottoms), 1.0)
    pad = span * 0.03
    for i, d in enumerate(deltas):
        if i == len(deltas) - 1:
            ax.text(i, d + pad, f"{d:+,.0f}{unit}", ha="center", va="bottom", fontsize=9.6, fontweight="bold", color=C_CRIMSON)
        elif d >= 0:
            ax.text(i, bottoms[i] + heights[i] + pad, f"+{d:,.0f}", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=C_NAVY)
        else:
            ax.text(i, bottoms[i] - pad, f"{d:,.0f}", ha="center", va="top", fontsize=8.4, fontweight="bold", color=C_MUTED)

    swiss_ax(ax, "y")
    ax.set_xticks(x); ax.set_xticklabels(labels, fontsize=8.3, color=C_NAVY, fontweight="bold")
    ax.set_ylim(min(min(bottoms) - span * 0.14, -span * 0.08), max(bottoms[i] + heights[i] for i in range(len(deltas))) + span * 0.16)
    ax.set_ylabel(ylabel, fontsize=9.0, color=C_MUTED)
    return save_fig(fig, out_path)


def plot_horizontal_range_ruler(out_path: str, items, ref_line: float | None = None,
                                ref_label: str = "", xlabel: str = "", xlim=None, figsize=(6.4, 3.5)):
    """items: list of (label, lo, hi, color_hex) ordered bottom-to-top."""
    fig, ax = plt.subplots(figsize=figsize)
    y = np.arange(len(items))
    if ref_line is not None:
        ax.axvline(ref_line, color=C_CRIMSON, linestyle="--", linewidth=1.2, zorder=4)
        if ref_label:
            ax.text(ref_line, len(items) - 0.35, ref_label, ha="center", va="bottom",
                    fontsize=8.8, fontweight="bold", color=C_CRIMSON)
    max_hi = max(x[2] for x in items)
    for i, (lb, lo, hi, col) in enumerate(items):
        ax.barh(i, hi - lo, left=lo, height=0.50, color=col, zorder=3)
        ax.text(hi + max_hi * 0.02, i, f"{lo:,}–{hi:,}", va="center", ha="left", fontsize=8.9,
                fontweight="bold" if col in (C_NAVY, C_CRIMSON) else "normal",
                color=C_CRIMSON if col == C_CRIMSON else C_NAVY)
    swiss_ax(ax, "x", left_spine=True, bottom_spine=True)
    ax.set_yticks(y); ax.set_yticklabels([x[0] for x in items], fontsize=9.0, color=C_NAVY)
    ax.set_xlim(xlim if xlim else (0, max_hi * 1.22))
    ax.set_xlabel(xlabel, fontsize=9.2, color=C_MUTED)
    return save_fig(fig, out_path)


def build_chart_contact_sheet(chart_paths, out_jpg: str, cols: int = 4) -> str:
    rows = max(1, math.ceil(len(chart_paths) / float(cols)))
    tw, th = 640, 400
    canvas = Image.new("RGB", (cols * tw + 30, rows * th + 30), (242, 245, 248))
    for i, p in enumerate(chart_paths):
        if not os.path.exists(p):
            continue
        r, c = divmod(i, cols)
        im = Image.open(p).convert("RGB")
        im.thumbnail((tw - 16, th - 16), Image.Resampling.LANCZOS)
        canvas.paste(im, (15 + c * tw + (tw - im.width) // 2, 15 + r * th + (th - im.height) // 2))
    os.makedirs(os.path.dirname(os.path.abspath(out_jpg)), exist_ok=True)
    canvas.save(out_jpg, "JPEG", quality=88)
    return out_jpg
