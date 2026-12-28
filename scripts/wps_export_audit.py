# -*- coding: utf-8 -*-
"""
Universal WPS Office COM Visual Export + 2x3 Contact Sheet + XML Banned-Word Auditor.
Usage:
    python wps_export_audit.py <path_to_deck.pptx> [--slides 1,5,15] [--out-dir <dir>]
"""
import os
import re
import sys
import math
import argparse
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
import win32com.client

BANNED_PATTERN = re.compile(r"铁律|降维|王牌|杀手锏|生死线|暴雷|穿仓|★|核心导读")


def audit_pptx_text(pptx_path: str):
    prs = Presentation(pptx_path)
    hits = []
    for idx, sl in enumerate(prs.slides, 1):
        for sh in sl.shapes:
            texts = []
            if sh.has_text_frame:
                texts.append(sh.text)
            if sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        texts.append(cell.text)
            for t in texts:
                if BANNED_PATTERN.search(t):
                    hits.append((idx, t.strip()[:70]))
    print(f"[XML AUDIT] Slides: {len(prs.slides)} | Banned buzzword hits: {len(hits)}")
    for s_no, txt in hits:
        print(f"   - Slide {s_no:02d}: {txt}")
    return len(prs.slides), hits


def export_via_wps(pptx_path: str, out_dir: str, slide_indices=None):
    os.makedirs(out_dir, exist_ok=True)
    created_new = False
    try:
        app = win32com.client.GetActiveObject("KWPP.Application")
    except Exception:
        app = win32com.client.Dispatch("KWPP.Application")
        created_new = True
    try:
        app.Visible = True
    except Exception:
        pass
    prs = app.Presentations.Open(os.path.abspath(pptx_path), ReadOnly=True, Untitled=False, WithWindow=False)
    total = prs.Slides.Count
    targets = slide_indices if slide_indices else list(range(1, total + 1))
    for i in targets:
        if 1 <= i <= total:
            prs.Slides(i).Export(os.path.join(out_dir, f"S{i:02d}.png"), "PNG", 1600, 900)
    print(f"[WPS EXPORT] Exported {len(targets)} / {total} slides -> {out_dir}")
    prs.Close()
    if created_new:
        try:
            app.Quit()
        except Exception:
            pass
    return total


def build_contact_sheets(out_dir: str, total: int, per_sheet: int = 6):
    sheet_dir = os.path.join(out_dir, "sheets")
    os.makedirs(sheet_dir, exist_ok=True)
    cols, rows = 2, 3
    tw, th = 1280, 720
    pad_x, pad_y, margin = 24, 38, 24
    W = margin * 2 + cols * tw + (cols - 1) * pad_x
    H = margin * 2 + rows * (th + pad_y)
    try:
        font = ImageFont.truetype(r"C:\Windows\Fonts\msyhbd.ttc", 22)
    except Exception:
        font = ImageFont.load_default()

    paths = []
    for s_idx in range(math.ceil(total / float(per_sheet))):
        start_no = s_idx * per_sheet + 1
        end_no = min(total, (s_idx + 1) * per_sheet)
        canvas = Image.new("RGB", (W, H), (235, 239, 244))
        draw = ImageDraw.Draw(canvas)
        for k, slide_no in enumerate(range(start_no, end_no + 1)):
            r, c = divmod(k, cols)
            x = margin + c * (tw + pad_x)
            y = margin + r * (th + pad_y)
            p = os.path.join(out_dir, f"S{slide_no:02d}.png")
            if os.path.exists(p):
                im = Image.open(p).convert("RGB").resize((tw, th), Image.Resampling.LANCZOS)
                canvas.paste(im, (x, y + 30))
                draw.rectangle([x, y + 30, x + tw - 1, y + 30 + th - 1], outline=(165, 178, 192), width=2)
                draw.text((x + 6, y + 2), f"Slide {slide_no:02d} / {total}", fill=(14, 30, 54), font=font)
        sp = os.path.join(sheet_dir, f"sheet_{s_idx+1:02d}_S{start_no:02d}-S{end_no:02d}.jpg")
        canvas.save(sp, "JPEG", quality=88)
        paths.append(sp)
        print(f"[SHEET] {sp}")
    return paths


def main():
    parser = argparse.ArgumentParser(description="Export PPTX slides via WPS COM and build visual QA contact sheets.")
    parser.add_argument("pptx", help="Absolute path to the .pptx file")
    parser.add_argument("--slides", default="", help="Optional comma-separated 1-based slide indices to re-export")
    parser.add_argument("--out-dir", default="", help="Output directory for PNGs and sheets")
    args = parser.parse_args()

    if not os.path.exists(args.pptx):
        sys.exit(f"File not found: {args.pptx}")
    out_dir = args.out_dir or os.path.join(os.path.dirname(os.path.abspath(args.pptx)), "_visual_qa")
    indices = [int(x.strip()) for x in args.slides.split(",") if x.strip()] if args.slides else None

    audit_pptx_text(args.pptx)
    total = export_via_wps(args.pptx, out_dir, indices)
    build_contact_sheets(out_dir, total)


if __name__ == "__main__":
    main()
