# -*- coding: utf-8 -*-
"""
Universal Visual QA Export + 2x3 Contact Sheet + Automated Static Audit CLI (MIT).
- Always runs cross-platform static PPTX validation (`validate_pptx_deck.py`) first.
- On Windows: exports 1600x900 real rendered PNGs via WPS Office COM (`KWPP.Application`)
  with automatic fallback to Microsoft PowerPoint COM (`PowerPoint.Application`).
- On macOS / Linux: attempts LibreOffice headless PDF -> PNG fallback if available,
  or outputs exact install guidance without crashing.

Usage:
    python scripts/wps_export_audit.py <path_to_deck.pptx> [--slides 1,5,15] [--out-dir <dir>]
"""
from __future__ import annotations
import os
import sys
import math
import shutil
import argparse
import subprocess
from PIL import Image, ImageDraw, ImageFont

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import validate_pptx_deck as validator


def export_via_windows_com(pptx_path: str, out_dir: str, slide_indices=None) -> int:
    import win32com.client  # Windows-only import

    out_dir = os.path.abspath(out_dir)
    os.makedirs(out_dir, exist_ok=True)
    app = None
    created_new = False
    engine_name = ""

    for prog_id, label in [("KWPP.Application", "WPS Office"), ("PowerPoint.Application", "Microsoft PowerPoint")]:
        try:
            app = win32com.client.GetActiveObject(prog_id)
            engine_name = label
            break
        except Exception:
            try:
                app = win32com.client.Dispatch(prog_id)
                created_new = True
                engine_name = label
                break
            except Exception:
                continue

    if app is None:
        raise RuntimeError("Neither WPS Office (KWPP.Application) nor Microsoft PowerPoint COM is available.")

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
    print(f"[VISUAL EXPORT · {engine_name}] Exported {len(targets)} / {total} slides (1600x900) -> {out_dir}")
    prs.Close()
    if created_new:
        try:
            app.Quit()
        except Exception:
            pass
    return total


def export_via_libreoffice(pptx_path: str, out_dir: str) -> int:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    pdftoppm = shutil.which("pdftoppm")
    if not soffice or not pdftoppm:
        raise RuntimeError("Cross-platform fallback requires both 'soffice' (LibreOffice) and 'pdftoppm' (poppler).")
    os.makedirs(out_dir, exist_ok=True)
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", out_dir, os.path.abspath(pptx_path)], check=True)
    stem = os.path.splitext(os.path.basename(pptx_path))[0]
    pdf_path = os.path.join(out_dir, f"{stem}.pdf")
    prefix = os.path.join(out_dir, "_lo_page")
    subprocess.run([pdftoppm, "-png", "-r", "150", pdf_path, prefix], check=True)
    rendered = sorted(f for f in os.listdir(out_dir) if f.startswith("_lo_page-") and f.endswith(".png"))
    for idx, fname in enumerate(rendered, 1):
        src = os.path.join(out_dir, fname)
        dst = os.path.join(out_dir, f"S{idx:02d}.png")
        im = Image.open(src).convert("RGB").resize((1600, 900), Image.Resampling.LANCZOS)
        im.save(dst, "PNG")
        os.remove(src)
    if os.path.exists(pdf_path):
        os.remove(pdf_path)
    print(f"[VISUAL EXPORT · LibreOffice] Exported {len(rendered)} slides -> {out_dir}")
    return len(rendered)


def build_contact_sheets(out_dir: str, total: int, per_sheet: int = 6):
    sheet_dir = os.path.join(out_dir, "sheets")
    os.makedirs(sheet_dir, exist_ok=True)
    cols, rows = 2, 3
    tw, th = 1280, 720
    pad_x, pad_y, margin = 24, 38, 24
    W = margin * 2 + cols * tw + (cols - 1) * pad_x
    H = margin * 2 + rows * (th + pad_y)
    font = ImageFont.load_default()
    for fp in [r"C:\Windows\Fonts\msyhbd.ttc", "/System/Library/Fonts/PingFang.ttc", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"]:
        if os.path.exists(fp):
            try:
                font = ImageFont.truetype(fp, 22)
                break
            except Exception:
                pass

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
        sp = os.path.join(sheet_dir, f"sheet_{s_idx + 1:02d}_S{start_no:02d}-S{end_no:02d}.jpg")
        canvas.save(sp, "JPEG", quality=88)
        paths.append(sp)
        print(f"[SHEET] {sp}")
    return paths


def main():
    parser = argparse.ArgumentParser(description="Static PPTX audit + WPS/PowerPoint/LibreOffice 1600x900 visual QA contact sheet builder.")
    parser.add_argument("pptx", help="Path to the .pptx file")
    parser.add_argument("--slides", default="", help="Optional comma-separated 1-based slide indices to re-export")
    parser.add_argument("--out-dir", default="", help="Output directory for PNGs and sheets")
    parser.add_argument("--skip-render", action="store_true", help="Run static PPTX validation only (no Office/LibreOffice render)")
    args = parser.parse_args()

    if not os.path.exists(args.pptx):
        sys.exit(f"File not found: {args.pptx}")

    # Step 1: Always run cross-platform static validator
    rep = validator.validate_deck(args.pptx)
    print(f"[STATIC AUDIT] Slides: {rep['slides']} | P0 Errors: {len(rep['errors'])} | P1 Warnings: {len(rep['warnings'])}")
    for e in rep["errors"]:
        print(f"   x [P0] {e}")
    for w in rep["warnings"]:
        print(f"   ! [P1] {w}")

    if args.skip_render:
        sys.exit(1 if rep["errors"] else 0)

    # Step 2: Real visual rendering
    out_dir = args.out_dir or os.path.join(os.path.dirname(os.path.abspath(args.pptx)), "_visual_qa")
    indices = [int(x.strip()) for x in args.slides.split(",") if x.strip()] if args.slides else None

    if sys.platform.startswith("win"):
        total = export_via_windows_com(args.pptx, out_dir, indices)
    else:
        total = export_via_libreoffice(args.pptx, out_dir)
    build_contact_sheets(out_dir, total)

    if rep["errors"]:
        sys.exit(1)


if __name__ == "__main__":
    main()
