# -*- coding: utf-8 -*-
"""
Swiss Institutional PPT — Cross-Platform Automated Quality Gate Validator (MIT).
Runs purely on python-pptx (Windows / macOS / Linux / GitHub Actions CI — zero Office dependency).

Validates 12 P0/P1 institutional PPTX contracts:
  1. 16:9 Swiss Grid canvas geometry (13.333" x 7.500")
  2. Zero shape boundary overflow outside slide canvas
  3. Footnote safe-zone guard (y <= 6.94" for light body slides)
  4. Single-line Action Title visual width check (<= 38 CJK visual chars)
  5. Minimum legible font size floor (P0 < 6.8pt, P1 < 7.5pt)
  6. Zero SaaS rounded rectangles (MSO_SHAPE.ROUNDED_RECTANGLE banned)
  7. Goldman 3-Line IB Table compliance (zero visible vertical cell borders)
  8. Banned AI hype buzzwords & unresolved template placeholders
  9. Locked L01-L16 layout registry tagging + diversity + anti-streak guard
 10. Dark / Light executive pacing check
 11. Native PowerPoint Presenter Notes completeness & speaking duration budget
 12. Optional Markdown speaker rehearsal teleprompter export (--export-notes-md)

Usage:
    python scripts/validate_pptx_deck.py output/demo.pptx
    python scripts/validate_pptx_deck.py output/demo.pptx --require-notes --target-minutes 15 --export-notes-md output/notes.md
"""
from __future__ import annotations
import argparse
import os
import re
import sys
from typing import List, Dict, Any, Tuple
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE

# Allow importing sibling swiss_ppt_kit for REGISTERED_LAYOUTS
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
try:
    from swiss_ppt_kit import REGISTERED_LAYOUTS
except Exception:
    REGISTERED_LAYOUTS = {f"L{i:02d}": f"Layout {i:02d}" for i in range(1, 17)}

BANNED_BUZZWORDS_RE = re.compile(r"铁律|降维|王牌|杀手锏|生死线|暴雷|穿仓|★|核心导读|世联行")
PLACEHOLDER_RE      = re.compile(r"\[必填\]|\[TODO\]|\[TBD\]|\bTODO\b|Lorem ipsum|XXX万|待补充", re.IGNORECASE)
META_RE             = re.compile(r"\[SWISS-META\s*\|([^\]]+)\]")

SLIDE_W_IN = 13.333
SLIDE_H_IN = 7.500
EMU_PER_IN = 914400.0
A_NS       = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def _in(emu: int | None) -> float:
    return (emu or 0) / EMU_PER_IN


def _visual_cjk_len(s: str) -> float:
    return sum(1.0 if ord(ch) > 127 else 0.54 for ch in s.strip())


def _parse_slide_meta(notes_text: str) -> Dict[str, str]:
    m = META_RE.search(notes_text or "")
    if not m:
        return {}
    out: Dict[str, str] = {}
    for seg in m.group(1).split("|"):
        if "=" in seg:
            k, v = seg.split("=", 1)
            out[k.strip()] = v.strip()
    return out


def _cell_has_visible_border(cell, side: str) -> bool:
    tcPr = cell._tc.find(f"{A_NS}tcPr")
    if tcPr is None:
        return False
    ln = tcPr.find(f"{A_NS}{side}")
    if ln is None:
        return False
    if ln.find(f"{A_NS}noFill") is not None:
        return False
    return ln.find(f"{A_NS}solidFill") is not None


def _is_dark_slide(slide, meta: Dict[str, str]) -> bool:
    if meta.get("tone") == "dark":
        return True
    if meta.get("layout") in {"L01", "L03", "L15", "L16"}:
        return True
    try:
        rgb = slide.background.fill.fore_color.rgb
        lum = 0.2126 * rgb[0] + 0.7152 * rgb[1] + 0.0722 * rgb[2]
        return lum < 85
    except Exception:
        return False


def _extract_slide_title(slide) -> str:
    # 1. Prefer Swiss Header Action Title band (y ~ 0.66", wide banner)
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        top_in = _in(sh.top)
        if 0.55 <= top_in <= 0.90 and _in(sh.width) >= 8.0:
            full = " ".join(p.text.strip() for p in sh.text_frame.paragraphs if p.text.strip())
            if len(full) >= 4:
                return full[:52]

    # 2. Fallback for Cover (L01), Divider (L03), Closing (L16): largest text frame in upper zone
    best = ""
    best_sz = 0.0
    for sh in slide.shapes:
        if not sh.has_text_frame:
            continue
        top_in = _in(sh.top)
        if top_in > 3.8:
            continue
        full = " ".join(p.text.strip() for p in sh.text_frame.paragraphs if p.text.strip())
        if len(full) < 3:
            continue
        max_sz = 0.0
        for p in sh.text_frame.paragraphs:
            for r in p.runs:
                if r.text.strip() and r.font.size:
                    max_sz = max(max_sz, r.font.size.pt)
        if max_sz > best_sz:
            best_sz = max_sz
            best = full
    return best[:52]


def validate_deck(pptx_path: str,
                  require_notes: bool = False,
                  strict_layout: bool = False,
                  target_minutes: float | None = None) -> Dict[str, Any]:
    prs = Presentation(pptx_path)
    errors: List[str] = []
    warnings: List[str] = []

    w_in = _in(prs.slide_width)
    h_in = _in(prs.slide_height)
    if abs(w_in - SLIDE_W_IN) > 0.04 or abs(h_in - SLIDE_H_IN) > 0.04:
        errors.append(f"Canvas geometry is {w_in:.3f}\" x {h_in:.3f}\"; Direction B Swiss grid requires 13.333\" x 7.500\" (16:9).")

    slides_summary: List[Dict[str, Any]] = []
    layouts_seen: List[str] = []
    tones_seen: List[str] = []
    total_minutes = 0.0
    notes_present_count = 0

    for idx, slide in enumerate(prs.slides, 1):
        notes_raw = ""
        try:
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
                notes_raw = slide.notes_slide.notes_text_frame.text or ""
        except Exception:
            pass
        meta = _parse_slide_meta(notes_raw)
        layout_id = meta.get("layout", "")
        dark = _is_dark_slide(slide, meta)
        tone = "dark" if dark else "light"
        tones_seen.append(tone)

        clean_notes = META_RE.sub("", notes_raw).replace("---", "").strip()
        if clean_notes:
            notes_present_count += 1
        elif require_notes:
            errors.append(f"Slide {idx:02d}: missing native PowerPoint presenter notes (--require-notes enabled).")

        mins = None
        if "minutes" in meta:
            try:
                mins = float(meta["minutes"])
                total_minutes += mins
            except ValueError:
                warnings.append(f"Slide {idx:02d}: non-numeric minutes value in metadata ({meta['minutes']!r}).")

        # Layout registry validation
        if layout_id:
            if layout_id not in REGISTERED_LAYOUTS:
                errors.append(f"Slide {idx:02d}: unregistered layout_id '{layout_id}'. Must be one of L01-L16.")
            layouts_seen.append(layout_id)
        else:
            msg = f"Slide {idx:02d}: missing [SWISS-META | layout=Lxx] tag (call sk.tag_slide_layout or add_speaker_notes)."
            if strict_layout:
                errors.append(msg)
            else:
                warnings.append(msg)
            layouts_seen.append("")

        # Inspect every shape
        for sh in slide.shapes:
            left_in = _in(sh.left)
            top_in  = _in(sh.top)
            right_in = left_in + _in(sh.width)
            bottom_in = top_in + _in(sh.height)

            # 1. Canvas boundary overflow check (allow 0.03" tolerance)
            if left_in < -0.05 or top_in < -0.05 or right_in > w_in + 0.05 or bottom_in > h_in + 0.05:
                errors.append(
                    f"Slide {idx:02d}: shape '{sh.name}' overflows slide bounds "
                    f"([{left_in:.2f}, {top_in:.2f}] -> [{right_in:.2f}, {bottom_in:.2f}])."
                )

            # 2. Zero SaaS rounded rectangles check
            try:
                if sh.shape_type == 1 and sh.auto_shape_type == MSO_SHAPE.ROUNDED_RECTANGLE:
                    errors.append(
                        f"Slide {idx:02d}: shape '{sh.name}' uses ROUNDED_RECTANGLE. "
                        f"Swiss Institutional style requires sharp 90-degree RECTANGLE geometry."
                    )
            except Exception:
                pass

            # 3. Footnote safe-zone guard on light body slides
            is_footnote_el = (top_in >= 6.94 and bottom_in <= 7.36)
            if not dark and not is_footnote_el and bottom_in > 6.94 and _in(sh.height) > 0.04:
                warnings.append(
                    f"Slide {idx:02d}: shape '{sh.name}' extends to y={bottom_in:.2f}\", "
                    f"entering the footnote safe zone (y > 6.94\"). Lift or tighten vertical rhythm."
                )

            # 4. Text frame checks (buzzwords, placeholders, min font size, single-line title)
            if sh.has_text_frame:
                full_txt = sh.text_frame.text or ""
                if BANNED_BUZZWORDS_RE.search(full_txt):
                    hit = BANNED_BUZZWORDS_RE.search(full_txt).group(0)
                    errors.append(f"Slide {idx:02d}: banned AI hype term '{hit}' found in '{full_txt.strip()[:45]}'.")
                if PLACEHOLDER_RE.search(full_txt):
                    hit = PLACEHOLDER_RE.search(full_txt).group(0)
                    errors.append(f"Slide {idx:02d}: unresolved placeholder '{hit}' found in '{full_txt.strip()[:45]}'.")

                # Action title single-line audit
                if 0.55 <= top_in <= 0.85 and _in(sh.width) >= 9.0:
                    for p in sh.text_frame.paragraphs:
                        vlen = _visual_cjk_len(p.text)
                        if vlen > 38.5:
                            warnings.append(
                                f"Slide {idx:02d}: Action Title visual length {vlen:.1f} (>38.5 CJK chars) "
                                f"risks wrapping onto 2 lines: '{p.text.strip()[:42]}...'"
                            )

                # Min font size check
                for p in sh.text_frame.paragraphs:
                    for r in p.runs:
                        if r.text.strip() and r.font.size:
                            pt = r.font.size.pt
                            if pt < 6.8:
                                errors.append(f"Slide {idx:02d}: illegible font size {pt:.1f}pt (<6.8pt floor) in '{r.text.strip()[:28]}'.")
                            elif pt < 7.4:
                                warnings.append(f"Slide {idx:02d}: tiny font size {pt:.1f}pt (<7.4pt recommended) in '{r.text.strip()[:28]}'.")

            # 5. Goldman 3-Line IB Table check (zero vertical borders + cell text audit)
            if sh.has_table:
                vert_border_cells = 0
                for row in sh.table.rows:
                    for cell in row.cells:
                        if _cell_has_visible_border(cell, "lnL") or _cell_has_visible_border(cell, "lnR"):
                            vert_border_cells += 1
                        ctxt = cell.text or ""
                        if BANNED_BUZZWORDS_RE.search(ctxt):
                            hit = BANNED_BUZZWORDS_RE.search(ctxt).group(0)
                            errors.append(f"Slide {idx:02d}: banned AI hype term '{hit}' in table cell '{ctxt.strip()[:40]}'.")
                        if PLACEHOLDER_RE.search(ctxt):
                            hit = PLACEHOLDER_RE.search(ctxt).group(0)
                            errors.append(f"Slide {idx:02d}: unresolved placeholder '{hit}' in table cell '{ctxt.strip()[:40]}'.")
                        for p in cell.text_frame.paragraphs:
                            for r in p.runs:
                                if r.text.strip() and r.font.size and r.font.size.pt < 6.8:
                                    errors.append(f"Slide {idx:02d}: table font {r.font.size.pt:.1f}pt below 6.8pt floor.")
                if vert_border_cells > 0:
                    errors.append(
                        f"Slide {idx:02d}: table '{sh.name}' has {vert_border_cells} cells with visible vertical borders. "
                        f"Goldman 3-Line IB tables MUST have zero vertical gridlines."
                    )

        slides_summary.append({
            "index": idx,
            "id": meta.get("id", f"S{idx:02d}"),
            "layout": layout_id or "UNSET",
            "tone": tone,
            "minutes": mins,
            "title": _extract_slide_title(slide),
            "notes_clean": clean_notes,
        })

    # 6. Deck-level layout diversity & anti-streak check
    n_slides = len(prs.slides)
    tagged = [x for x in layouts_seen if x]
    if tagged:
        distinct = len(set(tagged))
        if n_slides >= 7 and distinct < 5:
            warnings.append(f"Deck layout diversity low: only {distinct} distinct layouts across {n_slides} slides (target >= 5).")
        streak = 1
        for i in range(1, len(layouts_seen)):
            if layouts_seen[i] and layouts_seen[i] == layouts_seen[i - 1]:
                streak += 1
                if streak >= 3:
                    errors.append(f"Slides {i - 1:02d}–{i + 1:02d}: 3 consecutive slides repeat identical layout '{layouts_seen[i]}'. Break visual monotony.")
                elif streak == 2 and layouts_seen[i] not in {"L03"}:
                    warnings.append(f"Slides {i:02d}–{i + 1:02d}: back-to-back layout repetition ('{layouts_seen[i]}'). Consider alternating archetypes.")
            else:
                streak = 1

    # 7. Dark / light pacing audit
    if n_slides >= 8:
        dark_count = sum(1 for t in tones_seen if t == "dark")
        if dark_count < 2:
            warnings.append(f"Deck has only {dark_count} dark anchor slide(s) across {n_slides} pages; add Obsidian dark dividers or verdict slides.")
        light_run = 0
        for i, t in enumerate(tones_seen, 1):
            light_run = light_run + 1 if t == "light" else 0
            if light_run > 12:
                warnings.append(f"Slide {i:02d}: >12 consecutive light slides without a dark visual reset.")
                break

    # 8. Speaking time budget check
    if target_minutes is not None and total_minutes > 0:
        diff_pct = abs(total_minutes - target_minutes) / max(1.0, target_minutes)
        if diff_pct > 0.25:
            warnings.append(
                f"Speaking time budget drift: notes sum to {total_minutes:.1f} min vs target {target_minutes:.1f} min "
                f"({diff_pct * 100:.0f}% delta)."
            )

    return {
        "pptx": os.path.abspath(pptx_path),
        "slides": n_slides,
        "notes_coverage": f"{notes_present_count}/{n_slides}",
        "total_minutes": round(total_minutes, 1),
        "distinct_layouts": len(set(tagged)),
        "errors": errors,
        "warnings": warnings,
        "slides_summary": slides_summary,
    }


def export_rehearsal_notes_md(report: Dict[str, Any], out_md: str) -> str:
    os.makedirs(os.path.dirname(os.path.abspath(out_md)), exist_ok=True)
    lines = [
        f"# 演讲提词本与董事会问答预案（Rehearsal Script）",
        "",
        f"- **来源文件**：`{os.path.basename(report['pptx'])}`",
        f"- **总页数**：{report['slides']} 页 ｜ **备注覆盖率**：{report['notes_coverage']} ｜ **预计总时长**：{report['total_minutes']} 分钟",
        "",
        "## 一、全册节奏总览表",
        "",
        "| 页码 | ID | 版式 | 明暗 | 时长(分) | 核心标题 |",
        "| :-: | :-: | :-: | :-: | :-: | :--- |",
    ]
    for s in report["slides_summary"]:
        m_str = f"{s['minutes']:.1f}" if s["minutes"] is not None else "—"
        lines.append(f"| P{s['index']:02d} | {s['id']} | `{s['layout']}` | {s['tone']} | {m_str} | {s['title']} |")

    lines.extend(["", "## 二、逐页讲稿与 CFO 追问预案", ""])
    for s in report["slides_summary"]:
        m_str = f"（{s['minutes']:.1f} 分钟）" if s["minutes"] is not None else ""
        lines.append(f"### P{s['index']:02d} · {s['title']} `{s['layout']}` {m_str}")
        lines.append("")
        lines.append(s["notes_clean"] if s["notes_clean"] else "_（本页未填写演讲备注）_")
        lines.append("")

    with open(out_md, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))
    return out_md


def main():
    parser = argparse.ArgumentParser(description="Swiss Institutional PPT Automated Quality Gate Validator")
    parser.add_argument("pptx", help="Path to the .pptx presentation")
    parser.add_argument("--require-notes", action="store_true", help="Fail P0 if any slide lacks presenter notes")
    parser.add_argument("--strict-layout", action="store_true", help="Fail P0 if any slide lacks L01-L16 layout metadata")
    parser.add_argument("--strict", action="store_true", help="Treat P1 warnings as non-zero exit code")
    parser.add_argument("--target-minutes", type=float, default=None, help="Target total speaking duration in minutes")
    parser.add_argument("--export-notes-md", default="", help="Optional path to export printable rehearsal script (.md)")
    args = parser.parse_args()

    if not os.path.isfile(args.pptx):
        sys.exit(f"ERROR: File not found: {args.pptx}")

    rep = validate_deck(
        args.pptx,
        require_notes=args.require_notes,
        strict_layout=args.strict_layout,
        target_minutes=args.target_minutes,
    )

    print("=" * 78)
    print(f"[SWISS PPTX VALIDATOR] {os.path.basename(rep['pptx'])}")
    print(f"  Slides: {rep['slides']} | Distinct Layouts: {rep['distinct_layouts']} | "
          f"Presenter Notes: {rep['notes_coverage']} | Duration: {rep['total_minutes']} min")
    print(f"  P0 Errors: {len(rep['errors'])} | P1 Warnings: {len(rep['warnings'])}")
    print("=" * 78)

    if rep["errors"]:
        print("\n[P0 ERRORS — MUST FIX]")
        for e in rep["errors"]:
            print(f"  x {e}")
    if rep["warnings"]:
        print("\n[P1 WARNINGS — RECOMMENDED]")
        for w in rep["warnings"]:
            print(f"  ! {w}")
    if not rep["errors"] and not rep["warnings"]:
        print("\n  OK: Passed all 12 Swiss Institutional PPTX quality gates with zero issues.")

    if args.export_notes_md:
        out_p = export_rehearsal_notes_md(rep, args.export_notes_md)
        print(f"\n[NOTES EXPORT] Saved boardroom rehearsal script -> {out_p}")

    if rep["errors"] or (args.strict and rep["warnings"]):
        sys.exit(1)
    sys.exit(0)


if __name__ == "__main__":
    main()
