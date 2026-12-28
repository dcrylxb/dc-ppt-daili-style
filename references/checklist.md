# Battle-Tested P0 / P1 / P2 Quality Checklist

Every failure mode below was caught and fixed during real 60+ slide commercial real estate & investment committee PPTX production. Run `scripts/validate_pptx_deck.py` AND `scripts/wps_export_audit.py` on every build.

---

## 🔴 P0 · Zero-Tolerance Defects (Must Be 0 Before Delivery)

### P0-1. Financial & Arithmetic Integrity (Verify Before Writing Slide Code)
- **Failure**: Presenting net yield using overly harsh non-market assumptions (e.g., deducting full-year property fee from landlord when tenants pay property fee during occupancy), unequal refurbishment costs across benchmark comps, or table subtotals off by `1` due to rounding (`3,779` vs `3,780`).
- **Fix**: Run a standalone Python audit script BEFORE rendering charts or slides. Verify:
  1. Gross Yield (`月租 × 出租率 × 12 / 总投入`) vs Self-Managed Net Yield vs Managed Net Yield vs Land-Term IRR (0% residual & 50% residual);
  2. Equal-footing comparison across all benchmark assets;
  3. Exact row & column sums across every cashflow waterfall and residual asset table.

### P0-2. Zero SaaS Rounded Rectangles & Zero Vertical Table Gridlines
- **Failure**: Rounded boxes (`MSO_SHAPE.ROUNDED_RECTANGLE`) or default PowerPoint vertical table borders sneaking into the deck.
- **Fix**: Strictly use `MSO_SHAPE.RECTANGLE` and `sk.add_ib_table()` (which forces `a:lnL` and `a:lnR` to `<a:noFill/>`). Verified automatically by `validate_pptx_deck.py`.

### P0-3. Zero Banned AI Buzzwords & Zero Unresolved Placeholders
- **Failure**: Hype terms (`铁律`, `降维`, `王牌`, `杀手锏`, `生死线`, `暴雷`, `穿仓`, `★`, `核心导读`) or internal prompt artifacts (`世联行`, `[必填]`, `TODO`, `XXX万`) leaking into boardroom slides.
- **Fix**: Caught automatically across ALL textboxes and table cells by `validate_pptx_deck.py`.

### P0-4. Zero Canvas Boundary Overflows & Zero Footnote Collisions
- **Failure**: Table bottom row or lower card edge extending past `y = 6.94"` into the bottom footnote hairline (`y = 6.96"`), or a shape clipping past `x = 13.333"` / `y = 7.500"`.
- **Fix**: Keep all light body slide content inside `y ∈ [1.36", 6.84"]`. Fix ladder for vertical overflow:
  - **`<= 0.15"` over**: Tighten gap between KPI strip and main stage (`y=2.42"` instead of `2.52"`).
  - **`0.15"–0.35"` over**: Reduce table/chart height slightly (`0.20"–0.30"`) or reduce table `font_size` by `0.3pt` (never below `7.8pt`).
  - **`> 0.35"` over**: Split into two focused slides or switch from table (`L04`) to compact visual scorecard (`L07`).

### P0-5. Zero Orphan Minus-Sign Wraps & Zero KPI Numeral Wraps
- **Failure**: Narrow paired-value cells wrapping `"托-0.02%"` into `"托-\n0.02%"`, or giant KPI numerals wrapping into the subtitle below.
- **Fix**:
  - Always insert explicit `\n` inside paired numeric cells (`"自+0.65%\n托-0.02%"`);
  - Always use `sk.add_open_kpi_strip()` which auto-scales font size (`13.5–27.0pt`) by visual CJK/ASCII width against available column width.

### P0-6. Dark-Slide Contrast Safety
- **Failure**: Printing dark `#B92B27` Crimson text directly on dark `#162945` Navy cards — virtually unreadable on conference projectors.
- **Fix**: On Dark Navy slides (`L01`, `L03`, `L15`, `L16`), ALWAYS use `sk.CRIMSON_LIGHT` (`#E05A52`) for alert/loss numerals and `sk.CHAMPAGNE` (`#D6B278`) for positive highlights. Verified mathematically by `swiss_theme.py` WCAG audit.

---

## 🟡 P1 · Editorial Rhythm & Chart Discipline

### P1-1. Single-Line Action Title Discipline
- Keep Action Titles `<= 36` visual Chinese characters (`19.0–20.5pt Bold`) so they NEVER wrap onto 2 lines and collide with the `y = 1.22"` header hairline.

### P1-2. Seamless Chart Pre-Inspection (Before PPTX Assembly)
- Every Matplotlib chart MUST use `sc.set_theme(...)` so its background matches the slide paper (`#FFFFFF` or `#FAF8F4` for `knight-bronze`).
- Omit redundant internal titles on single-panel charts (render titles cleanly via `sk.add_seamless_chart(..., title=...)`).
- Inspect `build_chart_contact_sheet()` BEFORE building the PPTX to catch legend/reference-line collisions (`bbox_to_anchor` conflicts, overlapping bar value labels).

### P1-3. De-Tablification & Anti-Streak Pacing
- Never run 3 consecutive slides with the same `Lxx` layout ID.
- Never place >12 consecutive light slides without a dark Obsidian anchor (`L03` Divider or `L15` Verdict).
- Replace spatial tables with `L08`, 6–12 option comparisons with `L07`, and 5–8 legal/hardware checks with `L09`.

### P1-4. Sharp 90° Photography (`ImageOps.fit`)
- Never stretch photos to fit mismatched rectangles; always use `sk.add_editorial_photo()` which auto-crops cleanly to container aspect ratio with zero borders/shadows/rounding.

---

## 🟢 P2 · Boardroom Polish & Rehearsal Readiness

- [ ] Every slide carries structured native PowerPoint Presenter View notes (`purpose`, `talking_points`, `transition`, `minutes`, `qna_defense`).
- [ ] Speaking duration sums within ±20% of the scheduled board meeting slot (`--target-minutes`).
- [ ] `validate_pptx_deck.py` exits `0` with `0` P0 errors.
- [ ] `wps_export_audit.py` exported `1600×900` contact sheets and every single slide passed multi-modal visual inspection (with targeted `--slides` re-verification after any polish edit).
