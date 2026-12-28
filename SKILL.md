---
name: swiss-institutional-ppt
description: >-
  Build boardroom-grade, 100% editable commercial real estate, asset management,
  and financial research PowerPoint presentations in Direction B Swiss Institutional
  style (inspired by JLL, Savills, and Goldman Sachs). Use whenever the user asks to
  design, rebuild, or upgrade a market research report, pitch deck, investment memo,
  or real estate strategy PPT with Swiss institutional minimalism, JLL/Savills/Goldman
  3-line financial tables, de-tablified native vector infographics (building elevations,
  dot-scorecard matrices, compliance gates, waterfall bridges), seamless pure-white
  300-DPI charts, and mandatory WPS Office slide-by-slide visual QA.
---

# Swiss Institutional PPT System (Direction B · JLL × Savills × Goldman Sachs)

Produce publication-clean, 100% editable native PowerPoint decks modeled on international commercial real estate & investment banking research reports.

> **Core Principle**: Visual authority comes from **pure white whitespace (`#FFFFFF`), Obsidian Navy (`#0E1E36`), restrained Editorial Crimson (`#B92B27`, ≤7% area), `0.5pt` Swiss hairlines, Goldman 3-line tables (zero vertical borders), and native vector infographics** — NEVER rounded SaaS cards, colorful pill clutter, double-framed charts, or repetitive bottom gray conclusion bars.

---

## Reference Library (Read On-Demand)

- **Color tokens, 16:9 grid, typography & anti-patterns**: [visual_system_spec.md](./references/visual_system_spec.md)
- **10 de-tablified slide archetypes & pacing rhythm**: [layout_archetypes.md](./references/layout_archetypes.md)
- **Pure-white 300-DPI Matplotlib chart styling & anti-overlap rules**: [chart_style_guide.md](./references/chart_style_guide.md)
- **Visual north-star benchmarks (`resources/`)**:
  - [ref_direction_b_northstar.jpg](./resources/ref_direction_b_northstar.jpg) (Direction B aesthetic north star)
  - [ref_s15_kpi_table_chart.png](./resources/ref_s15_kpi_table_chart.png) (Open KPI strip + dual subplots + 3-line IB table + left-bar verdict)
  - [ref_s50_vector_scorecard.png](./resources/ref_s50_vector_scorecard.png) (Native vector 5-dot scorecard + horizontal mini-bars)
  - [ref_s53_vector_elevation.png](./resources/ref_s53_vector_elevation.png) (Native vector multi-building architectural floor cutaway)
  - [ref_s60_waterfall_navy_tower.png](./resources/ref_s60_waterfall_navy_tower.png) (Cashflow waterfall bridge + Obsidian Navy summary tower)
  - [ref_s63_dark_verdict.png](./resources/ref_s63_dark_verdict.png) (Obsidian Navy 3-column boardroom final verdict)

---

## Reusable Production Toolkit (`scripts/`)

Import directly from `<skill_dir>/scripts` in any project build script:

1. **[swiss_ppt_kit.py](./scripts/swiss_ppt_kit.py)** — Project-agnostic 100% native editable vector PowerPoint engine:
   - Structure: `new_swiss_prs`, `add_swiss_slide`, `add_swiss_cover`, `add_swiss_toc`, `add_swiss_divider`, `add_swiss_closing`, `add_swiss_header`, `add_swiss_footnote`
   - Data & Editorial: `add_open_kpi_strip` (width-aware anti-wrapping), `add_ib_table` (3-line Goldman table, zero vertical lines), `add_editorial_verdict`, `add_editorial_notes_stack`, `add_seamless_chart`, `add_editorial_photo` (auto aspect-ratio center-crop, sharp 90° edges), `add_proportional_split_bar`
   - De-Tablified Infographics: `add_visual_scorecard` (5-dot ratings + horizontal mini-bars), `add_elevation_diagram` (multi-tower floor cutaway), `add_compliance_gates` (status gate checklist), `add_navy_summary_tower`, `add_dark_verdict_columns`
2. **[swiss_chart_kit.py](./scripts/swiss_chart_kit.py)** — Seamless `#FFFFFF` 300-DPI Matplotlib chart primitives (`swiss_ax`, `save_fig`, `plot_waterfall_bridge`, `plot_horizontal_range_ruler`, `build_chart_contact_sheet`).
3. **[wps_export_audit.py](./scripts/wps_export_audit.py)** — CLI tool for automated XML text auditing + WPS Office COM `1600×900` PNG export + `2×3` contact-sheet stitching.

---

## Mandatory 4-Stage Execution Workflow

### Stage 1 — Audit Numbers & Map De-Tablified Archetypes
1. **Verify financial & arithmetic integrity FIRST**: Cross-check all totals, ratios, IRRs, payback periods, and horizontal/vertical table sums in Python before laying out slides. Never publish unverified or single-sided harsh assumptions (e.g., always distinguish Gross Yield vs Net Yield vs Land-Term IRR, and apply identical cost/refurbishment assumptions across compared assets).
2. **Enforce pacing diversity**: Map every slide to one of the 10 archetypes in [layout_archetypes.md](./references/layout_archetypes.md) so **no two consecutive slides repeat the same layout**. Replace dense tables with `add_elevation_diagram` (spatial zoning), `add_visual_scorecard` (6–12 option evaluations), `add_compliance_gates` (5–8 legal/technical checks), or `add_dark_verdict_columns` (executive decisions).

### Stage 2 — Generate & Visually Inspect Seamless 300-DPI Charts
1. Render all charts using [swiss_chart_kit.py](./scripts/swiss_chart_kit.py) on pure `#FFFFFF` canvas matching Direction B hex colors (`#0E1E36`, `#34547A`, `#94A3B8`, `#B92B27`).
2. Omit single-panel internal Matplotlib titles (render titles natively in PowerPoint via `add_seamless_chart(..., title=...)`).
3. Stitch all charts via `build_chart_contact_sheet()` and **inspect visually BEFORE building the PPTX**. Fix every legend/label collision immediately.

### Stage 3 — Build Native Editable PPTX
1. Build the deck cleanly in modular scripts importing [swiss_ppt_kit.py](./scripts/swiss_ppt_kit.py).
2. Enforce strict editorial rules on every slide:
   - Action Title fits on **1 single line** (≤36 Chinese characters) and states the governing conclusion.
   - Right-align all numeric columns in `add_ib_table`; use explicit `\n` inside paired numeric cells (e.g., `"自+0.65%\n托-0.02%"`) to prevent orphan minus-sign wrapping.
   - Use **Obsidian Navy (`#0E1E36`)** for Cover, Section Dividers, Summary Towers, Final Verdict, and Closing to create deliberate dark/light executive rhythm.
   - Zero AI hype buzzwords (`铁律 / 降维 / 王牌 / 杀手锏 / 生死线 / 暴雷 / 穿仓 / ★ / 核心导读`).

### Stage 4 — Mandatory WPS COM Visual QA Loop (NEVER SKIP)
1. Run the audit & export CLI:
   ```powershell
   python "<skill_dir>/scripts/wps_export_audit.py" "<path_to_deck.pptx>"
   ```
2. Visually inspect **ALL** generated `sheets/sheet_*.jpg` contact sheets checking specifically for:
   - Action Title wrapping onto 2 lines or colliding with the `y=1.22"` hairline;
   - KPI numerals wrapping into subtitles;
   - Table bottom rows colliding with the `y=6.96"` footnote hairline or orphan 1-character line wraps;
   - Chart labels touching bars/legends or dark-slide contrast issues (`CRIMSON_LIGHT #E05A52` required on `#162945` dark cards).
3. Fix every visual defect, re-build, re-export ONLY modified slides (`--slides 10,15,55,63`), and visually confirm each fixed `Sxx.png` before delivering to the user.
