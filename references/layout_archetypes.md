# 10 De-Tablified Institutional Layout Archetypes & Visual Rhythm Guide

**Golden Rule of Pacing**: Never use the exact same slide template twice in a row. Alternate between data-heavy spreads, visual infographics, architectural/photo spreads, and dark Obsidian Navy anchor slides to maintain executive attention across 30–70+ page decks.

---

## Visual Archetype Catalog

| # | Archetype | Function in `swiss_ppt_kit.py` | Best Used For | Key Visual Signature |
| :-: | :--- | :--- | :--- | :--- |
| **01** | **Asymmetric Split Cover** | `add_swiss_cover` | Deck cover (`P01`) | Left `#0E1E36` editorial + crimson accent strip + 4 hairline metrics; Right full-bleed 90° architectural photo |
| **02** | **2×3 Swiss Editorial TOC** | `add_swiss_toc` | Table of contents (`P02`) | Unboxed 2×3 grid with `1.5pt` top rules, `26pt` chapter numerals, bottom left-crimson governing verdict |
| **03** | **Obsidian Navy Divider** | `add_swiss_divider` | Chapter openers | Deep `#0E1E36` canvas, `64pt` crimson numeral, 4 vertical hairline-separated chapter pillars (zero cards) |
| **04** | **North Star Flagship Data Spread** | `add_open_kpi_strip` + `add_seamless_chart` + `add_ib_table` + `add_editorial_verdict` | Financial returns, market breakdowns, sensitivity analysis (`S04 / S10 / S15 / S17`) | Top 3–4 giant unboxed numerals separated by `0.65pt` vertical hairlines → Bottom Left seamless chart + Bottom Right 3-line IB table + left-crimson verdict |
| **05** | **Unboxed Hairline Column Summary** | 4-column (`S07`) or 2×2 quad (`S12`) or 3-tier (`S33`) | Section takeaways, 3-tier market segmentation, 4-mode comparison (`S24`) | `2.0pt` colored top bars + large hero values + hairline-separated bullets — **zero enclosing boxes** |
| **06** | **Native Vector Visual Scorecard** | `add_visual_scorecard` | Multi-entity evaluation matrices (6–12 items: format selection, competitor scoring, site selection, `S50`) | Grouped vertical left color rails (Emerald/Bronze/Crimson) + **drawn 5-dot geometric ratings (`●●●●○`)** + **proportional horizontal mini-bars** + sharp status tags + right 3-point hairline synthesis |
| **07** | **Native Vector Architectural Elevation / Cutaway** | `add_elevation_diagram` | Multi-building zoning, floor-by-floor stacking, commercial mix (`S53`) | Proportional floor-scale axis (`1F–15F`) + color-coded stacked floor bands + lock/isolation markers + continuous street/basement foundation strips + directional axis |
| **08** | **Compliance Gate Checklist** | `add_compliance_gates` | Regulatory/licensing checklists, technical hardware audits (5–8 criteria, `S32`) | Alternating hairline strips with `0.055"` left semantic rail + bold index `01–07` + crisp right-aligned status tag (`原生达标 / 前置把关 / 待核增容 / 硬件否决`) |
| **09** | **Waterfall Bridge + Dark Navy Summary Tower** | `add_seamless_chart` (waterfall) + `add_navy_summary_tower` | Cashflow bridges, P&L waterfalls, capex-to-value rollups (`S60`) | Left 64% seamless waterfall chart + 3-year pacing strip; Right 33% solid `#0E1E36` full-height executive ledger with champagne gold total & off-balance-sheet callout |
| **10** | **Dark Obsidian 3-Column Boardroom Verdict** | `add_dark_verdict_columns` | Final strategic option comparison & board resolution (`S63`) | Full `#0E1E36` canvas, 3 raised `#162945` columns, giant coral-crimson loss figures vs champagne-gold framed winning option + bottom champagne-gold authorization bar |

### Additional High-Impact Combinations
- **Magazine Sharp-Corner Photo Gallery** (`add_editorial_photo`): 3×2 grid of real in-operation benchmark photos on left + 3-point unboxed engineering spec on right (`S27`), OR full-height right hero photo beside KPI strip + 3-line table (`S30`, `S46`). All images MUST be pre-cropped cleanly via `ImageOps.fit` to exact container aspect ratio — ZERO stretching, ZERO rounded corners!
- **Connected Multi-Stage Progression Stepper** (`S42`, `S45`, `S58`): 3 or 4 equal columns linked by crisp `→` arrows, top solid Navy/Crimson header bars, open hairline-separated milestones, and bottom tinted stop-loss/checkpoint gates (`30 / 60 / 90 天检查阀`).
- **50/50 Twin Goldman Spec Tables** (`S40`): Two symmetric 3-line IB tables side by side with aligned row heights for clean apples-to-apples track comparison.
- **Native Vector Proportional Budget/Split Bar** (`S55`): Flush horizontal colored segments drawn directly as native rectangles (never embed tiny narrow Matplotlib single-bar PNGs that clip text).

---

## De-Tablification Decision Tree (Before Drawing Any Table!)

Ask before creating a table:
1. **Does it describe physical spaces, floors, or buildings?** → Draw an **Architectural Elevation Cutaway** (Archetype 07), NOT a table!
2. **Does it evaluate 6–12 items across Demand / Fit / Payback / Verdict?** → Draw a **Visual Dot-Scorecard + Mini-Bar Matrix** (Archetype 06), NOT a dense text table!
3. **Does it check 5–8 Pass/Fail or Pending legal/hardware requirements?** → Draw a **Compliance Gate Checklist** (Archetype 08), NOT a bordered table!
4. **Does it compare 3–4 strategic paths or business models?** → Use **3 or 4 Open Unboxed Hairline Columns** (Archetype 05) or **Dark 3-Column Verdict** (Archetype 10)!
5. **Does it show cumulative financial additions/subtractions?** → Draw a **Financial Waterfall Bridge + Dark Summary Tower** (Archetype 09)!
6. **Is it genuinely a financial/benchmark numeric ledger (3–8 rows)?** → Use **`add_ib_table`** (True 3-Line Goldman Table with right-aligned tabular numerals, max 1–2 subtle highlighted rows, crimson reserved strictly for critical variances).
