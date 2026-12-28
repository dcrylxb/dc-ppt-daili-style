# Locked 16-Layout Registry (`L01–L16`) & Pacing Contract

Every slide generated under `swiss-institutional-ppt` MUST map to one of the **16 registered layouts (`L01–L16`)** and be tagged via `sk.add_swiss_slide(..., layout_id="Lxx")` or `sk.tag_slide_layout(slide, "Lxx")`.

This guarantees mathematical grid consistency, prevents layout bloat, and lets `scripts/validate_pptx_deck.py` verify diversity and catch monotonous back-to-back layouts automatically.

---

## Complete Registered Layout Catalog (`L01–L16`)

| ID | Layout Name | Default Tone | Primary Builder (`swiss_ppt_kit.py`) | Max Copy Budget & Use Case |
| :-: | :--- | :-: | :--- | :--- |
| **`L01`** | Asymmetric Split Dark Cover | Dark | `add_swiss_cover()` | Cover (`S01`): 3-line title + 4 bottom hairline KPIs + right full-bleed photo |
| **`L02`** | Swiss 2×3 Editorial TOC | Light | `add_swiss_toc()` | TOC (`S02`): 6 chapters in unboxed 2×3 top-rule grid + bottom governing verdict |
| **`L03`** | Obsidian Dark Chapter Divider | Dark | `add_swiss_divider()` | Chapter openers: `64pt` accent numeral + 4 hairline-separated pillars |
| **`L04`** | North Star Flagship Data Spread | Light | `add_open_kpi_strip` + `add_seamless_chart` + `add_ib_table` + `add_editorial_verdict` | Flagship market/financial analysis: top 3–4 KPIs, bottom-left chart, bottom-right 3-line IB table + verdict |
| **`L05`** | Twin Data Spread (Charts or 50/50 IB Tables) | Light | 2× `add_seamless_chart` or 2× `add_ib_table` | Direct apples-to-apples comparison (e.g., Track A vs Track B, Submarket A vs B) |
| **`L06`** | Unboxed Hairline Multi-Column / Quadrant | Light | 3-tier / 4-column / 2×2 open hairline grid | Chapter takeaways, 3-tier segmentation, 4 business-model camps (zero enclosing cards!) |
| **`L07`** | Native Vector 5-Dot Visual Scorecard | Light | `add_visual_scorecard()` + `add_editorial_notes_stack` | Evaluate 6–12 formats, sites, or competitors across Demand / Fit / Payback / Verdict |
| **`L08`** | Multi-Tower Architectural Elevation Cutaway | Light | `add_elevation_diagram()` | Spatial zoning, multi-building floor stacking, commercial podium + basement garage |
| **`L09`** | Compliance & Technical Gate Checklist | Light | `add_compliance_gates()` | 5–8 legal, licensing, fire-safety, or MEP/hardware gate checks (`Pass / Pending / Veto`) |
| **`L10`** | Waterfall Bridge + Dark Summary Tower | Light+Dark | `plot_waterfall_bridge()` + `add_navy_summary_tower()` | Multi-year cashflow bridge, P&L buildup, CapEx-to-value ledger with off-balance-sheet notes |
| **`L11`** | Magazine Sharp-Corner Photo Gallery + Spec | Light | 2×2 or 3×2 `add_editorial_photo()` + right hairline spec | Real in-operation benchmark comps, field visit evidence, interior standards |
| **`L12`** | Editorial KPI/Table + Full-Height Hero Visual | Light | Left KPI/3-line table + right full-height `add_editorial_photo()` | Spatial upgrades, storefront facelift, anchor tenant showcases |
| **`L13`** | Connected Multi-Stage Roadmap / Stop-Loss Stepper | Light | `add_stage_stepper()` | 3- or 4-phase execution plan (`D1–D30`, `D31–D90`, `D91–D365`) with explicit stop-loss gates |
| **`L14`** | Proportional Vector Allocation Bar + Notes | Light | `add_proportional_split_bar()` + `add_editorial_notes_stack` | Budget split, CapEx allocation, unit-mix ratio (never use cramped tiny Matplotlib bar strips) |
| **`L15`** | Dark Obsidian 3-Column Boardroom Verdict | Dark | `add_dark_verdict_columns()` | Executive decision comparison (Do Nothing vs Discount vs Recommended Plan) + authorization bar |
| **`L16`** | Obsidian Dark Executive Closing | Dark | `add_swiss_closing()` | Closing slide with subtle accent bar, report subtitle, and Q&A footer |

---

## Pacing & Anti-Repetition Rules (Enforced by `validate_pptx_deck.py`)

1. **Zero 3-Peat Streaks (P0 Error)**: Never place 3 consecutive slides with the same `Lxx` ID.
2. **Avoid Back-to-Back Body Repeats (P1 Warning)**: Alternate between data spreads (`L04`/`L05`), vector infographics (`L07`/`L08`/`L09`/`L13`/`L14`), photography (`L11`/`L12`), and dark anchors (`L03`/`L10`/`L15`).
3. **Minimum Diversity**: Any deck with `>= 7` slides should use at least **5 distinct registered layouts**.
4. **Dark / Light Executive Rhythm**: Decks with `>= 8` slides must include at least 2 dark anchor slides (`L01`, `L03`, `L15`, `L16`) and never exceed 12 consecutive light slides without a dark visual reset.
