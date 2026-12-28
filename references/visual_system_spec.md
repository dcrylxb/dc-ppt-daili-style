# Direction B Visual System Specification (JLL × Savills × Goldman Sachs)

## 1. Core Aesthetic Philosophy

This system models **international institutional real estate research and investment banking presentations** (JLL, Savills, Cushman & Wakefield, Goldman Sachs). Its visual authority comes from **radical clarity, mathematical Swiss grid alignment, sharp 90-degree architectural geometry, and strict color restraint** — never decorative clutter.

### Strict Anti-Patterns (NEVER DO)
1. **NO SaaS Rounded Card Soup**: Never wrap charts, bullets, or KPI blocks in gray-bordered rounded rectangles (`rounded=True`). Use whitespace and `0.5pt–0.75pt` hairlines as the structural container.
2. **NO Pill-Badge Clutter**: Never scatter colorful pill badges across every sub-heading. Use clean uppercase/numbered typographic kickers (`01 / ...`) or single ultra-thin accent bars.
3. **NO Double Framing on Charts**: Never place a white Matplotlib PNG inside a gray-bordered box. Charts MUST use `#FFFFFF` canvas so they blend invisibly into `#FFFFFF` slides.
4. **NO Vertical Table Gridlines**: Standard Excel/Word grids feel amateur. All data tables MUST use the **Goldman Sachs 3-Line Investment Banking Table** style (top `1.5pt` navy rule, header `0.85pt` navy rule, subtle `0.5pt` `#DCE2EA` horizontal row dividers, bottom `1.25pt` navy rule, **zero vertical borders**).
5. **NO Bloated Fixed Bottom Conclusion Bar**: Never sacrifice 12% of vertical slide height to a repetitive gray boxed footer bar (`◎ 核心结论 | ...`). Put the governing conclusion directly in the **Action Headline** (top) and reserve the bottom `0.40"` strictly for a `7.8pt` muted source/methodology footnote.
6. **NO Multi-Color Rainbow Clashing**: Strictly obey the **60-30-10 rule**: ≥65% gallery white, ~28% Obsidian Navy & cool slate, and **≤7% Editorial Crimson** reserved strictly for warnings, negative metrics, thresholds, or the single most critical callout on the page.
7. **NO AI Hype Buzzwords**: Ban words like `铁律`, `降维`, `王牌`, `杀手锏`, `生死线`, `暴雷`, `穿仓`, `★`, `核心导读：`, or internal prompting artifacts (`世联行` etc.).

---

## 2. Color Tokens (Exact Hex & Usage)

| Token | Hex | RGB | Strict Role & Quota |
| :--- | :--- | :--- | :--- |
| `BG_WHITE` | `#FFFFFF` | `(255, 255, 255)` | Primary content slide & chart canvas (≥65% area) |
| `BG_TINT` | `#F5F7FA` | `(245, 247, 250)` | Highlighted table row, left-bar verdict fill (ZERO outer border) |
| `NAVY` | `#0E1E36` | `(14, 30, 54)` | Primary ink: action titles, table headers, dominant bars, Cover/Divider/Verdict dark canvas |
| `NAVY_CARD` | `#162945` | `(22, 41, 69)` | Raised dark panel surface on Obsidian Navy dark slides |
| `NAVY_RULE` | `#283E5E` | `(40, 62, 94)` | Hairlines on dark Navy slides |
| `STEEL` | `#34547A` | `(52, 84, 122)` | Secondary chart series, sub-kickers, secondary architectural blocks |
| `MIDBLUE` | `#5B7C9F` | `(91, 124, 159)` | Tertiary cool chart series |
| `SLATE_LIGHT` | `#94A3B8` | `(148, 163, 184)` | Baseline/neutral chart bars, directional arrows |
| `INK_BODY` | `#334155` | `(51, 65, 85)` | Primary body copy (never pure `#000000`) |
| `INK_MUTED` | `#64748B` | `(100, 116, 139)` | Kickers, axis ticks, captions, footnotes |
| `RULE_LIGHT` | `#DCE2EA` | `(220, 226, 234)` | `0.5pt–0.65pt` Swiss horizontal/vertical structural hairlines |
| `CRIMSON` | `#B92B27` | `(185, 43, 39)` | **Primary Single Accent (≤7%)**: top-left micro-bar, negative/warning KPIs, dashed thresholds |
| `CRIMSON_LIGHT` | `#E05A52` | `(224, 90, 82)` | High-contrast coral crimson strictly for negative hero numerals on Dark Navy slides |
| `CHAMPAGNE` | `#D6B278` | `(214, 178, 120)` | Restrained executive gold strictly on Dark Navy Cover / Summary Tower / Final Verdict winning column |
| `EMERALD` | `#1B5E53` | `(27, 94, 83)` | Semantic positive ONLY in multi-tier visual scorecards, compliance gates, or building zoning |
| `BRONZE` | `#A8763E` | `(168, 118, 62)` | Semantic secondary ONLY in multi-tier visual scorecards, compliance gates, or building zoning |

---

## 3. Swiss 16:9 Grid & Coordinate System

- **Canvas Size**: `13.333" × 7.500"` (16:9 widescreen)
- **Horizontal Margins**: `MARGIN_L = 0.65"`, `MARGIN_R = 0.65"`, `CONTENT_W = 12.033"`
- **Header Zone (`y = 0.34"` to `1.22"`)**:
  - Top-left crimson micro-bar: `x = 0.65", y = 0.42", w = 0.36", h = 0.06"` (`#B92B27`)
  - Kicker text: `x = 1.13", y = 0.34"`, `9.2pt`, `#64748B` (e.g., `03 / 投资价值反推 · 财务回报实测`)
  - Top-right quiet wordmark: `x = 8.88", w = 3.80"`, right-aligned, `8.8pt`, `#64748B` (e.g., `项目名 ｜ 研究报告`) — **ZERO top-right page numbers or bulky logo boxes**
  - Main Action Title: `x = 0.65", y = 0.66", h = 0.48"`, **`19.5–20.5pt Bold`**, `#0E1E36` — **MUST fit cleanly on 1 single line** (keep ≤ 36 Chinese chars!)
  - Top Hairline Divider: `y = 1.22"`, full `CONTENT_W`, `0.6pt`, `#DCE2EA`
- **Main Visual Stage (`y = 1.38"` to `6.82"` — `5.44"` vertical gallery height)**:
  - Column gaps: `0.28"–0.34"` between major zones (`Left Chart / Right Table` or multi-column spreads).
- **Footnote Zone (`y = 6.96"` to `7.30"`)**:
  - Bottom Hairline: `y = 6.96"`, `0.5pt`, `#DCE2EA`
  - Source/Methodology Footnote: `y = 7.03"`, `7.8pt`, `#64748B`

---

## 4. Typography & Width-Aware Anti-Wrapping Discipline

- **Font Family**: `Microsoft YaHei` (universal crisp Chinese rendering across Windows PowerPoint & WPS Office).
- **Hierarchy**:
  - Cover Title: `32pt Bold` | Divider Title: `30pt Bold` (`64pt` chapter numeral)
  - Slide Action Title: `19.5–20.5pt Bold` (single line strictly enforced)
  - Open Hero KPI Numerals: `18–27pt Bold` (dynamically width-fitted via visual character count so **NO KPI number EVER wraps onto 2 lines!**)
  - Chart / Table Sub-headers: `11.5pt Bold` (`#0E1E36`)
  - Body Copy & Insights: `8.8–9.5pt Regular`, line spacing `1.26–1.36`
  - Table Body: `7.9–8.8pt`, right-align ALL numeric/percentage/currency columns; left-align text columns
  - Captions & Footnotes: `7.8–8.4pt` (`#64748B`)
- **Explicit Line-Break Rule in Tight Cells**: Whenever a narrow numeric table cell carries two paired values (e.g. self-managed vs managed), ALWAYS insert an explicit `\n` (`"自+0.65%\n托-0.02%"`) rather than letting PowerPoint auto-wrap after a minus sign (`"- \n 0.02%"`).
