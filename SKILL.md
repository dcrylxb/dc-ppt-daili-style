---
name: swiss-institutional-ppt
description: >-
  Build boardroom-grade, 100% editable commercial real estate, asset management,
  and financial research PowerPoint presentations (.pptx) in Direction B Swiss
  Institutional style (JLL × Savills × Goldman Sachs). Features 4 WCAG-verified
  institutional themes + brand-color generator, 16 locked de-tablified vector
  layouts (L01-L16), native PowerPoint Presenter View speaker notes + CFO Q&A
  defense, 12-gate automated cross-platform PPTX validator, seamless 300-DPI
  charts, and mandatory WPS/PowerPoint visual QA.
---

# Swiss Institutional PPT System (v2.0 · JLL × Savills × Goldman Sachs)

Build publication-grade, **100% native editable PowerPoint (`.pptx`)** presentations modeled on international commercial real estate research and investment banking memos.

> **Core Discipline**: Visual authority comes from **generous gallery whitespace, disciplined institutional contrast (`4 curated themes` + WCAG-verified custom brand generator), `0.5pt` Swiss hairlines, Goldman 3-line tables (zero vertical gridlines), 16 locked vector layouts (`L01–L16`), and native PowerPoint Presenter View scripts** — NEVER rounded SaaS cards, colorful pill clutter, double-framed charts, AI hype buzzwords, or unverified math.

---

## Reference Library (Progressive Disclosure — Read On-Demand)

| Topic | File | When to Read |
| :--- | :--- | :--- |
| **Color tokens, 16:9 grid & anti-patterns** | [references/visual_system_spec.md](./references/visual_system_spec.md) | Before designing any new deck |
| **4 Institutional Themes & Brand Color CLI** | [references/themes.md](./references/themes.md) | When choosing a preset or generating a client brand theme |
| **16 Locked Layouts (`L01–L16`) & Pacing** | [references/layout_lock.md](./references/layout_lock.md) | Before mapping the slide-by-slide blueprint |
| **De-Tablification Quick Decision Tree** | [references/layout_archetypes.md](./references/layout_archetypes.md) | Whenever converting dense tables into visual infographics |
| **300-DPI Seamless Chart Styling** | [references/chart_style_guide.md](./references/chart_style_guide.md) | Before writing Matplotlib chart code |
| **Presenter View Notes & CFO Q&A Defense** | [references/presenter_notes.md](./references/presenter_notes.md) | Before writing slide speaker scripts & rehearsal exports |
| **Architectural Photo & AI Render Rules** | [references/image_guidelines.md](./references/image_guidelines.md) | Whenever sourcing photos or generating space renders |
| **P0/P1/P2 Battle-Tested Checklist** | [references/checklist.md](./references/checklist.md) | Before running final QA & fixing layout/overflow defects |

**Visual North-Star Benchmarks (`resources/`)**:
- [ref_direction_b_northstar.jpg](./resources/ref_direction_b_northstar.jpg) (Direction B aesthetic north star)
- [ref_s15_kpi_table_chart.png](./resources/ref_s15_kpi_table_chart.png) (`L04` Open KPI + seamless chart + 3-line IB table + verdict)
- [ref_s50_vector_scorecard.png](./resources/ref_s50_vector_scorecard.png) (`L07` Native vector 5-dot scorecard + mini-bars)
- [ref_s53_vector_elevation.png](./resources/ref_s53_vector_elevation.png) (`L08` Native vector multi-tower building cutaway)
- [ref_s60_waterfall_navy_tower.png](./resources/ref_s60_waterfall_navy_tower.png) (`L10` Cashflow waterfall bridge + dark summary tower)
- [ref_s63_dark_verdict.png](./resources/ref_s63_dark_verdict.png) (`L15` Dark 3-column boardroom verdict)

---

## Production Toolkit (`scripts/`)

Import directly from `<skill_dir>/scripts`:

1. **[swiss_theme.py](./scripts/swiss_theme.py)** — 4 WCAG-verified institutional presets (`jll-crimson`, `cbre-emerald`, `knight-bronze`, `goldman-cobalt`) + CLI brand-color theme generator (`brand "#HEX" --out theme.json`).
2. **[swiss_ppt_kit.py](./scripts/swiss_ppt_kit.py)** — 100% native editable vector PPTX engine supporting `set_theme()`, `L01–L16` locked layout builders (`add_swiss_cover`, `add_swiss_toc`, `add_swiss_divider`, `add_open_kpi_strip`, `add_ib_table`, `add_visual_scorecard`, `add_elevation_diagram`, `add_compliance_gates`, `add_stage_stepper`, `add_navy_summary_tower`, `add_dark_verdict_columns`, `add_editorial_photo`, `add_proportional_split_bar`, `add_swiss_closing`), `tag_slide_layout()`, and `add_speaker_notes()`.
3. **[swiss_chart_kit.py](./scripts/swiss_chart_kit.py)** — Theme-synced 300-DPI seamless Matplotlib chart primitives (`set_theme`, `swiss_ax`, `save_fig`, `plot_waterfall_bridge`, `plot_horizontal_range_ruler`, `build_chart_contact_sheet`).
4. **[validate_pptx_deck.py](./scripts/validate_pptx_deck.py)** — Cross-platform 12-gate automated PPTX validator (zero Office dependency; works on Windows/macOS/Linux/CI) + printable rehearsal script exporter (`--export-notes-md`).
5. **[wps_export_audit.py](./scripts/wps_export_audit.py)** — Static audit + WPS Office / PowerPoint COM (Windows) or LibreOffice (macOS/Linux) `1600×900` real slide export + `2×3` QA contact-sheet builder.

---

## Mandatory 6-Step Execution Workflow

### Step 0 — Optional Upstream Skill Check (Read-Only)
If the skill folder is a git clone and the user starts a fresh major deck, optionally run `git fetch --dry-run` or check whether upstream updates exist. **NEVER auto-pull or overwrite local edits without asking the user first.**

### Step 1 — Structured 7-Question Intake & Slide Blueprint (Before Coding)
Skip questions the user already answered in their prompt; ask only missing high-leverage questions (use `ask_question` in Antigravity, `AskUserQuestion` in Claude Code, or clean numbered text in plain chat):
1. **Audience & Core Decision**: Board / Investment Committee / Client pitch / Research publication? What single decision must this deck win?
2. **Theme Preset or Client Brand Hex**: Default `jll-crimson`, or `cbre-emerald` / `knight-bronze` / `goldman-cobalt`, or a custom corporate `#HEX`?
3. **Target Slide Count & Speaking Slot**: e.g., 15 slides / 15 min, or 60-slide full research monograph?
4. **Source Material**: Existing Markdown report, Excel data tables, or raw notes?
5. **Financial Audit Scope**: Are there IRR, yield, payback, or cashflow tables requiring independent Python arithmetic cross-checks?
6. **Photography / Visual Assets**: Local project photos available, or generate clean zero-text architectural renders?
7. **Hard Constraints**: Confidentiality wordmark, banned words, mandatory approval clauses, or presenter notes / CFO Q&A requirements?

After intake, output a compact **Slide-by-Slide Blueprint & Pacing Table** (`Slide # | Layout ID L01–L16 | Tone Dark/Light | Minutes | Governing Action Title | Visual Component`) confirming:
- Every slide uses a registered `L01–L16` layout;
- **Zero 3-peat streaks** (and avoid back-to-back identical body spreads);
- Balanced dark/light executive rhythm (`L01`, `L03`, `L10`, `L15`, `L16`).

### Step 2 — Financial & Arithmetic Cross-Audit Gate (Mandatory for Numeric Decks)
Before writing any chart or slide code, run a standalone Python verification script checking:
- Gross yield vs self-managed net yield vs managed net yield vs land-term IRR;
- Equal-footing assumptions across all compared benchmarks;
- Exact horizontal/vertical sums across every waterfall and financial ledger (zero `±1` rounding drift).

### Step 3 — Generate & Visually Pre-Inspect Seamless 300-DPI Charts
1. Call `sk.set_theme(theme_ref, sync_charts=True)` (or `sc.set_theme(theme_ref)`) so chart canvas matches the slide background seamlessly.
2. Omit duplicate inner titles on single-panel charts (render titles cleanly via `sk.add_seamless_chart(..., title=...)`).
3. Stitch charts via `sc.build_chart_contact_sheet()` and inspect visually BEFORE building the PPTX. Fix every legend, tick, or bar-label collision immediately.

### Step 4 — Build Native Editable `.pptx` + Native Presenter Notes
1. Construct slides cleanly using `scripts/swiss_ppt_kit.py` with explicit `layout_id="Lxx"` on every slide.
2. Follow strict Swiss editorial hygiene:
   - Single-line Action Title (`<= 36` Chinese visual chars) stating the conclusion, not a topic label;
   - Right-align all numeric columns in `add_ib_table()`; insert explicit `\n` inside paired cells (`"自+0.65%\n托-0.02%"`);
   - On Dark slides (`L01/L03/L15/L16`), use `sk.CRIMSON_LIGHT` for losses and `sk.CHAMPAGNE` for winning highlights;
   - Zero AI hype buzzwords (`铁律 / 降维 / 王牌 / 杀手锏 / 生死线 / 暴雷 / 穿仓 / ★ / 核心导读`).
3. Embed structured **Native PowerPoint Presenter View notes** on every slide via `sk.add_speaker_notes(slide, purpose=..., talking_points=[...], transition=..., minutes=..., qna_defense=...)`.

### Step 5 — Dual Automated QA Gate (NEVER SKIP)
1. **Gate A — Cross-Platform Static Validator + Rehearsal Script Export**:
   ```bash
   python "<skill_dir>/scripts/validate_pptx_deck.py" "<deck.pptx>" \
     --require-notes --strict-layout --target-minutes <N> \
     --export-notes-md "<rehearsal_notes.md>"
   ```
   Fix **ALL P0 errors** until exit code is `0`.
2. **Gate B — Real Rendered Visual QA Loop**:
   ```bash
   python "<skill_dir>/scripts/wps_export_audit.py" "<deck.pptx>"
   ```
   Visually inspect EVERY `sheets/sheet_*.jpg` contact sheet for 2-line title wrapping, KPI collisions, table-to-footnote clearance, chart label legibility, and dark-card contrast. After targeted fixes, re-export modified pages (`--slides 2,6,15`) and visually confirm each `Sxx.png` before final delivery.
