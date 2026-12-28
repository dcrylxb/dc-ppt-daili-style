# 🏛️ DC-PPT-Daili-Style | Swiss Institutional Research PPT System & AI Agent Skill (v2.0)

<p align="center">
  <a href="README.md">中文说明</a> ｜ <b>English Documentation</b>
</p>

<p align="center">
  <a href="https://github.com/dcrylxb/dc-ppt-daili-style/actions/workflows/ci-validate.yml"><img src="https://github.com/dcrylxb/dc-ppt-daili-style/actions/workflows/ci-validate.yml/badge.svg" alt="CI Validate" /></a>
  <a href="references/themes.md"><img src="https://img.shields.io/badge/Themes-4%20Presets%20%2B%20WCAG%20Brand%20CLI-0E1E36?style=flat-square" alt="Themes" /></a>
  <a href="references/layout_lock.md"><img src="https://img.shields.io/badge/Layouts-L01%E2%80%93L16%20Locked%20Vector%20PPTX-B92B27?style=flat-square" alt="Layouts" /></a>
  <a href="scripts/validate_pptx_deck.py"><img src="https://img.shields.io/badge/Validator-12--Gate%20Cross--Platform%20QA-1B5E53?style=flat-square" alt="Validator" /></a>
  <a href="LICENSE"><img src="https://img.shields.io/badge/License-MIT-64748B?style=flat-square" alt="MIT License" /></a>
</p>

> **End "AI rounded-card soup", cluttered Excel tables, and uneditable flat slide images forever.**  
> **DC-PPT-Daili-Style (`swiss-institutional-ppt` v2.0)** is an enterprise-grade AI Agent Skill & **100% Native Editable PowerPoint (`.pptx`)** vector layout engine modeled on **JLL × Savills × Goldman Sachs** institutional real estate and investment research reports.

---

## 🎯 Why This Skill Exists (Native Editable `.pptx` vs HTML Slides)

While HTML slide skills excel at personal keynotes and lightweight web presentations, institutional investment committees, commercial real estate consultancies, and asset management boards require **native editable `.pptx` deliverables** with rigorous financial tables, vector graphics, and multi-stakeholder review workflows:

| Dimension | HTML Slide Skills | **DC-PPT-Daili-Style (`swiss-institutional-ppt` v2.0)** |
| :--- | :--- | :--- |
| **Output Artifact** | Static browser HTML | **100% Native Editable `.pptx`** (PowerPoint / WPS / Keynote editable text, tables & vector shapes) |
| **Sweet Spot** | Keynotes, tech talks, web sharing | **Commercial Real Estate Research, Asset Turnaround Decks, Investment Memos, 30–80 Slide Data Reports** |
| **Financial Tables & Visuals** | Headline/quote focused | **Goldman 3-Line IB Tables (0 vertical borders) + Seamless 300-DPI Waterfall/Ruler Charts + Vector Scorecards & Building Cutaways** |
| **Theming & Brand Colors** | CSS theme variables | **4 WCAG-Audited Institutional Presets + `swiss_theme.py brand "#HEX"` CLI** (auto-synced with Matplotlib charts) |
| **Presenter Support** | Browser dual-window mode | **Native PowerPoint Presenter View Scripts + Boardroom CFO Q&A Defense + Printable `rehearsal_script.md` Exporter** |
| **Quality Assurance** | HTML/Playwright lint | **Dual Gate: Cross-Platform 12-Gate Static PPTX Validator (CI-ready) + WPS/PowerPoint/LibreOffice 1600×900 Visual QA Sheets** |

---

## 📸 Real Rendered Output (100% Native Editable Vector PPTX)

<table>
  <tr>
    <td width="50%">
      <img src="resources/ref_s15_kpi_table_chart.png" alt="L04 Flagship Data Spread" />
      <p align="center"><b>1. <code>L04</code> North Star Data Spread</b>: Width-aware unboxed KPI strip + seamless 300-DPI chart + Goldman 3-line table + left-accent verdict</p>
    </td>
    <td width="50%">
      <img src="resources/ref_s50_vector_scorecard.png" alt="L07 Vector Dot-Scorecard" />
      <p align="center"><b>2. <code>L07</code> Native Vector Visual Scorecard</b>: Drawn 5-dot ratings + proportional payback bars + 3-pillar synthesis</p>
    </td>
  </tr>
  <tr>
    <td width="50%">
      <img src="resources/ref_s53_vector_elevation.png" alt="L08 Architectural Elevation Cutaway" />
      <p align="center"><b>3. <code>L08</code> Multi-Tower Building Cutaway</b>: Floor-scaled architectural zoning diagram with retail podium & basement layers</p>
    </td>
    <td width="50%">
      <img src="resources/ref_s60_waterfall_navy_tower.png" alt="L10 Waterfall Bridge + Navy Tower" />
      <p align="center"><b>4. <code>L10</code> Waterfall Bridge + Dark Summary Tower</b>: Cashflow bridge paired with a full-height Obsidian Navy executive ledger</p>
    </td>
  </tr>
  <tr>
    <td width="50%">
      <img src="resources/ref_s63_dark_verdict.png" alt="L15 Dark 3-Column Board Verdict" />
      <p align="center"><b>5. <code>L15</code> Dark 3-Column Boardroom Verdict</b>: High-contrast coral-red downside alerts vs champagne-framed winning strategy</p>
    </td>
    <td width="50%">
      <img src="resources/ref_direction_b_northstar.jpg" alt="Direction B North Star" />
      <p align="center"><b>6. Direction B North Star Reference</b>: Disciplined 60-30-10 color restraint, 90° sharp edges, and 0.5pt Swiss grid order</p>
    </td>
  </tr>
</table>

---

## ⚡ Quick Install

### Option 1 — Ask Your AI Agent Directly (Antigravity / Claude Code / Codex)
> "Install `https://github.com/dcrylxb/dc-ppt-daili-style.git` as my `swiss-institutional-ppt` skill, install `requirements.txt`, and verify with `examples/demo_swiss_deck.py` and `scripts/validate_pptx_deck.py`."

### Option 2 — One-Line `npx skills` CLI
```bash
npx skills add https://github.com/dcrylxb/dc-ppt-daili-style --skill swiss-institutional-ppt
```

### Option 3 — Manual Clone & 30-Second Local Demo
```bash
git clone https://github.com/dcrylxb/dc-ppt-daili-style.git
cd dc-ppt-daili-style
pip install -r requirements.txt

# Inspect all 4 curated institutional themes + WCAG contrast audit
python scripts/swiss_theme.py list

# Generate an 8-slide 100% editable showcase deck (with speaker notes & CFO Q&A defense)
python examples/demo_swiss_deck.py --theme jll-crimson

# Run the 12-gate cross-platform PPTX validator & export printable rehearsal script
python scripts/validate_pptx_deck.py output/demo_swiss_institutional_deck.pptx \
  --require-notes --strict-layout --target-minutes 15 \
  --export-notes-md output/demo_rehearsal_script.md

# Render 1600x900 visual QA contact sheets (WPS/PowerPoint COM on Windows; LibreOffice on macOS/Linux)
python scripts/wps_export_audit.py output/demo_swiss_institutional_deck.pptx
```

---

## 🧭 How to Invoke in Google Antigravity (and Other AI Agents)

> **Skill ID Note**: The GitHub repository is `dc-ppt-daili-style`, while the registered **local Skill name** is **`swiss-institutional-ppt`** (defined in `SKILL.md`).

- **Auto-Discovery Paths**:
  - **Global (all projects)**: `~/.gemini/config/skills/swiss-institutional-ppt/SKILL.md` (`%USERPROFILE%\.gemini\config\skills\swiss-institutional-ppt\SKILL.md` on Windows)
  - **Workspace-scoped (higher precedence)**: `<project-root>/.agents/skills/swiss-institutional-ppt/SKILL.md`
- **How to Trigger in Antigravity**:
  1. **Explicit Invocation (most reliable)**: Mention `swiss-institutional-ppt` directly in your prompt — e.g. *"Use `swiss-institutional-ppt` with the `cbre-emerald` theme to turn `report.md` into a 15-minute editable boardroom PPTX with speaker notes and CFO Q&A defense."*
  2. **Semantic Auto-Trigger**: Asking for a *"Direction B Swiss institutional real estate deck / JLL-Savills-Goldman style editable PPTX with 3-line IB tables and de-tablified vector infographics"* automatically activates the skill via Antigravity's progressive disclosure mechanism.
  3. **Verify Activation**: Confirm the agent reads `skills/swiss-institutional-ppt/SKILL.md` first and runs `validate_pptx_deck.py` + `wps_export_audit.py` before final delivery.

---

## 🎨 4 Curated Institutional Themes + WCAG Brand Color Generator

| Preset ID | Lineage | Paper / Dark Ink / Accent | Ideal Use Cases |
| :--- | :--- | :--- | :--- |
| **`jll-crimson`** *(Default)* | Direction B · JLL × Savills × Goldman | `#FFFFFF` / `#0E1E36` / `#B92B27` | Commercial real estate research, asset turnaround memos, investment underwriting |
| **`cbre-emerald`** | CBRE × Institutional Pine | `#FFFFFF` / `#0C2D27` / `#9B5616` | ESG / green building, multifamily & long-term rental asset management |
| **`knight-bronze`** | Knight Frank Warm Monograph | `#FAF8F4` / `#1E1D1B` / `#9C5A2D` | Luxury real estate branding, urban renewal, architectural masterplans |
| **`goldman-cobalt`** | Goldman Capital Markets | `#FFFFFF` / `#0F172A` / `#BE2525` (`#1D4ED8` Steel) | REITs / CMBS pitchbooks, M&A decks, macro & capital markets research |

Generate a WCAG 2.1 verified custom client theme from any corporate hex color:
```bash
python scripts/swiss_theme.py brand "#1E40AF" --id client-blue --out output/client_theme.json
python examples/demo_swiss_deck.py --theme output/client_theme.json
```

<table>
  <tr>
    <td width="33%">
      <img src="resources/ref_theme_cbre_emerald.png" alt="cbre-emerald real render" />
      <p align="center"><b><code>cbre-emerald</code></b>: Synchronized pine-green waterfall & dark tower</p>
    </td>
    <td width="33%">
      <img src="resources/ref_theme_knight_bronze.png" alt="knight-bronze real render" />
      <p align="center"><b><code>knight-bronze</code></b>: Charts seamlessly blend onto warm <code>#FAF8F4</code> paper</p>
    </td>
    <td width="33%">
      <img src="resources/ref_l13_stage_stepper.png" alt="L13 Stage Stepper" />
      <p align="center"><b>New <code>L13</code> Execution Stepper</b>: Native connectors & D30/D90/D365 stop-loss gates</p>
    </td>
  </tr>
</table>

---

## 🧩 16 Locked De-Tablified Layouts (`L01–L16`) & 12-Gate Automated QA

- **Locked Layout Registry** ([references/layout_lock.md](references/layout_lock.md)): Covers asymmetric dark cover (`L01`), editorial TOC (`L02`), dark dividers (`L03`), flagship KPI+chart+IB-table spreads (`L04`), twin spreads (`L05`), unboxed multi-columns (`L06`), vector 5-dot scorecards (`L07`), multi-tower building elevations (`L08`), compliance gates (`L09`), waterfall + dark summary towers (`L10`), sharp-corner photo galleries (`L11–L12`), stop-loss stage steppers (`L13`), proportional split bars (`L14`), dark 3-column board verdicts (`L15`), and executive closing (`L16`).
- **12-Gate Automated Validator** ([scripts/validate_pptx_deck.py](scripts/validate_pptx_deck.py)): Enforces 16:9 grid geometry, zero canvas overflows, footnote safe-zone clearance, single-line title width, legible font floor, zero rounded rectangles, zero table vertical gridlines, zero banned AI hype words or placeholders, layout diversity & anti-streak pacing, dark/light executive rhythm, speaker notes coverage, and speaking time budget.

---

## 📜 License

Released under the [MIT License](LICENSE). Contributions are welcome — see [CONTRIBUTING.md](CONTRIBUTING.md).
