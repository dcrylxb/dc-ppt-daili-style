# Multi-Theme System & Constrained Brand-Color Generator

Never let raw, neon, or low-contrast hex colors ruin an executive research presentation. `swiss_theme.py` ships **4 WCAG-audited institutional themes** plus a programmatic **Brand Color Theme Generator** that clamps corporate hex colors into disciplined institutional contrast & saturation ranges.

---

## 1. Four Curated Institutional Presets

| Theme ID | Visual Lineage | Paper / Dark / Primary Accent | Best Scenarios |
| :--- | :--- | :--- | :--- |
| **`jll-crimson`** *(Default)* | Direction B · JLL × Savills × Goldman | `#FFFFFF` / `#0E1E36` / `#B92B27` | Commercial real estate research, turnaround proposals, underwriting memos |
| **`cbre-emerald`** | CBRE × Greentown Institutional | `#FFFFFF` / `#0C2D27` / `#9B5616` | ESG & green real estate, long-term rental asset ops, SOE/platform decks |
| **`knight-bronze`** | Knight Frank Architectural Monograph | `#FAF8F4` / `#1E1D1B` / `#9C5A2D` | Luxury residential/commercial positioning, urban renewal, architectural plans |
| **`goldman-cobalt`** | Goldman Sachs Capital Markets | `#FFFFFF` / `#0F172A` / `#BE2525` (`#1D4ED8` Steel) | REITs / CMBS pitchbooks, capital markets, M&A and macro research |

### Inspect Presets via CLI
```bash
python scripts/swiss_theme.py list
python scripts/swiss_theme.py show cbre-emerald
```

### Activate in Any Build Script
```python
import swiss_ppt_kit as sk
import swiss_chart_kit as sc

# Single call syncs BOTH swiss_ppt_kit and swiss_chart_kit (including Matplotlib canvas facecolor!)
sk.set_theme("cbre-emerald", sync_charts=True)
```

---

## 2. Custom Corporate Brand Theme Generator (`swiss_theme.py brand`)

When a client provides their corporate logo hex (e.g., `#1E40AF`, `#006B5B`, `#8B1E3F`), generate a WCAG 2.1 verified theme file instead of hand-editing hex codes:

```bash
python scripts/swiss_theme.py brand "#1E40AF" --id client-blue --out output/client_theme.json
```

What the generator guarantees automatically:
1. **WCAG 2.1 Contrast Floors**: Primary ink (`>= 7.0:1`), body copy (`>= 7.0:1`), muted captions (`>= 4.5:1`), accent text on paper & tinted rows (`>= 4.2:1`), and dark-surface alert numerals (`>= 4.0:1` on `NAVY_CARD`).
2. **Institutional Saturation Restraint**: Caps chroma/saturation so neon corporate colors become refined print-grade institutional tones.
3. **Zero-Friction Loading**: Pass the generated JSON path straight into `sk.set_theme("output/client_theme.json", sync_charts=True)`.
4. **Fail-Closed Safety**: If an impossible contrast combination is forced, the CLI exits non-zero and prints exact failing ratios instead of outputting an unreadable theme.
