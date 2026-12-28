# Seamless Pure-White 300-DPI Matplotlib Chart Guide (Direction B)

## Core Rules
1. **Canvas Blending**: `figure.facecolor = "#FFFFFF"`, `axes.facecolor = "#FFFFFF"`, `savefig.facecolor = "#FFFFFF"`, `dpi = 300`, `bbox_inches = "tight"`, `pad_inches = 0.06`. Never add outer borders or backgrounds.
2. **No Duplicate Titles**: For single-panel charts, omit `ax.set_title()` inside Matplotlib and render the crisp `11.5pt Bold` title natively in PowerPoint directly above the image via `add_seamless_chart(..., title="...")`. Only use internal subplot titles (`9.6pt Bold`) on dual side-by-side subplots (`1×2`), with `pad=22` when legends sit above subplots (`bbox_to_anchor=(0.5, 1.01)`).
3. **Strict Palette Alignment**:
   - Primary Series: `#0E1E36` (`C_NAVY`)
   - Secondary Series: `#34547A` (`C_STEEL`)
   - Tertiary Series: `#5B7C9F` (`C_MIDBLUE`)
   - Neutral / Baseline: `#94A3B8` (`C_SLATE`) / `#CBD5E1` (`C_PALE`)
   - Critical Warning / Threshold / Focus Bar: `#B92B27` (`C_CRIMSON`)
   - Gridlines: `#E8EDF3` (`linewidth=0.7`), Spines: `#CBD5E1` (`linewidth=0.8`), Top & Right spines ALWAYS hidden (`set_visible(False)`).
4. **Font Setup**: `plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "SimHei", "DejaVu Sans"]`, `axes.unicode_minus = False`.
5. **Anti-Overlap Checklist (Mandatory Pre-Embed Verification)**:
   - Place legends **above** the plot area (`loc="lower center", bbox_to_anchor=(0.5, 1.02)`) when tall bars or horizontal reference lines occupy the top of the plot.
   - Always give `ylim` 15%–22% headroom above the highest bar + data label; give horizontal bar `xlim` 18%–25% right-margin room for inline value labels.
   - For scatter/bubble plots, specify explicit `(dx, dy)` pixel offsets per point so zero labels touch markers, dashed target zones, or neighboring labels.
   - Always stitch all generated charts into a contact sheet (`_verify_charts.jpg`) and visually inspect via `read_file` BEFORE embedding them into PowerPoint!
