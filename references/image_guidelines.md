# Architectural Photography, Charts & AI Visual Guidelines

In Swiss Institutional presentations, imagery is **architectural and operational evidence**, never decorative clip-art.

---

## 1. Image Role Rules

| Visual Role | Handling Rule in `swiss_ppt_kit.py` | Forbidden Mistakes |
| :--- | :--- | :--- |
| **Real Architecture / Field Photos** | Use `sk.add_editorial_photo(..., centering=(0.5, 0.42))` — automatic Lanczos `ImageOps.fit` center-crop to exact container aspect ratio | Stretching aspect ratio, adding rounded corners, drop shadows, or thick frames |
| **Matplotlib Data Charts** | Use `sc.save_fig()` + `sk.add_seamless_chart()` on active theme canvas (`#FFFFFF` or `#FAF8F4`), 300 DPI | Gray outer card boxes around white charts; duplicate inner Matplotlib title + outer PPT title |
| **Dense UI / Map Screenshots** | Keep native aspect ratio with `add_seamless_chart()` (contain fit) so text/labels are never cropped off | Cropping top headers or map legends via cover-fit |
| **Multi-Photo Galleries (`L11`)** | Strictly unify height, width, gutter (`0.18"–0.22"`), and single-line `8.2pt` bottom caption across all tiles | Mixing tall portrait shots and ultra-wide strips inside one irregular collage |

---

## 2. AI Architectural Render Prompt Rules (When Generating Space Concepts)

When generating renovation concepts (e.g., leasing center storefront facelift, youth apartment public lounge, night-lit retail street) to embed inside Direction B slides:

1. **Zero Baked-In Slide Chrome**: Explicitly forbid slide headers, footers, page numbers, watermarks, floating KPI callout boxes, or decorative frames inside the generated image — PowerPoint handles all typography crisply and editably.
2. **Sharp Architectural Framing**: Specify straight verticals (`architectural photography, 24mm tilt-shift lens, crisp daylight or warm dusk exterior lighting, natural realistic materials, zero cartoon/cyberpunk glow`).
3. **Theme Color Harmony**:
   - `jll-crimson`: Clean stone/concrete facade, dark navy aluminum mullions, warm interior architectural lighting;
   - `cbre-emerald`: Biophilic greenery, deep pine/bronze signage accents, matte travertine;
   - `knight-bronze`: Warm limestone, brushed bronze trim, sunlit gallery atmosphere;
   - `goldman-cobalt`: Contemporary glass-and-steel commercial tower, crisp cool-neutral sky.
4. **Target Aspect Ratios**: Generate at exact container ratio (`16:9` for full-bleed / wide strips, `4:3` or `3:2` for gallery tiles, `3:4` for right-side cover hero bleed `5.91" × 7.50"`).
