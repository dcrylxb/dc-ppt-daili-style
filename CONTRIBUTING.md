# Contributing to `dc-ppt-daili-style`

Contributions that strengthen institutional presentation quality, layout primitives, cross-platform validation, and documentation are warmly welcome!

## Guidelines

1. **100% Native Editable PPTX Only**: Every new visual component in `scripts/swiss_ppt_kit.py` must be composed of native editable PowerPoint shapes/tables/textboxes (never rasterized text).
2. **Respect Direction B Swiss Discipline**:
   - Sharp 90° `MSO_SHAPE.RECTANGLE` geometry (never rounded SaaS cards);
   - Goldman 3-Line tables with zero vertical gridlines;
   - Every color resolved dynamically from active `swiss_theme` tokens so all 4 presets (`jll-crimson`, `cbre-emerald`, `knight-bronze`, `goldman-cobalt`) and custom brand JSONs work out of the box.
3. **Pass All Quality Gates Before Opening a PR**:
   ```bash
   python scripts/swiss_theme.py list
   python scripts/swiss_theme.py brand "#1E40AF" --out output/test_brand.json
   python examples/demo_swiss_deck.py --theme jll-crimson
   python scripts/validate_pptx_deck.py output/demo_swiss_institutional_deck.pptx --require-notes --strict-layout --strict --target-minutes 15
   ```
4. **License Compliance**: All contributed code must be original and compatible with the repository's [MIT License](LICENSE).
