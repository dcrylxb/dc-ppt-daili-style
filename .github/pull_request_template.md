## Summary
- [ ] Describe the layout, theme, validator, or documentation change.

## Verification Checklist
- [ ] `python scripts/swiss_theme.py list` passes WCAG 2.1 checks for all presets
- [ ] `python examples/demo_swiss_deck.py` builds cleanly
- [ ] `python scripts/validate_pptx_deck.py output/demo_swiss_institutional_deck.pptx --require-notes --strict-layout --strict --target-minutes 15` exits `0`
- [ ] Visual contact sheets inspected (if visual/layout code changed)
- [ ] 100% original MIT-compatible code
