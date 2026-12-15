# Test report – Gemini/Grok grouped Excel

2026-11-05: `python -m unittest discover -s tests -q`

99 tests total: 82 passed, 17 skipped, 0 failed. The skipped checks depend on environment/browser support unavailable in this Linux container. No real Windows Chrome account sessions were exercised.

New grouped Excel-specific assertions: one prompt row, Gemini/Grok 3 columns each, independently numbered checks, sources, images, and Resume reopening. Legacy summary is rebuilt from canonical `Results` sheet.
