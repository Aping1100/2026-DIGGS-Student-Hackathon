# Knowledge base

`geotech_kb.json` holds the methods used by the design tools: short summary, formulas (plain text for Excel and search; `tex` holds the same formulas for the page, `null` = show the plain text), limits and sources.
It is served by `/api/kb`, shown on the Knowledge Base page, and cited in every report.

- Write notes in your own words. Do not add book text, figures, problems or PDF files: they are copyrighted.
- Every entry needs at least one source, with section or page where known.
- Code values (topic "US codes") name the edition that was read. When a new edition is adopted, check them again and update the tools, the tests and the entry together.
- When a formula in a tool changes, change its entry too.
