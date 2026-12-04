# Maintained blue templates v2.4 — verification

## Maintained scope

- Research blue CN/EN: 16 slides each. Management blue CN: 14 slides. All three variants have 12 named layouts and are delivered as both PPTX and POTX.
- Red research and management files are frozen in `../backup/red/`; blue English management is frozen in `../backup/management-en/`. Each backup includes its PDF previews and index images.
- The original v2.3 report and full-set validation records are preserved in [backup/validation/](../backup/validation/). Active manifests and validation records contain only the three maintained variants.

## Reorganization checks — 2026-12-03

- SHA-256 comparison with the pre-move files confirmed that all 32 PowerPoint files and previews are byte-identical: 12 active files and 20 archived files. No slide content or layout was edited.
- The generator produced exactly the three maintained decks. Comparison with the pre-change generator found identical package content and styling after normalizing random slide-number IDs and document timestamps, including embedded workbooks.
- `verify_content.py` passed for all six final files and their six existing native round-trip copies against the rebuilt inputs: slide/layout text, notes, chart data, table content, pictures and shape counts are preserved. Correct package content types and the Microsoft Office PowerPoint application identity were checked.
- `check_evidence_layout.py` inserted replacement text and two pictures in layout 12 for all three variants, retaining the expected slide counts.
- Contact-sheet generation was exercised with output redirected to scratch storage. It ignored retired render folders and reproduced all three active JPG indexes byte-for-byte.
- Active file inventories, manifest/validation membership, Python syntax and the PowerShell scripts' variant lists were checked. Git whitespace checks passed with the existing native JSON CRLF endings treated as line endings.
- Native PowerPoint export, rendering and save/reopen were not rerun for this move. A PowerShell syntax-check attempt was blocked by the WSL-to-Windows socket connection; the PowerShell changes were reviewed as filename/list updates. The delivered binaries retain the native verification below because their hashes are unchanged.

## Retained Microsoft PowerPoint verification

The [v2.3 report](../backup/validation/QA.md) records Microsoft PowerPoint 16.0 at `C:\Program Files\Microsoft Office\root\Office16`, native save/reopen without repair, insertion of all 12 layouts, populated-layout checks and independent visual review. Each active research file retains four editable charts and two tables; management retains one editable chart and five tables. Native text-height checks reported no concerns above the 3-point threshold.

The maintained decks use navy `#092E77`, dark body text, 16 pt source/footer lines and page numbers, and no lower-left institutional label. Research retains the pale-blue `#A8BDE2` gradient endpoint, original logos, scientific figures and data-series colors. Calibri and Microsoft YaHei were installed on the original rendering computer.

Current machine-readable records are `powerpoint_validation.json`, `content_validation.json`, `text_fit_validation.json` and `evidence_layout_validation.json`. Native results are retained from the prior verification; `content_validation.json` was refreshed against the rebuilt inputs and records the six unchanged final hashes.

## Limits and intended use

- Native verification covers Microsoft PowerPoint 16.0 on the original computer. Fonts are not embedded; other computers may wrap text differently.
- Source logos, campus photo and research-framework illustrations are reused unchanged. Research-framework illustrations remain attributed to the supplied COSMAL deck.
- The two FeGd figures are unchanged bitmaps from QB slide 9, fitted without cropping. `assets/qb_manifest.json` records provenance and hashes. Their original Chinese annotations remain in the English research version. Scientific claims and the supplied bibliographic line were not independently revalidated.
- Bracketed prompts and labelled synthetic curves, budgets and schedules are intentional template content and must be replaced. Remove instructional color/use pages before presenting.
