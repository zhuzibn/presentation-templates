# Approved QB update v2.1 — verification

## Design and visual review

- References: the supplied `COSMAL_ppt_2026.01.pptx`, `2026年度报告.pptx` and `QB-.pptx`, plus the user's approved one-slide preview (now incorporated in the final edition).
- Research CN/EN each have 16 slides; management CN/EN each have 14. All four have 12 named layouts. Research retains the red gradient banner, paired logos and campus cover. Management retains its deep-red cover, red headings, gray separator, tables and editable schedule bars.
- Applied question / innovation / evidence / result to research results; adapted objective / action / evidence / impact to management progress, comparison and budget pages. Research slide 7 is reusable; slide 8 contains the approved FeGd example. Layout 12 supports direct text and picture replacement.
- Independent visual review covered all 60 Microsoft-rendered slides in contact sheets and 16 changed slides at full resolution. Bracketed prompts and labelled synthetic values are intentional template content.
- The review identified reduced figure space on research slide 10. Restored the larger figure frames and placed the claim in the title. Shortened the management English slide 11 header to `Priority / owner` after a text-height check. Both fixes were re-rendered and independently rechecked with no remaining visual defects identified.
- A populated-layout test found default PowerPoint bullets and oversized text after replacement. Added inherited placeholder text styles, then repeated native rendering for all four variants. Independent review confirmed correct text, picture, caption and result-band formatting, with complete figure axes and labels.
- PDF previews and overview JPGs correspond to the final Microsoft exports.

## Microsoft PowerPoint checks

- Verified application: Microsoft PowerPoint 16.0, `C:\Program Files\Microsoft Office\root\Office16`.
- Opened all four generated files normally; saved separate native `.pptx`, `.potx`, PDF and PNG outputs.
- All eight final files opened, saved to separate round-trip copies and reopened without repair. All 12 custom layouts were inserted successfully for each `.potx`.
- Each research file retained 4 editable charts and 2 tables. Each management file retained 1 editable chart and 5 tables.
- `content_validation.json` compares the final files **and** their round-trip copies with the generated inputs: slide/layout text, notes, table text, chart series/categories/values, picture hashes and shape counts are preserved.
- Correct package content types checked for both presentation and template formats. `docProps/app.xml` identifies Microsoft Office PowerPoint.
- The skill's identifier preflight passed for all eight final files. This is an additional check, not the basis for the Microsoft compatibility claim.
- Native slide-text height checking reported zero concerns above the 3-point threshold. This check supplements visual review; it does not cover every possible overflow condition.
- New-layout reuse checks inserted two pictures and replaced all text fields in each language/purpose variant. All four copies opened and rendered correctly in Microsoft PowerPoint, with zero text-height concerns.

Machine-readable results: `powerpoint_validation.json`, `content_validation.json`, `text_fit_validation.json`, and `evidence_layout_validation.json`. Per-slide renders and layout-check images were reviewed during validation and are omitted from the final repository; the scripts regenerate them in ignored output folders.

## Limits and intended use

- Verification covers Microsoft PowerPoint 16.0 on this computer, not every Office version or operating system. Fonts are not embedded; another computer may wrap text differently.
- Final editable files are in `v2/artifacts/`. Earlier editions, the pre-update backup, superseded proposals and duplicate delivery/scratch folders have been removed. Original reference presentations outside this repository remain untouched. Recorded checks describe the final files before this packaging cleanup; their SHA-256 hashes are unchanged.
- Source logos, campus photo and research-framework illustrations are reused unchanged. Research-framework illustrations are explicitly attributed to the supplied COSMAL deck.
- The two FeGd figures remain unchanged bitmap images from QB slide 9, fitted without cropping. `assets/qb_manifest.json` records provenance and hashes. They are not editable charts; their original Chinese annotations remain in the English version. Scientific claims and the supplied bibliographic line were not independently revalidated for this design task.
- Synthetic curves, normalized budget values and schedule bars are clearly labelled and must be replaced. The color guidance pages are instructional and should be removed from a live presentation.
