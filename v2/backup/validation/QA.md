# Blue research update v2.3 — verification

## Design and visual review

- References: the supplied `COSMAL_ppt_2026.01.pptx`, `2026年度报告.pptx` and `QB-.pptx`, plus the user's approved one-slide preview (now incorporated in the final edition).
- Red and blue research CN/EN each have 16 slides; red and blue management CN/EN each have 14. All eight variants have 12 named layouts. Research retains the gradient banner, paired logos and campus cover, with either COSMAL red `#CC0000` or navy `#092E77`. Management uses either deep red `#B00000` or QB navy `#092E77`, with the same gray separator, tables and editable schedule bars.
- New blue research variants use navy for banner, table headers and emphasis, with a pale-blue `#A8BDE2` banner endpoint. Theme accent 1 and placeholder defaults use the same navy. Slide 16's editable color guide labels the corresponding HEX value. Original logos, figures and data-series colors are preserved.
- Removed the lower-left institutional label from every master. Source/footer text, layout defaults and automatic page numbers now use 16 pt. Text-box heights were increased to fit the larger type while preserving their positions.
- Management body text, agenda numbers, objectives, milestones, summaries and result labels are dark. Titles and table headers retain the theme color. The overview highlights only annual target attainment; evidence pages highlight only the key result value. The two themes share the same data-series colors and unchanged university logo.
- Applied question / innovation / evidence / result to research results; adapted objective / action / evidence / impact to management progress, comparison and budget pages. Research slide 7 is reusable; slide 8 contains the approved FeGd example. Layout 12 supports direct text and picture replacement.
- The v2.2.1 footer review covered the existing 88 slides in Microsoft-rendered contact sheets and native-resolution footer strips, 11 full-slide renders and all six populated layout checks. Those files and previews remain unchanged in this update. The removed label is absent, footer lines remain on one line, and page numbers are fully visible without content collisions. Bracketed prompts and labelled synthetic values are intentional template content.
- Independent blue-research review covered all 32 new slides in contact sheets, eight representative full-resolution slides and both populated layout checks. No clipping, overlap, contrast or footer defects were found. The longest English title remains legible across the gradient, and both color-guide slides display `#092E77` correctly.
- The earlier v2.1 review identified reduced figure space on research slide 10 and a long management English slide 11 header. The larger figure frames and `Priority / owner` wording from that fix remain in place.
- The earlier populated-layout test led to inherited placeholder text styles. This update also checks the new dark labels and theme-colored result defaults after replacement. Native rendering confirms correct text, picture, caption and result-band formatting, with complete figure axes and labels.
- PDF previews and overview JPGs correspond to the final Microsoft exports.

## Microsoft PowerPoint checks

- Verified application: Microsoft PowerPoint 16.0, `C:\Program Files\Microsoft Office\root\Office16`.
- Opened both new blue research files normally; saved native `.pptx`, `.potx`, PDF and PNG outputs. Hash comparison confirms that the twelve existing PowerPoint files and twelve existing PDF/index previews were not changed.
- All sixteen final files opened, saved to separate round-trip copies and reopened without repair. All 12 custom layouts were inserted successfully for each `.potx`.
- Each research file retained 4 editable charts and 2 tables. Each management file retained 1 editable chart and 5 tables.
- `content_validation.json` compares the final files **and** their round-trip copies with the generated inputs: slide/layout text, notes, table text, chart series/categories/values, picture hashes and shape counts are preserved.
- Correct package content types checked for both presentation and template formats. `docProps/app.xml` identifies Microsoft Office PowerPoint.
- The skill's identifier preflight passed for all four new blue research files; the twelve unchanged files passed in v2.2.1. This is an additional check, not the basis for the Microsoft compatibility claim.
- Native slide-text height checking reported zero concerns above the 3-point threshold. This check supplements visual review; it does not cover every possible overflow condition.
- Layout reuse checks inserted two pictures and replaced all text fields in all eight variants. All eight copies opened and rendered correctly in Microsoft PowerPoint, with zero text-height concerns. Blue research theme accents and inherited navy result colors were checked in the final packages.
- Compared blue research files with the red variants: slide/layout text, notes, chart data, table content, pictures and slide shape counts are preserved except for the intentional theme HEX label on slide 16. Chart XML is identical after excluding PowerPoint-generated series UUIDs, confirming that chart styling is preserved too. Package checks confirm the master label is absent, all source/footer runs and defaults use 16 pt, and no old red banner/emphasis colors remain in editable slide/layout shapes.
- Calibri and Microsoft YaHei are installed on the rendering computer; Windows lists the latter under its localized family name, 微软雅黑. The project-local Python 3.10 environment uses the declared package versions and passes `pip check`.

Machine-readable results: `powerpoint_validation.json`, `content_validation.json`, `text_fit_validation.json`, and `evidence_layout_validation.json`. Per-slide renders and layout-check images were reviewed during validation and are omitted from the final repository; the scripts regenerate them in ignored output folders.

## Limits and intended use

- Verification covers Microsoft PowerPoint 16.0 on this computer, not every Office version or operating system. Fonts are not embedded; another computer may wrap text differently.
- Final editable files are in `v2/artifacts/`; research and management filenames without `_Blue` use red, while `_Blue_CN` / `_Blue_EN` use navy. Original reference presentations outside this repository remain untouched. `content_validation.json` records hashes for all sixteen current deliverables. Temporary baselines, generated inputs and round-trip copies stay in ignored folders.
- Source logos, campus photo and research-framework illustrations are reused unchanged. Research-framework illustrations are explicitly attributed to the supplied COSMAL deck.
- The two FeGd figures remain unchanged bitmap images from QB slide 9, fitted without cropping. `assets/qb_manifest.json` records provenance and hashes. They are not editable charts; their original Chinese annotations remain in the English version. Scientific claims and the supplied bibliographic line were not independently revalidated for this design task.
- Synthetic curves, normalized budget values and schedule bars are clearly labelled and must be replaced. The color guidance pages are instructional and should be removed from a live presentation.
