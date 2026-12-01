# Red and blue management update v2.2 — verification

## Design and visual review

- References: the supplied `COSMAL_ppt_2026.01.pptx`, `2026年度报告.pptx` and `QB-.pptx`, plus the user's approved one-slide preview (now incorporated in the final edition).
- Research CN/EN each have 16 slides; red and blue management CN/EN each have 14. All six variants have 12 named layouts. Research retains the red gradient banner, paired logos and campus cover. Management uses either deep red `#B00000` or QB navy `#092E77`, with the same gray separator, tables and editable schedule bars.
- Management body text, agenda numbers, objectives, milestones, summaries and result labels are dark. Titles and table headers retain the theme color. The overview highlights only annual target attainment; evidence pages highlight only the key result value. The two themes share the same data-series colors and unchanged university logo.
- Applied question / innovation / evidence / result to research results; adapted objective / action / evidence / impact to management progress, comparison and budget pages. Research slide 7 is reusable; slide 8 contains the approved FeGd example. Layout 12 supports direct text and picture replacement.
- Independent review of this update covered all 56 management slides in Microsoft-rendered contact sheets, slides 03, 06, 07, 09, 11, 13 and 14 at full resolution in each variant, and all four populated management layout-12 renders. No actionable clipping, overlap, wrapping, alignment or contrast defects were found. Bracketed prompts and labelled synthetic values are intentional template content.
- The earlier v2.1 review identified reduced figure space on research slide 10 and a long management English slide 11 header. The larger figure frames and `Priority / owner` wording from that fix remain in place.
- The earlier populated-layout test led to inherited placeholder text styles. This update also checks the new dark labels and theme-colored result defaults after replacement. Native rendering confirms correct text, picture, caption and result-band formatting, with complete figure axes and labels.
- PDF previews and overview JPGs correspond to the final Microsoft exports.

## Microsoft PowerPoint checks

- Verified application: Microsoft PowerPoint 16.0, `C:\Program Files\Microsoft Office\root\Office16`.
- Opened all four generated management files normally; saved native `.pptx`, `.potx`, PDF and PNG outputs. The four existing research `.pptx`/`.potx` binaries were not overwritten; their SHA-256 hashes are unchanged.
- All twelve final files opened, saved to separate round-trip copies and reopened without repair. All 12 custom layouts were inserted successfully for each `.potx`.
- Each research file retained 4 editable charts and 2 tables. Each management file retained 1 editable chart and 5 tables.
- `content_validation.json` compares the final files **and** their round-trip copies with the generated inputs: slide/layout text, notes, table text, chart series/categories/values, picture hashes and shape counts are preserved.
- Correct package content types checked for both presentation and template formats. `docProps/app.xml` identifies Microsoft Office PowerPoint.
- The skill's identifier preflight passed for all eight management files. This is an additional check, not the basis for the Microsoft compatibility claim.
- Native slide-text height checking reported zero concerns above the 3-point threshold. This check supplements visual review; it does not cover every possible overflow condition.
- Layout reuse checks inserted two pictures and replaced all text fields in all six variants. All six copies opened and rendered correctly in Microsoft PowerPoint, with zero text-height concerns. Management theme accents and inherited title/body/result colors were also checked in the final packages.
- Compared the revised management files with the previous edition: slides 1–13 and reusable layouts preserve text, notes, chart data, table content and pictures. Only the instructional slide's text changes to describe the new palette rules.
- Calibri and Microsoft YaHei are installed on the rendering computer; Windows lists the latter under its localized family name, 微软雅黑. The project-local Python 3.10 environment uses the declared package versions and passes `pip check`.

Machine-readable results: `powerpoint_validation.json`, `content_validation.json`, `text_fit_validation.json`, and `evidence_layout_validation.json`. Per-slide renders and layout-check images were reviewed during validation and are omitted from the final repository; the scripts regenerate them in ignored output folders.

## Limits and intended use

- Verification covers Microsoft PowerPoint 16.0 on this computer, not every Office version or operating system. Fonts are not embedded; another computer may wrap text differently.
- Final editable files are in `v2/artifacts/`; `Management_CN` / `Management_EN` are red and `Management_Blue_CN` / `Management_Blue_EN` are blue. Original reference presentations outside this repository remain untouched. `content_validation.json` records hashes for all twelve current deliverables. Temporary baselines, generated inputs and round-trip copies stay in ignored folders.
- Source logos, campus photo and research-framework illustrations are reused unchanged. Research-framework illustrations are explicitly attributed to the supplied COSMAL deck.
- The two FeGd figures remain unchanged bitmap images from QB slide 9, fitted without cropping. `assets/qb_manifest.json` records provenance and hashes. They are not editable charts; their original Chinese annotations remain in the English version. Scientific claims and the supplied bibliographic line were not independently revalidated for this design task.
- Synthetic curves, normalized budget values and schedule bars are clearly labelled and must be replaced. The color guidance pages are instructional and should be removed from a live presentation.
