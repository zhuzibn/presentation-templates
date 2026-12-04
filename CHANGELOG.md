# Project Guidelines & Documentation

All contributors (including AI Agents) must follow these protocols. Record meaningful changes concisely under the relevant sections.

---

## Section 1: Source Code Changes (Changelog)
Update `CHANGELOG.md` for meaningful behavior changes or significant fixes,
following the global changelog policy. Group related edits into one entry.

Include meaningful features, breaking changes, and setup or migration impacts.
Skip typo fixes, formatting, behavior-preserving internal refactors, test-only
changes, and routine documentation cleanup unless project conventions require them.

Append one concise entry per logical change to the bottom of this section.
Use the fields below where useful; omit inapplicable fields:

### [v1.0.0] | 2026-11-26
- **Type:** feat
- **Description:** Added separate Chinese and English research and institutional-reporting PowerPoint templates, each with 18 editable examples and 11 named layouts, plus PDF previews and a reuse guide. The new designs retain the supplied ShanghaiTech/COSMAL branding while providing more space for figures and clearer reporting structures.
- **Reference:** `README.md`; `source/QA.md`.
- **Test Strategy:** Open XML validation, layout and placeholder insertion, chart-data replacement, PDF rendering, and independent visual review with a fix-and-recheck cycle.

### [v1.1.0] | 2026-11-26
- **Type:** fix
- **Description:** Corrected chart identifiers outside PowerPoint's accepted signed range, normalized master/placeholder structures, and saved all language variants through Microsoft PowerPoint. The initial identifiers passed generic XML checks but caused PowerPoint repair prompts and could lead repair to discard chart content. Added application-identity and native save/reopen verification, with PowerPoint-rendered previews.
- **Motivation:** XML checks and LibreOffice rendering passed the original files but did not establish Microsoft PowerPoint compatibility.
- **Test Strategy:** Native PowerPoint opening, saving and reopening of all eight `.pptx`/`.potx` files; retained slide/layout/chart/table counts; insertion of all 11 layouts; visual review of all 72 PowerPoint-rendered slides.

### [v2.0.0] | 2026-11-26
- **Type:** feat
- **Description:** Rebuilt all four language/purpose variants to closely follow the user's COSMAL and annual-report references: red banners or headings, white scientific layouts, original branding, formal reporting tables and annual plans. Each now includes 14 example slides and 11 reusable layouts. Added a bilingual scientific color guide with HEX/RGB values and separate conventions for text, categorical data and continuous colormaps.
- **Motivation:** The previous generic card-based design did not match the user's preferred reference presentations.
- **Reference:** `v2/README.md`; `v2/Color_Guide.md`; `v2/source/QA.md`.
- **Test Strategy:** Independent full-slide visual review, fixes for Chinese prompts and shared axis limits, Microsoft PowerPoint save/reopen and layout insertion checks, and comparison of text, chart data, tables, notes and pictures with the generated inputs.

### [v3.0.0] | 2026-11-30
- **Type:** feat
- **Description:** Replaced the reference-matching styling with an original presentation system informed by all three supplied decks, including `QB-.pptx`. Research and management now use independent covers, open content layouts, graphite typography, teal/copper accents, and new contribution, external-evidence and decision examples. Each Chinese/English variant has 16 editable examples and 11 named layouts; earlier editions are preserved.
- **Reference:** `v3/README.md`; `v3/Design_Review.md`; `v3/source/QA.md`.
- **Test Strategy:** Microsoft PowerPoint 16 opening, saving and reopening of all eight formats; content-preservation comparison; native layout insertion; picture and chart editing on disposable copies; native rendering and independent visual review with a fix-and-recheck cycle.

### [v2.1.0] | 2026-11-30
- **Type:** feat
- **Description:** Applied the approved QB structure to the user's preferred v2 red design. Research now has 16 slides, including a reusable question/innovation/evidence/result example and the approved FeGd example; management retains 14 slides with clearer objectives, actions and outcomes. All four variants have 12 named layouts. Placeholder defaults now preserve the intended typography when entering replacement text. Previous v2 files are backed up in `v2/archive/`; v3 remains available separately.
- **Reference:** `v2/README.md`; `v2/source/QA.md`; `v2/qb_preview/README.md`.
- **Test Strategy:** Native Microsoft PowerPoint save/reopen for all eight files, insertion of all 12 layouts, content and image-hash preservation, populated-layout text/picture checks in both languages, and independent visual review of all 60 slides with targeted fixes and rechecks.


### [v2.1.1] | 2026-11-30
- **Type:** chore
- **Description:** Selected v2.1 as the sole final edition, removed earlier editions, superseded previews/backups and duplicate generated copies, and organized the final eight PowerPoint files, previews, sources and verification records for a private GitHub repository. Updated the entry guide and rebuild instructions; final PowerPoint binaries are unchanged.
- **Reference:** `README.md`; `v2/README.md`; `v2/source/QA.md`.
- **Test Strategy:** Verified all eight final SHA-256 hashes against the content-validation record, checked Python syntax and staged scope, and verified private repository visibility and the pushed commit.

### [v2.2.0] | 2026-11-30
- **Type:** feat
- **Description:** Reduced management-slide color emphasis to titles, table headers and selected key values, with dark body text, objectives, milestones and summaries. Added matching QB navy-blue Chinese and English decks and reusable templates; retained the existing layouts, charts and research deliverables.
- **Reference:** `README.md`; `v2/Color_Guide.md`; `v2/source/QA.md`.
- **Test Strategy:** Microsoft PowerPoint save/reopen, all-layout insertion, populated-placeholder checks, content and chart preservation, and native visual comparison of red and blue management variants.

### [v2.2.1] | 2026-12-03
- **Type:** fix
- **Description:** Removed the lower-left institutional label from all six template variants and increased source/footer lines and automatic page numbers to 16 pt, including reusable layout defaults. Enlarged their text boxes to fit the new size and refreshed all PPTX/POTX files and previews.
- **Reference:** `AGENTS.md`; `v2/README.md`; `v2/Color_Guide.md`; `v2/source/QA.md`.
- **Test Strategy:** Microsoft PowerPoint save/reopen for all twelve files, layout insertion and replacement-text checks, original-content comparison, package-level footer-size checks, and independent visual review of all 88 slides.

### [v2.3.0] | 2026-12-03
- **Type:** feat
- **Description:** Added navy-blue Chinese and English research presentations and reusable templates. The navy banner, table headers, emphasis and placeholder defaults retain the research layout, original logos, scientific figures, data colors and 16 pt footers. Existing red research and management deliverables are unchanged; rebuild and verification commands now include all eight variants.
- **Reference:** `README.md`; `v2/README.md`; `v2/Color_Guide.md`; `v2/source/QA.md`.
- **Test Strategy:** Microsoft PowerPoint save/reopen and layout insertion for all sixteen files; content, image and chart-style comparison with red research variants; footer-size and theme/default checks; independent visual review of the new research slides and populated layouts.

### [v2.4.0] | 2026-12-03
- **Type:** chore
- **Description:** Narrowed maintenance to blue research in Chinese and English and blue management in Chinese. Moved red variants, English management and their previews to `v2/backup/`, preserving their bytes and historical validation records. Build, export, verification and index commands now target only the three maintained variants and ignore stale generated files.
- **Reference:** `README.md`; `v2/backup/README.md`; `v2/source/QA.md`.
- **Test Strategy:** All 32 presentation/preview hashes preserved; three-deck build, six-file content and prior native-round-trip comparison, layout replacement checks, package/style comparison with the prior generator, and identical active index generation. Native PowerPoint checks were retained from the unchanged files, not rerun.

---

## Section 2: Error & Solution Log
For significant resolved errors, add a concise note here when useful. Skip
routine transient errors and avoid duplicating Section 1. Keep lengthy
investigations in issues or project documentation and link them here.

### [ERROR-ID] | Short Descriptive Title
- **Context:** Where/when did it happen?
- **Symptoms:** Brief description of the failure.
- **Root Cause:** Brief explanation of the cause.
- **Resolution:** Summary of the fix.
- **Prevention:** How to avoid recurrence, when useful.

---

## Section 3: Workflow for Agents
1. **Analyze** the task or error.
2. **Execute** code changes.
3. **Verify** with tests.
4. Update `CHANGELOG.md` for meaningful behavior changes or significant fixes,
   following the global changelog policy. Group related edits into one entry.
   Use Section 1 for changes and Section 2 for useful significant-error notes.
