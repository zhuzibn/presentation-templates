# Presentation template instructions

These rules apply to the research and management templates in this repository.

Maintain only the blue research templates in Chinese and English and the blue
management template in Chinese. Retired red and English management files in
`v2/backup/` are frozen backups, excluded from normal builds and validation.

## Typography

Follow the existing typography guidance in [v2/Color_Guide.md](v2/Color_Guide.md).
Use these defaults when adding or revising slide content unless the user specifies
different typography for the task:

| Element | Font or size |
| --- | --- |
| Chinese text | Microsoft YaHei (微软雅黑) |
| English text in English decks | Calibri; retain Microsoft YaHei for Chinese characters |
| Ordinary slide titles | 28–32 pt, bold; the generator uses 29 pt for research and 30 pt for management |
| Main body text | 22–26 pt |
| Plot labels and figure captions | Prefer 14–18 pt at the final slide size |

- Preserve the existing hierarchy when editing a supplied layout. Cover and
  section headings, table text, evidence-panel headings and numeric callouts
  have role-specific sizes; the ranges above are not a blanket resize rule.
- Source/footer lines and page numbers use approximately 16 pt. Do not restore
  the lower-left institutional label removed from the slide masters.
  Keep footer information separate from explanatory captions and main findings.
- Shorten text, reflow the layout or split a slide before shrinking main text
  to fit. Check readability, wrapping and clipping at the final slide size.
- Apply typography consistently to themes, masters, layouts and placeholder
  defaults so replacement text retains the intended formatting.
- Preserve annotations in supplied bitmap figures. Check their readability
  after scaling; they do not inherit the presentation's font settings.
- Fonts are not embedded. Verify font availability and inspect the native
  PowerPoint rendering when delivering changed presentation files.

## Spacing

Use the existing generator's spacing as the baseline for the 13.33 × 7.5 inch
(16:9) slides. Preserve the selected layout's title, figure and footer positions.

| Element | Default |
| --- | --- |
| Text-box line spacing | Multiple: 1.12 |
| Text-box paragraph spacing | 0 pt before, 6 pt after |
| Table text | Multiple: 1.05; 0 pt after paragraphs |
| Free-standing text-box internal margins | 0 on all sides; position the box to provide whitespace |
| Table-cell padding | 0.14 in (0.36 cm) left/right; 0.10 in (0.25 cm) top/bottom |
| Main-content side margins | Approximately 0.55 in (1.40 cm) |
| Two-column gutter | 0.46 in (1.17 cm) in the standard two-panel layouts |

- For new layouts, use approximately 0.3–0.5 in (0.76–1.27 cm) between
  independent content blocks. Keep a caption close to its own figure; this
  block-spacing range does not apply to every adjacent element.
- Align related panels and use equal gaps for repeated elements. Keep the
  chosen layout's clearance below the title/banner and above sources/footers;
  side-margin guidance does not move branding or full-width background bands.
- For new content, use paragraph settings and box positions to control spacing
  instead of repeated blank paragraphs or spaces. Retain normal character
  spacing; do not condense letters to make text fit.
- Check multiline Chinese and English text, equations and replacement content
  in native PowerPoint. Enlarge the box, simplify content or split the slide
  when needed rather than compressing the spacing to hide overflow.

## Documentation and validation

Keep this file, the typography guidance in `v2/Color_Guide.md` and the generator
consistent when changing typography or spacing defaults. Follow `v2/README.md` for rebuild
and validation commands when changing PowerPoint deliverables.

Update `CHANGELOG.md` for meaningful behavior changes or significant fixes,
following the global changelog policy. Group related edits into one entry.
