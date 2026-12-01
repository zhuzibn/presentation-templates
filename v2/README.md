# Research and management templates — v2.2, red and blue management themes

Final PowerPoint files: **[`artifacts/`](artifacts/)**. This is the only retained edition.
Open `Research_CN.pptx`, `Research_EN.pptx`, `Management_CN.pptx`, or `Management_EN.pptx`. The blue alternatives are `Management_Blue_CN.pptx` and `Management_Blue_EN.pptx`.
The matching `.potx` files start new presentations. ZIP archives are excluded from Git to avoid duplicate binaries.

## 中文

本版保留用户选定的 v2 视觉风格和已确认的 `QB-.pptx` 单页结构，减少管理模板中的非必要彩色文字，并新增 QB 深蓝主题。v2.2 是 v2 文件夹内的更新版本。

- **科研**：保留 COSMAL 红色渐变标题栏、双标识、白色画布和校园封面；结果页采用“科学问题 → 创新点 → 证据 → 关键结果”。第 7 页为空白可复用示例，第 8 页为用户确认的 FeGd 实例。
- **管理**：深红 `#B00000` 与深蓝 `#092E77` 两套配色，保留相同的封面、浅灰分隔、指标表和年度计划。主题色用于标题、表头和少量关键数值；正文、目标、里程碑和总结改为深灰。总览页只强调年度目标达成率，其余指标以字号和粗体区分。重点工作、前后对照与经费页保留“目标 → 举措 → 证据 → 成效”。
- 科研中英文各 **16 页**；管理红、蓝两套均有中英文，各 **14 页**；共六套，每套 **12 个命名版式**；16:9。第 12 个版式可直接输入文字与插入图片。
- 科研第 15–16 页为配色说明；管理第 14 页为使用说明，正式汇报前删除。科研第 14 页为补充材料；第 8 页 FeGd 实例可按需删除。

打开 `.pptx` 浏览完整示例，或双击 `.potx` 创建新演示文稿。复制最相近的示例页再替换内容，可保留完整组件；使用“开始 → 新建幻灯片”的命名版式创建新页。图片可“更改图片”，图表可“编辑数据”，标识和页脚可在“视图 → 幻灯片母版”修改。方括号是待填写内容。示例曲线、预算柱图和计划条形均非真实结果。

配色详见 [Color_Guide.md](Color_Guide.md)。PDF 预览与总览图位于 `artifacts/previews/`；均由 Microsoft PowerPoint 导出。

## English

This update retains the user's preferred v2 layout and the approved question / innovation / evidence / result structure. Management now has restrained red (`#B00000`) and QB navy (`#092E77`) alternatives. Theme color is reserved for titles, table headers and selected key values. Body text, objectives, milestones and summaries use dark gray. The overview highlights only annual target attainment; adjust that emphasis to the most important metric when filling the template. Both themes preserve the supplied university logo and the same data-series colors.

Research CN/EN each contain **16 slides**; red and blue management CN/EN each contain **14 slides**. All six variants have **12 named layouts** in 16:9. Research slide 7 is the reusable two-panel evidence example; slide 8 is the approved FeGd worked example. Management progress, comparison and resource pages make objectives, evidence and outcomes explicit. Dense four-panel research pages preserve figure space and put the claim in the title.

Use `.pptx` to browse examples or `.potx` to start a new presentation. Duplicate an example to retain its components, or select a named layout under **Home → New Slide**. Layout 12 contains editable question/objective, approach/action, panel-caption, numeric-result and source placeholders. Use **Change Picture**, **Edit Data**, and **View → Slide Master** as appropriate. Check **Crop → Fit** after inserting a figure. Replace prompts and labelled synthetic data. Remove research slides 15–16 and management slide 14 before presenting; remove the FeGd example when irrelevant.

Read [Color_Guide.md](Color_Guide.md) for exact colors. Native PDF previews and slide indexes are in `artifacts/previews/`.

## Validation and reproduction

The delivery includes Microsoft PowerPoint 16 save/reopen results and content-preservation checks in `source/QA.md`. This verifies the installed Microsoft application, rather than inferring compatibility from LibreOffice or WPS. Other PowerPoint versions and computers have not been tested.

The generator and extracted reference assets are in `source/`. Original reference presentations were not modified. COSMAL framework illustrations remain attributed. The two FeGd figures are unchanged bitmap images from QB slide 9; their hashes are recorded in `source/assets/qb_manifest.json`. They are not editable charts. Original figure annotations, including Chinese text, remain in both language variants. The scientific content is reproduced from the supplied slides without independent revalidation. Other example curves, budgets and schedules remain explicitly illustrative.

Earlier editions, the pre-update backup and the superseded single-slide proposal have been removed. The approved structure is incorporated in these final files.

From the repository root, using the project-local `.venv` described in the [root README](../README.md) (Python 3.10 tested):

```bash
mkdir -p v2/intermediates
.venv/bin/python v2/source/build_templates.py
```

Dependencies are recorded in `source/requirements.txt`; do not copy the machine-specific environment. Generation writes all six decks to `intermediates/`. On Windows, run `v2/source/run_native.ps1` from the repository root to create the final `.pptx`, `.potx`, PDFs and PNGs in `artifacts/`, using verified Microsoft PowerPoint. Add `-ManagementOnly` when only management deliverables need exporting. The native automation helper uses an explicit Microsoft executable to avoid this computer’s WPS COM registration. It does not alter Office file associations or registry settings.

`source/verify_native.ps1` tests all formats, layout insertion and slide-text height; `source/verify_content.py` compares text, notes, pictures, chart data and tables with the generated inputs. `source/check_evidence_layout.py` fills the new layout with replacement text and images; `source/verify_evidence_layout.ps1` opens and renders those copies in PowerPoint. `source/make_indexes.py` builds contact sheets. Intermediate and round-trip scratch files, per-slide renders and layout-check images are omitted and ignored; regenerate them before rerunning checks. Script paths in this paragraph are relative to `v2/`. Run the content comparison after native verification has recreated the round-trip copies.
