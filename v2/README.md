# Research and management templates — v2.1, approved QB update

Final PowerPoint files: **[`artifacts/`](artifacts/)**. This is the only retained edition.
Open `Research_CN.pptx`, `Research_EN.pptx`, `Management_CN.pptx`, or `Management_EN.pptx`.
The matching `.potx` files start new presentations. The optional local `Research_Management_Templates_v2.1.zip` contains the same repository layout and is excluded from Git to avoid duplicate binaries.

## 中文

本版保留用户选定的 v2 视觉风格，将已确认的 `QB-.pptx` 单页结构应用到中英文科研与管理模板。v2.1 是 v2 文件夹内的更新版本。

- **科研**：保留 COSMAL 红色渐变标题栏、双标识、白色画布和校园封面；结果页采用“科学问题 → 创新点 → 证据 → 关键结果”。第 7 页为空白可复用示例，第 8 页为用户确认的 FeGd 实例。
- **管理**：保留年度报告的深红封面、红色标题、浅灰分隔、指标表和年度计划；重点工作、前后对照与经费页强化“目标 → 举措 → 证据 → 成效”。
- 科研中英文各 **16 页**，管理中英文各 **14 页**；每套 **12 个命名版式**；16:9。新增第 12 个版式可直接输入文字与插入图片。
- 科研第 15–16 页为配色说明；管理第 14 页为使用说明，正式汇报前删除。科研第 14 页为补充材料；第 8 页 FeGd 实例可按需删除。

打开 `.pptx` 浏览完整示例，或双击 `.potx` 创建新演示文稿。复制最相近的示例页再替换内容，可保留完整组件；使用“开始 → 新建幻灯片”的命名版式创建新页。图片可“更改图片”，图表可“编辑数据”，标识和页脚可在“视图 → 幻灯片母版”修改。方括号是待填写内容。示例曲线、预算柱图和计划条形均非真实结果。

配色详见 [Color_Guide.md](Color_Guide.md)。PDF 预览与总览图位于 `artifacts/previews/`；均由 Microsoft PowerPoint 导出。

## English

This update retains the user's preferred v2 styling from `COSMAL_ppt_2026.01.pptx` and `2026年度报告.pptx`, and applies the approved question / innovation / evidence / result structure from `QB-.pptx`.

Research CN/EN each contain **16 slides**; management CN/EN each contain **14 slides**. All have **12 named layouts** in 16:9. Research slide 7 is the reusable two-panel evidence example; slide 8 is the approved FeGd worked example. Management progress, comparison and resource pages now make objectives, evidence and outcomes explicit. Dense four-panel research pages preserve figure space and put the claim in the title.

Use `.pptx` to browse examples or `.potx` to start a new presentation. Duplicate an example to retain its components, or select a named layout under **Home → New Slide**. Layout 12 contains editable question/objective, approach/action, panel-caption, numeric-result and source placeholders. Use **Change Picture**, **Edit Data**, and **View → Slide Master** as appropriate. Check **Crop → Fit** after inserting a figure. Replace prompts and labelled synthetic data. Remove research slides 15–16 and management slide 14 before presenting; remove the FeGd example when irrelevant.

Read [Color_Guide.md](Color_Guide.md) for exact colors. Native PDF previews and slide indexes are in `artifacts/previews/`.

## Validation and reproduction

The delivery includes Microsoft PowerPoint 16 save/reopen results and content-preservation checks in `source/QA.md`. This verifies the installed Microsoft application, rather than inferring compatibility from LibreOffice or WPS. Other PowerPoint versions and computers have not been tested.

The generator and extracted reference assets are in `source/`. Original reference presentations were not modified. COSMAL framework illustrations remain attributed. The two FeGd figures are unchanged bitmap images from QB slide 9; their hashes are recorded in `source/assets/qb_manifest.json`. They are not editable charts. Original figure annotations, including Chinese text, remain in both language variants. The scientific content is reproduced from the supplied slides without independent revalidation. Other example curves, budgets and schedules remain explicitly illustrative.

Earlier editions, the pre-update backup and the superseded single-slide proposal have been removed. The approved structure is incorporated in these final files.

From the repository root, using an environment with `source/requirements.txt` installed:

```bash
mkdir -p v2/intermediates
python v2/source/build_templates.py
```

Dependencies are recorded in `source/requirements.txt`; do not copy the machine-specific environment. Generation writes `intermediates/`. On Windows, run `v2/source/run_native.ps1` from the repository root to create the final `.pptx`, `.potx`, PDFs and PNGs in `artifacts/`, using verified Microsoft PowerPoint. The native automation helper uses an explicit Microsoft executable to avoid this computer’s WPS COM registration. It does not alter Office file associations or registry settings.

`source/verify_native.ps1` tests all formats, layout insertion and slide-text height; `source/verify_content.py` compares text, notes, pictures, chart data and tables with the generated inputs. `source/check_evidence_layout.py` fills the new layout with replacement text and images; `source/verify_evidence_layout.ps1` opens and renders those copies in PowerPoint. `source/make_indexes.py` builds contact sheets. Intermediate and round-trip scratch files, per-slide renders and layout-check images are omitted and ignored; regenerate them before rerunning checks. Script paths in this paragraph are relative to `v2/`. Run the content comparison after native verification has recreated the round-trip copies.
