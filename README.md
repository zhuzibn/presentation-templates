# Research and management presentation templates

The maintained edition is **v2.4**, kept under `v2/`. Research uses navy blue and is available in Chinese and English. Management uses navy blue and is available in Chinese only, with dark body text, selective numeric emphasis and the objective, action, evidence and result structure. Retired red templates and English management templates are preserved in [backup](v2/backup/README.md).

Private repository: [zhuzibn/presentation-templates](https://github.com/zhuzibn/presentation-templates).

| Template | Example presentation | Reusable template | Slides / layouts |
| --- | --- | --- | --- |
| Research blue 中文 | [PPTX](v2/artifacts/Research_Blue_CN.pptx) | [POTX](v2/artifacts/Research_Blue_CN.potx) | 16 / 12 |
| Research blue English | [PPTX](v2/artifacts/Research_Blue_EN.pptx) | [POTX](v2/artifacts/Research_Blue_EN.potx) | 16 / 12 |
| Management blue 中文 | [PPTX](v2/artifacts/Management_Blue_CN.pptx) | [POTX](v2/artifacts/Management_Blue_CN.potx) | 14 / 12 |

Open a PPTX to browse examples, or a POTX to create a presentation. Replace prompts and illustrative data before use. See the [bilingual guide](v2/README.md), [color guide](v2/Color_Guide.md), [PDF previews and slide indexes](v2/artifacts/previews/), and [verification report](v2/source/QA.md).

Typography and spacing defaults for future template edits are in [AGENTS.md](AGENTS.md).

## Rebuild and verification

Source scripts, assets and pinned Python dependencies are in `v2/source/`. Use a project-local environment (tested with Python 3.10 on WSL); Microsoft PowerPoint 16 on Windows is required for native export and checks. Recreate the ignored `.venv` on each computer. From the repository root:

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r v2/source/requirements.txt
mkdir -p v2/intermediates
.venv/bin/python v2/source/build_templates.py
```

```powershell
& ./v2/source/run_native.ps1
& ./v2/source/verify_native.ps1
```

Use `run_native.ps1 -ManagementOnly` to export just the Chinese blue management deck. Build, export, validation and preview scripts target only the three maintained variants; older intermediate files and renders are ignored. After native export and round-trip checks, run `.venv/bin/python v2/source/verify_content.py`. Use the additional commands in the [v2 guide](v2/README.md) to check layout reuse and rebuild preview indexes. Generated intermediates, round-trips and individual slide renders are ignored; final files, previews, source, backups and verification records are tracked.

The six maintained PowerPoint files retain their previously verified Microsoft PowerPoint 16 exports, with all 12 layouts checked. This reorganization leaves every presentation and preview unchanged. Recorded SHA-256 hashes are in `v2/source/content_validation.json`; historical results for the full set are in `v2/backup/validation/`. Fonts are not embedded. The supplied scientific figures retain their original bitmap content and attribution; scientific claims were not independently revalidated.
