# Research and management presentation templates

The final edition is **v2.2**, kept under `v2/`. Research retains the approved red COSMAL styling; management offers restrained deep-red and QB navy-blue themes with dark body text and selective numeric emphasis. Both management themes retain the objective, action, evidence and result structure.

Private repository: [zhuzibn/presentation-templates](https://github.com/zhuzibn/presentation-templates).

| Template | Example presentation | Reusable template | Slides / layouts |
| --- | --- | --- | --- |
| Research 中文 | [PPTX](v2/artifacts/Research_CN.pptx) | [POTX](v2/artifacts/Research_CN.potx) | 16 / 12 |
| Research English | [PPTX](v2/artifacts/Research_EN.pptx) | [POTX](v2/artifacts/Research_EN.potx) | 16 / 12 |
| Management red 中文 | [PPTX](v2/artifacts/Management_CN.pptx) | [POTX](v2/artifacts/Management_CN.potx) | 14 / 12 |
| Management red English | [PPTX](v2/artifacts/Management_EN.pptx) | [POTX](v2/artifacts/Management_EN.potx) | 14 / 12 |
| Management blue 中文 | [PPTX](v2/artifacts/Management_Blue_CN.pptx) | [POTX](v2/artifacts/Management_Blue_CN.potx) | 14 / 12 |
| Management blue English | [PPTX](v2/artifacts/Management_Blue_EN.pptx) | [POTX](v2/artifacts/Management_Blue_EN.potx) | 14 / 12 |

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

Use `run_native.ps1 -ManagementOnly` to export just the four management decks without overwriting research deliverables. After native export and round-trip checks, run `.venv/bin/python v2/source/verify_content.py`. Use the additional commands in the [v2 guide](v2/README.md) to check layout reuse and rebuild preview indexes. Generated intermediates, round-trips and individual slide renders are ignored; final files, previews, source and verification records are tracked.

The twelve final PowerPoint files were saved and reopened in Microsoft PowerPoint 16, with all 12 layouts checked. Recorded SHA-256 hashes are in `v2/source/content_validation.json`. Fonts are not embedded. The supplied scientific figures retain their original bitmap content and attribution; scientific claims were not independently revalidated.
