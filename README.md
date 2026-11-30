# Research and management presentation templates

The final edition is **v2.1**, kept under `v2/`. It combines the approved red COSMAL / annual-report styling with the question, innovation, evidence and result structure. Earlier editions and superseded proposals have been removed.

Private repository: [zhuzibn/presentation-templates](https://github.com/zhuzibn/presentation-templates).

| Template | Example presentation | Reusable template | Slides / layouts |
| --- | --- | --- | --- |
| Research 中文 | [PPTX](v2/artifacts/Research_CN.pptx) | [POTX](v2/artifacts/Research_CN.potx) | 16 / 12 |
| Research English | [PPTX](v2/artifacts/Research_EN.pptx) | [POTX](v2/artifacts/Research_EN.potx) | 16 / 12 |
| Management 中文 | [PPTX](v2/artifacts/Management_CN.pptx) | [POTX](v2/artifacts/Management_CN.potx) | 14 / 12 |
| Management English | [PPTX](v2/artifacts/Management_EN.pptx) | [POTX](v2/artifacts/Management_EN.potx) | 14 / 12 |

Open a PPTX to browse examples, or a POTX to create a presentation. Replace prompts and illustrative data before use. See the [bilingual guide](v2/README.md), [color guide](v2/Color_Guide.md), [PDF previews and slide indexes](v2/artifacts/previews/), and [verification report](v2/source/QA.md).

## Rebuild and verification

Source scripts, assets and pinned Python dependencies are in `v2/source/`. Create your own Python environment from [requirements.txt](v2/source/requirements.txt); Microsoft PowerPoint 16 on Windows is required for native export and checks. From the repository root:

```bash
mkdir -p v2/intermediates
python v2/source/build_templates.py
```

```powershell
& ./v2/source/run_native.ps1
& ./v2/source/verify_native.ps1
```

After native export and round-trip checks, run `python v2/source/verify_content.py`. Use the additional commands in the [v2 guide](v2/README.md) to check layout reuse and rebuild preview indexes. Generated intermediates, round-trips and individual slide renders are ignored; final files, previews, source and verification records are tracked.

The eight final PowerPoint files were saved and reopened in Microsoft PowerPoint 16, with all 12 layouts checked. Recorded SHA-256 hashes are in `v2/source/content_validation.json`. Fonts are not embedded. The supplied scientific figures retain their original bitmap content and attribution; scientific claims were not independently revalidated.
