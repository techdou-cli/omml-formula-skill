# OMML Formula Skill 🧮 | OMML 公式 Skill

<!-- techdou-show:begin -->

[简体中文](README.md)

![OMML Formula Skill project illustration](.github/readme/techdou-show.webp)

<!-- techdou-show:end -->

Replace placeholders in Word or PowerPoint with native, editable equations converted from LaTeX. The toolkit checks the resulting math structure and reports unresolved placeholders.

<a id="english"></a>

## Why placeholders?

PowerPoint can ignore a bare `m:oMath` node even when its XML is valid. Start with `{{OMML:id}}` placeholders in ordinary paragraphs or text boxes. Pandoc converts the LaTeX to a temporary DOCX, and the injector extracts its Office Math Markup Language (OMML) and replaces the placeholders. Word uses `m:oMathPara` or `m:oMath`, and PowerPoint uses `a14:m > m:oMathPara`. [Implementation details](references/implementation-notes.md)

## Core capabilities

| Command | Purpose |
| --- | --- |
| [latex_to_omml.py](scripts/latex_to_omml.py) | Convert one LaTeX expression through Pandoc and extract OMML |
| [insert_word_omml.py](scripts/insert_word_omml.py) | Replace DOCX placeholders with inline or standalone equations |
| [inject_ppt_omml.py](scripts/inject_ppt_omml.py) | Replace PPTX placeholders with PowerPoint math objects |
| [validate_office_math.py](scripts/validate_office_math.py) | Check for unresolved placeholders, equation counts, and PowerPoint math contexts |
| [preflight_check.py](scripts/preflight_check.py) | Check Pandoc and the Python dependencies |
| [extract_office_math.py](scripts/extract_office_math.py) | Extract formula XML from Office files for diagnosis |
| [render_latex_assets.py](scripts/render_latex_assets.py) | Generate fallback PNGs for display-only formulas |

## Quick start

### Install dependencies

Use Python 3.10+, Pandoc on PATH, and the Python packages in [requirements.txt](requirements.txt): `lxml`, `python-docx`, and `python-pptx`. For optional PNG fallback rendering, run `pip install -r requirements-optional.txt` to install matplotlib.

```bash
pandoc --version
pip install -r requirements.txt
python scripts/preflight_check.py
```

### Prepare formulas and placeholders

Save the definitions as `formulas.json`. Use stable ASCII IDs for entries and define custom macros under `macros`. [Complete formula example](examples/formulas.json)

```json
{
  "macros": { "\\E": "\\mathbb{E}", "\\R": "\\mathbb{R}" },
  "formulas": [
    {
      "id": "routing_weight",
      "latex": "\\alpha_{i,m}=\\frac{\\exp(z_{i,m})}{\\sum_{m'}\\exp(z_{i,m'})}",
      "display": true,
      "mode": "omml",
      "alt": "softmax routing weight over modalities"
    }
  ]
}
```

Place `{{OMML:routing_weight}}` in the input file, preferably in its own paragraph or text box. See the [Word example](examples/word_placeholder_example.txt) and [PowerPoint example](examples/ppt_placeholder_example.txt).

### Inject and validate

Choose the injection command for the input format and write to the specified output file.

```bash
python scripts/insert_word_omml.py \
  --input input.docx \
  --formulas formulas.json \
  --output output.docx

python scripts/inject_ppt_omml.py \
  --input input.pptx \
  --formulas formulas.json \
  --output output.pptx
```

```bash
python scripts/validate_office_math.py output.docx --strict
python scripts/validate_office_math.py output.pptx --strict --json
```

Once structural validation passes, open the finished file in Microsoft Word or PowerPoint to confirm that the equations render and can be edited. Verify LibreOffice or WPS compatibility separately in the intended application.

## Agent workflow

Use `--dry-run --json` to preview a change. Injection converts only formulas referenced by the input document. `--strict` makes validation failures available through the exit code. Use PowerPoint's `--scope all` when placeholders may also appear in notes, masters, or layouts. [Agent integration](references/agent-integration.md)

## Choosing a formula format

Use OMML for standard inline or display math, fractions, sums, integrals, and matrices. Split dense derivations and expand custom macros through `macros`. For TikZ, minipage, or text-heavy layouts, prepare a separate image if a display-only result is acceptable. Keep OMML and verify it in Office when editing is required.

The supported `mode` values are `omml` (convert and inject), `auto` (currently treated as OMML), and `image` (fallback asset only).

## Command reference

```bash
python scripts/preflight_check.py --json
python scripts/insert_word_omml.py --input input.docx --formulas formulas.json --output output.docx --dry-run --json
python scripts/inject_ppt_omml.py --input in.pptx --formulas f.json --output out.pptx --scope all
python scripts/extract_office_math.py out.docx
python scripts/render_latex_assets.py --formulas f.json --out-dir assets/
python scripts/smoke_test.py
```

## Limits

The injectors rebuild affected paragraphs, preserving paragraph properties and the first text run's style. Other run-level styles can be lost, so keep equations in their own paragraphs or text boxes when possible. This workflow handles mathematics in DOCX and PPTX. Use the appropriate tools for web math, full LaTeX documents, and publication typesetting.

## Documentation

- [SKILL.md](SKILL.md) and the [user workflow](references/workflow.md).
- [Implementation notes](references/implementation-notes.md), [troubleshooting](references/troubleshooting.md), and [agent integration](references/agent-integration.md).
- [Skill quality review](references/skill-quality-review.md) and [changelog](CHANGELOG.md).

## License

[MIT](LICENSE).
