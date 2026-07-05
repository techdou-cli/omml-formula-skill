# OMML Formula Skill v3

Convert LaTeX formulas into editable Office Math (OMML) in Word DOCX and PowerPoint PPTX files.

This package is designed as an Agent Skill: `SKILL.md` gives concise instructions, `references/` contains on-demand details, and `scripts/` contains deterministic helpers that agents can run without loading script contents into context.

## Why this exists

DOCX/PPTX files are XML containers, but Office does not render every legal XML node as a visible object. PowerPoint often ignores a bare `<m:oMath>` inserted directly inside a DrawingML paragraph. This skill uses a placeholder-first workflow:

```text
LaTeX → Pandoc temporary DOCX → extract OMML → replace {{OMML:id}} placeholders
```

PowerPoint formulas are wrapped as `a14:m + m:oMathPara`; Word formulas are inserted as `m:oMathPara` for block equations and `m:oMath` for inline equations.

## Install

```bash
pandoc --version
pip install -r requirements.txt
```

Optional PNG fallback:

```bash
pip install -r requirements-optional.txt
```

Run the preflight check:

```bash
python scripts/preflight_check.py
```

## Quick usage

### Word

Create a DOCX containing placeholders:

```text
The loss is {{OMML:bce_loss}}.

{{OMML:eq1}}
```

Inject editable formulas:

```bash
python scripts/insert_word_omml.py \
  --input input.docx \
  --formulas examples/formulas.json \
  --output output.docx
```

### PowerPoint

Create a PPTX containing text placeholders:

```text
{{OMML:eq1}}
Routing: {{OMML:routing_weight}}
```

Inject editable formulas:

```bash
python scripts/inject_ppt_omml.py \
  --input input.pptx \
  --formulas examples/formulas.json \
  --output output.pptx
```

If placeholders may be in speaker notes, masters, or layouts:

```bash
python scripts/inject_ppt_omml.py \
  --input input.pptx \
  --formulas examples/formulas.json \
  --output output.pptx \
  --scope all
```

## Agent-friendly dry runs

```bash
python scripts/insert_word_omml.py --input input.docx --formulas formulas.json --output output.docx --dry-run --json
python scripts/inject_ppt_omml.py --input input.pptx --formulas formulas.json --output output.pptx --dry-run --json
```

The injectors convert only formula IDs referenced by placeholders in the target file. This prevents unused broken formulas from failing a run.

## Validate

```bash
python scripts/validate_office_math.py output.docx --strict
python scripts/validate_office_math.py output.pptx --strict
python scripts/validate_office_math.py output.pptx --json > math_report.json
```

Validation checks unresolved placeholders, OMML counts, and PowerPoint `m:oMath` nodes outside `a14:m`. It cannot prove GUI rendering, so final files should be opened in Microsoft Word/PowerPoint.

## Smoke test

```bash
python scripts/smoke_test.py
```

This creates placeholder DOCX/PPTX files under `tests/out/`, injects formulas, and validates the results.

## Optional fallback assets

For formulas that must be visible but do not need Office editability:

```bash
python scripts/render_latex_assets.py \
  --formulas examples/formulas.json \
  --out-dir tests/out/formula-assets
```

PNG fallback is not editable. Use it only when OMML conversion or PowerPoint rendering is unreliable and display reliability is more important than editability.
