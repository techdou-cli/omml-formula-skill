# OMML Formula Skill 🧮 | OMML 公式 Skill

<!-- techdou-show:begin -->

[English](README.en.md)

![OMML Formula Skill 项目配图](.github/readme/techdou-show.webp)

<!-- techdou-show:end -->

把 LaTeX 公式填进 Word 或 PowerPoint 的占位符，输出可在 Office 中编辑的原生公式。工具会检查公式结构，并报告未替换的占位符。

<a id="中文"></a>

## 它解决什么问题？

PowerPoint 可能忽略直接插入的 `m:oMath` 节点，即使 XML 本身合法。先把 `{{OMML:id}}` 写进正常的段落或文本框，再用 Pandoc 把 LaTeX 转成临时 DOCX，从中提取 Office Math Markup Language（OMML），最后替换占位符。Word 采用 `m:oMathPara` 或 `m:oMath`，PowerPoint 使用 `a14:m > m:oMathPara` 的数学上下文。[实现说明](references/implementation-notes.md)

## 核心能力

| 命令 | 用途 |
| --- | --- |
| [latex_to_omml.py](scripts/latex_to_omml.py) | 用 Pandoc 转换单条 LaTeX 数学表达式并提取 OMML |
| [insert_word_omml.py](scripts/insert_word_omml.py) | 替换 DOCX 中的占位符，支持行内和独立公式 |
| [inject_ppt_omml.py](scripts/inject_ppt_omml.py) | 为 PPTX 占位符注入 PowerPoint 数学对象 |
| [validate_office_math.py](scripts/validate_office_math.py) | 检查残留占位符、公式数量与 PowerPoint 数学上下文 |
| [preflight_check.py](scripts/preflight_check.py) | 检查 Pandoc 和 Python 依赖 |
| [extract_office_math.py](scripts/extract_office_math.py) | 从 Office 文档提取公式 XML，便于排错 |
| [render_latex_assets.py](scripts/render_latex_assets.py) | 生成备用 PNG，适合只需展示的公式 |

## 快速开始

### 安装依赖

需要 Python 3.10+、PATH 中可用的 Pandoc，以及 [requirements.txt](requirements.txt) 中的 `lxml`、`python-docx` 和 `python-pptx`。选用 PNG 回退时，运行 `pip install -r requirements-optional.txt` 安装可选的 matplotlib。

```bash
pandoc --version
pip install -r requirements.txt
python scripts/preflight_check.py
```

### 准备公式和占位符

把公式保存为 `formulas.json`。用稳定的 ASCII 字符作为公式 ID，并在 `macros` 中声明自定义宏。[完整公式样例](examples/formulas.json)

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

在输入文件的合适位置放入 `{{OMML:routing_weight}}`。公式尽量单独占一个段落或文本框。[Word 占位示例](examples/word_placeholder_example.txt)和 [PowerPoint 占位示例](examples/ppt_placeholder_example.txt)可用于核对写法。

### 注入并验证

根据输入类型选择一条注入命令，将结果写入指定输出文件。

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

结构验证通过后，在 Microsoft Word 或 PowerPoint 中打开成稿，检查公式显示和可编辑性。LibreOffice 和 WPS 的兼容性需在实际宿主中单独复核。

## Agent 友好设计

`--dry-run --json` 适合先预览，注入时只转换目标文件实际引用的公式。`--strict` 用退出码表示结构验证失败。PowerPoint 的 `--scope all` 用于有意扫描备注、母版和版式中的占位符。[Agent 集成说明](references/agent-integration.md)

## 公式路由策略

普通行内公式、分数、求和、积分和矩阵优先用 OMML。复杂推导可拆分，自定义宏先通过 `macros` 展开。TikZ、minipage 或文字密集排版可另行准备显示用图片。公式必须可编辑时，优先保留 OMML 并在 Office 验证。只需显示时可使用图片回退。

`mode` 支持 `omml`（转换并注入）、`auto`（当前按 OMML 处理）与 `image`（仅作图片回退）。

## 命令速查

```bash
python scripts/preflight_check.py --json
python scripts/insert_word_omml.py --input input.docx --formulas formulas.json --output output.docx --dry-run --json
python scripts/inject_ppt_omml.py --input in.pptx --formulas f.json --output out.pptx --scope all
python scripts/extract_office_math.py out.docx
python scripts/render_latex_assets.py --formulas f.json --out-dir assets/
python scripts/smoke_test.py
```

## 技术约束

注入器会重建受影响的段落，保留段落属性和首个文字片段的样式。混合样式的局部格式可能丢失，建议让公式独占段落或文本框。该技能处理 DOCX 和 PPTX 中的数学公式。网页公式、完整 LaTeX 文档和出版排版应使用各自的工具链。

## 文档索引

- [SKILL.md](SKILL.md) 与[详细工作流](references/workflow.md)。
- [实现细节](references/implementation-notes.md)、[排错](references/troubleshooting.md)与 [Agent 集成](references/agent-integration.md)。
- [质量评审](references/skill-quality-review.md)与[变更记录](CHANGELOG.md)。

## 许可证

[MIT](LICENSE)。
