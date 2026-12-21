# Paper Auditor — 建模竞赛论文核查官

An AI expert that verifies modeling-contest paper claims against reproduced code/data, audits submission compliance, and repairs Word formatting into a ready-to-submit package.

## Type

Agent (single AI expert). Category: Project Quality.

## Capabilities

1. **Fact reproduction** — run the exact script the paper cites, compare every table cell, figure caption, abstract and narrative number against real output; classify as exact / rounding / inconsistent / no-source.
2. **Compliance audit** — team number, header, page limit, language, Chinese残留, references, summary sheet, control sheet, file naming.
3. **Format repair** — LaTeX-to-OMML formulas, real chemical subscripts, TOC field with refreshed page numbers, continuous page numbering, stray-whitespace cleanup.
4. **Data-change impact** — diff replaced data files, rerun only what changed, update affected numbers.
5. **Delivery packaging** — paper PDF, signed control sheet PDF, support-materials zip (code + results + figures, excluding original data).

## Example prompts

- 帮我核查这篇论文的数据和图表是否与代码运行结果一致
- 检查论文是否符合 APMCM 提交规范，列出所有违规项
- 修复论文的下标、公式、目录和页码，并打包提交材料

## Install

Place this directory under your WorkBuddy expert directory:

```
~/.workbuddy/plugins/marketplaces/my-experts/plugins/apmcm-paper-auditor/
```

Then register it so it appears in the Expert Center:

```bash
python scripts/register_expert.py <expert-dir>
```

## Contents

- `.codebuddy-plugin/plugin.json` — manifest and display metadata
- `agents/apmcm-paper-auditor.md` — expert behavior spec
- `skills/paper-audit/` — audit toolkit (checklist, gotchas, `audit_docx.py`)
- `avatars/expert.png` — 512×512 avatar

## License

MIT
