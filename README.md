# Paper Auditor — 建模竞赛论文核查官

An AI expert that audits modeling-contest papers. It verifies paper claims against reproduced code/data, checks submission compliance, and repairs Word formatting via bundled scripts.

## Type

Agent (single AI expert). Category: 10-ProjectQuality.

## What actually works

### Automated scripts (`skills/paper-audit/scripts/`)

| Script | Function | Status |
|--------|----------|--------|
| `audit_docx.py` | Read-only scan: placeholders, Chinese chars, `$$`, literal `CO2`, subscript runs, TOC field, header, trailing whitespace | ✅ tested |
| `fix_docx.py --subscripts` | `CO2` → real subscript runs | ✅ tested |
| `fix_docx.py --page-numbers` | Remove section page-number restarts | ✅ tested |
| `fix_docx.py --toc` | Static TOC → real TOC field + `updateFields` | ✅ tested |
| `fix_docx.py --refs` | Strip Word auto-numbering from `[n]` references | ✅ tested |
| `fix_docx.py --fonts` | Replace Chinese font names in XML attributes | ✅ tested |
| `fix_docx.py --formulas` | `$$...$$` → OMML equations | ⚠️ best-effort; malformed conversions are skipped with a warning |

```bash
python skills/paper-audit/scripts/audit_docx.py paper.docx
python skills/paper-audit/scripts/fix_docx.py paper.docx -o fixed.docx --all
```

Formula repair needs `pip install latex2mathml mathml2omml`. Word field refresh (TOC page numbers, `Page X of Y`) requires Word COM on Windows — see `skills/paper-audit/SKILL.md` §6.

### Agent reasoning workflows (no script; guided by the agent)

- **Fact reproduction** — run the exact cited script, compare every paper number against real output, classify exact/rounding/inconsistent/no-source.
- **Compliance judgment** — team number, header, page limit, language, Chinese in figures, references, summary sheet, control sheet, file naming.
- **Packaging** — paper PDF, signed control sheet PDF, support zip (code + results + figures, excluding original data).

These are reasoning tasks performed by the agent following the workflow in `skills/paper-audit/SKILL.md`, not automated by the scripts.

## Example prompts

- 帮我核查这篇论文的数据和图表是否与代码运行结果一致
- 检查论文是否符合 APMCM 提交规范，列出所有违规项
- 修复论文的下标、公式、目录和页码，并打包提交材料

## Install

Place this directory under your WorkBuddy expert directory:

```
~/.workbuddy/plugins/marketplaces/my-experts/plugins/apmcm-paper-auditor/
```

Then register it:

```bash
python scripts/register_expert.py <expert-dir>
```

## Contents

- `.codebuddy-plugin/plugin.json` — manifest and display metadata
- `agents/apmcm-paper-auditor.md` — expert behavior spec
- `skills/paper-audit/SKILL.md` — audit workflow + implementation status table
- `skills/paper-audit/scripts/` — `audit_docx.py`, `fix_docx.py`
- `skills/paper-audit/references/` — compliance checklist, gotchas
- `avatars/expert.png` — 512×512 avatar

## License

MIT
