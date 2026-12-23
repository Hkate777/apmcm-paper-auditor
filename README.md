# Paper Auditor — 建模竞赛论文核查官

An AI expert that audits modeling-contest papers. It verifies paper claims against reproduced code/data, checks submission compliance, and repairs Word formatting via bundled scripts.

## Type

Agent (single AI expert). Category: 10-ProjectQuality.

## What actually works

### Automated scripts (`skills/paper-audit/scripts/`)

| Script | Function | Status |
|--------|----------|--------|
| `audit_docx.py` | Read-only scan: placeholders, Chinese chars, `$$`, literal `CO2`, subscript runs, TOC field, header, trailing whitespace; `--json` for machine output | ✅ unit-tested |
| `fix_docx.py --subscripts` | `CO2` → real subscript runs | ✅ unit-tested |
| `fix_docx.py --page-numbers` | Remove section page-number restarts | ✅ unit-tested |
| `fix_docx.py --toc` | Static TOC → real TOC field + `updateFields` | ✅ unit-tested |
| `fix_docx.py --refs` | Strip Word auto-numbering from `[n]` references | ✅ unit-tested |
| `fix_docx.py --fonts` | Replace Chinese font names in XML attributes | ✅ unit-tested |
| `fix_docx.py --header-team <TEAM>` | Install `Team <TEAM> Page {PAGE} of {NUMPAGES}` fields | ✅ unit-tested + end-to-end |
| `fix_docx.py --formulas` | `$$...$$` → OMML equations, incl. repair for known `mathml2omml` `groupChrPr` bug | ✅ unit-tested (6 formulas); still best-effort for exotic LaTeX |
| `refresh_fields.py` | Refresh TOC + PAGE fields, export PDF, verify continuous page numbers | ✅ end-to-end (Windows + Word + pywin32 + pypdf) |

```bash
python skills/paper-audit/scripts/audit_docx.py paper.docx --json
python skills/paper-audit/scripts/fix_docx.py paper.docx -o fixed.docx --all --header-team apmcm26308666
python skills/paper-audit/scripts/refresh_fields.py fixed.docx -o Bapmcm26308666.pdf
```

Run tests: `python -m unittest discover -s skills/paper-audit/tests -v` (8 tests).

Optional deps: `pip install latex2mathml mathml2omml` (formulas), `pip install pywin32 pypdf` (field refresh, Windows only).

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
- `skills/paper-audit/scripts/` — `audit_docx.py`, `fix_docx.py`, `refresh_fields.py`
- `skills/paper-audit/tests/test_scripts.py` — 8 unit tests
- `skills/paper-audit/references/` — compliance checklist, gotchas
- `avatars/expert.png` — 512×512 avatar

## License

MIT
