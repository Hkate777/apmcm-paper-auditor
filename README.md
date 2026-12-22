# Paper Auditor — 建模竞赛论文核查官

An AI expert that audits modeling-contest papers: verifies paper claims against reproduced code/data, checks submission compliance, repairs Word formatting, and assembles the final delivery package.

## Type

Agent (single AI expert). Category: 10-ProjectQuality. Version: 1.1.0.

## What actually works

All scripts live in `skills/paper-audit/scripts/` and are covered by automated tests (14 tests, 91% statement coverage, CI on every push).

| Script | Function | Status |
|--------|----------|--------|
| `audit_docx.py` | Structured compliance scan (`--json`): placeholders, visible Chinese vs XML-attribute Chinese, `$$`, literal chemical formulas, TOC field, header, page restarts, trailing whitespace, ref numbering, OMML/subscript counts | ✅ tested |
| `fix_docx.py` | Mechanical repairs: cross-run chemical subscripts (`CO2/H2O/PM2.5/NO2/CH4`), TOC field, page-number restarts, reference auto-numbering, Chinese font attributes, `$$`/`\[...\]` → OMML | ✅ tested (formula conversion best-effort) |
| `claim_inventory.py` | Extract every numeric claim (tables, narrative, abstract) into a located JSON/CSV inventory | ✅ tested |
| `compare_claims.py` | Cross-check inventory against reproduced CSV/JSON outputs; classify exact / rounding / inconsistent / exact_by_value / no-source; emit evidence-chain Markdown | ✅ tested |
| `compliance_check.py` | Checklist automation: naming, header/team consistency, identity leaks, Chinese residue, citation integrity (dangling/uncited/duplicate), figure/table numbering, raw-data exclusion in zip | ✅ tested |
| `package_submission.py` | Assemble `<problem><team>.pdf / cns.pdf / fj.zip`, exclude raw data, verify PDF page headers are continuous `Team <no> Page i of N` | ✅ tested |

### Honest boundaries

- **Formula repair** (`$$` / `\[...\]` → OMML) needs `pip install latex2mathml mathml2omml`; malformed conversions are skipped with a warning, never silently mangled.
- **Word field refresh** (TOC page numbers, `Page X of Y`) requires Word COM on Windows — see `skills/paper-audit/SKILL.md` §6.
- **Claim cross-check verifies numbers only**. Figure visuals, unit consistency, methodological equivalence, Chinese text baked into PNGs, and signature quality are explicitly marked `[需人工复核]` rather than silently passed.
- `compliance_check.py` / `package_submission.py` flag likely raw-data files by name; the final exclusion decision remains with the human reviewer.

## End-to-end workflow

```bash
S=skills/paper-audit/scripts

# 1. Scan & repair formatting (check -> fix -> re-check)
python $S/audit_docx.py paper.docx --json > audit_before.json
python $S/fix_docx.py paper.docx -o fixed.docx --all
python $S/audit_docx.py fixed.docx --json > audit_after.json

# 2. Fact reproduction: enumerate paper claims, compare with real outputs
python $S/claim_inventory.py fixed.docx --json claims.json --csv claims.csv
python $S/compare_claims.py --inventory claims.json --reproduced results.json \
    --out diff.md --json diff.json

# 3. Compliance check & packaging
python $S/compliance_check.py --paper fixed.docx --problem B --team apmcm26308666 \
    --pdf fixed.pdf --control cns.pdf --zip support.zip --out compliance.md
python $S/package_submission.py --problem B --team apmcm26308666 \
    --paper fixed.pdf --control cns.pdf --support-dir support/ --out-dir deliverables/
```

## Example prompts

- 帮我核查这篇论文的数据和图表是否与代码运行结果一致
- 检查论文是否符合 APMCM 提交规范，列出所有违规项
- 修复论文的下标、公式、目录和页码，并打包提交材料

## Tests

```bash
pip install python-docx pypdf reportlab pytest
python -m pytest -q tests
```

Synthetic `.docx` / `.pdf` / `.zip` fixtures cover cross-run subscripts, idempotent repair, audit verdicts, claim classification, citation integrity, PDF header continuity and raw-data exclusion. CI runs the same suite plus CLI smoke checks.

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
- `skills/paper-audit/SKILL.md` — scripted workflow + implementation status table
- `skills/paper-audit/scripts/` — 6 audited scripts listed above
- `skills/paper-audit/references/` — compliance checklist, gotchas
- `tests/` — 14 tests over synthetic docx/pdf/zip fixtures
- `.github/workflows/ci.yml` — pytest + CLI smoke checks
- `avatars/expert.png` — 512×512 avatar

## License

MIT
