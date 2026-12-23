# Paper Auditor — 建模竞赛论文核查官

An AI expert that audits modeling-contest papers: verifies paper claims against reproduced code/data, checks submission compliance, repairs Word formatting, and assembles the final delivery package through a single submission gate.

## Type

Agent (single AI expert). Category: 10-ProjectQuality. Version: 1.4.0.

## What actually works

All scripts live in `skills/paper-audit/scripts/` and are covered by automated tests (31 tests, CI on every push).

| Script | Function | Status |
|--------|----------|--------|
| `audit_docx.py` | Structured compliance scan (`--json`): placeholders, visible Chinese vs XML-attribute Chinese, `$$`, literal chemical formulas, TOC field, header, page restarts, trailing whitespace, ref numbering, OMML/subscript counts | ✅ tested |
| `fix_docx.py` | Mechanical repairs: cross-run chemical subscripts (`CO2/H2O/PM2.5/NO2/CH4`), TOC field, page-number restarts, reference auto-numbering, Chinese font attributes, `$$`/`\[...\]` → OMML (incl. `groupChrPr` bug repair), `--header-team` PAGE/NUMPAGES fields | ✅ tested (formula conversion best-effort) |
| `refresh_fields.py` | Refresh TOC + PAGE/NUMPAGES fields, export PDF, verify continuous page numbering | ✅ end-to-end (Windows + Word + pywin32 + pypdf) |
| `claim_inventory.py` | Extract every numeric claim (tables, narrative, abstract) into a located JSON/CSV inventory | ✅ tested |
| `compare_claims.py` | Cross-check inventory against reproduced CSV/JSON outputs; classify exact / rounding / inconsistent / exact_by_value / no-source; emit evidence-chain Markdown | ✅ tested |
| `compliance_check.py` | Checklist automation: naming, header/team consistency, identity leaks, Chinese residue, citation integrity (dangling/uncited/duplicate), figure/table numbering, raw-data exclusion in zip | ✅ tested |
| `package_submission.py` | Assemble `<problem><team>.pdf / cns.pdf / fj.zip`, exclude raw data, verify PDF page headers are continuous `Team <no> Page i of N` | ✅ tested |
| `cross_ref_audit.py` | Citations `[1,3-5]` expansion, sequential-coding first-appearance order + renumbering map, figure/table caption vs in-text reference, equation numbering | ✅ tested |
| `numerical_consistency.py` | Internal numeric consistency: abstract vs body, table Total-row recomputation, percentage shares, decimal drift, percent/fraction ambiguity | ✅ tested |
| `gate.py` | **Single submission gate**: chains all checks + optional `--fix`, unified findings, exit `0=PASS / 1=WARN / 2=BLOCK`, lists every `[需人工复核]` item | ✅ tested |
| `make_fixture.py` | Generate a reproducible synthetic defect fixture (`paper.docx`, `paper.pdf`, `cns.pdf`, `results.json`, `support/`) | ✅ tested |
| `layout_audit.py` | DOCX layout: A4 size, margins, body font size/line spacing consistency, header + PAGE field, heading hierarchy, figure/table captions, image DPI estimate | ✅ tested |
| `pdf_audit.py` | PDF structure: readability/encryption, page size uniformity, blank/near-blank pages, text density, image XObjects, header page sequence | ✅ tested |
| `manifest.py` | SHA-256 delivery manifest generation and `--verify` integrity check | ✅ tested |

### Honest boundaries

- **Formula repair** (`$$` / `\[...\]` → OMML) needs `pip install latex2mathml mathml2omml`; malformed conversions are skipped with a warning, never silently mangled.
- **Word field refresh** (TOC page numbers, `Page X of Y`) requires Word COM on Windows — see `skills/paper-audit/SKILL.md` §6.
- **Claim cross-check verifies numbers only**. Figure visuals, unit consistency, methodological equivalence, Chinese text baked into PNGs, and signature quality are explicitly marked `[需人工复核]` rather than silently passed.
- `compliance_check.py` / `package_submission.py` flag likely raw-data files by name; the final exclusion decision remains with the human reviewer.
- `cross_ref_audit.py` / `numerical_consistency.py` are text-level checks: caption semantics, units, dimension analysis, and whether a percentage column is meant to sum to 100% are flagged for manual review rather than silently passed.
- `gate.py --fix` keeps pre-fix findings as `[before]` informational rows for the audit trail; mechanical repair never clears semantic defects (dangling citations, abstract/body numeric conflicts, wrong totals, claim mismatches).
- `layout_audit.py` / `pdf_audit.py` are **opt-in** (`--layout` / `--pdf-audit`): contest templates vary, so stylistic deviations are `warn` with `[需人工复核]` rather than blocking a valid submission; image DPI and text density are estimates from OOXML/pypdf, not visual verification.
- Packaging via `gate.py --out-dir` writes `manifest.sha256.json` for the three deliverables; verify before upload with `manifest.py --verify`. A valid manifest proves byte-level integrity, not that the contents are correct.

## End-to-end workflow

One command for a verdict (recommended):

```bash
S=skills/paper-audit/scripts
python $S/gate.py --paper paper.docx --fix \
    --problem B --team apmcm26308666 \
    --pdf paper.pdf --control cns.pdf \
    --support-dir support/ --out-dir deliverables/ \
    --reproduced results.json --layout --pdf-audit \
    --out gate.md --json gate.json
python $S/manifest.py --verify deliverables/manifest.sha256.json
# exit code: 0 PASS / 1 WARN / 2 BLOCK (--allow-warn makes WARN exit 0)
```

Or run each stage explicitly:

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

# 4. Cross-references & internal numeric consistency
python $S/cross_ref_audit.py fixed.docx --out cross_ref.md
python $S/numerical_consistency.py fixed.docx --out numbers.md

# 5. Layout, PDF structure & delivery manifest
python $S/layout_audit.py fixed.docx --json > layout.json
python $S/pdf_audit.py fixed.pdf --team apmcm26308666 --json > pdf.json
python $S/manifest.py --dir deliverables/ --out deliverables/manifest.sha256.json
```

To see the entire toolkit on a reproducible defective paper without bringing your own files:

```bash
python $S/make_fixture.py --out-dir /tmp/fixture
python $S/gate.py --paper /tmp/fixture/paper.docx --reproduced /tmp/fixture/results.json
```

## Example prompts

- 帮我核查这篇论文的数据和图表是否与代码运行结果一致
- 检查论文是否符合 APMCM 提交规范，列出所有违规项
- 修复论文的下标、公式、目录和页码，并打包提交材料

## Tests

```bash
pip install -r requirements.txt
python -m pytest -q tests
```

Synthetic `.docx` / `.pdf` / `.zip` fixtures cover cross-run subscripts, idempotent repair, audit verdicts, claim classification, citation integrity, PDF header continuity and raw-data exclusion, plus v1.2 sequential citation order, figure/table cross-references, abstract/body numeric conflicts, table total recomputation, and before/after gate behavior, plus v1.3 layout rules, PDF structural checks and SHA-256 manifest tamper detection. CI runs the same suite, CLI smoke checks, and an end-to-end gate run on the generated defect fixture.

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
- `skills/paper-audit/scripts/` — 13 audited scripts listed above
- `skills/paper-audit/references/` — compliance checklist, gotchas
- `requirements.txt` — Python dependencies for tests and scripts
- `tests/` — 31 tests over synthetic docx/pdf/zip fixtures
- `.github/workflows/ci.yml` — pytest + CLI smoke checks
- `avatars/expert.png` — 512×512 avatar

## License

MIT
