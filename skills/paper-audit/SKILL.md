---
name: paper-audit
description: "Toolkit for auditing and repairing modeling contest papers: one submission gate, Word compliance scanning, claim inventory and numeric cross-check, citation/figure/equation cross-reference audit, internal numeric consistency, submission compliance, DOCX layout and PDF structural audit, SHA-256 delivery manifest, formula/subscript/TOC repair, fixture generation, and packaging. Use when verifying paper claims, fixing formatting, or assembling deliverables."
---

# Paper Audit Toolkit

## What is actually implemented

| Capability | Script | Status |
|-----------|--------|--------|
| Structured compliance scan (11 checks, `--json`) | `scripts/audit_docx.py` | ✅ read-only, tested |
| Cross-run chemical subscripts (`CO2/H2O/PM2.5/...`) | `scripts/fix_docx.py --subscripts` | ✅ tested, idempotent |
| Remove page-number restarts (any `start` value) | `scripts/fix_docx.py --page-numbers` | ✅ tested |
| Static TOC → real TOC field + `updateFields` | `scripts/fix_docx.py --toc` | ✅ tested |
| Strip Word auto-numbering from `[n]` references | `scripts/fix_docx.py --refs` | ✅ tested |
| Clean Chinese font attributes only (`w:rFonts`) | `scripts/fix_docx.py --fonts` | ✅ tested |
| `$$...$$` / `\[...\]` → OMML equations (incl. `groupChrPr` bug repair) | `scripts/fix_docx.py --formulas` | ⚠️ best-effort; malformed conversions skipped with warning |
| `Team <TEAM> Page {PAGE} of {NUMPAGES}` header fields | `scripts/fix_docx.py --header-team <TEAM>` | ✅ tested |
| Refresh fields + PDF export + continuous page check | `scripts/refresh_fields.py` | ✅ end-to-end (Windows + Word + pywin32 + pypdf) |
| Numeric claim inventory (table / narrative / abstract) | `scripts/claim_inventory.py` | ✅ tested |
| Claim ↔ reproduced value cross-check + evidence chain | `scripts/compare_claims.py` | ✅ tested |
| Submission compliance (naming, header, identity, citations, numbering, zip) | `scripts/compliance_check.py` | ✅ tested |
| Package three files + PDF page-header verification | `scripts/package_submission.py` | ✅ tested |
| Citation order / figure-table / equation cross-reference audit | `scripts/cross_ref_audit.py` | ✅ tested |
| Internal numeric consistency (abstract/body, totals, percentages) | `scripts/numerical_consistency.py` | ✅ tested |
| Single submission gate (orchestrates all checks, exit 0/1/2) | `scripts/gate.py` | ✅ tested |
| Reproducible synthetic defect fixture | `scripts/make_fixture.py` | ✅ tested |
| DOCX layout audit (A4, margins, fonts, spacing, captions, image DPI) | `scripts/layout_audit.py` | ✅ tested, opt-in `--layout` |
| PDF structure audit (size, blank pages, density, images, header order) | `scripts/pdf_audit.py` | ✅ tested, opt-in `--pdf-audit` |
| Delivery SHA-256 manifest generation / verification | `scripts/manifest.py` | ✅ tested, auto on packaging |
| Word field refresh (TOC page numbers, `Page X of Y`) | — (Word COM) | 📋 procedure in §6 |
| Figure visual content, baked-in Chinese, signature quality | — (manual) | 📋 always report `[需人工复核]` |

28 automated tests run in CI. Never claim a script did more than the table says.

## Workflow

### 1. Scan and repair formatting (deterministic loop)

```bash
S=skills/paper-audit/scripts
python $S/audit_docx.py paper.docx --json > audit_before.json
python $S/fix_docx.py paper.docx -o fixed.docx --all
python $S/audit_docx.py fixed.docx --json > audit_after.json
```

Read `audit_after.json`: `summary.verdict` must not be `BLOCK`. Every check carries a `fix_hint`; report unpassed checks by code, not as vague prose. Formula deps: `pip install latex2mathml mathml2omml`.

### 2. Build claim inventory and reproduce

**Always run the exact script the paper cites** on the actual data. A different script version or dataset turns a comparison into a false accusation. Keep the run log and CSV outputs.

```bash
python $S/claim_inventory.py fixed.docx --json claims.json --csv claims.csv
```

The inventory locates every numeric claim (table cell, narrative metric, abstract) with paragraph/cell coordinates and a `hint_metric`.

### 3. Cross-check numbers (evidence chain)

```bash
python $S/compare_claims.py --inventory claims.json --reproduced results.json \
    --out diff.md --json diff.json
```

`results.json` is a flat `{metric: value}` object (or `{"metrics": {...}}`); CSV long format `metric,value` also works. Use `--map mapping.json` when claim IDs need explicit metric names.

Verdicts: `exact` / `rounding` (within 0.5% by default) / `inconsistent` / `exact_by_value` / `no-source`. Report the `diff.md` table as the evidence chain: position / paper value / reproduced value / verdict. The script checks **numbers only** — figures, units and method equivalence still need human/agent review.

### 4. Compliance check

```bash
python $S/compliance_check.py --paper fixed.docx --problem B --team apmcm26308666 \
    --pdf fixed.pdf --control cns.pdf --zip support.zip --out compliance.md
```

Covers file naming, header/team consistency, identity leaks, Chinese residue, citation integrity (dangling / uncited / duplicate), figure/table numbering, likely raw data in support zip. Anything marked `manual_review: true` must be reported as `[需人工复核]`, not passed silently.

### 5. Format repair

```bash
python $S/fix_docx.py <paper> -o <fixed> --all
```

Or individual flags: `--subscripts --toc --page-numbers --refs --formulas --fonts`. The script never overwrites the input unless `-o` is omitted; in that case a `.bak` is created. Formula repair is best-effort; skipped formulas are printed with a warning.

### 6. Word field refresh (Windows, Word installed)

TOC page numbers and `Page X of Y` need Word to recalculate:

```powershell
$word=New-Object -ComObject Word.Application
$word.Visible=$false; $word.DisplayAlerts=0
$doc=$word.Documents.Open($path,$false,$false)
$doc.Fields.Update()
foreach($t in $doc.TablesOfContents){$t.Update()}
$doc.Repaginate()
foreach($t in $doc.TablesOfContents){$t.UpdatePageNumbers()}
$doc.Save()
$doc.ExportAsFixedFormat($pdf,17)
```

Verify PDF page text: first line `Team <number> Page 1 of N`, then increments continuously. `package_submission.py` automates this check.

### 7. Package

```bash
python $S/package_submission.py --problem B --team apmcm26308666 \
    --paper fixed.pdf --control cns.pdf --support-dir support/ \
    --out-dir deliverables/
```

Produces `<problem><team>.pdf`, `<problem><team>cns.pdf`, `<problem><team>fj.zip` (source + results + figures + AI declaration; raw-data-like names excluded), and verifies page headers. Signature quality and figure labels remain manual checks.

### 8. Single submission gate (recommended entrypoint)

When the user wants a verdict rather than a single check, run `gate.py`. It chains
formatting scan → optional deterministic repair → cross-reference audit → internal
numeric consistency → claim cross-check → compliance → packaging (+ SHA-256 manifest),
and returns one verdict with exit code `0=PASS / 1=WARN / 2=BLOCK`
(`--allow-warn` makes WARN exit 0).

```bash
S=skills/paper-audit/scripts
python $S/gate.py --paper paper.docx --fix \
    --problem B --team apmcm26308666 \
    --pdf paper.pdf --control cns.pdf \
    --support-dir support/ --out-dir deliverables/ \
    --reproduced results.json --layout --pdf-audit \
    --out gate.md --json gate.json
python $S/manifest.py --verify deliverables/manifest.sha256.json
```

- `--fix` shows a before/after comparison; pre-fix findings stay in the report as `[before]` informational rows and no longer block the post-fix verdict.
- Mechanical repair never hides semantic defects: dangling citations, abstract/body numeric conflicts, wrong table totals and claim mismatches remain BLOCK.
- `--layout` / `--pdf-audit` are opt-in because templates differ: stylistic deviations are `warn` with `[需人工复核]`, never presented as proof of a rule violation; image DPI and text density are estimates, not visual checks.
- Packaging writes `manifest.sha256.json` automatically; `--verify-manifest <path>` can fold an existing manifest into the gate. A valid manifest proves byte integrity only.
- Every `manual_review` row is listed under `Manual review required` as `[需人工复核]` — never silently passed.

To reproduce the full demo without a real paper:

```bash
python $S/make_fixture.py --out-dir /tmp/fixture
python $S/gate.py --paper /tmp/fixture/paper.docx --reproduced /tmp/fixture/results.json
```

## References
- `references/compliance_checklist.md` — APMCM/MCM/ICM rule checklist
- `references/gotchas.md` — hard-won lessons from real audits
- `tests/` — synthetic docx/pdf/zip fixtures showing every script's expected behavior
