---
name: paper-audit
description: "Toolkit for auditing and repairing modeling contest papers: Word compliance scanning, formula/subscript/TOC repair, and submission packaging. Use when verifying paper claims, fixing formatting, or assembling deliverables."
---

# Paper Audit Toolkit

## What is actually implemented

| Capability | Script | Status |
|-----------|--------|--------|
| Compliance scan (placeholders, Chinese, `$$`, CO2, subscripts, TOC, header, whitespace; `--json`) | `scripts/audit_docx.py` | ✅ unit-tested |
| Chemical subscripts: literal `CO2` → real subscript runs | `scripts/fix_docx.py --subscripts` | ✅ unit-tested |
| Remove page-number restarts for continuous numbering | `scripts/fix_docx.py --page-numbers` | ✅ unit-tested |
| Static TOC paragraphs → real TOC field + `updateFields` | `scripts/fix_docx.py --toc` | ✅ unit-tested |
| Strip Word auto-numbering from `[n]` references | `scripts/fix_docx.py --refs` | ✅ unit-tested |
| Replace Chinese font names in XML attributes | `scripts/fix_docx.py --fonts` | ✅ unit-tested |
| `Team <TEAM> Page {PAGE} of {NUMPAGES}` header fields | `scripts/fix_docx.py --header-team <TEAM>` | ✅ unit-tested + end-to-end |
| `$$...$$` → OMML equation objects (incl. `groupChrPr` bug repair) | `scripts/fix_docx.py --formulas` | ✅ unit-tested (6 formulas); best-effort for exotic LaTeX |
| Refresh TOC/PAGE fields + PDF export + continuous page-number check | `scripts/refresh_fields.py` | ✅ end-to-end (Windows + Word + pywin32 + pypdf) |
| Fact reproduction (run cited script, compare numbers) | — (agent workflow) | 📋 see §1–3 below |
| Submission packaging | — (agent workflow) | 📋 see §7 below |

Fact reproduction, compliance judgment and packaging are **agent reasoning tasks**, not scripted. The scripts handle mechanical docx edits only.

Run `python -m unittest discover -s tests -v` to verify all 8 scripted capabilities.

## Workflow

### 1. Build claim inventory
Extract every number from the paper (tables, figures, abstract, narrative) into a list. Locate the exact script the paper cites. Never compare against a different script version or dataset.

### 2. Reproduce
Run the cited script on the actual data:
```
python <cited_script>.py --data_dir <dir> --out_dir <results>
```
Record CSV outputs and figure paths. Keep the log.

### 3. Cross-check
Compare paper values vs reproduced values per cell. Classify: exact / rounding / inconsistent / no-source. For "no-source" tables, run a dedicated script or recommend deletion.

### 4. Compliance scan
```
python scripts/audit_docx.py <paper.docx>
```

### 5. Format repair
```
python scripts/fix_docx.py <paper.docx> -o <fixed.docx> --all --header-team <TEAM>
```
Or select individual fixes: `--subscripts --toc --page-numbers --refs --formulas --fonts --header-team <TEAM>`.
The script never overwrites the input unless `-o` is omitted; in that case a `.bak` is created.
Formula deps: `pip install latex2mathml mathml2omml`.

### 6. Word field refresh (Windows, Word installed)
```
python scripts/refresh_fields.py <fixed.docx> -o <team>.pdf
```
Updates TOC + PAGE/NUMPAGES fields, exports PDF, verifies continuous page numbering.
Deps: `pip install pywin32 pypdf`. Manual PowerShell COM fallback in `references/gotchas.md`.

### 7. Package
- `<problem><team>.pdf` — paper
- `<problem><team>cns.pdf` — signed control sheet
- `<problem><team>fj.zip` — source + results + figures + AI declaration (exclude original competition data)

## References
- `references/compliance_checklist.md` — APMCM/MCM/ICM rule checklist
- `references/gotchas.md` — hard-won lessons from real audits
