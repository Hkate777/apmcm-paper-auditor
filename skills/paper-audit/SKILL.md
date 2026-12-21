---
name: paper-audit
description: "Toolkit for auditing and repairing modeling contest papers: Word compliance scanning, formula/subscript/TOC repair, and submission packaging. Use when verifying paper claims, fixing formatting, or assembling deliverables."
---

# Paper Audit Toolkit

## What is actually implemented

| Capability | Script | Status |
|-----------|--------|--------|
| Compliance scan (placeholders, Chinese, `$$`, CO2, subscripts, TOC, header, whitespace) | `scripts/audit_docx.py` | ✅ read-only, tested |
| Chemical subscripts: literal `CO2` → real subscript runs | `scripts/fix_docx.py --subscripts` | ✅ tested |
| Remove page-number restarts for continuous numbering | `scripts/fix_docx.py --page-numbers` | ✅ tested |
| Static TOC paragraphs → real TOC field + `updateFields` | `scripts/fix_docx.py --toc` | ✅ tested |
| Strip Word auto-numbering from `[n]` references | `scripts/fix_docx.py --refs` | ✅ tested |
| Replace Chinese font names in XML attributes | `scripts/fix_docx.py --fonts` | ✅ tested |
| `$$...$$` → OMML equation objects | `scripts/fix_docx.py --formulas` | ⚠️ best-effort; some LaTeX constructs yield malformed OMML in `mathml2omml` and are skipped with a warning |
| PAGE / NUMPAGES header fields | — (manual Word COM) | 📋 procedure in `references/gotchas.md` |
| Fact reproduction (run cited script, compare numbers) | — (agent workflow) | 📋 see §1–3 below |
| Submission packaging | — (agent workflow) | 📋 see §7 below |

Fact reproduction, compliance judgment and packaging are **agent reasoning tasks**, not scripted. The scripts handle mechanical docx edits only.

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
python scripts/fix_docx.py <paper.docx> -o <fixed.docx> --all
```
Or select individual fixes: `--subscripts --toc --page-numbers --refs --formulas --fonts`.
The script never overwrites the input unless `-o` is omitted; in that case a `.bak` is created.
Formula deps: `pip install latex2mathml mathml2omml`.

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
Verify PDF page text: first line `Team <number> Page 1 of N`, then increments continuously.

### 7. Package
- `<problem><team>.pdf` — paper
- `<problem><team>cns.pdf` — signed control sheet
- `<problem><team>fj.zip` — source + results + figures + AI declaration (exclude original competition data)

## References
- `references/compliance_checklist.md` — APMCM/MCM/ICM rule checklist
- `references/gotchas.md` — hard-won lessons from real audits
