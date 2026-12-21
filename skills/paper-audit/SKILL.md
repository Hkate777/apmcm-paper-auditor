---
name: paper-audit
description: "Toolkit for auditing modeling contest papers: Word compliance scanning, formula/subscript/TOC repair, and submission packaging. Use when verifying paper claims, fixing formatting, or assembling deliverables."
---

# Paper Audit Toolkit

## When to use
- Audit a modeling paper against reproduced code/data results.
- Check submission compliance (team number, header, language, references, page limit).
- Fix Word formatting: OMML formulas, chemical subscripts, TOC field, page numbering, stray whitespace.
- Package final submission files with correct names.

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
Run `scripts/audit_docx.py <paper.docx>` for:
- placeholder team numbers, Chinese characters, literal `CO2`, `$$` source, OMML count
- header text, page-number restart, TOC field, figure count, trailing whitespace

### 5. Format repair
Use `scripts/fix_docx.py` helpers (copy into a working script and adapt):
- `subscript_co2()` — split runs, add `w:vertAlign=subscript` on the 2
- `latex_to_omml()` — requires `latex2mathml` + `mathml2omml`; inject with namespace declarations
- `install_toc()` — replace static TOC paragraphs with a `TOC \\o "1-3"` field; set `w:updateFields=true`
- `remove_page_restart()` — remove `w:pgNumType[start=1]` from sections so pages run continuously

### 6. Export & package
Use Word COM (Windows) to update fields and export PDF:
```
$word=New-Object -ComObject Word.Application
$doc=$word.Documents.Open($path,$false,$false)
foreach($t in $doc.TablesOfContents){$t.Update()}
$doc.Repaginate(); $doc.Save()
$doc.ExportAsFixedFormat($pdf,17)
```
Verify PDF page text starts `Team <number> Page 1 of N` and increments continuously.

Package:
- `<problem><team>.pdf` — paper
- `<problem><team>cns.pdf` — signed control sheet
- `<problem><team>fj.zip` — source code + results + figures + AI declaration (exclude original competition data)

## References
- `references/compliance_checklist.md` — APMCM/MCM/ICM rule checklist
- `references/gotchas.md` — hard-won lessons from real audits
