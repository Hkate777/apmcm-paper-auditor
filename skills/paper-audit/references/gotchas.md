# Audit Gotchas (learned the hard way)

## Reproduction
- Always run the *exact script the paper cites*. A different script version produces different numbers; comparing them creates false "fabrication" claims.
- When data files are replaced, do a cell-by-cell diff first. Often only a few columns change; full rework is unnecessary.
- A channel that is all-zero in old data may be valid in new data — check `gas_column_invalid` flags before assuming exclusion.

## Word formatting
- `$$...$$` in a paragraph is plain text with SimSun font — it renders as backslash garbage. Convert to OMML via `latex2mathml` + `mathml2omml`; wrap injected XML with proper namespace declarations.
- Chemical subscripts must be separate runs with `w:vertAlign="subscript"`. Replacing text after a prior repair can reintroduce plain `CO2` — always re-scan at the end.
- Static TOC entries with page `1` are placeholders. Replace with a `TOC \\o "1-3"` field, set `w:updateFields=true`, then open in Word and call `TablesOfContents.Update()` + `Repaginate()` + `UpdatePageNumbers()`.
- Page numbering restarting at the body comes from `w:pgNumType[start="1"]` on a later section. Remove it for continuous numbering.
- Word COM save rewrites picture object names in the active UI language (Chinese on zh-CN Office), injecting Chinese into XML attributes even if not visible. Reset `name` attributes to ASCII.
- Header `Page X of Y` fields show cached values in python-docx; verify in exported PDF, not by reading runs.

## Compliance
- Chinese in `w:rFonts w:eastAsia="宋体"` counts as Chinese in raw XML scans but is invisible on the page. Decide based on rule strictness; strip if uncertain.
- Image captions and embedded images must be inspected visually; text extraction misses Chinese drawn into PNGs.
- Signature images should be transparent PNG, not white-background cutouts.

## Packaging
- Verify PDF page sequence by extracting text from every page: first line should be `Team <number> Page 1 of N` then 2, 3, ... N.
- Support zip: exclude original competition data (rule explicitly says so); include code, results, figures, AI declaration, README.
