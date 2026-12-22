# -*- coding: utf-8 -*-
"""Generate a reproducible synthetic defect fixture for demos and CI.

Usage:
  python make_fixture.py --out-dir demo_fixture/

Creates:
  paper.docx            paper with known formatting, cross-reference and numeric defects
  results.json          reproduced metrics for compare_claims
  paper.pdf             two-page PDF with continuous Team header (for packaging)
  cns.pdf               control sheet placeholder
  support/model.py      benign support file
  support/raw_data.csv  raw-data-like file (must be excluded by gate)

This fixture is intentionally dirty. Running gate.py on it must return BLOCK,
and --fix must reduce formatting errors without silently passing semantic defects.
"""
import argparse
import json
import os
import sys

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

TEAM = "apmcm26308666"


def make_docx(path):
    d = Document()
    d.sections[0].header.paragraphs[0].text = f"Team {TEAM} Page 1 of 2"
    d.add_paragraph("Abstract", style=d.styles["Heading 1"])
    d.add_paragraph("The R2 = 0.753 and MAE = 4.2 mg/L. CO2 and H2O were measured. ")
    d.add_paragraph("Introduction", style=d.styles["Heading 1"])
    d.add_paragraph("In this study R2 = 0.812 and MAE = 4.2 mg/L. See [3] and [1,7]. ")
    d.add_paragraph("As shown in Figure 3 and Table 2, the model performs well. ")
    d.add_paragraph("Figure 1: Model pipeline. ")
    d.add_paragraph("Equation (2) and (1) are used. ")
    d.add_paragraph("Formula: $$E = mc^2$$ ")
    d.add_paragraph("Wang University, XXXXX group, 中文残留   ")
    # Table with wrong Total row
    t = d.add_table(rows=4, cols=3)
    for row, vals in zip(t.rows, [
        ["Region", "Count", "Share"],
        ["A", "30", "30%"],
        ["B", "70", "70%"],
        ["Total", "80", "100%"],
    ]):
        for c, v in zip(row.cells, vals):
            c.text = v
    # Chinese font attribute residue
    run = d.add_paragraph("English body").add_run("English body")
    rpr = run._r.get_or_add_rPr()
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:eastAsia"), "宋体")
    rpr.append(rf)
    pg = OxmlElement("w:pgNumType")
    pg.set(qn("w:start"), "1")
    d.sections[0]._sectPr.append(pg)
    d.add_paragraph("References", style=d.styles["Heading 1"])
    d.add_paragraph("[1] Author A, Title A, 2024.")
    d.add_paragraph("[2] Author B, Title B, 2025.")
    d.add_paragraph("[3] Author C, Title C, 2023.")
    d.save(path)


def make_pdf(path, pages=2, header=True):
    from reportlab.lib.pagesizes import A4
    from reportlab.pdfgen import canvas
    c = canvas.Canvas(path, pagesize=A4)
    for i in range(1, pages + 1):
        if header:
            c.drawString(60, 800, f"Team {TEAM} Page {i} of {pages}")
        c.drawString(60, 740, f"Modeling paper page {i}")
        c.showPage()
    c.save()


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--out-dir", default="demo_fixture")
    args = ap.parse_args(argv)
    root = args.out_dir
    os.makedirs(os.path.join(root, "support"), exist_ok=True)
    make_docx(os.path.join(root, "paper.docx"))
    make_pdf(os.path.join(root, "paper.pdf"), pages=2)
    make_pdf(os.path.join(root, "cns.pdf"), pages=1, header=False)
    with open(os.path.join(root, "results.json"), "w", encoding="utf-8") as f:
        json.dump({"R2": 0.7532, "MAE": 4.2}, f, indent=2)
    with open(os.path.join(root, "support", "model.py"), "w", encoding="utf-8") as f:
        f.write("# reproduced model\nR2 = 0.7532\n")
    with open(os.path.join(root, "support", "raw_data.csv"), "w", encoding="utf-8") as f:
        f.write("x,y\n1,2\n")
    print("fixture created:", root)


if __name__ == "__main__":
    sys.exit(main())
