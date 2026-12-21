# -*- coding: utf-8 -*-
"""Audit a .docx for common modeling-paper compliance issues.
Usage: python audit_docx.py <paper.docx>
Requires: python-docx
"""
import re
import sys
from docx import Document

def iter_paras(doc):
    for p in doc.paragraphs:
        yield p
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p

def main(path):
    d = Document(path)
    body = d.element.body.xml
    print("=== AUDIT:", path, "===")
    print("paragraphs:", len(d.paragraphs), "tables:", len(d.tables),
          "figures:", len(d.inline_shapes))
    print("Chinese chars:", len(re.findall(r"[\u4e00-\u9fff]", body)))
    print("OMML math objects:", body.count("<m:oMath>"))
    print("literal '$$' paragraphs:", sum("$$" in p.text for p in iter_paras(d)))
    print("literal 'CO2' runs:", body.count("CO2"))
    print("subscript runs:", body.count('w:val="subscript"'))
    print("TOC field:", "TOC \\o" in body or "TOC \\o" in body)
    print("placeholder XXXXX:", body.count("XXXXX"))
    print("page-number restart attrs:", body.count('w:pgNumType'))
    trailing = [(i, p.text[:60]) for i, p in enumerate(iter_paras(d))
                if p.text.strip() and p.text != p.text.rstrip()]
    print("trailing-space paragraphs:", len(trailing))
    for i, t in trailing[:5]:
        print("   ", i, repr(t))
    for si, sec in enumerate(d.sections):
        hdr = " | ".join(p.text for p in sec.header.paragraphs)
        print("header%d:" % si, hdr)

if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit("Usage: python audit_docx.py <paper.docx>")
    main(sys.argv[1])
