# -*- coding: utf-8 -*-
"""Audit a .docx for common modeling-paper compliance issues.

Usage:
  python audit_docx.py <paper.docx>
  python audit_docx.py <paper.docx> --json

Requires: python-docx
"""
import argparse
import json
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


def collect(path):
    d = Document(path)
    body = d.element.body.xml
    paras = list(iter_paras(d))
    trailing = [(i, p.text[:60]) for i, p in enumerate(paras)
                if p.text.strip() and p.text != p.text.rstrip()]
    result = {
        "path": path,
        "paragraphs": len(d.paragraphs),
        "tables": len(d.tables),
        "figures": len(d.inline_shapes),
        "chinese_chars": len(re.findall(r"[\u4e00-\u9fff]", body)),
        "omml_math": body.count("<m:oMath>"),
        "literal_dollar_dollar_paras": sum("$$" in p.text for p in paras),
        "literal_CO2": body.count("CO2"),
        "subscript_runs": body.count('w:val="subscript"'),
        "toc_field": "TOC \\o" in body,
        "placeholder_XXXXX": body.count("XXXXX"),
        "page_number_restart_attrs": body.count("w:pgNumType"),
        "trailing_space_paras": len(trailing),
        "trailing_space_samples": [t for _, t in trailing[:5]],
        "headers": [" | ".join(p.text for p in sec.header.paragraphs)
                    for sec in d.sections],
    }
    return result


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args()
    r = collect(args.input)
    if args.json:
        print(json.dumps(r, ensure_ascii=False, indent=2))
        return
    print("=== AUDIT:", r["path"], "===")
    print("paragraphs:", r["paragraphs"], "tables:", r["tables"],
          "figures:", r["figures"])
    print("Chinese chars:", r["chinese_chars"])
    print("OMML math objects:", r["omml_math"])
    print("literal '$$' paragraphs:", r["literal_dollar_dollar_paras"])
    print("literal 'CO2' runs:", r["literal_CO2"])
    print("subscript runs:", r["subscript_runs"])
    print("TOC field:", r["toc_field"])
    print("placeholder XXXXX:", r["placeholder_XXXXX"])
    print("page-number restart attrs:", r["page_number_restart_attrs"])
    print("trailing-space paragraphs:", r["trailing_space_paras"])
    for t in r["trailing_space_samples"]:
        print("   ", repr(t))
    for i, hdr in enumerate(r["headers"]):
        print("header%d:" % i, hdr)


if __name__ == "__main__":
    main()
