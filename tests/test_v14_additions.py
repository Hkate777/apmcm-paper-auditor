# -*- coding: utf-8 -*-
"""Tests for v1.4 incremental capabilities: OMML groupChrPr repair, header fields."""
import os
import sys
from docx import Document

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "skills", "paper-audit", "scripts"))
import fix_docx


def test_repair_omml_groupchrpr():
    bad = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:groupChr><m:groupChrPr><m:chr m:val="¯"/></m:groupChr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:groupChr></m:oMath>'
    fixed = fix_docx.repair_omml(bad)
    from docx.oxml import parse_xml
    parse_xml(fixed)  # must not raise
    assert "</m:groupChrPr>" in fixed


def test_formula_bar_conversion():
    try:
        import latex2mathml, mathml2omml
    except ImportError:
        return
    d = Document()
    d.add_paragraph(r"$$E = mc^2$$")
    d.add_paragraph(r"$$\sum_{i=1}^{n} x_i = \bar{x} \cdot n$$")
    n, msg = fix_docx.fix_formulas(d)
    assert n == 2, msg
    assert "(1 repaired)" in msg
    assert d.element.body.xml.count("<m:oMath>") == 2


def test_header_team_fields():
    d = Document()
    n = fix_docx.install_header_fields(d, "apmcm26308666")
    assert n == 1
    xml = d.sections[0].header.paragraphs[0]._p.xml
    assert "apmcm26308666" in xml
    assert "PAGE" in xml and "NUMPAGES" in xml
