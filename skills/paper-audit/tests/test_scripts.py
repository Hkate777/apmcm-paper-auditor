# -*- coding: utf-8 -*-
"""Unit tests for paper-audit scripts. Run: python -m unittest discover -s tests"""
import os
import sys
import tempfile
import unittest

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

SCRIPTS = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "scripts"))
sys.path.insert(0, SCRIPTS)

import audit_docx
import fix_docx


def sample_docx():
    d = Document()
    d.add_paragraph("Team # apmcm263XXXXX")
    d.add_paragraph("CO2 and CO are measured; CO2 again.")
    d.add_paragraph("Formulas below: ")
    d.add_paragraph(r"$$E = mc^2$$")
    d.add_paragraph(r"$$\sum_{i=1}^{n} x_i = \bar{x} \cdot n$$")
    d.add_paragraph("References")
    ref = d.add_paragraph("[1] Author, Title[J], 2026.")
    pPr = ref._p.get_or_add_pPr()
    numPr = OxmlElement("w:numPr")
    pPr.append(numPr)
    # Chinese font name in attributes (explicit rFonts element)
    rpr = d.paragraphs[0].add_run("")._r.get_or_add_rPr()
    rfonts = OxmlElement("w:rFonts")
    rfonts.set(qn("w:eastAsia"), "宋体")
    rpr.append(rfonts)
    # page-number restart
    pg = OxmlElement("w:pgNumType")
    pg.set(qn("w:start"), "1")
    d.sections[0]._sectPr.append(pg)
    return d


class TestAudit(unittest.TestCase):
    def test_collect(self):
        with tempfile.TemporaryDirectory() as td:
            p = os.path.join(td, "a.docx")
            sample_docx().save(p)
            r = audit_docx.collect(p)
            self.assertEqual(r["placeholder_XXXXX"], 1)
            self.assertEqual(r["literal_CO2"], 2)
            self.assertEqual(r["literal_dollar_dollar_paras"], 2)
            self.assertEqual(r["page_number_restart_attrs"], 1)
            self.assertFalse(r["toc_field"])
            self.assertGreater(r["chinese_chars"], 0)


class TestFixes(unittest.TestCase):
    def test_subscripts(self):
        d = sample_docx()
        self.assertEqual(fix_docx.fix_subscripts(d), 2)
        body = d.element.body.xml
        self.assertNotIn("CO2", body)
        self.assertGreaterEqual(body.count('w:val="subscript"'), 2)

    def test_page_restarts(self):
        d = sample_docx()
        self.assertEqual(fix_docx.remove_page_restarts(d), 1)
        self.assertEqual(d.element.body.xml.count("w:pgNumType"), 0)

    def test_refs(self):
        d = sample_docx()
        self.assertEqual(fix_docx.remove_ref_numbering(d), 1)
        self.assertNotIn("<w:numPr", d.element.body.xml)

    def test_fonts(self):
        d = sample_docx()
        n = fix_docx.strip_chinese_font_names(d)
        self.assertGreater(n, 0)
        self.assertEqual(len([c for c in d.element.body.xml if "\u4e00" <= c <= "\u9fff"]), 0)

    def test_toc(self):
        d = sample_docx()
        n, msg = fix_docx.install_toc(d)
        self.assertEqual(n, 0)
        self.assertIn("no static TOC", msg)
        # static TOC doc
        d2 = Document()
        d2.styles.add_style("toc 1", WD_STYLE_TYPE.PARAGRAPH)
        for i in range(3):
            p = d2.add_paragraph("Section %d\t1" % i)
            p.style = "toc 1"
        n2, msg2 = fix_docx.install_toc(d2)
        self.assertEqual(n2, 3)
        self.assertIn("TOC \\o", d2.element.body.xml)
        self.assertIsNotNone(d2.settings.element.find(qn("w:updateFields")))

    def test_header_fields(self):
        d = sample_docx()
        n = fix_docx.install_header_fields(d, "apmcm26308666")
        self.assertEqual(n, 1)
        hdr = d.sections[0].header.paragraphs[0]._p.xml
        self.assertIn("apmcm26308666", hdr)
        self.assertIn("PAGE", hdr)
        self.assertIn("NUMPAGES", hdr)

    def test_formulas(self):
        try:
            import latex2mathml, mathml2omml
        except ImportError:
            self.skipTest("latex2mathml/mathml2omml not installed")
        d = sample_docx()
        n, msg = fix_docx.fix_formulas(d)
        self.assertEqual(n, 2, msg)
        self.assertIn("(1 repaired)", msg)
        self.assertEqual(d.element.body.xml.count("<m:oMath>"), 2)
        self.assertEqual(fix_docx.fix_formulas(d)[0], 0)  # idempotent


if __name__ == "__main__":
    unittest.main()
