# -*- coding: utf-8 -*-
"""Repair common Word formatting issues in modeling papers.

Usage:
  python fix_docx.py <input.docx> [-o output.docx] [--all]
  python fix_docx.py <input.docx> -o out.docx --subscripts --toc --page-numbers --refs

Each fix is opt-in via flag or bundled under --all. The original file is never
overwritten unless -o points to the same path; a .bak is written in that case.

Requires: python-docx. Formula repair additionally needs latex2mathml + mathml2omml.
"""
import argparse
import copy
import os
import re
import shutil
import sys

from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn


def iter_paras(doc):
    yield from doc.paragraphs
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from cell.paragraphs


def make_run(rpr_owner, text, subscript=False):
    r = OxmlElement("w:r")
    rpr = copy.deepcopy(rpr_owner) if rpr_owner is not None else None
    if subscript:
        if rpr is None:
            rpr = OxmlElement("w:rPr")
        for old in rpr.findall(qn("w:vertAlign")):
            rpr.remove(old)
        va = OxmlElement("w:vertAlign")
        va.set(qn("w:val"), "subscript")
        rpr.append(va)
    if rpr is not None and len(rpr):
        r.append(rpr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r.append(t)
    return r


def fix_subscripts(doc, pattern="CO2"):
    """Replace literal formula text with real subscript runs (e.g. CO2 -> CO + sub 2)."""
    n = 0
    head, tail = pattern[:-1], pattern[-1]
    for p in iter_paras(doc):
        for r in list(p.runs):
            if pattern not in r.text:
                continue
            parts = r.text.split(pattern)
            rpr = r._r.find(qn("w:rPr"))
            new = []
            for i, seg in enumerate(parts):
                if seg:
                    new.append(make_run(rpr, seg))
                if i < len(parts) - 1:
                    new.append(make_run(rpr, head))
                    new.append(make_run(rpr, tail, subscript=True))
                    n += 1
            parent = r._r.getparent()
            idx = list(parent).index(r._r)
            for nr in new:
                parent.insert(idx, nr)
                idx += 1
            parent.remove(r._r)
    return n


def _fld_run(kind=None, instr=None, text=None):
    r = OxmlElement("w:r")
    if kind:
        fc = OxmlElement("w:fldChar")
        fc.set(qn("w:fldCharType"), kind)
        if kind == "begin":
            fc.set(qn("w:dirty"), "true")
        r.append(fc)
    if instr is not None:
        it = OxmlElement("w:instrText")
        it.set(qn("xml:space"), "preserve")
        it.text = instr
        r.append(it)
    if text is not None:
        t = OxmlElement("w:t")
        t.set(qn("xml:space"), "preserve")
        t.text = text
        r.append(t)
    return r


def install_toc(doc, levels="1-3"):
    """Remove static TOC paragraphs and insert a real TOC field; set updateFields."""
    paras = doc.paragraphs
    toc = [p for p in paras if p.style.name.lower().startswith("toc")]
    if not toc:
        return 0, "no static TOC found"
    first = toc[0]._p
    parent = first.getparent()
    idx = list(parent).index(first)
    for p in toc:
        parent.remove(p._p)

    p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    ps = OxmlElement("w:pStyle")
    ps.set(qn("w:val"), "toc 1")
    pPr.append(ps)
    p.append(pPr)
    p.append(_fld_run(kind="begin"))
    p.append(_fld_run(instr=r' TOC \o "%s" \h \z \u ' % levels))
    p.append(_fld_run(kind="separate"))
    p.append(_fld_run(text="Right-click and choose Update Field to build the table of contents."))
    p.append(_fld_run(kind="end"))
    parent.insert(idx, p)

    settings = doc.settings.element
    if settings.find(qn("w:updateFields")) is None:
        uf = OxmlElement("w:updateFields")
        uf.set(qn("w:val"), "true")
        settings.append(uf)
    return len(toc), "TOC field installed"


def remove_page_restarts(doc):
    """Remove w:pgNumType[start=1] so page numbers run continuously."""
    n = 0
    for sec in doc.sections:
        sectPr = sec._sectPr
        pg = sectPr.find(qn("w:pgNumType"))
        if pg is not None and pg.get(qn("w:start")) in ("1", "0"):
            sectPr.remove(pg)
            n += 1
    return n


def remove_ref_numbering(doc, heading="References"):
    """Strip Word auto-numbering from reference entries under a heading."""
    start = None
    for i, para in enumerate(doc.paragraphs):
        if para.text.strip().endswith(heading):
            start = i
            break
    if start is None:
        return 0
    n = 0
    for para in doc.paragraphs[start + 1:]:
        if not re.match(r"^\s*\[\d+\]", para.text):
            continue
        pPr = para._p.find(qn("w:pPr"))
        if pPr is None:
            continue
        numPr = pPr.find(qn("w:numPr"))
        if numPr is not None:
            pPr.remove(numPr)
            n += 1
        ind = pPr.find(qn("w:ind"))
        if ind is not None:
            pPr.remove(ind)
    return n


def repair_omml(xml):
    """Fix known mathml2omml malformed output.

    Bug: <m:groupChrPr>...</m:groupChr> (emitted e.g. for LaTeX \\bar{x})
    should close as </m:groupChrPr>. Applied only when raw XML fails to parse.
    """
    return re.sub(
        r"(<m:groupChrPr>)((?:(?!<m:e>).)*?)</m:groupChr>",
        r"\1\2</m:groupChrPr>",
        xml,
        flags=re.S,
    )


def fix_formulas(doc):
    """Convert $$...$$ paragraphs to OMML. Needs latex2mathml + mathml2omml."""
    try:
        import latex2mathml.converter
        from mathml2omml import convert as mml2omml
    except ImportError:
        return -1, "formula repair needs: pip install latex2mathml mathml2omml"
    n = 0
    skipped = 0
    repaired = 0
    for para in doc.paragraphs:
        m = re.fullmatch(r"\$\$\s*(.+?)\s*\$\$", para.text.strip())
        if not m:
            continue
        expr = m.group(1)
        try:
            mml = latex2mathml.converter.convert(expr)
            xml = mml2omml(mml)
            if "xmlns:m=" not in xml:
                xml = xml.replace("<m:oMath",
                                  '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"', 1)
            try:
                node = parse_xml(xml)
            except Exception:
                fixed_xml = repair_omml(xml)
                node = parse_xml(fixed_xml)
                repaired += 1
        except Exception as e:
            skipped += 1
            print("  skip formula:", expr[:40], "|", type(e).__name__, file=sys.stderr)
            continue
        p = para._p
        for child in list(p):
            if child.tag != qn("w:pPr"):
                p.remove(child)
        p.append(node)
        n += 1
    msg = "formulas converted"
    if repaired:
        msg += " (%d repaired)" % repaired
    if skipped:
        msg += " (skipped %d malformed)" % skipped
    return n, msg


def install_header_fields(doc, team):
    """Rebuild header with 'Team <team> Page {PAGE} of {NUMPAGES}' fields."""
    n = 0
    for sec in doc.sections:
        hp = sec.header.paragraphs[0] if sec.header.paragraphs else sec.header.add_paragraph()
        for r in list(hp.runs):
            r._r.getparent().remove(r._r)
        hp._p.append(_fld_run(text="Team %s Page " % team))
        hp._p.append(_fld_run(kind="begin"))
        hp._p.append(_fld_run(instr=" PAGE "))
        hp._p.append(_fld_run(kind="separate"))
        hp._p.append(_fld_run(text="1"))
        hp._p.append(_fld_run(kind="end"))
        hp._p.append(_fld_run(text=" of "))
        hp._p.append(_fld_run(kind="begin"))
        hp._p.append(_fld_run(instr=" NUMPAGES "))
        hp._p.append(_fld_run(kind="separate"))
        hp._p.append(_fld_run(text="1"))
        hp._p.append(_fld_run(kind="end"))
        n += 1
    return n


def strip_chinese_font_names(doc):
    """Replace Chinese font names in XML attributes (e.g. 宋体 -> Arial)."""
    n = 0
    for part in [doc.element.body, doc.styles.element, doc.settings.element]:
        for el in part.iter():
            for key, val in list(el.attrib.items()):
                if re.search(r"[\u4e00-\u9fff]", val):
                    el.set(key, re.sub(r"[\u4e00-\u9fff]+", "Arial", val))
                    n += 1
    return n


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("-o", "--output")
    ap.add_argument("--subscripts", action="store_true")
    ap.add_argument("--toc", action="store_true")
    ap.add_argument("--page-numbers", action="store_true")
    ap.add_argument("--refs", action="store_true")
    ap.add_argument("--formulas", action="store_true")
    ap.add_argument("--fonts", action="store_true")
    ap.add_argument("--header-team", metavar="TEAM",
                    help="install PAGE/NUMPAGES header with 'Team <TEAM> Page X of Y'")
    ap.add_argument("--all", action="store_true")
    ap.add_argument("--pattern", default="CO2", help="formula text to subscript (default CO2)")
    args = ap.parse_args()

    src = args.input
    dst = args.output or src
    if dst == src and not args.output:
        bak = src + ".bak"
        shutil.copy2(src, bak)
        print("backup:", bak)

    doc = Document(src)
    a = args.all
    if a or args.subscripts:
        print("subscripts fixed:", fix_subscripts(doc, args.pattern))
    if a or args.toc:
        n, msg = install_toc(doc)
        print("toc:", n, msg)
    if a or args.page_numbers:
        print("page restarts removed:", remove_page_restarts(doc))
    if a or args.refs:
        print("reference auto-numbering removed:", remove_ref_numbering(doc))
    if a or args.formulas:
        n, msg = fix_formulas(doc)
        print("formulas:", n, msg)
    if a or args.fonts:
        print("Chinese font attrs replaced:", strip_chinese_font_names(doc))
    if args.header_team:
        print("header fields installed:", install_header_fields(doc, args.header_team))
    doc.save(dst)
    print("saved:", dst)


if __name__ == "__main__":
    main()
