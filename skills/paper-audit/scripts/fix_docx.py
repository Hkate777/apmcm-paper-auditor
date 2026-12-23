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


# 常见 chemical / 数学下标：CO2, H2O, NO2, SO2, PM2.5, CH4, N2O, O3 ...
# 负向前查保证 CO2 里的 O2 不会被二次匹配；数字部分（含小数点）整体下标化。
CHEMICAL_SUB_RE = re.compile(
    r"(?<![A-Za-z0-9])((?:CO|NO|SO|CH|PM|H|N|O)(\d+(?:\.\d+)?))"
)


def fix_subscripts(doc, pattern="CO2"):
    """Replace literal formula text with real subscript runs (CO2 -> CO + sub 2).

    Works across run boundaries: Word often splits 'CO2' into separate runs
    ('CO' and '2'), which a per-run search misses. Rebuilds only paragraphs
    that contain a match, preserving each run's original rPr.
    """
    custom = pattern != "CO2"
    rx = re.compile(re.escape(pattern)) if custom else CHEMICAL_SUB_RE
    n = 0
    for p in iter_paras(doc):
        runs = list(p.runs)
        if not runs:
            continue
        full = "".join(r.text for r in runs)
        matches = list(rx.finditer(full))
        if not matches:
            continue
        chars = []
        for r in runs:
            rpr = r._r.find(qn("w:rPr"))
            va = rpr.find(qn("w:vertAlign")) if rpr is not None else None
            already_sub = va is not None and va.get(qn("w:val")) == "subscript"
            for ch in r.text:
                chars.append([ch, rpr, False, already_sub])
        for m in reversed(matches):
            if custom:
                s, e = m.start(), m.end()
                split = e - len(pattern[:-1])
            else:
                s, e = m.start(1), m.end(1)
                split = m.start(2)
            targets = [i for i in range(split, e) if not chars[i][3]]
            if not targets:
                continue  # 已下标化，保证重复运行幂等
            for i in targets:
                chars[i][2] = True
            n += 1
        parent = runs[0]._r.getparent()
        idx = list(parent).index(runs[0]._r)
        new_runs = []
        cur_key, buf = None, []

        def flush():
            nonlocal cur_key, buf
            if buf:
                rpr, sub = cur_key
                new_runs.append(make_run(rpr, "".join(buf), subscript=sub))
                buf = []

        for ch, rpr, sub, _ in chars:
            key = (rpr, sub)
            if key != cur_key:
                flush()
                cur_key = key
            buf.append(ch)
        flush()
        for r in runs:
            parent.remove(r._r)
        for nr in new_runs:
            parent.insert(idx, nr)
            idx += 1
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
    """Remove any w:pgNumType[start=...] so page numbers run continuously."""
    n = 0
    for sec in doc.sections:
        sectPr = sec._sectPr
        for pg in list(sectPr.findall(qn("w:pgNumType"))):
            if pg.get(qn("w:start")) is not None:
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
    for para in iter_paras(doc):
        text = para.text.strip()
        m = re.fullmatch(r"\$\$\s*(.+?)\s*\$\$|\\\[\s*(.+?)\s*\\\]", text)
        if not m:
            continue
        expr = m.group(1) or m.group(2)
        try:
            mml = latex2mathml.converter.convert(expr)
            xml = mml2omml(mml)
            if "xmlns:m=" not in xml:
                xml = xml.replace("<m:oMath",
                                  '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"', 1)
            try:
                node = parse_xml(xml)
            except Exception:
                node = parse_xml(repair_omml(xml))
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


def strip_chinese_font_names(doc):
    """Clean Chinese font names in w:rFonts attributes only.

    Word COM on zh-CN Office injects Chinese into rFonts@eastAsia / @ascii /
    @hAnsi / @cs. Replacing arbitrary XML attributes with Arial was too broad
    (it could corrupt unrelated metadata); scope the fix to font attributes:
    ascii/hAnsi -> Arial, eastAsia/cs -> remove the attribute.
    """
    n = 0
    font_attrs = (qn("w:ascii"), qn("w:hAnsi"), qn("w:eastAsia"), qn("w:cs"))
    for part in (doc.element.body, doc.styles.element):
        for el in part.iter(qn("w:rFonts")):
            for key in font_attrs:
                val = el.get(key)
                if val and re.search(r"[\u4e00-\u9fff]", val):
                    if key in (qn("w:ascii"), qn("w:hAnsi")):
                        el.set(key, "Arial")
                    else:
                        del el.attrib[key]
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
    ap.add_argument("--all", action="store_true")
    ap.add_argument("--header-team", metavar="TEAM",
                    help="install 'Team <TEAM> Page {PAGE} of {NUMPAGES}' header fields")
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
