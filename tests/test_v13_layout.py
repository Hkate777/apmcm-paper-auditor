"""v1.3 tests: DOCX layout audit, PDF structural audit, SHA-256 manifest, gate integration."""
import json
import os
import sys

import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Inches, Pt
from PIL import Image
from reportlab.lib.pagesizes import A4, letter
from reportlab.pdfgen import canvas

SCRIPTS = os.path.join(os.path.dirname(__file__), "..", "skills", "paper-audit", "scripts")
sys.path.insert(0, SCRIPTS)

import gate  # noqa: E402
import layout_audit  # noqa: E402
import manifest  # noqa: E402
import pdf_audit  # noqa: E402


def _add_page_field(footer):
    p = footer.paragraphs[0]
    r = p.add_run()
    fld = OxmlElement("w:fldChar")
    fld.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    for el in (fld, instr, end):
        r._r.append(el)


def _clean_docx(path, team="apmcm26308666"):
    d = Document()
    s = d.sections[0]
    s.page_width, s.page_height = Cm(21.0), Cm(29.7)
    s.top_margin = s.bottom_margin = s.left_margin = s.right_margin = Cm(2.5)
    s.header.paragraphs[0].text = f"Team {team} Page 1 of 1"
    _add_page_field(s.footer)
    normal = d.styles["Normal"]
    normal.font.size = Pt(11)
    normal.paragraph_format.line_spacing = 1.3
    d.add_paragraph("Abstract", style=d.styles["Heading 1"])
    d.add_paragraph("The model achieves R2 = 0.75. See Figure 1 and Table 1.")
    d.add_paragraph("Method", style=d.styles["Heading 2"])
    d.add_paragraph("Figure 1: Pipeline.")
    d.add_paragraph("Table 1: Results.")
    t = d.add_table(rows=2, cols=2)
    t.cell(0, 0).text, t.cell(0, 1).text = "Metric", "Value"
    t.cell(1, 0).text, t.cell(1, 1).text = "R2", "0.75"
    d.save(path)
    return path


def _make_pdf(path, pages=2, size=A4, header=True, team="apmcm26308666", blank=False):
    c = canvas.Canvas(path, pagesize=size)
    for i in range(1, pages + 1):
        if header:
            c.drawString(60, 800, f"Team {team} Page {i} of {pages}")
        if not blank:
            c.drawString(60, 740, f"Modeling paper page {i} with sufficient body text " * 3)
        c.showPage()
    c.save()
    return path


def test_layout_clean_docx_passes(tmp_path):
    p = _clean_docx(tmp_path / "clean.docx")
    res = layout_audit.audit(p)
    assert res["summary"]["verdict"] == "PASS"
    assert all(c["passed"] for c in res["checks"])


def test_layout_detects_gross_defects(tmp_path):
    p = str(tmp_path / "bad.docx")
    d = Document()
    s = d.sections[0]  # Letter default, 2.54cm margins
    s.left_margin = Cm(1.0)
    d.add_paragraph("Abstract", style=d.styles["Heading 1"])
    d.add_paragraph("Body text with no caption or footer.")
    d.add_table(rows=2, cols=2)
    d.save(p)
    res = layout_audit.audit(p)
    codes = {c["code"]: c for c in res["checks"]}
    assert not codes["LAY-01"]["passed"]
    assert codes["LAY-02"]["severity"] == "error" and not codes["LAY-02"]["passed"]
    assert not codes["LAY-05"]["passed"]
    assert not codes["LAY-07"]["passed"]
    assert res["summary"]["verdict"] == "BLOCK"


def test_layout_image_dpi_estimation(tmp_path):
    img = tmp_path / "low.png"
    Image.new("RGB", (60, 40), "white").save(img)
    p = str(tmp_path / "img.docx")
    d = Document()
    d.add_picture(str(img), width=Inches(3.0))
    d.save(p)
    res = layout_audit.audit(p)
    codes = {c["code"]: c for c in res["checks"]}
    assert not codes["LAY-08"]["passed"]
    assert "低于 150 DPI" in codes["LAY-08"]["detail"]


def test_pdf_audit_clean_and_defective(tmp_path):
    ok = _make_pdf(str(tmp_path / "ok.pdf"), pages=2)
    res = pdf_audit.audit(ok, team="apmcm26308666")
    assert res["summary"]["verdict"] == "PASS"

    bad = str(tmp_path / "bad.pdf")
    c = canvas.Canvas(bad, pagesize=letter)
    c.drawString(60, 800, "Team apmcm26308666 Page 1 of 2")
    c.drawString(60, 740, "Enough body text for this page to pass density check. " * 3)
    c.showPage()  # blank second page
    c.showPage()
    c.save()
    res2 = pdf_audit.audit(bad, team="apmcm26308666")
    codes = {x["code"]: x for x in res2["checks"]}
    assert not codes["PDF-02"]["passed"]
    assert not codes["PDF-03"]["passed"]
    assert not codes["PDF-06"]["passed"]
    assert res2["summary"]["verdict"] == "BLOCK"


def test_manifest_generate_verify_and_tamper(tmp_path):
    a = tmp_path / "a.pdf"
    b = tmp_path / "b.pdf"
    _make_pdf(str(a), pages=1)
    _make_pdf(str(b), pages=1)
    mpath = str(tmp_path / "manifest.json")
    man = manifest.build_manifest(files=[str(a), str(b)], root=str(tmp_path))
    manifest.write_manifest(man, mpath)
    checks = manifest.verify_manifest(mpath)
    assert all(c["passed"] for c in checks)
    assert any(c["code"] == "MAN-02" for c in checks)

    b.write_bytes(b"tampered content")
    checks2 = manifest.verify_manifest(mpath)
    assert any(c["code"] == "MAN-ERR" and not c["passed"] for c in checks2)


def test_manifest_rejects_missing_file(tmp_path):
    man = {"format": "apmcm-submission-manifest-v1", "algorithm": "sha256",
           "file_count": 1, "total_bytes": 3,
           "files": [{"path": "gone.pdf", "size": 3, "sha256": "abc"}]}
    checks = manifest.verify_manifest(man, root=str(tmp_path))
    assert any(c["code"] == "MAN-ERR" and "缺失" in c["detail"] for c in checks)


def test_gate_v13_options_and_auto_manifest(tmp_path):
    paper = _clean_docx(tmp_path / "paper.docx")
    pdf = _make_pdf(str(tmp_path / "paper.pdf"), pages=1)
    cns = _make_pdf(str(tmp_path / "cns.pdf"), pages=1, header=False)
    out = str(tmp_path / "deliverables")
    mpath = str(tmp_path / "m.json")
    manifest.write_manifest(
        manifest.build_manifest(files=[pdf], root=str(tmp_path)), mpath
    )
    res = gate.run_gate(
        paper, problem="B", team="apmcm26308666", pdf=pdf, control=cns,
        support_dir=str(tmp_path / "support"), out_dir=out,
        layout=True, pdf_structure=True, verify_manifest=mpath,
    )
    srcs = {f["source"] for f in res["findings"]}
    assert {"layout_audit", "pdf_audit", "manifest"} <= srcs
    assert res["meta"]["manifest"] == os.path.join(out, "manifest.sha256.json")
    assert os.path.isfile(res["meta"]["manifest"])
    assert any(f["code"] == "MAN-GEN" for f in res["findings"])
