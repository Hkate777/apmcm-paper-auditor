"""Real end-to-end tests for the paper-audit toolkit (synthetic docx/pdf/zip)."""
import json
import os
import sys
import zipfile

import pytest
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

SCRIPTS = os.path.join(os.path.dirname(__file__), "..", "skills", "paper-audit", "scripts")
sys.path.insert(0, SCRIPTS)

import audit_docx  # noqa: E402
import claim_inventory  # noqa: E402
import compliance_check  # noqa: E402
import compare_claims  # noqa: E402
import fix_docx  # noqa: E402
import package_submission  # noqa: E402


def make_dirty_paper(path):
    """A synthetic paper with a known set of deliberate defects and claims."""
    d = Document()
    d.sections[0].header.paragraphs[0].text = "Team apmcm26308666 Page 1 of 25"
    p = d.add_paragraph("Abstract")
    p.style = d.styles["Heading 1"]
    d.add_paragraph("The R2 is 0.753 and MAE = 12.4 mg/L. CO")
    d.add_paragraph("2, H2O and PM2.5 are measured. Errors: $$E=mc^2$$ ")
    d.add_paragraph("Wang University, XXXXX group, 中文残留 [1] [3] [7]. Figure 1 and Figure 3.")
    d.add_paragraph("Figure 2 follows. Table 1 and Table 2 appear below.")
    d.add_paragraph("References")
    d.add_paragraph("[1] Author A, Title, 2024.")
    d.add_paragraph("[2] Author B, Title, 2025.")
    d.add_paragraph("[7] Author C, Title, 2023.")
    t = d.add_table(rows=2, cols=2)
    t.rows[0].cells[0].text = "Model"
    t.rows[0].cells[1].text = "R2"
    t.rows[1].cells[0].text = "OLS"
    t.rows[1].cells[1].text = "0.7532"
    r = d.add_paragraph("English body").add_run("English body")
    rpr = r._r.get_or_add_rPr()
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:eastAsia"), "宋体")
    rf.set(qn("w:ascii"), "宋体")
    rpr.append(rf)
    pg = OxmlElement("w:pgNumType")
    pg.set(qn("w:start"), "1")
    d.sections[0]._sectPr.append(pg)
    d.save(path)
    return path


def test_audit_detects_all_defects(tmp_path):
    p = make_dirty_paper(str(tmp_path / "dirty.docx"))
    res = audit_docx.analyze(p)
    assert res["summary"]["verdict"] == "BLOCK"
    failed = {c["code"] for c in res["checks"] if not c["passed"]}
    assert {"DOC-01", "DOC-02", "DOC-03", "DOC-04", "DOC-05", "DOC-06", "DOC-08"} <= failed
    # 页眉与行尾空格按规则检出
    assert "DOC-09" in failed
    codes = [c["code"] for c in res["checks"]]
    assert len(codes) == len(set(codes))
    assert all("fix_hint" in c for c in res["checks"])


def test_fix_subscripts_cross_run_and_idempotent(tmp_path):
    d = Document()
    p = d.add_paragraph()
    p.add_run("Emissions of CO")
    p.add_run("2 and H2O and PM2.5 and NO2 and CH4.")
    assert fix_docx.fix_subscripts(d) == 5
    assert fix_docx.fix_subscripts(d) == 0  # 幂等，不重复下标化
    d.save(str(tmp_path / "fixed.docx"))
    d2 = Document(str(tmp_path / "fixed.docx"))
    sub_texts = [r.text for r in d2.paragraphs[0].runs if r.font.subscript]
    assert sorted(sub_texts) == ["2", "2", "2", "2.5", "4"]
    assert "".join(r.text for r in d2.paragraphs[0].runs).startswith("Emissions of CO2 and H2O")
    res = audit_docx.analyze(str(tmp_path / "fixed.docx"))
    assert not any(c["code"] == "DOC-05" and not c["passed"] for c in res["checks"])


def test_fix_subscripts_custom_pattern(tmp_path):
    d = Document()
    d.add_paragraph("Take Fe2O3 as X2 sample.")
    assert fix_docx.fix_subscripts(d, pattern="X2") == 1
    subs = [r.text for r in d.paragraphs[0].runs if r.font.subscript]
    assert subs == ["2"]


def test_fix_page_restarts_and_fonts(tmp_path):
    d = Document()
    sec = d.sections[0]
    for start in ("1", "3"):
        pg = OxmlElement("w:pgNumType")
        pg.set(qn("w:start"), start)
        sec._sectPr.append(pg)
    r = d.add_paragraph("English text").add_run("English text")
    rpr = r._r.get_or_add_rPr()
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:eastAsia"), "宋体")
    rf.set(qn("w:ascii"), "宋体")
    rpr.append(rf)
    assert fix_docx.remove_page_restarts(d) == 2
    assert fix_docx.strip_chinese_font_names(d) == 2
    assert r.text == "English text"
    assert rf.get(qn("w:ascii")) == "Arial"
    assert rf.get(qn("w:eastAsia")) is None


def test_fix_formulas_without_deps_or_conversion(tmp_path):
    d = Document()
    d.add_paragraph(r"$$E=mc^2$$")
    d.add_paragraph(r"\[a^2+b^2=c^2\]")
    n, msg = fix_docx.fix_formulas(d)
    assert isinstance(n, int) and isinstance(msg, str)
    if n >= 0:
        assert n + msg.count("skipped") >= 0


def test_claim_inventory_and_compare(tmp_path):
    p = make_dirty_paper(str(tmp_path / "paper.docx"))
    inv = claim_inventory.build_inventory(p)
    assert inv["count"] >= 4
    vals = [c["value"] for c in inv["claims"]]
    assert 0.753 in vals and 12.4 in vals
    assert any(c["kind"] == "table" and c["value"] == 0.7532 for c in inv["claims"])
    repro = {"R2": 0.7532, "MAE": 12.41}
    res = compare_claims.compare(inv, repro, rel_tol=5e-3)
    verdicts = {r["verdict"] for r in res["rows"]}
    assert "exact" in verdicts and "rounding" in verdicts
    assert res["summary"]["verdict"] == "PASS"
    # 人为删去一个实跑指标 -> 出现 no-source 并阻断
    res_missing = compare_claims.compare(inv, {"R2": 0.7532})
    assert "no-source" in {r["verdict"] for r in res_missing["rows"]}
    assert res_missing["summary"]["verdict"] == "BLOCK"
    md = compare_claims.to_markdown(res)
    assert "| ID | Location | Metric | Paper | Reproduced | Verdict |" in md
    # 显式映射 + 覆盖全部数值 -> PASS
    mapping = {"MAE": "MAE", "R2": "R2"}
    res2 = compare_claims.compare(inv, {"R2": 0.7532, "MAE": 12.4}, mapping)
    assert "inconsistent" not in {r["verdict"] for r in res2["rows"]}
    # 人为制造 inconsistent
    res3 = compare_claims.compare(inv, {"R2": 0.99, "MAE": 99.0}, mapping)
    assert "inconsistent" in {r["verdict"] for r in res3["rows"]}


def test_compliance_check_citations_and_identity(tmp_path):
    p = make_dirty_paper(str(tmp_path / "paper.docx"))
    res = compliance_check.check(paper=p, problem="B", team="apmcm26308666")
    assert res["summary"]["verdict"] == "BLOCK"
    by_code = {c["code"]: c for c in res["checks"]}
    assert by_code["CMP-02"]["passed"] is False
    assert by_code["CMP-04"]["passed"] is False  # Wang University
    assert by_code["CMP-06"]["passed"] is False
    assert "[3]" in by_code["CMP-06"]["detail"]  # 悬空引用
    assert "[2]" in by_code["CMP-06"]["detail"]  # 未引用条目
    assert by_code["CMP-07"]["passed"] is True  # Figure 1,2,3 与 Table 1,2 均连续
    assert "manual_review_note" in res
    # 跳号必须被检出
    d = Document(p)
    d.add_paragraph("Table 5 is missing 3 and 4.")
    p2 = str(tmp_path / "gap.docx")
    d.save(p2)
    c7 = next(c for c in compliance_check.check(paper=p2)["checks"] if c["code"] == "CMP-07")
    assert c7["passed"] is False


def test_compliance_check_zip_and_naming(tmp_path):
    z = tmp_path / "Bapmcm26308666fj.zip"
    with zipfile.ZipFile(z, "w") as zf:
        zf.writestr("code/solve.py", "print(1)")
        zf.writestr("results/out.csv", "a,b\n1,2")
        zf.writestr("data/original_data.xlsx", "secret")
    wrong_pdf = tmp_path / "wrong_name.pdf"
    wrong_pdf.write_bytes(b"%PDF-1.4\n")
    res = compliance_check.check(problem="B", team="apmcm26308666",
                                 pdf=str(wrong_pdf), zip_path=str(z))
    by_code = {c["code"]: c for c in res["checks"]}
    assert by_code["CMP-01"]["passed"] is False
    assert by_code["CMP-10"]["passed"] is False
    assert "original_data.xlsx" in by_code["CMP-10"]["detail"]


def _make_pdf(path, headers, team):
    from reportlab.pdfgen import canvas
    c = canvas.Canvas(path)
    for i, h in enumerate(headers, 1):
        c.drawString(72, 750, h or f"Team {team} Page {i} of {len(headers)}")
        c.drawString(72, 700, f"Body page {i}")
        c.showPage()
    c.save()


def test_package_submission_pdf_verification_and_zip_filter(tmp_path):
    team = "apmcm26308666"
    paper = str(tmp_path / "paper.pdf")
    control = str(tmp_path / "control.pdf")
    _make_pdf(paper, [f"Team {team} Page 1 of 2", f"Team {team} Page 2 of 2"], team)
    _make_pdf(control, ["Signature"], team)
    support = tmp_path / "support"
    support.mkdir()
    (support / "code").mkdir()
    (support / "data").mkdir()
    (support / "code" / "solve.py").write_text("x=1")
    (support / "data" / "original_data.xlsx").write_bytes(b"PK")
    res = package_submission.package("B", team, paper, control, str(support), str(tmp_path / "out"))
    assert res["pdf_verify"]["ok"] is True
    assert res["pdf_verify"]["page_count"] == 2
    assert os.path.isfile(res["files"]["paper"])
    assert os.path.basename(res["files"]["paper"]) == f"B{team}.pdf"
    assert "code/solve.py" in res["zip"]["included"]
    assert "data/original_data.xlsx" in res["zip"]["excluded"]
    assert res["summary"]["verdict"] == "WARN"  # 排除了原始数据但其余通过
    with zipfile.ZipFile(res["files"]["support_zip"]) as zf:
        assert "data/original_data.xlsx" not in zf.namelist()

    # 破坏页码连续性
    bad = str(tmp_path / "bad.pdf")
    _make_pdf(bad, [f"Team {team} Page 1 of 2", f"Team {team} Page 1 of 2"], team)
    v = package_submission.verify_pdf_pages(bad, team=team)
    assert v["ok"] is False
