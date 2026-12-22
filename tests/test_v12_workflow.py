"""v1.2 tests: cross-reference audit, numerical consistency, single gate, fixture."""
import json
import os
import sys

import pytest
from docx import Document
from docx.enum.style import WD_STYLE_TYPE

SCRIPTS = os.path.join(os.path.dirname(__file__), "..", "skills", "paper-audit", "scripts")
sys.path.insert(0, SCRIPTS)

import cross_ref_audit  # noqa: E402
import gate  # noqa: E402
import make_fixture  # noqa: E402
import numerical_consistency  # noqa: E402


def test_expand_cite_ranges():
    assert cross_ref_audit.expand_cite("1,3-5,8") == [1, 3, 4, 5, 8]
    assert cross_ref_audit.expand_cite("bad") == []
    assert cross_ref_audit.expand_cite("10-2") == []


def test_cross_ref_detects_order_and_figure_defects(tmp_path):
    p = str(tmp_path / "ref.docx")
    d = Document()
    d.add_paragraph("We use [3] and [1,7]. See Figure 3 and Table 9.")
    d.add_paragraph("Figure 1: pipeline.")
    d.add_paragraph("Eq. (2) is central.")
    d.add_paragraph("References")
    d.add_paragraph("[1] A, 2024.")
    d.add_paragraph("[2] B, 2025.")
    d.add_paragraph("[3] C, 2023.")
    d.save(p)
    res = cross_ref_audit.audit(p)
    codes = {c["code"]: c for c in res["checks"]}
    assert res["summary"]["verdict"] == "BLOCK"
    assert "7" in codes["XREF-01"]["detail"]
    assert "2" in codes["XREF-02"]["detail"]
    assert not codes["XREF-03"]["passed"]
    assert res["renumber_map"] == {"3": "1", "1": "2", "7": "3"}
    assert not codes["XREF-04"]["passed"]
    assert not codes["XREF-05"]["passed"]
    assert "Cross-Reference Audit" in cross_ref_audit.to_markdown(res)


def test_cross_ref_clean_paper(tmp_path):
    p = str(tmp_path / "clean.docx")
    d = Document()
    d.add_paragraph("We use [1] and [2]. As shown in Figure 1 and Table 1.")
    d.add_paragraph("Figure 1: pipeline.")
    d.add_paragraph("Table 1: results.")
    d.add_paragraph("Equation (1)")
    d.add_paragraph("We use Eq. (1).")
    d.add_paragraph("References")
    d.add_paragraph("[1] A, 2024.")
    d.add_paragraph("[2] B, 2025.")
    d.save(p)
    res = cross_ref_audit.audit(p)
    assert res["summary"]["verdict"] == "PASS"


def test_numerical_consistency_detects_conflicts(tmp_path):
    p = str(tmp_path / "num.docx")
    d = Document()
    d.add_paragraph("Abstract")
    d.add_paragraph("The R2 = 0.753 and MAE = 4.2 mg/L.")
    d.add_paragraph("Introduction")
    d.add_paragraph("In this study R2 = 0.812 and MAE = 4.2 mg/L.")
    d.add_paragraph("Accuracy is 0.85 and 85% in different places.")
    t = d.add_table(rows=4, cols=3)
    for row, vals in zip(t.rows, [
        ["Region", "Count", "Share"],
        ["A", "30", "30%"],
        ["B", "70", "70%"],
        ["Total", "80", "100%"],
    ]):
        for c, v in zip(row.cells, vals):
            c.text = v
    d.save(p)
    res = numerical_consistency.check(p)
    codes = {c["code"]: c for c in res["checks"]}
    assert res["summary"]["verdict"] == "BLOCK"
    assert not codes["NUM-01"]["passed"]
    assert not codes["NUM-02"]["passed"]
    assert codes["NUM-03"]["passed"]  # Total row excluded from share sum
    assert not codes["NUM-05"]["passed"]
    assert "Numerical Consistency Audit" in numerical_consistency.to_markdown(res)


def test_numerical_consistency_clean(tmp_path):
    p = str(tmp_path / "clean_num.docx")
    d = Document()
    d.add_paragraph("Abstract")
    d.add_paragraph("The R2 = 0.753 and MAE = 4.2 mg/L.")
    d.add_paragraph("Introduction")
    d.add_paragraph("The R2 = 0.753 and MAE = 4.2 mg/L.")
    t = d.add_table(rows=4, cols=3)
    for row, vals in zip(t.rows, [
        ["Region", "Count", "Share"],
        ["A", "30", "30%"],
        ["B", "70", "70%"],
        ["Total", "100", "100%"],
    ]):
        for c, v in zip(row.cells, vals):
            c.text = v
    d.save(p)
    res = numerical_consistency.check(p)
    assert res["summary"]["verdict"] == "PASS"


def test_gate_blocks_and_fix_reduces_formatting_errors(tmp_path):
    root = str(tmp_path / "fixture")
    make_fixture.main(["--out-dir", root])
    res = gate.run_gate(
        os.path.join(root, "paper.docx"),
        problem="B", team=make_fixture.TEAM,
        pdf=os.path.join(root, "paper.pdf"),
        control=os.path.join(root, "cns.pdf"),
        zip_path=os.path.join(root, "missing.zip"),
        reproduced=os.path.join(root, "results.json"),
    )
    assert res["summary"]["verdict"] == "BLOCK"
    assert res["exit_code"] == 2
    assert any(f["code"] == "CMP-10" and not f["passed"] for f in res["findings"])
    assert any(f["code"] == "XREF-03" and not f["passed"] for f in res["findings"])
    assert any(f["code"] == "NUM-01" and not f["passed"] for f in res["findings"])
    assert res["summary"]["manual_review_count"] > 0
    assert "Manual review required" in gate.to_markdown(res)

    fixed = gate.run_gate(
        os.path.join(root, "paper.docx"),
        reproduced=os.path.join(root, "results.json"),
        fix=True, allow_warn=True,
    )
    assert fixed["meta"]["fix_applied"] is True
    assert fixed["meta"]["after"]["errors"] < fixed["meta"]["before"]["errors"]
    assert fixed["summary"]["verdict"] == "BLOCK"  # semantic defects survive --fix


def test_gate_pass_on_clean_paper(tmp_path):
    p = str(tmp_path / "clean.docx")
    d = Document()
    d.sections[0].header.paragraphs[0].text = f"Team {make_fixture.TEAM} Page 1 of 1"
    d.styles.add_style("TOC 1", WD_STYLE_TYPE.PARAGRAPH)
    d.add_paragraph("Contents", style="TOC 1")
    d.add_paragraph("Abstract", style=d.styles["Heading 1"])
    d.add_paragraph("The R2 = 0.75.")
    d.add_paragraph("Introduction", style=d.styles["Heading 1"])
    d.add_paragraph("The R2 = 0.75. See [1] and Figure 1.")
    d.add_paragraph("Figure 1: pipeline.")
    d.add_paragraph("References")
    d.add_paragraph("[1] A, 2024.")
    d.save(p)
    res = gate.run_gate(p)
    # Missing TOC field is a legitimate WARN, not silently passed
    assert res["summary"]["verdict"] == "WARN"
    assert res["exit_code"] == 1
    assert gate.run_gate(p, allow_warn=True)["exit_code"] == 0
    fixed = gate.run_gate(p, fix=True)
    assert fixed["summary"]["verdict"] == "PASS"
    assert fixed["exit_code"] == 0
