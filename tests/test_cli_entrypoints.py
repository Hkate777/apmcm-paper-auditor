"""End-to-end CLI tests: every script must actually run, not just --help."""
import json
import os
import sys

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "skills", "paper-audit", "scripts"))

import audit_docx  # noqa: E402
import claim_inventory  # noqa: E402
import compare_claims  # noqa: E402
import compliance_check  # noqa: E402
import fix_docx  # noqa: E402
import package_submission  # noqa: E402
from test_paper_audit import make_dirty_paper  # noqa: E402


def _argv(monkeypatch, *args):
    monkeypatch.setattr(sys, "argv", ["prog"] + list(args))


def test_audit_docx_cli_json_and_text(tmp_path, capsys, monkeypatch):
    p = make_dirty_paper(str(tmp_path / "paper.docx"))
    _argv(monkeypatch, p, "--json")
    assert audit_docx.main() == 1  # BLOCK
    payload = json.loads(capsys.readouterr().out)
    assert payload["summary"]["verdict"] == "BLOCK"
    _argv(monkeypatch, p)
    assert audit_docx.main() == 0
    assert "verdict: BLOCK" in capsys.readouterr().out


def test_fix_docx_cli_all_and_backup(tmp_path, capsys, monkeypatch):
    p = make_dirty_paper(str(tmp_path / "paper.docx"))
    _argv(monkeypatch, p, "-o", str(tmp_path / "fixed.docx"), "--all")
    fix_docx.main()
    out = capsys.readouterr().out
    assert "saved:" in out and "subscripts fixed: 2" in out
    assert "toc:" in out and "page restarts removed:" in out
    # 同路径覆盖时写 .bak
    _argv(monkeypatch, str(tmp_path / "fixed.docx"), "--subscripts")
    fix_docx.main()
    assert (tmp_path / "fixed.docx.bak").exists()
    capsys.readouterr()


def test_fix_docx_toc_and_refs(tmp_path):
    d = Document()
    from docx.enum.style import WD_STYLE_TYPE
    d.styles.add_style("TOC 1", WD_STYLE_TYPE.PARAGRAPH)
    p = d.add_paragraph("Contents")
    p.style = d.styles["TOC 1"]
    d.add_paragraph("References")
    q = d.add_paragraph("[1] Author, Title, 2024.")
    numPr = OxmlElement("w:numPr")
    q._p.get_or_add_pPr().append(numPr)
    assert fix_docx.install_toc(d)[0] == 1
    assert "updateFields" in d.settings.element.xml
    assert fix_docx.remove_ref_numbering(d) == 1


def test_inventory_and_compare_cli(tmp_path, capsys, monkeypatch):
    p = make_dirty_paper(str(tmp_path / "paper.docx"))
    inv_json = str(tmp_path / "claims.json")
    inv_csv = str(tmp_path / "claims.csv")
    _argv(monkeypatch, p, "--json", inv_json, "--csv", inv_csv)
    assert claim_inventory.main() == 0
    assert os.path.isfile(inv_json) and os.path.isfile(inv_csv)
    capsys.readouterr()

    repro_json = str(tmp_path / "repro.json")
    with open(repro_json, "w", encoding="utf-8") as f:
        json.dump({"metrics": {"R2": 0.7532, "MAE": 12.4}}, f)
    diff_md = str(tmp_path / "diff.md")
    diff_json = str(tmp_path / "diff.json")
    _argv(monkeypatch, "--inventory", inv_json, "--reproduced", repro_json,
          "--out", diff_md, "--json", diff_json)
    assert compare_claims.main() == 0
    assert os.path.isfile(diff_md) and os.path.isfile(diff_json)
    assert "| C001 |" in open(diff_md, encoding="utf-8").read()
    capsys.readouterr()

    # CSV long-format reproduced input
    repro_csv = str(tmp_path / "repro.csv")
    with open(repro_csv, "w", encoding="utf-8") as f:
        f.write("metric,value\nR2,0.7532\nMAE,12.4\n")
    _argv(monkeypatch, "--inventory", inv_json, "--reproduced", repro_csv)
    assert compare_claims.main() == 0
    capsys.readouterr()


def test_compliance_and_package_cli(tmp_path, capsys, monkeypatch):
    p = make_dirty_paper(str(tmp_path / "paper.docx"))
    rep = str(tmp_path / "compliance.json")
    md = str(tmp_path / "compliance.md")
    _argv(monkeypatch, "--paper", p, "--problem", "B", "--team", "apmcm26308666",
          "--json", rep, "--out", md)
    assert compliance_check.main() == 1
    assert "Submission Compliance Check" in open(md, encoding="utf-8").read()
    capsys.readouterr()

    from test_paper_audit import _make_pdf
    team = "apmcm26308666"
    paper_pdf = str(tmp_path / "paper.pdf")
    control = str(tmp_path / "cns.pdf")
    _make_pdf(paper_pdf, [f"Team {team} Page 1 of 1"], team)
    _make_pdf(control, ["Signed"], team)
    support = tmp_path / "support"
    support.mkdir()
    (support / "solve.py").write_text("x=1")
    out_report = str(tmp_path / "pkg.json")
    _argv(monkeypatch, "--problem", "B", "--team", team, "--paper", paper_pdf,
          "--control", control, "--support-dir", str(support),
          "--out-dir", str(tmp_path / "out"), "--json", out_report)
    assert package_submission.main() == 0
    assert os.path.isfile(out_report)
    capsys.readouterr()
