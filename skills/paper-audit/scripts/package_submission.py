# -*- coding: utf-8 -*-
"""Assemble and verify the three-file APMCM submission package.

Usage:
  python package_submission.py --problem B --team apmcm26308666 \
      --paper paper.pdf --control cns.pdf --support-dir support/ \
      --out-dir deliverables/ [--json report.json]

Produces:
  <problem><team>.pdf       paper
  <problem><team>cns.pdf    signed control sheet
  <problem><team>fj.zip     code + results + figures + AI declaration
                            (original competition data excluded by name rules)

Verifies PDF page sequence: first line of page i must contain
"Team <team> Page i of N" for i = 1..N, with N the actual page count.
"""
import argparse
import json
import os
import re
import shutil
import sys
import zipfile

HEADER_RE = re.compile(r"Team\s+([A-Za-z0-9_-]+)\s+Page\s+(\d+)\s+of\s+(\d+)", re.IGNORECASE)
EXCLUDE_RE = re.compile(
    r"(^|/)(\s*original|\s*raw[_-]?data|\s*data[/_]?original|train\.csv|test\.csv|"
    r"原题数据|原始数据)", re.IGNORECASE,
)


def verify_pdf_pages(pdf, team=None, pypdf_module=None):
    """Return per-page header info and whether numbering is continuous."""
    try:
        from pypdf import PdfReader
    except ImportError:
        return {"available": False, "ok": None, "note": "pypdf not installed; run pdftotext check manually"}
    reader = PdfReader(pdf)
    n = len(reader.pages)
    pages = []
    for i, page in enumerate(reader.pages, 1):
        txt = (page.extract_text() or "").strip()
        first = txt.splitlines()[0].strip() if txt else ""
        m = HEADER_RE.search(first)
        pages.append({"page": i, "first_line": first[:120],
                      "team": m.group(1) if m else None,
                      "num": int(m.group(2)) if m else None,
                      "total": int(m.group(3)) if m else None})
    ok = all(p["num"] == p["page"] and p["total"] == n for p in pages)
    if team:
        ok = ok and all(p["team"] == team for p in pages)
    return {"available": True, "ok": bool(ok), "page_count": n, "pages": pages}


def package(problem, team, paper, control, support_dir, out_dir):
    os.makedirs(out_dir, exist_ok=True)
    name_paper = f"{problem}{team}.pdf"
    name_control = f"{problem}{team}cns.pdf"
    name_zip = f"{problem}{team}fj.zip"
    dst_paper = os.path.join(out_dir, name_paper)
    dst_control = os.path.join(out_dir, name_control)
    dst_zip = os.path.join(out_dir, name_zip)
    shutil.copy2(paper, dst_paper)
    shutil.copy2(control, dst_control)

    included, excluded = [], []
    with zipfile.ZipFile(dst_zip, "w", zipfile.ZIP_DEFLATED) as zf:
        for root, _, files in os.walk(support_dir):
            for fn in sorted(files):
                full = os.path.join(root, fn)
                rel = os.path.relpath(full, support_dir)
                arc = rel.replace(os.sep, "/")  # ZIP entries always use forward slashes
                if EXCLUDE_RE.search(arc):
                    excluded.append(arc)
                    continue
                zf.write(full, arc)
                included.append(arc)

    pdf_check = verify_pdf_pages(dst_paper, team=team)
    errors = []
    if not os.path.isfile(dst_control) or os.path.getsize(dst_control) == 0:
        errors.append("control sheet missing or empty")
    if pdf_check["available"] and not pdf_check["ok"]:
        errors.append("paper PDF page headers are not continuous / team mismatch")
    if excluded:
        errors.append(f"excluded {len(excluded)} raw-data-like files from support zip")
    return {
        "files": {"paper": dst_paper, "control": dst_control, "support_zip": dst_zip},
        "zip": {"included": included, "excluded": excluded},
        "pdf_verify": pdf_check,
        "summary": {"errors": errors[:10],
                    "verdict": "PASS" if not errors else
                               "WARN" if all("excluded" in e for e in errors) else "BLOCK"},
        "manual_review_note": "control sheet signature, figure labels and AI declaration still need human review",
    }


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--problem", required=True)
    ap.add_argument("--team", required=True)
    ap.add_argument("--paper", required=True)
    ap.add_argument("--control", required=True)
    ap.add_argument("--support-dir", required=True)
    ap.add_argument("--out-dir", default="deliverables")
    ap.add_argument("--json")
    args = ap.parse_args(argv)
    res = package(args.problem, args.team, args.paper, args.control,
                  args.support_dir, args.out_dir)
    if args.json:
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(res, f, ensure_ascii=False, indent=2)
    print("verdict:", res["summary"]["verdict"])
    for k, v in res["files"].items():
        print(f"  {k}: {v}")
    print(f"  zip included {len(res['zip']['included'])}, excluded {len(res['zip']['excluded'])}")
    print("  PDF pages:", res["pdf_verify"].get("page_count", "n/a"),
          "continuous:", res["pdf_verify"].get("ok"))
    for e in res["summary"]["errors"]:
        print("  !", e)
    return 0 if res["summary"]["verdict"] != "BLOCK" else 1


if __name__ == "__main__":
    sys.exit(main())
