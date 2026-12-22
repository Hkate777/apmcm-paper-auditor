# -*- coding: utf-8 -*-
"""Deterministic submission-compliance checker for APMCM / MCM / ICM papers.

Usage:
  python compliance_check.py --paper paper.docx [--problem B --team apmcm26308666] \
      [--pdf paper.pdf --control cns.pdf --zip support.zip] [--json report.json]

Automates the mechanical clauses of compliance_checklist.md. Anything requiring
visual inspection (Chinese text baked into PNGs, signature quality) is explicitly
flagged as manual review rather than silently passed.
"""
import argparse
import json
import os
import re
import sys
import zipfile

from docx import Document

HEADER_RE = re.compile(r"Team\s+([A-Za-z0-9_-]+)\s+Page\s+(\d+)\s+of\s+(\d+)", re.IGNORECASE)
IDENTITY_RE = re.compile(
    r"\b(university|college|institute|school\s+of|student\s+id|advisor|supervisor)\b"
    r"|[\u4e00-\u9fff]*(大学|学院|学号|指导教师)[\u4e00-\u9fff]*",
    re.IGNORECASE,
)
RAW_DATA_HINT = re.compile(
    r"(^|/)(\s*original|\s*raw[_-]?data|\s*data[/_]?original|train\.csv|test\.csv|"
    r"原题数据|原始数据)", re.IGNORECASE,
)


def check(paper=None, problem=None, team=None, pdf=None, control=None, zip_path=None):
    checks = []

    def add(code, item, severity, ok, detail, manual=False):
        checks.append({"code": code, "item": item, "severity": severity,
                       "passed": bool(ok), "detail": detail,
                       "manual_review": manual})

    if paper:
        d = Document(paper)
        paras = [p.text.strip() for p in d.paragraphs if p.text.strip()]
        full = "\n".join(paras)
        headers = [" | ".join(p.text for p in sec.header.paragraphs) for sec in d.sections]
        body_xml = d.element.body.xml

        add("CMP-02", "队号占位符", "error", "XXXXX" not in body_xml,
            "发现 XXXXX 占位符" if "XXXXX" in body_xml else "无占位符")
        hdr_ok = bool(headers) and all(HEADER_RE.search(h) for h in headers)
        hdr_teams = {m.group(1) for h in headers for m in [HEADER_RE.search(h)] if m}
        detail = "页眉=" + str(headers)
        if team and hdr_teams and hdr_teams != {team}:
            hdr_ok = False
            detail += f"；与指定队号 {team} 不一致"
        add("CMP-03", "页眉格式与队号", "error", hdr_ok, detail)
        idm = IDENTITY_RE.findall(full + "\n" + "\n".join(headers))
        add("CMP-04", "身份信息泄露", "error", not idm,
            f"疑似学校/身份线索 {len(idm)} 处：" + ", ".join(
                sorted({x if isinstance(x, str) else next((y for y in x if y), "") for x in idm})[:6]
            ) or "未发现文本身份线索")
        visible_cn = re.findall(r"[\u4e00-\u9fff]", full)
        add("CMP-05", "可见中文残留", "error", not visible_cn,
            f"正文可见中文 {len(visible_cn)} 字" if visible_cn else "正文无中文",
            manual=True)  # 图片内中文仍需人工看

        # 引用完整性
        ref_idx = next((i for i, t in enumerate(paras)
                        if re.fullmatch(r"(references|参考文献|bibliography)", t, re.IGNORECASE)), None)
        body_text = "\n".join(paras[:ref_idx]) if ref_idx is not None else full
        ref_lines = paras[ref_idx + 1:] if ref_idx is not None else []
        cited = {int(x) for x in re.findall(r"\[(\d+)\]", body_text)}
        listed = [int(m.group(1)) for line in ref_lines
                  for m in [re.match(r"^\s*\[(\d+)\]", line)] if m]
        listed_set = set(listed)
        dangling = sorted(cited - listed_set)
        uncited = sorted(listed_set - cited)
        dup = sorted({x for x in listed if listed.count(x) > 1})
        ok = not (dangling or uncited or dup)
        add("CMP-06", "引用完整性", "error", ok,
            f"正文引用 {len(cited)} 条，参考文献 {len(listed)} 条；"
            f"悬空引用={dangling}，未引用条目={uncited}，重复编号={dup}")

        # 图表编号连续性
        figs = sorted({int(x) for x in re.findall(r"\bFigure\s+(\d+)", full, re.IGNORECASE)})
        tabs = sorted({int(x) for x in re.findall(r"\bTable\s+(\d+)", full, re.IGNORECASE)})
        fig_ok = figs == list(range(1, max(figs) + 1)) if figs else True
        tab_ok = tabs == list(range(1, max(tabs) + 1)) if tabs else True
        add("CMP-07", "图表编号连续", "warn", fig_ok and tab_ok,
            f"Figure={figs} (连续={fig_ok})，Table={tabs} (连续={tab_ok})",
            manual=True)  # 图注语言与内容仍需人工看

    # 文件命名与打包
    if problem and team:
        expected = {"paper": f"{problem}{team}.pdf",
                    "control": f"{problem}{team}cns.pdf",
                    "support": f"{problem}{team}fj.zip"}
        provided = {"paper": pdf, "control": control, "support": zip_path}
        mismatches = [(k, os.path.basename(v), expected[k]) for k, v in provided.items()
                      if v and os.path.basename(v) != expected[k]]
        if any(provided.values()):
            add("CMP-01", "交付文件命名", "error", not mismatches,
                f"命名不符 {mismatches}" if mismatches else "三件套命名符合规范")
        else:
            add("CMP-01", "交付文件命名", "info", True,
                f"预期：{expected['paper']} / {expected['control']} / {expected['support']}",
                manual=True)
    if pdf:
        add("CMP-08", "论文 PDF", "error", os.path.isfile(pdf) and os.path.getsize(pdf) > 0,
            f"{pdf} ({os.path.getsize(pdf) if os.path.isfile(pdf) else 0} B)")
    if control:
        add("CMP-09", "控制页 PDF", "error", os.path.isfile(control) and os.path.getsize(control) > 0,
            f"{control}", manual=True)  # 签名质量需人工看
    if zip_path:
        with zipfile.ZipFile(zip_path) as zf:
            names = zf.namelist()
        risky = [n for n in names if RAW_DATA_HINT.search(n)]
        add("CMP-10", "支撑材料排除原始数据", "error", not risky,
            f"zip 内 {len(names)} 个文件；疑似原始数据 {risky}" if risky
            else f"zip 内 {len(names)} 个文件，未命中原始数据命名规则",
            manual=True)

    errors = sum(1 for c in checks if c["severity"] == "error" and not c["passed"])
    warnings = sum(1 for c in checks if c["severity"] == "warn" and not c["passed"])
    return {"summary": {"errors": errors, "warnings": warnings,
                        "verdict": "BLOCK" if errors else "WARN" if warnings else "PASS"},
            "checks": checks,
            "manual_review_note": "图片内中文、签名质量、图注语义与单位一致性不在脚本判定范围内"}


def to_markdown(res):
    s = res["summary"]
    lines = ["# Submission Compliance Check", "",
             f"- Verdict: **{s['verdict']}** (errors {s['errors']}, warnings {s['warnings']})", "",
             "| Code | Item | Severity | Result | Detail | Manual |",
             "|---|---|---|---|---|---|"]
    for c in res["checks"]:
        lines.append(f"| {c['code']} | {c['item']} | {c['severity']} | "
                     f"{'PASS' if c['passed'] else 'FAIL'} | {c['detail']} | "
                     f"{'yes' if c.get('manual_review') else 'no'} |")
    lines.append("")
    lines.append("> " + res["manual_review_note"])
    return "\n".join(lines) + "\n"


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--paper")
    ap.add_argument("--problem")
    ap.add_argument("--team")
    ap.add_argument("--pdf")
    ap.add_argument("--control")
    ap.add_argument("--zip")
    ap.add_argument("--json")
    ap.add_argument("--out")
    args = ap.parse_args(argv)
    res = check(args.paper, args.problem, args.team, args.pdf, args.control, args.zip)
    if args.json:
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(res, f, ensure_ascii=False, indent=2)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(to_markdown(res))
    print("verdict:", res["summary"]["verdict"], res["summary"])
    if not (args.json or args.out):
        print(to_markdown(res))
    return 0 if res["summary"]["verdict"] != "BLOCK" else 1


if __name__ == "__main__":
    sys.exit(main())
