# -*- coding: utf-8 -*-
"""Deep cross-reference audit: sequential citation order, figure/table & equation references.

Usage:
  python cross_ref_audit.py paper.docx [--json report.json] [--out report.md]

Goes beyond compliance_check.py's basic citation integrity:
  - XREF-01 dangling citations (including ranges like [1,3-5])
  - XREF-02 listed references never cited in body
  - XREF-03 sequential coding order: first-appearance order vs reference list order,
            with a concrete old->new renumbering map
  - XREF-04 figure/table caption vs in-text reference (uncited & nonexistent)
  - XREF-05 equation numbering continuity and in-text "Eq. (n)" references

Scope note: text-level checks only. Caption semantics, visual figure quality and
baked-in Chinese inside PNGs remain manual review.
"""
import argparse
import json
import re
import sys

from docx import Document

REF_HEADING_RE = re.compile(r"^\s*(references|reference|参考文献|bibliography)\s*$", re.IGNORECASE)
CITE_RE = re.compile(r"\[(\d+(?:\s*,\s*\d+(?:\s*-\s*\d+)?)*)\]")
LISTED_RE = re.compile(r"^\s*\[(\d+)\]\s*(.+)$")
CAPTION_RE = re.compile(r"^\s*(Figure|Fig\.|Table|Tab\.)\s*(\d+)\b", re.IGNORECASE)
INTEXT_FT_RE = re.compile(r"\b(?:Figure|Fig\.|Table|Tab\.)\s*(\d+)\b", re.IGNORECASE)
EQ_REF_RE = re.compile(r"\b(?:Eq\.?|Equation|公式)\s*\((\d+)\)", re.IGNORECASE)
EQ_NUM_RE = re.compile(r"(?:\(|（)(\d+)(?:\)|）)\s*$")


def expand_cite(spec):
    """Expand '[1,3-5]' content into [1, 3, 4, 5], preserving duplicates for order."""
    out = []
    for part in spec.split(","):
        part = part.strip()
        m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if b < a or b - a > 50:
                continue
            out.extend(range(a, b + 1))
        elif part.isdigit():
            out.append(int(part))
    return out


def audit(path):
    d = Document(path)
    paras = [p.text.strip() for p in d.paragraphs if p.text.strip()]
    ref_idx = next((i for i, t in enumerate(paras) if REF_HEADING_RE.match(t)), None)
    body = paras[:ref_idx] if ref_idx is not None else paras
    ref_lines = paras[ref_idx + 1:] if ref_idx is not None else []

    first_order, cited = [], set()
    for line in body:
        for m in CITE_RE.finditer(line):
            for n in expand_cite(m.group(1)):
                if n not in cited:
                    first_order.append(n)
                cited.add(n)

    listed, listed_order = [], []
    for line in ref_lines:
        m = LISTED_RE.match(line)
        if m:
            num = int(m.group(1))
            listed.append(num)
            listed_order.append(num)

    dangling = sorted(cited - set(listed))
    uncited = sorted(set(listed) - cited)

    # Sequential coding order: expected label k at position k of first_order
    sequential_ok = first_order == list(range(1, len(first_order) + 1))
    renumber_map = {}
    if not sequential_ok and first_order:
        # New number = position of old number in first-appearance order
        renumber_map = {str(old): str(i + 1) for i, old in enumerate(first_order)}
    order_detail = (
        "引用按首次出现顺序连续编号"
        if sequential_ok else
        "首次出现顺序=" + str(first_order) + "；参考文献顺序=" + str(listed_order)
    )

    # Figure / Table captions vs in-text references
    captions = {"Figure": [], "Table": []}
    caption_texts = {"Figure": [], "Table": []}
    for line in paras:
        m = CAPTION_RE.match(line)
        if m:
            kind = "Figure" if m.group(1).lower().startswith(("figure", "fig")) else "Table"
            captions[kind].append(int(m.group(2)))
            caption_texts[kind].append(line[:120])
    body_ft = {"Figure": set(), "Table": set()}
    for line in body:
        if CAPTION_RE.match(line):
            continue  # caption itself is not an in-text reference
        for m in INTEXT_FT_RE.finditer(line):
            kind = "Figure" if m.group(0).lower().startswith(("figure", "fig")) else "Table"
            body_ft[kind].add(int(m.group(1)))

    ft_issues = []
    for kind in ("Figure", "Table"):
        cap_set, ref_set = set(captions[kind]), body_ft[kind]
        for n in sorted(ref_set - cap_set):
            ft_issues.append(f"正文引用了不存在的 {kind} {n}")
        for n in sorted(cap_set - ref_set):
            ft_issues.append(f"{kind} {n} 未在正文被引用")
        if len(captions[kind]) != len(set(captions[kind])):
            ft_issues.append(f"{kind} 编号重复：{captions[kind]}")
        numbered = sorted(set(captions[kind]))
        if numbered and numbered != list(range(1, max(numbered) + 1)):
            ft_issues.append(f"{kind} 编号不连续：{numbered}")

    # Equation numbers: captions/standalone numbered lines and in-text Eq. (n)
    eq_defined = []
    for line in body:
        m = EQ_NUM_RE.search(line)
        if m and ("=" in line or "Equation" in line or len(line) < 90):
            eq_defined.append(int(m.group(1)))
    eq_refs = sorted({int(m.group(1)) for line in body for m in EQ_REF_RE.finditer(line)})
    eq_set = sorted(set(eq_defined))
    eq_gaps = []
    if eq_set and eq_set != list(range(1, max(eq_set) + 1)):
        eq_gaps.append(f"公式编号不连续：{eq_set}")
    if eq_refs:
        bad = sorted(set(eq_refs) - set(eq_set))
        if bad:
            eq_gaps.append(f"正文引用了未定义公式编号：{bad}")

    checks = []

    def add(code, item, severity, ok, detail, fix_hint="", manual=False):
        checks.append({"code": code, "item": item, "severity": severity,
                       "passed": bool(ok), "detail": detail,
                       "fix_hint": fix_hint, "manual_review": manual})

    add("XREF-01", "悬空引用", "error", not dangling,
        f"悬空引用={dangling}" if dangling else f"正文 {len(cited)} 个引用编号均有对应条目",
        "补上缺失的参考文献条目或修正编号")
    add("XREF-02", "未引用文献", "warn", not uncited,
        f"未引用条目={uncited}" if uncited else "所有参考文献均在正文被引用",
        "在正文引用该条目，或删除未使用的参考文献")
    add("XREF-03", "顺序编码制顺序", "error", sequential_ok,
        order_detail + (f"；建议重排映射 {renumber_map}" if renumber_map else ""),
        "按正文首次出现顺序重排参考文献并同步更新正文编号")
    add("XREF-04", "图表编号与正文引用", "warn" if not ft_issues else "error",
        not ft_issues,
        "; ".join(ft_issues) if ft_issues else
        f"Figure {captions['Figure']} / Table {captions['Table']} 编号连续且均被正文引用",
        "补齐正文引用或修正图/表编号", manual=True)
    add("XREF-05", "公式编号与引用", "warn", not eq_gaps,
        "; ".join(eq_gaps) if eq_gaps else
        f"已编号公式 {eq_set}，正文引用 {eq_refs}",
        "统一公式编号并检查引用")

    errors = sum(1 for c in checks if c["severity"] == "error" and not c["passed"])
    warnings = sum(1 for c in checks if c["severity"] == "warn" and not c["passed"])
    return {
        "summary": {"errors": errors, "warnings": warnings,
                    "verdict": "BLOCK" if errors else "WARN" if warnings else "PASS"},
        "checks": checks,
        "first_order": first_order, "listed_order": listed_order,
        "renumber_map": renumber_map, "captions": captions,
    }


def to_markdown(res):
    s = res["summary"]
    lines = ["# Cross-Reference Audit", "",
             f"- Verdict: **{s['verdict']}** (errors {s['errors']}, warnings {s['warnings']})", "",
             "| Code | Item | Severity | Result | Detail |",
             "|---|---|---|---|---|"]
    for c in res["checks"]:
        lines.append(f"| {c['code']} | {c['item']} | {c['severity']} | "
                     f"{'PASS' if c['passed'] else 'FAIL'} | {c['detail']} |")
    if res.get("renumber_map"):
        lines.append("")
        lines.append("> Renumbering suggestion: " + str(res["renumber_map"]))
    return "\n".join(lines) + "\n"


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("paper")
    ap.add_argument("--json")
    ap.add_argument("--out")
    args = ap.parse_args(argv)
    res = audit(args.paper)
    if args.json:
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(res, f, ensure_ascii=False, indent=2)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(to_markdown(res))
    print("verdict:", res["summary"]["verdict"], res["summary"])
    if not (args.json or args.out):
        print(to_markdown(res), end="")
    return 2 if res["summary"]["verdict"] == "BLOCK" else 1 if res["summary"]["verdict"] == "WARN" else 0


if __name__ == "__main__":
    sys.exit(main())
