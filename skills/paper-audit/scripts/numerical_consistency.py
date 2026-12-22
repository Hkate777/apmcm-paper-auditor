# -*- coding: utf-8 -*-
"""Internal numerical consistency checks for a modeling-contest paper (.docx).

Usage:
  python numerical_consistency.py paper.docx [--json report.json] [--out report.md]

Checks (conservative by design; uncertain cases are WARN + manual_review):
  - NUM-01 abstract vs body: same named metric with >1% numeric discrepancy
  - NUM-02 table Total/Sum row: recompute column sum and compare
  - NUM-03 percentage column: composition shares should sum to ~100% (warn)
  - NUM-04 decimal precision drift for the same metric (>2 decimals apart)
  - NUM-05 percentage vs fraction ambiguity (e.g. 0.85 and 85% for same metric)

Scope note: this audits INTERNAL consistency only; correctness against reproduced
code/data is compare_claims.py's job. Units, rounding policy and dimension
analysis still require human review.
"""
import argparse
import json
import re
import sys

from docx import Document

METRIC_EQ = re.compile(
    r"(?<![A-Za-z0-9])([A-Za-z][A-Za-z0-9_\s/\-\[\]²]{1,30}?)\s*"
    r"(?:=|is|are|was|were|of)\s*([-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?)\s*(%|percent)?",
    re.IGNORECASE,
)
STOP = {"the", "a", "an", "and", "or", "of", "in", "at", "to", "by", "with",
        "for", "from", "that", "this", "is", "are", "was", "were", "as", "on",
        "our", "we", "it", "then", "about", "approximately", "around", "total"}
NUM_CELL = re.compile(r"^\s*([-+]?\d+(?:\.\d+)?)\s*(%|percent)?\s*$", re.IGNORECASE)
TOTAL_ROW = re.compile(r"^(total|sum|overall|合计|总计)\b", re.IGNORECASE)
ABSTRACT_END = re.compile(r"^(keywords?|introduction|1\.?\s*introduction)\b", re.IGNORECASE)


VALUE_WORDS = {"value", "score", "rate", "error", "ratio", "index", "coefficient", "accuracy"}


def _norm_metric(s):
    """取紧邻数值的指标名（最后 1 个 token，必要时并入 value/rate 等修饰词）。

    不保留整段形容词（如 'In this study R2'），否则同一指标在摘要与正文
    会生成不同 key，导致摘要/正文冲突漏检。
    """
    toks = [t.strip(".,:;()[]") for t in re.split(r"\s+", s.strip().lower())]
    toks = [t for t in toks if t and t not in STOP]
    if not toks:
        return ""
    key = toks[-1]
    if len(toks) >= 2 and toks[-2] in VALUE_WORDS:
        key = toks[-2] + "_" + key
    return key


def _extract_metrics(text):
    out = {}
    for m in METRIC_EQ.finditer(text):
        key = _norm_metric(m.group(1))
        if not key or len(key) < 2 or key in STOP:
            continue
        try:
            val = float(m.group(2))
        except ValueError:
            continue
        out.setdefault(key, []).append((val, bool(m.group(3)), m.group(0)[:100]))
    return out


def check(path):
    d = Document(path)
    paras = [p.text.strip() for p in d.paragraphs if p.text.strip()]
    abstract_idx = next((i for i, t in enumerate(paras) if t.lower().startswith("abstract")), None)
    if abstract_idx is not None:
        end = next((i for i in range(abstract_idx + 1, len(paras))
                    if ABSTRACT_END.match(paras[i])), min(abstract_idx + 8, len(paras)))
        abstract_text = "\n".join(paras[abstract_idx:end])
        body_text = "\n".join(paras[end:])
    else:
        abstract_text, body_text = "", "\n".join(paras)
    ab_m = _extract_metrics(abstract_text)
    body_m = _extract_metrics(body_text)

    checks = []

    def add(code, item, severity, ok, detail, fix_hint="", manual=False):
        checks.append({"code": code, "item": item, "severity": severity,
                       "passed": bool(ok), "detail": detail,
                       "fix_hint": fix_hint, "manual_review": manual})

    # NUM-01 abstract vs body
    conflicts = []
    for k, entries in ab_m.items():
        if k not in body_m:
            continue
        av = entries[0][0]
        bvals = [v for v, _, _ in body_m[k]]
        if all(abs(av - bv) > max(0.01, 0.01 * max(abs(av), abs(bv))) for bv in bvals):
            conflicts.append(f"{k}: abstract={av}, body={bvals[:3]}")
    add("NUM-01", "摘要与正文数值一致", "error", not conflicts,
        "; ".join(conflicts) if conflicts else "摘要与正文同名指标无冲突",
        "统一摘要与正文中的指标数值，或检查是否口径不同", manual=True)

    # NUM-02 table Total/Sum rows + NUM-03 percentage columns
    total_bad, pct_bad = [], []
    for ti, table in enumerate(d.tables, 1):
        rows = [[c.text.strip() for c in r.cells] for r in table.rows]
        if len(rows) < 3:
            continue
        total_idx = next((i for i, r in enumerate(rows) if r and TOTAL_ROW.match(r[0])), None)
        if total_idx is not None and total_idx >= 2:
            for ci in range(1, len(rows[0])):
                vals = []
                for ri in range(1, total_idx):
                    if ci < len(rows[ri]):
                        m = NUM_CELL.fullmatch(rows[ri][ci])
                        if m:
                            vals.append(float(m.group(1)))
                tm = NUM_CELL.fullmatch(rows[total_idx][ci]) if ci < len(rows[total_idx]) else None
                if tm and len(vals) >= 2:
                    s, declared = sum(vals), float(tm.group(1))
                    if abs(s - declared) > max(0.02, 0.01 * max(abs(s), abs(declared))):
                        total_bad.append(f"Table {ti} col {ci}: sum={s:.4g}, Total={declared:g}")
        # percentage column: >=3 numeric percent cells and all numeric cells are percentages
        for ci in range(1, len(rows[0])):
            pcts, has_plain = [], False
            for ri in range(1, len(rows)):
                if ci >= len(rows[ri]) or (rows[ri][0] and TOTAL_ROW.match(rows[ri][0])):
                    continue  # 合计行不参与构成比例求和
                cell = rows[ri][ci]
                m = NUM_CELL.fullmatch(cell)
                if m:
                    if m.group(2):
                        pcts.append(float(m.group(1)))
                    else:
                        has_plain = True
            if len(pcts) >= 3 and not has_plain:
                s = sum(pcts)
                if not (98 <= s <= 102):
                    pct_bad.append(f"Table {ti} col {ci}: {len(pcts)} 个百分比之和={s:.2f}%")

    add("NUM-02", "表格合计行复算", "error", not total_bad,
        "; ".join(total_bad) if total_bad else "含 Total 行的表格列求和一致（或无合计行）",
        "复算合计行数值，区分加权平均与直接求和")
    add("NUM-03", "百分比列合计", "warn", not pct_bad,
        "; ".join(pct_bad) if pct_bad else "百分比列未见异常合计",
        "确认该列是否为构成比例（应合计约 100%）", manual=True)

    # NUM-04 precision drift & NUM-05 percentage/fraction ambiguity
    drift, ambiguous = [], []
    all_m = _extract_metrics("\n".join(paras))
    # Also pair a "metric = 0.85" phrase with a bare "85%" in the same paragraph
    for para in paras:
        for m in METRIC_EQ.finditer(para):
            key = _norm_metric(m.group(1))
            if not key or m.group(3):
                continue
            try:
                val = float(m.group(2))
            except ValueError:
                continue
            pcts = [float(p.group(1)) for p in re.finditer(r"(?<![A-Za-z0-9])(\d+(?:\.\d+)?)\s*%", para)]
            matched_pct = next((p for p in pcts if abs(p / 100 - val) < 0.005), None)
            if matched_pct is not None:
                all_m.setdefault(key, []).append((matched_pct, True, m.group(0)[:100]))
    for k, entries in all_m.items():
        if len(entries) < 2:
            continue
        decimals = [len(str(v).split(".")[1]) if "." in str(v) else 0 for v, _, _ in entries]
        if max(decimals) - min(decimals) > 2:
            drift.append(f"{k}: 小数位 {min(decimals)}..{max(decimals)}")
        pct_vals = [v for v, is_pct, _ in entries if is_pct]
        plain_vals = [v for v, is_pct, _ in entries if not is_pct]
        if pct_vals and plain_vals and any(
            abs(p / 100 - q) < 0.005 or abs(p - q * 100) < 0.5
            for p in pct_vals for q in plain_vals
        ):
            ambiguous.append(f"{k}: 百分比={pct_vals[:2]}，小数={plain_vals[:2]}")

    add("NUM-04", "有效数字一致性", "warn", not drift,
        "; ".join(drift) if drift else "同一指标小数位一致",
        "统一全文有效数字与小数位", manual=True)
    add("NUM-05", "百分比/小数口径", "warn", not ambiguous,
        "; ".join(ambiguous) if ambiguous else "未见百分比与小数混写歧义",
        "统一标注 % 或小数，避免 0.85 与 85% 混用", manual=True)

    errors = sum(1 for c in checks if c["severity"] == "error" and not c["passed"])
    warnings = sum(1 for c in checks if c["severity"] == "warn" and not c["passed"])
    return {
        "summary": {"errors": errors, "warnings": warnings,
                    "verdict": "BLOCK" if errors else "WARN" if warnings else "PASS"},
        "checks": checks,
        "scope": "internal numeric consistency only; compare against reproduced outputs separately",
    }


def to_markdown(res):
    s = res["summary"]
    lines = ["# Numerical Consistency Audit", "",
             f"- Verdict: **{s['verdict']}** (errors {s['errors']}, warnings {s['warnings']})", "",
             "| Code | Item | Severity | Result | Detail | Manual |",
             "|---|---|---|---|---|---|"]
    for c in res["checks"]:
        lines.append(f"| {c['code']} | {c['item']} | {c['severity']} | "
                     f"{'PASS' if c['passed'] else 'FAIL'} | {c['detail']} | "
                     f"{'yes' if c.get('manual_review') else 'no'} |")
    return "\n".join(lines) + "\n"


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("paper")
    ap.add_argument("--json")
    ap.add_argument("--out")
    args = ap.parse_args(argv)
    res = check(args.paper)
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
