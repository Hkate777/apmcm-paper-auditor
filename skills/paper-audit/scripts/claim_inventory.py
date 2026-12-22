# -*- coding: utf-8 -*-
"""Extract every numeric claim from a modeling paper (.docx) into a claim inventory.

Usage:
  python claim_inventory.py paper.docx --json claims.json --csv claims.csv

Claim kinds:
  - table      : numeric cell inside a table (with table index, row/col, header)
  - narrative  : "metric = value [unit]" phrase in body text
  - abstract   : numeric claim inside the Abstract section

This is the deterministic first step of fact reproduction: you cannot verify
what you have not enumerated. Every claim carries its exact location so a later
cell-by-cell diff can point to the paragraph/cell that needs editing.
"""
import argparse
import csv
import json
import re
import sys

from docx import Document

NUM = r"[-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?%?"
# 指标词 + 数值，或数值 + 单位
METRIC_BEFORE = re.compile(
    r"([A-Za-z\u4e00-\u9fff][A-Za-z0-9_\s²²/\-\[\]()]{0,40}?)\s*(?:=|is|are|was|were|of|约|为|:|：)\s*(" + NUM + r")",
    re.IGNORECASE,
)
NUM_WITH_UNIT = re.compile(
    r"(" + NUM + r")\s*(mg/L|kg/m3|km/h|tonnes?|tons?|万元|亿元|件|人|%|percent|hours?|days?|万元|元)",
    re.IGNORECASE,
)
PURE_NUM = re.compile(r"^\s*" + NUM + r"\s*$")
STOPWORDS = {"the", "a", "an", "and", "or", "of", "in", "at", "to", "by",
             "with", "for", "from", "that", "this", "is", "are", "was",
             "were", "as", "on", "our", "we", "it", "then"}


def _clean_metric(text):
    """Strip leading filler words so 'The R2' becomes 'R2'."""
    toks = re.split(r"\s+", text.strip())
    while toks and toks[0].lower().strip(".,:;()") in STOPWORDS:
        toks.pop(0)
    return " ".join(toks).strip()


def _emit(claims, kind, location, text, value, unit, context, hint_metric=""):
    raw = str(value).strip().rstrip("%")
    try:
        num = float(raw)
    except ValueError:
        return
    claims.append({
        "id": "C%03d" % (len(claims) + 1),
        "kind": kind, "location": location,
        "text": text.strip()[:180], "value": num,
        "raw_value": str(value), "unit": unit or "",
        "hint_metric": hint_metric,
        "context": context.strip()[:180],
    })


def build_inventory(path):
    d = Document(path)
    claims = []

    # 1) Tables
    for ti, table in enumerate(d.tables, 1):
        headers = [c.text.strip() for c in table.rows[0].cells] if table.rows else []
        for ri, row in enumerate(table.rows[1:], 2):
            row_label = row.cells[0].text.strip() if row.cells else ""
            for ci, cell in enumerate(row.cells[1:], 2):
                txt = cell.text.strip()
                m = PURE_NUM.fullmatch(txt)
                if not m:
                    continue
                col_name = headers[ci - 1] if ci - 1 < len(headers) else ""
                metric = " | ".join(x for x in (row_label, col_name) if x)
                _emit(claims, "table", f"Table {ti} R{ri}C{ci}", txt,
                      m.group(0), "", metric or f"Table {ti} R{ri}C{ci}")

    # 2) Narrative & abstract
    in_abstract = False
    for pi, p in enumerate(d.paragraphs, 1):
        txt = p.text.strip()
        if not txt:
            continue
        style = (p.style.name if p.style else "").lower()
        if "abstract" in style or re.match(r"^(abstract|摘要)\b", txt, re.IGNORECASE):
            in_abstract = True
        elif re.match(r"^(1\.?\s|introduction|keywords|关键词)", txt, re.IGNORECASE):
            in_abstract = False
        kind = "abstract" if in_abstract else "narrative"
        seen = set()
        metric_positions = []
        for m in METRIC_BEFORE.finditer(txt):
            metric = _clean_metric(m.group(1))
            # 过滤太泛的指标词
            if len(metric) < 2 or metric.lower() in ("the", "a", "of", "in", "at", "and"):
                continue
            val = m.group(2)
            key = (metric, val)
            if key in seen:
                continue
            seen.add(key)
            metric_positions.append((m.start(), metric))
            _emit(claims, kind, f"Paragraph {pi}", m.group(0), val, "", metric + " :: " + txt,
                  hint_metric=metric)
        for m in NUM_WITH_UNIT.finditer(txt):
            key = ("unit", m.group(0))
            if key in seen:
                continue
            seen.add(key)
            # 带单位的数值继承同段最近的指标名（距离 <= 60 字符）
            nearest = ""
            if metric_positions:
                mp, mn = min(metric_positions, key=lambda x: abs(x[0] - m.start()))
                if abs(mp - m.start()) <= 60:
                    nearest = mn
            _emit(claims, kind, f"Paragraph {pi}", m.group(0), m.group(1), m.group(2), txt,
                  hint_metric=nearest)
    return {"file": path, "count": len(claims), "claims": claims}


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("--json", help="输出 JSON 清单路径")
    ap.add_argument("--csv", help="输出 CSV 清单路径")
    ap.add_argument("--stdout", action="store_true", help="打印 JSON 到 stdout")
    args = ap.parse_args(argv)
    inv = build_inventory(args.input)
    if args.json:
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(inv, f, ensure_ascii=False, indent=2)
    if args.csv:
        with open(args.csv, "w", encoding="utf-8", newline="") as f:
            w = csv.DictWriter(f, fieldnames=["id", "kind", "location", "text", "value", "raw_value", "unit", "hint_metric", "context"])
            w.writeheader()
            w.writerows(inv["claims"])
    if args.stdout or not (args.json or args.csv):
        print(json.dumps(inv, ensure_ascii=False, indent=2))
    else:
        print(f"extracted {inv['count']} claims -> {args.json or args.csv}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
