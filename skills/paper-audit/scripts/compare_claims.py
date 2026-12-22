# -*- coding: utf-8 -*-
"""Cross-check every paper claim against reproduced numeric results.

Usage:
  python compare_claims.py --inventory claims.json --reproduced results.json \
      [--map mapping.json] [--out diff.md] [--json diff.json]

Reproduced input formats:
  - JSON object: {"R2": 0.7532, "MAE": 12.4}
  - JSON list:   [{"metric": "R2", "value": 0.7532}, ...]
  - CSV:         metric,value[,unit]  (long) or one-row wide table

Classification (deterministic, no LLM guessing):
  exact          : within strict tolerance
  rounding       : within presentation tolerance (e.g. 0.753 vs 0.7532)
  inconsistent   : same metric, difference beyond tolerance
  exact_by_value : value found in reproduced outputs but metric name not matched
  no-source      : no corresponding reproduced value found

Scope note: this script verifies NUMBERS ONLY. Figure visual content, unit
consistency and methodological equivalence still require human/agent review.
"""
import argparse
import csv
import json
import re
import sys


def load_reproduced(path):
    if path.lower().endswith(".csv"):
        with open(path, encoding="utf-8-sig", newline="") as f:
            rows = list(csv.DictReader(f))
        if not rows:
            return {}
        keys = [k for k in rows[0] if k and k.lower() not in ("metric", "name", "item", "unit")]
        if "metric" in rows[0] and "value" in rows[0]:
            return {r["metric"].strip(): float(r["value"]) for r in rows
                    if r.get("metric") and r.get("value")}
        return {k: float(rows[0][k]) for k in keys if rows[0].get(k)}
    with open(path, encoding="utf-8") as f:
        data = json.load(f)
    if isinstance(data, dict) and isinstance(data.get("metrics"), dict):
        data = data["metrics"]
    if isinstance(data, list):
        return {str(r["metric"]).strip(): float(r["value"]) for r in data}
    return {str(k).strip(): float(v) for k, v in data.items()}


def _metric_for_claim(claim, repro, mapping):
    """Resolve the metric for a claim, preferring the phrase nearest the number.

    Searching the whole paragraph first mis-assigns 'R2 = 0.753' to MAE when
    both metric names appear in the same paragraph; therefore the matched
    claim phrase takes precedence over the surrounding context.
    """
    cid = claim["id"]
    if cid in mapping:
        return mapping[cid]
    hint = claim.get("hint_metric", "")
    if hint and (not repro or hint in repro):
        return hint
    short = claim.get("text", "").lower()
    long = claim.get("context", "").lower()
    for hay in (short, long):
        hits = []
        for key in mapping:
            if key == cid:
                continue
            pos = hay.rfind(key.lower())
            if pos >= 0:
                hits.append((len(hay) - (pos + len(key)), key))
        if hits:
            return mapping[min(hits)[1]]
    # 最长指标名优先，避免 "r" 抢先匹配 "r2"；只在 claim 短语内匹配，
    # 不扫整段 context，避免同段出现的其他指标名串扰。
    for k in sorted(repro.keys(), key=len, reverse=True):
        kl = k.lower()
        if len(kl) >= 2 and re.search(r"(?<![a-z0-9])" + re.escape(kl) + r"(?![a-z0-9])", short):
            return k
    return None


def compare(inventory, repro, mapping=None, strict_rel=1e-4, rel_tol=5e-3, abs_tol=1e-3):
    mapping = mapping or {}
    rows = []
    values = list(repro.values())
    for c in inventory["claims"]:
        metric = _metric_for_claim(c, repro, mapping)
        val = c["value"]
        if metric is not None and metric in repro:
            ref = repro[metric]
            diff = abs(val - ref)
            scale = max(abs(ref), 1.0)
            if diff <= max(abs_tol, strict_rel * scale):
                verdict = "exact"
            elif diff <= max(abs_tol, rel_tol * scale):
                verdict = "rounding"
            else:
                verdict = "inconsistent"
            shown = ref
        else:
            shown = None
            verdict = "no-source"
            # 不依赖指标名的数值兜底：仅当数值严格一致时登记
            for v in values:
                if abs(val - v) <= max(abs_tol, strict_rel * max(abs(v), 1.0)):
                    shown = v
                    verdict = "exact_by_value"
                    break
        rows.append({
            "id": c["id"], "location": c["location"], "kind": c["kind"],
            "metric": metric or "", "paper_value": val, "reproduced_value": shown,
            "verdict": verdict, "text": c["text"],
        })
    counts = {k: sum(1 for r in rows if r["verdict"] == k)
              for k in ("exact", "rounding", "inconsistent", "exact_by_value", "no-source")}
    return {
        "summary": {"total": len(rows), **counts,
                    "verdict": "BLOCK" if (counts["inconsistent"] or counts["no-source"]) else "PASS"},
        "rows": rows,
        "tolerances": {"strict_rel": strict_rel, "rel_tol": rel_tol, "abs_tol": abs_tol},
        "scope": "numeric claims only; figure visuals, units and methodology require human/agent review",
    }


def to_markdown(result):
    s = result["summary"]
    lines = [
        "# Claim Cross-Check Report", "",
        f"- Verdict: **{s['verdict']}**",
        f"- Total claims: {s['total']} | exact: {s['exact']} | rounding: {s['rounding']} | "
        f"exact_by_value: {s['exact_by_value']} | inconsistent: {s['inconsistent']} | "
        f"no-source: {s['no-source']}",
        "",
        "> Checks numeric claims only. Verify figure visuals, units and method equivalence manually.",
        "",
        "| ID | Location | Metric | Paper | Reproduced | Verdict |",
        "|---|---|---|---:|---:|---|",
    ]
    for r in result["rows"]:
        lines.append(
            f"| {r['id']} | {r['location']} | {r['metric'] or '—'} | {r['paper_value']} | "
            f"{'—' if r['reproduced_value'] is None else r['reproduced_value']} | {r['verdict']} |"
        )
    return "\n".join(lines) + "\n"


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--inventory", required=True)
    ap.add_argument("--reproduced", required=True)
    ap.add_argument("--map", help="JSON: claim id or keyword -> reproduced metric name")
    ap.add_argument("--strict-rel", type=float, default=1e-4)
    ap.add_argument("--rel-tol", type=float, default=5e-3)
    ap.add_argument("--abs-tol", type=float, default=1e-3)
    ap.add_argument("--out", help="Markdown output path")
    ap.add_argument("--json", help="JSON output path")
    args = ap.parse_args(argv)
    inv = json.load(open(args.inventory, encoding="utf-8"))
    repro = load_reproduced(args.reproduced)
    mapping = json.load(open(args.map, encoding="utf-8")) if args.map else {}
    res = compare(inv, repro, mapping, args.strict_rel, args.rel_tol, args.abs_tol)
    if args.json:
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(res, f, ensure_ascii=False, indent=2)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(to_markdown(res))
    print("verdict:", res["summary"]["verdict"], res["summary"])
    if not (args.out or args.json):
        print(to_markdown(res))
    return 0 if res["summary"]["verdict"] == "PASS" else 1


if __name__ == "__main__":
    sys.exit(main())
