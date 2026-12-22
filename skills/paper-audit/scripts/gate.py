# -*- coding: utf-8 -*-
"""Single submission gate: orchestrate every audit script into one verdict.

Usage:
  python gate.py --paper paper.docx [--problem B --team apmcm26308666] \
      [--pdf paper.pdf --control cns.pdf --zip support.zip --support-dir support/ \
       --out-dir deliverables/] [--reproduced results.json --mapping mapping.json] \
      [--fix] [--allow-warn] [--out gate.md --json gate.json]

Pipeline (read-only unless --fix):
  1. audit_docx            formatting / XML compliance (before)
  2. fix_docx   (--fix)    deterministic mechanical repairs, then re-audit (after)
  3. cross_ref_audit       citation order, figure/table & equation cross-references
  4. numerical_consistency abstract/body, totals, percentages, precision
  5. claim_inventory +     numeric claims vs reproduced outputs (if --reproduced)
     compare_claims
  6. compliance_check      naming, header, identity, Chinese residue, raw data
  7. package_submission    three-file package + PDF page-header continuity (if --out-dir)
  8. layout_audit          DOCX page size, margins, fonts, spacing, captions (--layout)
  9. pdf_audit             PDF size, blank pages, density, images, headers (--pdf-audit)
 10. manifest              SHA-256 manifest generated on packaging, verified with --verify-manifest

Exit codes: 0 = PASS, 1 = WARN, 2 = BLOCK (or 1 when --allow-warn).
Nothing is silently passed: every manual_review item is listed in the report.
"""
import argparse
import atexit
import json
import os
import subprocess
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import audit_docx  # noqa: E402
import claim_inventory  # noqa: E402
import compare_claims  # noqa: E402
import compliance_check  # noqa: E402
import cross_ref_audit  # noqa: E402
import fix_docx  # noqa: E402
import layout_audit  # noqa: E402
import manifest  # noqa: E402
import numerical_consistency  # noqa: E402
import package_submission  # noqa: E402
import pdf_audit  # noqa: E402


def _normalize(source, result, historical=False):
    """Convert any script's check dict into a unified gate finding.

    historical=True records the pre-fix scan for the audit trail without letting
    already-repaired defects keep the post-fix gate red.
    """
    out = []
    for c in result.get("checks", []):
        passed = c.get("passed", True)
        sev = c.get("severity", "warn")
        if historical:
            passed, sev = True, "info"
        out.append({
            "source": source, "code": c.get("code", ""),
            "item": ("[before] " if historical else "") + c.get("item", ""),
            "severity": sev, "passed": bool(passed),
            "detail": c.get("detail", ""),
            "fix_hint": c.get("fix_hint", ""),
            "manual_review": bool(c.get("manual_review", False)),
        })
    return out


def run_gate(paper, problem=None, team=None, pdf=None, control=None, zip_path=None,
             support_dir=None, out_dir=None, reproduced=None, mapping=None,
             fix=False, allow_warn=False, layout=False, pdf_structure=False,
             verify_manifest=None):
    findings = []
    meta = {"paper": paper, "fix_applied": False}

    before = audit_docx.analyze(paper)
    meta["before"] = before["summary"]
    active = paper
    if fix:
        tmp = tempfile.NamedTemporaryFile(suffix=".docx", delete=False)
        tmp.close()
        subprocess.run([sys.executable, fix_docx.__file__, paper, "-o", tmp.name, "--all"],
                       check=True, capture_output=True, text=True)
        active = tmp.name
        atexit.register(lambda p=active: os.path.exists(p) and os.unlink(p))
        meta["fix_applied"] = True
        meta["fixed_path"] = active
        after = audit_docx.analyze(active)
        meta["after"] = after["summary"]
        findings.extend(_normalize("audit_docx.before", before, historical=True))
        findings.extend(_normalize("audit_docx.after", after))
    else:
        findings.extend(_normalize("audit_docx", before))

    findings.extend(_normalize("cross_ref_audit", cross_ref_audit.audit(active)))
    findings.extend(_normalize("numerical_consistency", numerical_consistency.check(active)))

    if reproduced:
        inv = claim_inventory.build_inventory(active)
        map_obj = None
        if mapping:
            with open(mapping, encoding="utf-8") as f:
                map_obj = json.load(f)
        cmp_res = compare_claims.compare(inv, compare_claims.load_reproduced(reproduced), map_obj)
        meta["claims_summary"] = cmp_res["summary"]
        for r in cmp_res["rows"]:
            if r["verdict"] == "inconsistent":
                sev, ok = "error", False
            elif r["verdict"] == "no-source":
                sev, ok = "warn", False
            else:
                sev, ok = "info", True
            findings.append({
                "source": "compare_claims", "code": "CLAIM-" + r["verdict"].upper(),
                "item": f"{r['id']} {r['location']}", "severity": sev, "passed": ok,
                "detail": (f"paper={r['paper_value']}, reproduced={r['reproduced_value']} "
                           f"({r['metric'] or 'metric unmatched'})"),
                "fix_hint": "核对论文数值或复现脚本输出；无来源项需补 results.json 字段" if not ok else "",
                "manual_review": r["verdict"] == "no-source",
            })

    if zip_path and not os.path.isfile(zip_path):
        findings.append({
            "source": "compliance_check", "code": "CMP-10", "item": "支撑材料 zip 存在性",
            "severity": "error", "passed": False, "detail": f"文件不存在：{zip_path}",
            "fix_hint": "提供真实 zip 文件路径，或省略 --zip", "manual_review": False,
        })
        zip_path = None
    if problem or team or pdf or control or zip_path:
        cmp_check = compliance_check.check(active, problem, team, pdf, control, zip_path)
        findings.extend(_normalize("compliance_check", cmp_check))

    if out_dir and support_dir and problem and team and pdf and control:
        pkg = package_submission.package(problem, team, pdf, control, support_dir, out_dir)
        meta["package"] = pkg["summary"]
        meta["package_files"] = pkg["files"]
        pdf_v = pkg.get("pdf_verify", {})
        findings.append({
            "source": "package_submission", "code": "PKG-01", "item": "PDF 页眉连续性",
            "severity": "error",
            "passed": bool(pdf_v.get("ok")),
            "detail": (f"pages={pdf_v.get('page_count')}, continuous={pdf_v.get('ok')}"
                       if pdf_v.get("available") else "pypdf 不可用，需人工检查"),
            "fix_hint": "确保每页首行 Team <队号> Page i of N",
            "manual_review": not pdf_v.get("available"),
        })
        excluded = pkg.get("zip", {}).get("excluded", [])
        findings.append({
            "source": "package_submission", "code": "PKG-02", "item": "支撑材料排除原始数据",
            "severity": "warn", "passed": not excluded,
            "detail": f"已排除疑似原始数据 {excluded}" if excluded else "未命中原始数据命名规则",
            "fix_hint": "最终是否包含仍由人工确认", "manual_review": True,
        })
        for err in pkg["summary"]["errors"]:
            if "excluded" in err:
                continue
            findings.append({
                "source": "package_submission", "code": "PKG-ERR", "item": "交付包校验",
                "severity": "error", "passed": False, "detail": err,
                "fix_hint": "修复交付包问题后重新打包", "manual_review": False,
            })

    if layout:
        findings.extend(_normalize("layout_audit", layout_audit.audit(active)))

    if pdf_structure:
        pdf_target = pdf
        if meta.get("package_files"):
            pdf_target = meta["package_files"]["paper"]
        if pdf_target and os.path.isfile(pdf_target):
            findings.extend(_normalize("pdf_audit", pdf_audit.audit(pdf_target, team=team)))
        else:
            findings.append({
                "source": "pdf_audit", "code": "PDF-00", "item": "PDF 结构检查输入",
                "severity": "error", "passed": False,
                "detail": "未提供 --pdf 或打包所需的论文 PDF，无法做结构检查",
                "fix_hint": "提供 --pdf paper.pdf，或启用 --out-dir 打包",
                "manual_review": False,
            })

    if out_dir and meta.get("package_files"):
        files = list(meta["package_files"].values())
        try:
            man = manifest.build_manifest(files=files, root=out_dir)
            man_path = manifest.write_manifest(man, os.path.join(out_dir, "manifest.sha256.json"))
            meta["manifest"] = man_path
            findings.append({
                "source": "manifest", "code": "MAN-GEN", "item": "交付包 SHA-256 清单",
                "severity": "info", "passed": True,
                "detail": f"已生成 {man_path}：{man['file_count']} 个文件",
                "fix_hint": "", "manual_review": False,
            })
        except OSError as exc:
            findings.append({
                "source": "manifest", "code": "MAN-GEN", "item": "交付包 SHA-256 清单",
                "severity": "warn", "passed": False, "detail": f"生成失败：{exc}",
                "fix_hint": "检查交付目录写权限", "manual_review": False,
            })

    if verify_manifest:
        findings.extend(_normalize("manifest", {"checks": manifest.verify_manifest(verify_manifest)}))

    errors = sum(1 for f in findings if not f["passed"] and f["severity"] == "error")
    warnings = sum(1 for f in findings if not f["passed"] and f["severity"] == "warn")
    manual = [f"{f['source']}:{f['code']} {f['item']}" for f in findings if f["manual_review"]]
    verdict = "BLOCK" if errors else "WARN" if warnings else "PASS"
    return {
        "summary": {"verdict": verdict, "errors": errors, "warnings": warnings,
                    "total_checks": len(findings), "manual_review_count": len(manual)},
        "meta": meta, "findings": findings, "manual_review": manual,
        "exit_code": 0 if verdict == "PASS" or (allow_warn and verdict == "WARN")
                     else 1 if verdict == "WARN" else 2,
    }


def to_markdown(res):
    s = res["summary"]
    lines = ["# Submission Gate Report", "",
             f"- Verdict: **{s['verdict']}** — errors {s['errors']}, warnings {s['warnings']}, "
             f"checks {s['total_checks']}", ""]
    before = res["meta"].get("before")
    after = res["meta"].get("after")
    if before and after:
        lines.append(f"- Fix loop: before errors {before['errors']}/warnings {before['warnings']} → "
                     f"after errors {after['errors']}/warnings {after['warnings']}")
    lines.append("")
    lines.append("| Source | Code | Item | Severity | Result | Detail | Manual |")
    lines.append("|---|---|---|---|---|---|---|")
    for f in res["findings"]:
        lines.append(f"| {f['source']} | {f['code']} | {f['item']} | {f['severity']} | "
                     f"{'PASS' if f['passed'] else 'FAIL'} | {f['detail'][:160]} | "
                     f"{'yes' if f['manual_review'] else 'no'} |")
    lines.append("")
    if res["manual_review"]:
        lines.append("## Manual review required")
        lines.append("")
        for m in res["manual_review"]:
            lines.append(f"- [需人工复核] {m}")
    else:
        lines.append("> No manual-review flags were emitted by the scripts; "
                     "figure visuals and signature quality still require human inspection.")
    return "\n".join(lines) + "\n"


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--paper", required=True)
    ap.add_argument("--problem")
    ap.add_argument("--team")
    ap.add_argument("--pdf")
    ap.add_argument("--control")
    ap.add_argument("--zip")
    ap.add_argument("--support-dir")
    ap.add_argument("--out-dir")
    ap.add_argument("--reproduced")
    ap.add_argument("--mapping")
    ap.add_argument("--fix", action="store_true", help="apply deterministic repairs before auditing")
    ap.add_argument("--allow-warn", action="store_true", help="exit 0 on WARN")
    ap.add_argument("--layout", action="store_true", help="include DOCX layout audit")
    ap.add_argument("--pdf-audit", action="store_true", help="include PDF structural audit")
    ap.add_argument("--verify-manifest", default=None, help="verify an existing SHA-256 manifest")
    ap.add_argument("--out")
    ap.add_argument("--json")
    args = ap.parse_args(argv)
    res = run_gate(
        args.paper, args.problem, args.team, args.pdf, args.control, args.zip,
        args.support_dir, args.out_dir, args.reproduced, args.mapping,
        args.fix, args.allow_warn, args.layout, args.pdf_audit, args.verify_manifest,
    )
    if args.json:
        with open(args.json, "w", encoding="utf-8") as f:
            json.dump(res, f, ensure_ascii=False, indent=2)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(to_markdown(res))
    print("verdict:", res["summary"]["verdict"], res["summary"])
    if not (args.json or args.out):
        print(to_markdown(res), end="")
    return res["exit_code"]


if __name__ == "__main__":
    sys.exit(main())
