# -*- coding: utf-8 -*-
"""Deterministic structural audit for the submitted paper PDF.

Usage:
  python pdf_audit.py paper.pdf [--json] [--team apmcm26308666]

Complements package_submission.verify_pdf_pages (which checks the exact Team
header sequence) with structural checks: readability, encryption, page size
consistency, blank/near-blank pages, text density and embedded image objects.

Honest boundary: pypdf text extraction is approximate for scanned or vector-
outlined PDFs; low text density is a warning for human inspection, not proof
of a defect. Figure content and typography are never claimed to be verified.
"""
import argparse
import json
import re
import sys

HEADER_RE = re.compile(r"Team\s+([A-Za-z0-9_-]+)\s+Page\s+(\d+)\s+of\s+(\d+)", re.I)
A4_PT = (595.28, 841.89)


def _image_count(page):
    try:
        xobj = page.get("/Resources", {}).get("/XObject", {})
        if hasattr(xobj, "get_object"):
            xobj = xobj.get_object()
        return sum(1 for v in xobj.values()
                   if getattr(v, "get_object", lambda: v)().get("/Subtype") == "/Image")
    except (AttributeError, TypeError):
        return 0


def audit(path, team=None):
    """Return structured PDF checks."""
    checks = []

    def add(code, item, severity, ok, detail, fix_hint="", manual_review=False):
        checks.append({"code": code, "item": item, "severity": severity,
                       "passed": bool(ok), "detail": detail,
                       "fix_hint": fix_hint, "manual_review": bool(manual_review)})

    try:
        from pypdf import PdfReader
    except ImportError:
        add("PDF-01", "pypdf 可用性", "error", False, "pypdf 未安装",
            "pip install -r requirements.txt")
        return {"file": path, "summary": {"verdict": "BLOCK", "errors": 1, "warnings": 0,
                                          "checks": 1, "pages": 0}, "checks": checks}

    try:
        reader = PdfReader(path)
        encrypted = bool(getattr(reader, "is_encrypted", False))
        if encrypted:
            try:
                reader.decrypt("")
                encrypted = bool(reader.is_encrypted)
            except Exception:
                pass
        n = len(reader.pages)
    except Exception as exc:  # noqa: BLE001
        add("PDF-01", "PDF 可读性", "error", False, f"无法解析 PDF：{exc}",
            "重新导出 PDF，确认文件未损坏")
        return {"file": path, "summary": {"verdict": "BLOCK", "errors": 1, "warnings": 0,
                                          "checks": 1, "pages": 0}, "checks": checks}

    add("PDF-01", "PDF 可读性与加密", "error", n > 0 and not encrypted,
        f"pages={n}, encrypted={encrypted}",
        "导出未加密、非空 PDF" if (n == 0 or encrypted) else "")

    sizes, texts, imgs = [], [], []
    for i, p in enumerate(reader.pages, 1):
        try:
            w, h = float(p.mediabox.width), float(p.mediabox.height)
        except Exception:  # noqa: BLE001
            w, h = 0.0, 0.0
        sizes.append((round(w, 1), round(h, 1)))
        try:
            txt = (p.extract_text() or "").strip()
        except Exception:  # noqa: BLE001
            txt = ""
        texts.append(txt)
        imgs.append(_image_count(p))

    unique = sorted(set(sizes))
    uniform = len(unique) == 1
    a4 = all(abs(w - A4_PT[0]) <= 4 and abs(h - A4_PT[1]) <= 4 for w, h in sizes)
    add("PDF-02", "页面尺寸一致性与 A4", "error", uniform and a4,
        f"sizes={unique}（A4≈{A4_PT} pt ±4）",
        "统一全部页面为 A4；若赛题另有尺寸规定请人工确认",
        manual_review=not a4)

    blank = [i for i, (t, im) in enumerate(zip(texts, imgs), 1)
             if len(t) < 30 and im == 0]
    add("PDF-03", "空白/近空白页", "warn", not blank,
        f"疑似空白页={blank}" if blank else f"无空白页（每页文本 30+ 字符或含图片）",
        "删除导出时多余的分页/空页；扫描版需人工核对",
        manual_review=bool(blank))

    sparse = [i for i, t in enumerate(texts, 1) if 0 < len(t) < 100]
    add("PDF-04", "文本密度异常", "warn", not sparse,
        f"文本不足 100 字符的页={sparse}" if sparse else "各页文本密度正常",
        "检查是否为纯图页、矢量转曲或分页错误",
        manual_review=bool(sparse))

    total_imgs = sum(imgs)
    add("PDF-05", "嵌入图像对象", "info", True,
        f"共 {total_imgs} 个图像 XObject；逐页={imgs}",
        "若正文有图但此处为 0，检查导出是否丢图", manual_review=True)

    firsts = [(t.splitlines()[0].strip() if t else "")[:100] for t in texts]
    if team:
        ok_hdr = all(HEADER_RE.search(f) and f"Team {team}" in f for f in firsts)
    else:
        ok_hdr = all(re.search(r"Page\s+\d+\s+of\s+" + str(n), f, re.I) for f in firsts)
    add("PDF-06", "页眉页序", "error", ok_hdr,
        f"页眉行={firsts[:4]}" + (f" ...（共 {n} 页）" if n > 4 else ""),
        f"每页首行写 Team {team or '<队号>'} Page i of {n}",
        manual_review=False)

    errors = sum(1 for c in checks if c["severity"] == "error" and not c["passed"])
    warnings = sum(1 for c in checks if c["severity"] == "warn" and not c["passed"])
    verdict = "BLOCK" if errors else "WARN" if warnings else "PASS"
    return {"file": path, "summary": {"verdict": verdict, "errors": errors,
                                      "warnings": warnings, "checks": len(checks),
                                      "pages": n}, "checks": checks}


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("--team", default=None)
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args(argv)
    res = audit(args.input, team=args.team)
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["summary"]["verdict"] != "BLOCK" else 1
    print("=== PDF AUDIT:", args.input, "===")
    for c in res["checks"]:
        mark = "OK  " if c["passed"] else c["severity"].upper()
        print(f"[{mark}] {c['code']} {c['item']}: {c['detail']}")
        if c["fix_hint"] and not c["passed"]:
            print("      ->", c["fix_hint"])
    print("verdict:", res["summary"]["verdict"])
    return 0


if __name__ == "__main__":
    sys.exit(main())
