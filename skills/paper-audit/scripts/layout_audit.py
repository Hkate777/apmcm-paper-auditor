# -*- coding: utf-8 -*-
"""Deterministic layout audit for a modeling-contest .docx.

Usage:
  python layout_audit.py paper.docx [--json]

Checks objective layout properties that a submission gate can verify from OOXML:
  page size, margins, body font size consistency, line spacing, header/footer,
  heading hierarchy, figure/table captions, and embedded image resolution.

Honest boundary: contest templates vary. Only gross violations are `error`;
stylistic deviations are `warn` with manual_review=True where appropriate.
This script never claims to judge visual aesthetics, figure content or layout
after PDF conversion.
"""
import argparse
import collections
import json
import re
import sys

from docx import Document
from docx.enum.style import WD_STYLE_TYPE

W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A4_CM = (21.0, 29.7)


def _body_paragraphs(doc):
    """Paragraphs outside tables (layout applies to main flow)."""
    return [p for p in doc.paragraphs if p.text.strip()]


def _font_size_pt(p, doc):
    """Effective explicit font size in pt, or None when inherited/unspecified."""
    for r in p.runs:
        if r.font.size is not None:
            return float(r.font.size.pt)
    style = p.style
    while style is not None:
        try:
            if style.font.size is not None:
                return float(style.font.size.pt)
        except AttributeError:
            pass
        style = style.base_style
    try:
        if doc.styles["Normal"].font.size is not None:
            return float(doc.styles["Normal"].font.size.pt)
    except (KeyError, AttributeError):
        pass
    return None


def _line_spacing_value(p):
    """Return (kind, value) for a paragraph's line spacing, or (None, None)."""
    fmt = p.paragraph_format
    if fmt.line_spacing is None:
        return None, None
    if isinstance(fmt.line_spacing, (int, float)):
        return "multiple", float(fmt.line_spacing)
    return "exact_or_at_least", round(float(fmt.line_spacing.pt), 2)


def _has_page_field(footer):
    xml = footer._element.xml
    return "PAGE" in xml and ("instrText" in xml or "fldChar" in xml)


def _image_dpi(doc):
    """Estimate DPI for embedded inline images from pixel size and display size."""
    out = []
    for sh in doc.inline_shapes:
        try:
            rid = sh._inline.graphic.graphicData.pic.blipFill.blip.embed
            img = doc.part.related_parts[rid]
            px_w, px_h = img.image.px_width, img.image.px_height
            w_in, h_in = float(sh.width.inches), float(sh.height.inches)
            if w_in > 0 and h_in > 0:
                out.append({"px": [px_w, px_h], "display_in": [round(w_in, 2), round(h_in, 2)],
                            "dpi": round(min(px_w / w_in, px_h / h_in), 1)})
        except (AttributeError, KeyError, ValueError):
            out.append({"px": None, "display_in": None, "dpi": None})
    return out


def audit(path):
    """Return structured layout checks (same schema shape as audit_docx)."""
    doc = Document(path)
    checks = []

    def add(code, item, severity, ok, detail, fix_hint="", manual_review=False):
        checks.append({"code": code, "item": item, "severity": severity,
                       "passed": bool(ok), "detail": detail,
                       "fix_hint": fix_hint, "manual_review": bool(manual_review)})

    secs = list(doc.sections)
    sizes = [(round(s.page_width.cm, 2), round(s.page_height.cm, 2)) for s in secs]
    a4 = all(abs(w - A4_CM[0]) <= 0.5 and abs(h - A4_CM[1]) <= 0.5 for w, h in sizes)
    add("LAY-01", "页面尺寸 A4", "warn", a4,
        f"sections={sizes}（目标 A4 21.0×29.7 cm ±0.5）",
        "在 Word 页面设置中改为 A4；若赛题模板允许 Letter 请人工确认",
        manual_review=not a4)

    margins = [(round(s.top_margin.cm, 2), round(s.bottom_margin.cm, 2),
                round(s.left_margin.cm, 2), round(s.right_margin.cm, 2)) for s in secs]
    min_m = min(m for quad in margins for m in quad) if margins else 0
    margins_ok = min_m >= 2.0
    add("LAY-02", "页边距", "error" if min_m < 1.5 else "warn", margins_ok,
        f"最小页边距 {min_m} cm；各节 (top,bottom,left,right)={margins}",
        "设上下左右页边距 ≥ 2.0 cm（常见 2.54 cm）",
        manual_review=0 <= min_m < 2.0)

    paras = _body_paragraphs(doc)
    heading_styles = {s.name for s in doc.styles if s.type == WD_STYLE_TYPE.PARAGRAPH
                      and re.match(r"heading\s*[1-9]", s.name, re.I)}
    headings = [p for p in paras if p.style and p.style.name in heading_styles]
    body = [p for p in paras if not (p.style and p.style.name in heading_styles)]
    sizes_pt = collections.Counter(_font_size_pt(p, doc) for p in body)
    sizes_pt.pop(None, None)
    outside = [v for v in sizes_pt if v is not None and not (9.0 <= v <= 14.5)]
    inconsistent = len(sizes_pt) > 2
    font_ok = not outside and not inconsistent
    font_detail = (f"字号分布(pt)={dict(sizes_pt) if sizes_pt else '未显式指定，沿用模板默认'}；"
                   f"偏离 9–14.5pt={outside}，种类>2={inconsistent}")
    add("LAY-03", "正文字号一致性", "warn", font_ok, font_detail,
        "统一正文样式字号（常见 11–12pt），标题单独用 Heading 样式",
        manual_review=True)

    spacings = [_line_spacing_value(p) for p in body]
    kinds = collections.Counter(k for k, v in spacings if k is not None)
    mult = [v for k, v in spacings if k == "multiple"]
    sp_ok = (not mult) or sum(1 for v in mult if 1.0 <= v <= 2.0) >= 0.8 * len(body)
    sp_range = f"{min(mult)}–{max(mult)}" if mult else "未显式指定，沿用模板默认"
    add("LAY-04", "正文行距", "warn", sp_ok,
        f"行距类型={dict(kinds) or '未显式指定'}；倍数行距范围={sp_range}",
        "正文设为 1.25–1.5 倍行距或固定 20–24pt，避免全篇默认单倍行距",
        manual_review=True)

    hdr_ok = all(any(p.text.strip() for p in s.header.paragraphs) for s in secs)
    ftr_ok = all(_has_page_field(s.footer) for s in secs)
    add("LAY-05", "页眉与页码域", "warn", hdr_ok and ftr_ok,
        f"页眉非空={hdr_ok}，页脚含 PAGE 域={ftr_ok}",
        "页眉写 Team <队号> Page X of Y，页脚插入 Word 动态 PAGE 域")
    add("LAY-06", "标题层级", "warn", len(headings) >= 2,
        f"检测到 {len(headings)} 个 Heading 段落：{[p.text[:40] for p in headings[:6]]}",
        "用 Heading 1/2 样式标记章节，便于自动目录与评审导航")

    n_fig, n_tbl = len(doc.inline_shapes), len(doc.tables)
    fig_caps = sum(bool(re.match(r"^\s*Figure\s+\d+", p.text, re.I)) for p in paras)
    tbl_caps = sum(bool(re.match(r"^\s*Table\s+\d+", p.text, re.I)) for p in paras)
    cap_ok = (n_fig == 0 or fig_caps >= 1) and (n_tbl == 0 or tbl_caps >= 1)
    add("LAY-07", "图表题注", "warn", cap_ok,
        f"图片 {n_fig} / Figure 题注 {fig_caps}；表格 {n_tbl} / Table 题注 {tbl_caps}",
        "每张图配 'Figure N: ...'，每张表配 'Table N: ...'，并在正文引用",
        manual_review=True)

    imgs = _image_dpi(doc)
    low = [i["dpi"] for i in imgs if i["dpi"] is not None and i["dpi"] < 150]
    add("LAY-08", "嵌入图片分辨率", "warn", not low,
        f"图片 {len(imgs)} 张，估计 DPI={[i['dpi'] for i in imgs]}，低于 150 DPI={low}",
        "重导出高清矢量/≥300 DPI 位图；DPI 为按显示尺寸粗估，需目视复核",
        manual_review=True)

    summary = {"errors": sum(1 for c in checks if c["severity"] == "error" and not c["passed"]),
               "warnings": sum(1 for c in checks if c["severity"] == "warn" and not c["passed"]),
               "checks": len(checks),
               "verdict": "BLOCK" if any(c["severity"] == "error" and not c["passed"] for c in checks)
                          else "WARN" if any(c["severity"] == "warn" and not c["passed"] for c in checks)
                          else "PASS"}
    return {"file": path, "summary": summary, "checks": checks}


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("--json", action="store_true")
    args = ap.parse_args(argv)
    res = audit(args.input)
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["summary"]["verdict"] != "BLOCK" else 1
    print("=== LAYOUT:", args.input, "===")
    for c in res["checks"]:
        mark = "OK  " if c["passed"] else c["severity"].upper()
        print(f"[{mark}] {c['code']} {c['item']}: {c['detail']}")
        if c["fix_hint"] and not c["passed"]:
            print("      ->", c["fix_hint"])
    print("verdict:", res["summary"]["verdict"])
    return 0


if __name__ == "__main__":
    sys.exit(main())
