# -*- coding: utf-8 -*-
"""Audit a .docx for common modeling-paper compliance issues.

Usage:
  python audit_docx.py <paper.docx>            # human-readable report
  python audit_docx.py <paper.docx> --json     # structured JSON for agents/CI

Requires: python-docx
"""
import argparse
import json
import re
import sys

from docx import Document

# 与 fix_docx.py 保持一致的化学式检测模式
CHEMICAL_RE = re.compile(
    r"(?<![A-Za-z0-9])((?:CO|NO|SO|CH|PM|H|N|O)(\d+(?:\.\d+)?))"
)
HEADER_RE = re.compile(r"Team\s+[A-Za-z0-9_-]+\s+Page\s+\d+\s+of\s+\d+", re.IGNORECASE)


def iter_paras(doc):
    """遍历正文与表格内所有段落。"""
    for p in doc.paragraphs:
        yield p
    for t in doc.tables:
        for row in t.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    yield p


def non_subscript_text(doc):
    """拼接非下标 run 的文本：已下标化的 CO₂ 不再被误判为字面 CO2。"""
    out = []
    for p in iter_paras(doc):
        parts = []
        for r in p.runs:
            rpr = r._r.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}rPr")
            va = rpr.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}vertAlign") if rpr is not None else None
            if va is not None and va.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val") == "subscript":
                continue
            parts.append(r.text)
        out.append("".join(parts))
    return "\n".join(out)


def analyze(path):
    """返回结构化审计结果（可 JSON 序列化），供 Agent / CI 消费。"""
    d = Document(path)
    body = d.element.body.xml
    paras = list(iter_paras(d))
    visible_text = "\n".join(p.text for p in paras)
    headers = [" | ".join(p.text for p in sec.header.paragraphs) for sec in d.sections]
    visible_cn = re.findall(r"[\u4e00-\u9fff]", visible_text + "\n" + "\n".join(headers))
    attr_cn = []
    for part in (d.element.body, d.styles.element, d.settings.element):
        for el in part.iter():
            for key, val in el.attrib.items():
                if re.search(r"[\u4e00-\u9fff]", val):
                    attr_cn.append((key, val))
    trailing = [(i, p.text[:60]) for i, p in enumerate(paras)
                if p.text.strip() and p.text != p.text.rstrip()]
    literal_chem = CHEMICAL_RE.findall(non_subscript_text(d))
    dollar_paras = sum("$$" in p.text for p in paras)
    has_toc = ('TOC \\o' in body) or ('TOC \\h' in body)
    placeholder = body.count("XXXXX")
    page_restarts = len(re.findall(r"<w:pgNumType\b", body))
    header_ok = all(HEADER_RE.search(h) for h in headers) if headers else False
    ref_auto = sum(
        1 for i, p in enumerate(d.paragraphs)
        if p.text.strip().endswith("References")
        for q in d.paragraphs[i + 1:]
        if re.match(r"^\s*\[\d+\]", q.text)
        and q._p.pPr is not None
        and q._p.pPr.numPr is not None
    )
    omml = body.count("<m:oMath>")
    sub_runs = body.count('w:val="subscript"')

    checks = []

    def add(code, item, severity, ok, detail, fix_hint=""):
        checks.append({"code": code, "item": item, "severity": severity,
                       "passed": bool(ok), "detail": detail, "fix_hint": fix_hint})

    add("DOC-01", "队号占位符", "error", placeholder == 0,
        f"XXXXX 出现 {placeholder} 处", "全文替换为真实队号；检查页眉/页脚/正文")
    add("DOC-02", "可见中文残留", "error", len(visible_cn) == 0,
        f"正文与页眉可见中文 {len(visible_cn)} 字", "按赛事要求改为英文；图片内中文需人工检查")
    add("DOC-03", "XML 属性中文", "warn", len(attr_cn) == 0,
        f"属性含中文 {len(attr_cn)} 处（如 rFonts eastAsia）",
        "fix_docx.py --fonts；Word COM 保存后需重跑")
    add("DOC-04", "公式源文本残留", "error", dollar_paras == 0,
        f"含 $$ 的段落 {dollar_paras} 个", "fix_docx.py --formulas（需 latex2mathml + mathml2omml）")
    add("DOC-05", "字面化学式", "error", len(literal_chem) == 0,
        f"未下标化的化学式 {len(literal_chem)} 处：" +
        ", ".join(sorted({a for a, _ in literal_chem})[:8]),
        "fix_docx.py --subscripts")
    add("DOC-06", "TOC 域", "warn", has_toc,
        "已安装 TOC 域" if has_toc else "未发现 TOC 域（静态目录页码无法自动更新）",
        "fix_docx.py --toc，然后在 Word 中 Update Field")
    add("DOC-07", "页眉格式", "warn", header_ok,
        f"页眉={headers}" if not header_ok else "页眉符合 Team <number> Page X of Y",
        "按规则设置 Team <队号> Page X of Y，不得含学校/姓名")
    add("DOC-08", "页码连续", "error", page_restarts == 0,
        f"pgNumType 重启标记 {page_restarts} 处", "fix_docx.py --page-numbers")
    add("DOC-09", "行尾空格", "warn", len(trailing) == 0,
        (f"行尾空格段落 {len(trailing)} 个；前 5 个：" +
         "; ".join(f"#{i}:{t!r}" for i, t in trailing[:5])) if trailing else "无",
        "清理行尾空格")
    add("DOC-10", "参考文献双重编号", "warn", ref_auto == 0,
        f"疑似 Word 自动编号残留 {ref_auto} 处", "fix_docx.py --refs")
    add("DOC-11", "公式与下标对象", "info", True,
        f"OMML 公式 {omml} 个，下标 run {sub_runs} 个", "")

    summary = {"paragraphs": len(d.paragraphs), "tables": len(d.tables),
               "figures": len(d.inline_shapes),
               "errors": sum(1 for c in checks if c["severity"] == "error" and not c["passed"]),
               "warnings": sum(1 for c in checks if c["severity"] == "warn" and not c["passed"]),
               "passed": sum(1 for c in checks if c["passed"]),
               "verdict": "BLOCK" if any(c["severity"] == "error" and not c["passed"] for c in checks)
                          else "WARN" if any(c["severity"] == "warn" and not c["passed"] for c in checks)
                          else "PASS"}
    return {"file": path, "summary": summary, "checks": checks}


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("--json", action="store_true", help="输出结构化 JSON")
    args = ap.parse_args(argv)
    res = analyze(args.input)
    if args.json:
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res["summary"]["verdict"] != "BLOCK" else 1
    print("=== AUDIT:", args.input, "===")
    print("paragraphs:", res["summary"]["paragraphs"], "tables:", res["summary"]["tables"],
          "figures:", res["summary"]["figures"])
    for c in res["checks"]:
        mark = "OK  " if c["passed"] else c["severity"].upper()
        print(f"[{mark}] {c['code']} {c['item']}: {c['detail']}")
        if c["fix_hint"] and not c["passed"]:
            print("      ->", c["fix_hint"])
    print("verdict:", res["summary"]["verdict"])
    return 0


if __name__ == "__main__":
    sys.exit(main())
