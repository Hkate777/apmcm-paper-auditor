# -*- coding: utf-8 -*-
"""Refresh TOC and PAGE/NUMPAGES fields, export PDF, verify continuous page numbers.

Windows only; requires Microsoft Word installed (uses COM automation).

Usage:
  python refresh_fields.py <paper.docx> [-o paper.pdf] [--no-pdf]

Example:
  python refresh_fields.py Bapmcm26308666.docx -o Bapmcm26308666.pdf
"""
import argparse
import os
import re
import sys


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("-o", "--pdf")
    ap.add_argument("--no-pdf", action="store_true")
    args = ap.parse_args()

    if os.name != "nt":
        sys.exit("refresh_fields.py requires Windows + Microsoft Word (COM)")
    try:
        import win32com.client
    except ImportError:
        sys.exit("needs pywin32: pip install pywin32")

    src = os.path.abspath(args.input)
    pdf = os.path.abspath(args.pdf) if args.pdf else os.path.splitext(src)[0] + ".pdf"
    word = win32com.client.Dispatch("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0
    try:
        doc = word.Documents.Open(src, False, False)
        doc.Fields.Update()
        for toc in doc.TablesOfContents:
            toc.Update()
        doc.Repaginate()
        for toc in doc.TablesOfContents:
            toc.UpdatePageNumbers()
        doc.Save()
        pages = doc.ComputeStatistics(2)
        if not args.no_pdf:
            doc.ExportAsFixedFormat(pdf, 17)
        doc.Close(False)
    finally:
        word.Quit()

    print("pages:", pages)
    if not args.no_pdf:
        print("pdf:", pdf)
        try:
            from pypdf import PdfReader
            nums = []
            for p in PdfReader(pdf).pages:
                m = re.search(r"Page\s+(\d+)\s+of\s+(\d+)", p.extract_text() or "")
                if m:
                    nums.append(int(m.group(1)))
            expected = list(range(1, pages + 1))
            if nums == expected:
                print("page numbering: continuous OK (1-%d)" % pages)
            else:
                print("page numbering: MISMATCH got %d headers" % len(nums), file=sys.stderr)
        except ImportError:
            print("page-number check skipped (install pypdf)")


if __name__ == "__main__":
    main()
