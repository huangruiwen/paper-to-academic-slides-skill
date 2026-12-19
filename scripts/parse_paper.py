#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Parse a research paper (PDF or plain text/markdown) into a locator index.

The index is a help for the agent, not automatic scientific judgment. It
extracts: section headings, figure/table captions with numbers and page hints,
verbatim numeric strings with context, and (when available) embedded images.

PDF text uses an external tool if present (pdftotext / mutool); otherwise a
conservative stdlib extractor handles uncompressed/simple PDFs. If the PDF is
encrypted or unreadable, status is reported honestly and text stays empty.
No third-party Python dependency.
"""
import argparse
import json
import os
import re
import subprocess
import sys
import shutil

FIG_RE = re.compile(r"(?:Figure|Fig\.?|图)\s*(\d+)\s*[:.\-–—]?\s*(.{0,200})", re.I)
TAB_RE = re.compile(r"(?:Table|Tab\.?|表)\s*(\d+)\s*[:.\-–—]?\s*(.{0,200})", re.I)
NUM_RE = re.compile(r"(?<![\w])[-+]?\d+(?:\.\d+)?\s?(?:%|°|nm|µm|um|ms|s|kg|g|m|cm|mm|K|℃|dB|eV|Hz|mM|µM|nM|M)?")
HEAD_RE = re.compile(r"^\s*(?:(\d+(?:\.\d+)*)\s+)?([A-Z][A-Za-z\- ]{3,60}|[\u4e00-\u9fff][\u4e00-\u9fff\- ]{1,30})\s*$")


def external_pdf_text(pdf, work):
    for tool, args in (("pdftotext", ["-layout"]), ("mutool", ["draw", "-F", "txt"])):
        exe = shutil.which(tool)
        if not exe:
            continue
        out = os.path.join(work, "paper_text.txt")
        try:
            if tool == "pdftotext":
                cmd = [exe] + args + [pdf, out]
            else:
                cmd = [exe] + args + [out, pdf]
            p = subprocess.run(cmd, capture_output=True, text=True, timeout=120)
            if os.path.isfile(out) and os.path.getsize(out) > 0:
                return open(out, "r", encoding="utf-8", errors="ignore").read(), tool
        except Exception:
            pass
    return None, None


def stdlib_pdf_text(pdf):
    """Best-effort: extract text from simple/uncompressed PDF streams."""
    data = open(pdf, "rb").read()
    if b"/Encrypt" in data[:2000]:
        return None, "encrypted"
    texts = []
    # uncompressed text-showing operators: (txt) Tj  and [(a)(b)] TJ
    for m in re.finditer(rb"\((?:\\.|[^\\()])*\)", data):
        s = m.group(0)[1:-1]
        s = s.replace(b"\\(", b"(").replace(b"\\)", b")").replace(b"\\\\", b"\\")
        try:
            texts.append(s.decode("utf-8"))
        except UnicodeDecodeError:
            texts.append(s.decode("latin-1", errors="ignore"))
    text = " ".join(texts)
    return (text if len(text) > 80 else None), "stdlib-stream"


def read_text(path, work):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        text, tool = external_pdf_text(path, work)
        if text:
            return text, tool, False
        text, why = stdlib_pdf_text(path)
        if text:
            return text, "stdlib:" + str(why), False
        return "", "unreadable:" + str(why), True
    # plain text / markdown
    for enc in ("utf-8", "utf-8-sig", "gb18030", "latin-1"):
        try:
            return open(path, "r", encoding=enc).read(), enc, False
        except UnicodeDecodeError:
            continue
    return "", "decode-failed", True


def build_index(text, source_name):
    lines = text.splitlines() or [text]
    sections, figures, tables, numbers = [], [], [], []
    page = 1
    for ln in lines:
        if re.search(r"page\s*\d+|第\s*\d+\s*页", ln, re.I):
            m = re.search(r"(\d+)", ln)
            if m:
                page = int(m.group(1))
        m = HEAD_RE.match(ln)
        if m and len(ln.strip()) < 70:
            sections.append({"number": m.group(1) or "", "title": ln.strip(), "page": page})
        for fm in FIG_RE.finditer(ln):
            figures.append({"number": fm.group(1), "caption": fm.group(2).strip(), "page": page})
        for tm in TAB_RE.finditer(ln):
            tables.append({"number": tm.group(1), "caption": tm.group(2).strip(), "page": page})
        for nm in NUM_RE.finditer(ln):
            s, e = nm.span()
            ctx = ln[max(0, s - 50):min(len(ln), e + 50)].strip()
            numbers.append({"value": nm.group(0).strip(), "context": ctx, "page": page})
    # de-duplicate numbers preserving order
    seen = set()
    uniq = []
    for n in numbers:
        if n["value"] not in seen:
            seen.add(n["value"])
            uniq.append(n)
    return {"sections": sections, "figures": figures, "tables": tables,
            "numbers": uniq[:400], "n_chars": len(text)}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("paper")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--extract-images-dir", default=None)
    ap.add_argument("--work", default=None)
    args = ap.parse_args()

    work = args.work or os.path.dirname(os.path.abspath(args.out))
    os.makedirs(work, exist_ok=True)
    os.makedirs(os.path.dirname(os.path.abspath(args.out)) or ".", exist_ok=True)

    text, method, unreadable = read_text(args.paper, work)
    index = build_index(text, args.paper)
    index.update({
        "status": "unreadable" if unreadable else "ok",
        "source": args.paper,
        "extraction_method": method,
        "uncertainty": ([{"category": "material_missing",
                          "note": "paper text could not be extracted (%s); agent must read source manually" % method}]
                        if unreadable else []),
    })
    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(index, f, ensure_ascii=False, indent=2)
    print(json.dumps({"status": index["status"], "method": method,
                      "sections": len(index["sections"]), "figures": len(index["figures"]),
                      "tables": len(index["tables"]), "numbers": len(index["numbers"]),
                      "out": args.out}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
