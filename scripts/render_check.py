#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Best-effort render of the deck to PDF + per-page PNG previews.

Uses real tools if present (soffice/LibreOffice, pdftoppm). If unavailable,
it does NOT fabricate a PDF: it records an honest warning and exits 0 so the
pipeline continues with a partial result. The editable PPTX is authoritative.
Stdlib only (subprocess to external binaries).
"""
import argparse
import json
import os
import shutil
import subprocess
import sys
import zipfile
import re


def which(cmd):
    return shutil.which(cmd)


def slide_count(deck):
    try:
        with zipfile.ZipFile(deck) as z:
            return len([n for n in z.namelist() if re.match(r"ppt/slides/slide\d+\.xml$", n)])
    except Exception:
        return None


def run(cmd, timeout=240):
    try:
        p = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
        return p.returncode, (p.stdout or ""), (p.stderr or "")
    except Exception as e:
        return -1, "", str(e)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--deck", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--report", required=True)
    args = ap.parse_args()

    os.makedirs(args.out, exist_ok=True)
    warnings = []
    fonts = []
    pdf = None
    previews = []
    pdf_pages = None

    soffice = which("soffice") or which("libreoffice")
    pdftoppm = which("pdftoppm")

    if soffice:
        code, out, err = run([soffice, "--headless", "--convert-to", "pdf",
                              "--outdir", args.out, args.deck])
        cand = os.path.join(args.out, os.path.splitext(os.path.basename(args.deck))[0] + ".pdf")
        if code == 0 and os.path.isfile(cand):
            pdf = cand
            pdf_pages = slide_count(args.deck)
        else:
            warnings.append("soffice convert failed: %s" % (err or out)[-300:])
    else:
        warnings.append("no soffice/LibreOffice in PATH; PDF not produced (not fabricated)")

    if pdf and pdftoppm:
        code, out, err = run([pdftoppm, "-png", "-r", "110", pdf,
                              os.path.join(args.out, "slide")])
        if code == 0:
            previews = sorted([os.path.join(args.out, f) for f in os.listdir(args.out)
                               if f.startswith("slide-") and f.endswith(".png")])
        else:
            warnings.append("pdftoppm failed: %s" % (err or out)[-200:])
    elif pdf and not pdftoppm:
        warnings.append("no pdftoppm; per-page PNG previews skipped")

    report = {
        "status": "ok" if pdf else "partial",
        "pdf": pdf, "pdf_pages": pdf_pages, "previews": previews,
        "fonts": fonts, "warnings": warnings,
        "deck_slide_count": slide_count(args.deck),
        "note": "render is best-effort; editable PPTX is the authoritative artifact",
    }
    os.makedirs(os.path.dirname(os.path.abspath(args.report)) or ".", exist_ok=True)
    with open(args.report, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print(json.dumps({"status": report["status"], "pdf": bool(pdf),
                      "n_previews": len(previews), "warnings": warnings}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
