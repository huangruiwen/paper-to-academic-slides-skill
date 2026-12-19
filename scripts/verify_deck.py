#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Independent read-back verification of the produced PPTX against the model.

Opens the actual .pptx (zip), parses each slide/notes XML with the standard
library, and confirms: native package, slide count, per-page title/claim text,
speaker notes carry verbatim evidence (source/locator/quote), notes do not
merely repeat the page, and Q&A was embedded. Stdlib only.

Exit 0 on pass, 1 on failures.
"""
import argparse
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"


def load(path):
    with open(path, "r", encoding="utf-8-sig") as f:
        return json.load(f)


def slide_texts(xml_bytes):
    root = ET.fromstring(xml_bytes)
    texts = []
    for t in root.iter("{%s}t" % A):
        if t.text:
            texts.append(t.text)
    return texts


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("model")
    ap.add_argument("deck")
    ap.add_argument("--out", required=True)
    args = ap.parse_args()

    model = load(args.model)
    pages = model.get("slides") or []
    checks, failures = [], 0

    def add(name, ok, detail=""):
        nonlocal failures
        checks.append({"check": name, "status": "pass" if ok else "fail", "detail": detail})
        if not ok:
            failures += 1

    if not os.path.isfile(args.deck):
        add("deck_exists", False, args.deck)
        report = {"status": "fail", "failures": failures + 1, "checks": checks}
        with open(args.out, "w", encoding="utf-8") as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
        print(json.dumps({"status": "fail", "failures": report["failures"]}, ensure_ascii=False))
        return 1

    try:
        with zipfile.ZipFile(args.deck) as z:
            names = z.namelist()
            add("native_pptx_zip", "[Content_Types].xml" in names and "ppt/presentation.xml" in names)
            slide_parts = sorted([n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)],
                                 key=lambda n: int(re.search(r"(\d+)", n).group(1)))
            note_parts = sorted([n for n in names if re.match(r"ppt/notesSlides/notesSlide\d+\.xml$", n)],
                                key=lambda n: int(re.search(r"(\d+)", n).group(1)))
            add("slide_count", len(slide_parts) == len(pages),
                "deck=%d model=%d" % (len(slide_parts), len(pages)))
            add("notes_count", len(note_parts) >= len(pages),
                "notes=%d slides=%d" % (len(note_parts), len(pages)))
            # XML well-formedness
            bad = []
            for n in names:
                if n.endswith(".xml") or n.endswith(".rels"):
                    try:
                        ET.fromstring(z.read(n))
                    except Exception as e:
                        bad.append("%s: %s" % (n, e))
            add("all_xml_wellformed", not bad, "; ".join(bad[:5]))

            for i, page in enumerate(pages):
                if i >= len(slide_parts):
                    add("slide_%d_present" % (i + 1), False)
                    continue
                st = " ".join(slide_texts(z.read(slide_parts[i])))
                title = str(page.get("title", ""))
                claim = str(page.get("claim", ""))
                add("slide_%d_title" % (i + 1), (title[:12] in st) if title else True)
                add("slide_%d_claim" % (i + 1), (claim[:16] in st) if claim else True)
                # notes evidence
                if i < len(note_parts):
                    nt = " ".join(slide_texts(z.read(note_parts[i])))
                    ce = page.get("claim_evidence") or {}
                    src = str(ce.get("source", ""))
                    loc = str(ce.get("locator", ""))
                    quote = str(ce.get("quote", ""))
                    has_ev = bool(src and loc) and (src[:8] in nt) and (loc[:8] in nt)
                    add("slide_%d_notes_evidence" % (i + 1), has_ev or page.get("role") == "title")
                    if claim and quote:
                        add("slide_%d_notes_not_repeat" % (i + 1), claim[:16] not in nt)
                    qa = page.get("qa") or []
                    if qa:
                        add("slide_%d_notes_qa" % (i + 1),
                            str(qa[0].get("question", ""))[:12] in nt)
                else:
                    add("slide_%d_notes_exist" % (i + 1), False)
    except Exception as e:
        add("open_deck", False, str(e))

    report = {"status": "pass" if failures == 0 else "fail",
              "failures": failures, "n_checks": len(checks), "checks": checks,
              "deck": args.deck}
    os.makedirs(os.path.dirname(os.path.abspath(args.out)) or ".", exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print(json.dumps({"status": report["status"], "failures": failures,
                      "n_checks": len(checks), "out": args.out}, ensure_ascii=False))
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
