#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Export the page-level evidence map and human-readable speaker notes.

Produces evidence-map.json, evidence-map.md and speaker-notes.md -- the
per-page gold standard that lets a third party check every claim against its
source. Stdlib only.
"""
import argparse
import json
import os
import sys


def load(path):
    with open(path, "r", encoding="utf-8-sig") as f:
        return json.load(f)


def claim_text(c):
    if not isinstance(c, dict):
        return str(c)
    if c.get("kind", "qualitative") == "qualitative":
        return str(c.get("text", "")).strip()
    label = str(c.get("label", "")).strip()
    display = str(c.get("display", c.get("value", "")))
    unit = str(c.get("unit", "")).strip()
    return (label + ": " if label else "") + display + (" " + unit if unit else "")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("model")
    ap.add_argument("--outdir", required=True)
    args = ap.parse_args()

    model = load(args.model)
    os.makedirs(args.outdir, exist_ok=True)
    pages = model.get("slides") or []

    ev_rows = []
    md = ["# 页级证据映射 / Evidence Map", "",
          "每一页的主张、证据强度与逐字来源定位；供第三方逐条回核。", ""]
    notes_md = ["# 讲稿备注 / Speaker Notes", ""]

    for i, p in enumerate(pages, start=1):
        ce = p.get("claim_evidence") or {}
        row = {
            "slide": i, "id": p.get("id"), "role": p.get("role"),
            "title": p.get("title"), "claim": p.get("claim"),
            "evidence_strength": p.get("evidence_strength"),
            "claim_evidence": ce,
            "claims": [{"text": claim_text(c), "evidence": c.get("evidence")}
                       for c in (p.get("claims") or []) if isinstance(c, dict)],
            "assets": p.get("assets") or [],
            "qa": p.get("qa") or [],
        }
        ev_rows.append(row)
        md.append("## %d. %s" % (i, p.get("title", "")))
        md.append("- 主张 (claim): %s" % p.get("claim", ""))
        md.append("- 强度 (strength): %s" % p.get("evidence_strength", ""))
        md.append("- 主证据: %s | %s | “%s”" % (ce.get("source", ""), ce.get("locator", ""), ce.get("quote", "")))
        for c in (p.get("claims") or []):
            if isinstance(c, dict):
                e = c.get("evidence") or {}
                md.append("  - %s ← %s | %s" % (claim_text(c), e.get("source", ""), e.get("locator", "")))
        md.append("")
        n = p.get("notes") or {}
        notes_md.append("## %d. %s" % (i, p.get("title", "")))
        for k in ("transition", "emphasis", "backup", "limits"):
            if n.get(k):
                notes_md.append("- %s: %s" % (k, n[k]))
        notes_md.append("")

    ev = {"schema": "evidence-map/1.0", "title": model.get("title"),
          "paper_citation": model.get("paper_citation"), "pages": ev_rows}
    with open(os.path.join(args.outdir, "evidence-map.json"), "w", encoding="utf-8") as f:
        json.dump(ev, f, ensure_ascii=False, indent=2)
    with open(os.path.join(args.outdir, "evidence-map.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(md))
    with open(os.path.join(args.outdir, "speaker-notes.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(notes_md))

    print(json.dumps({"status": "ok", "n_pages": len(pages), "outdir": args.outdir}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
