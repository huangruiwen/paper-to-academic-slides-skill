#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Inventory a real .pptx template: masters, layouts, placeholders, theme.

Read-only. Uses the pure-stdlib engine so it works in the evaluation container.
Tells the agent which layout names / placeholder types are actually available,
slide dimensions, and theme colors, so page models can reference real layouts.
Stdlib only.
"""
import argparse
import json
import os
import re
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import pptx_lib as L  # noqa: E402


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("template")
    ap.add_argument("--out", required=True)
    args = ap.parse_args()

    if not os.path.isfile(args.template):
        report = {"status": "missing", "template": args.template,
                  "note": "template file not found; deck will use self-contained minimal"}
    else:
        try:
            parts = L.read_parts(args.template)
            cx, cy = L.slide_size(parts)
            layouts = L.discover_layouts(parts)
            masters = [n for n in parts if re.match(r"ppt/slideMasters/slideMaster\d+\.xml$", n)]
            themes = [n for n in parts if re.match(r"ppt/theme/theme\d+\.xml$", n)]
            report = {
                "status": "ok", "template": args.template,
                "slide_size": [cx, cy],
                "aspect": "16:9" if abs(cx / cy - 16 / 9) < 0.05 else "other",
                "n_masters": len(masters), "n_themes": len(themes),
                "n_layouts": len(layouts),
                "layouts": layouts,
                "placeholder_types": sorted({p["type"] for l in layouts for p in l["placeholders"]}),
                "note": "layout names below are the exact strings to use in deck-model.template_layout",
            }
        except Exception as e:
            report = {"status": "unreadable", "template": args.template,
                      "error": str(e), "note": "treat as no template"}

    os.makedirs(os.path.dirname(os.path.abspath(args.out)) or ".", exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print(json.dumps({"status": report["status"], "n_layouts": report.get("n_layouts", 0),
                      "out": args.out}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
