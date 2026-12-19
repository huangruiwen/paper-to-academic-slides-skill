#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Build an editable PPTX from a deck model using the pure-stdlib engine.

Primary path: real template -> copy master/layout/theme byte-for-byte, create
slides that reference template placeholders (<p:ph>) so geometry/fonts inherit.
Fallback path: self-contained minimal deck when no template is usable.

No third-party dependency. Stdlib only.
"""
import argparse
import json
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import pptx_lib as L  # noqa: E402


def load(path):
    with open(path, "r", encoding="utf-8-sig") as f:
        return json.load(f)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("model")
    ap.add_argument("--template", default=None, help="path to a real .pptx template")
    ap.add_argument("--start", default=None, help="starting deck (used as template if no --template)")
    ap.add_argument("-o", "--out", required=True)
    ap.add_argument("--manifest", required=True)
    ap.add_argument("--work", default=None)
    args = ap.parse_args()

    model = load(args.model)
    template = args.template or args.start
    work = args.work or os.path.dirname(os.path.abspath(args.model))

    manifest = L.build(model, template, args.out, work=work, manifest_path=args.manifest)
    ok, check = L.verify_parts(args.out)
    manifest["structure_check"] = {"ok": ok, **check}
    # rewrite manifest with structure check included
    with open(args.manifest, "w", encoding="utf-8") as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)

    print(json.dumps({"status": "ok" if ok else "fail", "engine": manifest["engine"],
                      "out": args.out, "n_slides": len(manifest["pages"]),
                      "structure_check": check,
                      "limitations": manifest.get("limitations", [])}, ensure_ascii=False))
    return 0 if ok else 2


if __name__ == "__main__":
    sys.exit(main())
