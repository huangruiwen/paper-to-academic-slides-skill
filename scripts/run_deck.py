#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""One-command orchestrator: deck-model.json -> complete /app/output.

check -> build -> verify -> evidence -> render(best-effort) -> result.
Every step is best-effort; the pipeline ALWAYS writes result.json so a partial
run is honest rather than empty. Stdlib only.

Usage:
  python run_deck.py --model deck-model.json --case case.json \\
    [--template template.pptx] [--paper paper.json] [--out /app/output] [--work /app/work]
"""
import argparse
import json
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PY = sys.executable


def run(script, extra, ok_codes=(0,)):
    cmd = [PY, os.path.join(HERE, script)] + extra
    try:
        p = subprocess.run(cmd, capture_output=True, text=True, timeout=400)
        return {"ok": p.returncode in ok_codes, "code": p.returncode,
                "stdout": (p.stdout or "")[-1500:], "stderr": (p.stderr or "")[-1500:]}
    except Exception as e:
        return {"ok": False, "code": None, "stdout": "", "stderr": str(e)}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--model", required=True)
    ap.add_argument("--case", required=True)
    ap.add_argument("--paper", default=None)
    ap.add_argument("--template", default=None)
    ap.add_argument("--start", default=None)
    ap.add_argument("--out", default="/app/output")
    ap.add_argument("--work", default="/app/work")
    args = ap.parse_args()

    os.makedirs(args.out, exist_ok=True)
    os.makedirs(args.work, exist_ok=True)
    steps, limitations = {}, []

    # 1. model check
    ck = [args.model, "--out", os.path.join(args.work, "model-check.json")]
    if args.paper and os.path.isfile(args.paper):
        ck += ["--paper", args.paper]
    r = run("check_model.py", ck, ok_codes=(0, 1))
    steps["check"] = r["ok"]
    if not r["ok"]:
        limitations.append("model check failed: %s" % r["stderr"][-300:])

    # 2. build deck
    deck = os.path.join(args.out, "presentation.pptx")
    manifest = os.path.join(args.out, "slide_manifest.json")
    bk = [args.model, "-o", deck, "--manifest", manifest, "--work", args.work]
    template = args.template or args.start
    if template:
        bk += ["--template", template]
    r = run("build_deck.py", bk, ok_codes=(0,))
    steps["build"] = r["ok"]
    if not r["ok"]:
        limitations.append("build failed: %s" % r["stderr"][-300:])

    # 3. verify read-back
    r = run("verify_deck.py", [args.model, deck, "--out", os.path.join(args.out, "verification.json")], ok_codes=(0, 1))
    steps["verify"] = r["ok"]
    if not r["ok"]:
        limitations.append("verify failed: %s" % r["stderr"][-200:])

    # 4. evidence map + notes
    r = run("export_evidence.py", [args.model, "--outdir", args.out], ok_codes=(0,))
    steps["evidence"] = r["ok"]
    if not r["ok"]:
        limitations.append("evidence export failed")

    # 5. render (best effort)
    r = run("render_check.py", ["--deck", deck, "--out", os.path.join(args.out, "rendered"),
                                "--report", os.path.join(args.out, "render_report.json")], ok_codes=(0,))
    steps["render"] = r["ok"]
    pdf = os.path.join(args.out, "rendered", "presentation.pdf")
    if not os.path.isfile(pdf):
        pdf = None
        limitations.append("render unavailable (no PDF produced; not fabricated)")

    # 6. write result (always)
    n = None
    try:
        n = len((json.load(open(args.model, encoding="utf-8-sig"))).get("slides") or [])
    except Exception:
        pass
    wk = ["--case", args.case, "--model", args.model, "--manifest", manifest,
          "--render", os.path.join(args.out, "render_report.json"),
          "--verify", os.path.join(args.out, "verification.json"),
          "--check", os.path.join(args.work, "model-check.json"),
          "--deck", deck, "-o", os.path.join(args.out, "result.json")]
    if pdf:
        wk += ["--pdf", pdf]
    r = run("write_result.py", wk, ok_codes=(0,))
    steps["result"] = r["ok"]

    summary = {
        "status": "complete" if all(steps.get(k) for k in ("build", "result")) and pdf else "partial",
        "steps": steps, "limitations": limitations,
        "deck": deck if os.path.isfile(deck) else None,
        "pdf": pdf, "result": os.path.join(args.out, "result.json"), "n_slides": n,
    }
    print(json.dumps(summary, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
