#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Pre-build validation of a deck model (source-bound-academic-presentation/1.0).

Checks the scientific-presentation invariants that separate a usable deck from
paragraph-dumping: main narrative roles present, one claim per page, evidence
bound to a verbatim quote + locator, numbers verbatim, figure/table references
cross-checked against a parsed paper index, notes not repeating page text,
page-limit respected, assets actually cited. Stdlib only.

Exit 0 on pass, 1 on errors (report still written).
"""
import argparse
import json
import math
import os
import re
import sys


def load(path):
    if path and os.path.isfile(path):
        with open(path, "r", encoding="utf-8-sig") as f:
            return json.load(f)
    return None


def diag(code, path, message):
    return {"code": code, "path": path, "message": message}


def evidence_error(ev, path):
    if not isinstance(ev, dict):
        return diag("evidence_shape_missing", path, "use {quote, locator, source}")
    for k in ("quote", "locator", "source"):
        v = ev.get(k)
        need = 8 if k == "quote" else 1
        if not isinstance(v, str) or len(v.strip()) < need:
            return diag("evidence_" + k + "_missing", path + "." + k,
                        "populate verbatim quote and locator from actual material")
    return None


def claim_text(c):
    kind = c.get("kind", "qualitative")
    if kind == "qualitative":
        return str(c.get("text", "")).strip()
    display = str(c.get("display", c.get("value", "")))
    unit = str(c.get("unit", "")).strip()
    label = str(c.get("label", "")).strip()
    return (label + ": " if label else "") + display + (" " + unit if unit else "")


def figure_numbers(paper):
    """Collect valid figure/table numbers from a parsed paper index."""
    if not isinstance(paper, dict):
        return set(), set()
    figs, tabs = set(), set()
    for f in paper.get("figures", []) or []:
        if isinstance(f, dict):
            num = str(f.get("number", ""))
            m = re.search(r"(\d+)", num)
            if m:
                figs.add(int(m.group(1)))
    for t in paper.get("tables", []) or []:
        if isinstance(t, dict):
            num = str(t.get("number", ""))
            m = re.search(r"(\d+)", num)
            if m:
                tabs.add(int(m.group(1)))
    return figs, tabs


def validate(model, model_file=None, paper=None):
    errors, warnings = [], []
    seen_eids, claim_ids, asset_ids = {}, set(), set()
    if not isinstance(model, dict):
        return [diag("model_not_object", "$", "model must be an object")], warnings
    if not str(model.get("title", "")).strip():
        errors.append(diag("title_missing", "$.title", "presentation title required"))
    for field in ("goal", "audience"):
        if not model.get(field):
            warnings.append(diag(field + "_recommended", "$." + field,
                                 "state goal/audience when the case defines them"))
    slides = model.get("slides")
    if not isinstance(slides, list) or not slides:
        errors.append(diag("slides_missing", "$.slides", "provide page-level claim and source model"))
        return errors, warnings

    constraints = model.get("constraints") or {}
    limit = constraints.get("max_slides")
    if limit is not None and isinstance(limit, int) and len(slides) > limit:
        errors.append(diag("page_limit_exceeded", "$.slides",
                           "%d > %d; reselect evidence, do not hide overflow" % (len(slides), limit)))

    roles = set()
    found_limit = False
    figs, tabs = figure_numbers(paper)
    for i, slide in enumerate(slides):
        where = "$.slides[%d]" % i
        if not isinstance(slide, dict):
            errors.append(diag("slide_not_object", where, "object required"))
            continue
        role = slide.get("role", "other")
        roles.add(role)
        sid = slide.get("id")
        if not isinstance(sid, str) or not sid.strip():
            errors.append(diag("slide_id_missing", where, "stable slide id required"))
        title = str(slide.get("title", "")).strip()
        claim = str(slide.get("claim", "")).strip()
        if not title or not claim:
            errors.append(diag("page_claim_missing", where, "each page needs a distinct title and primary claim"))
        if title and claim and re.sub(r"\s+", "", title) == re.sub(r"\s+", "", claim):
            errors.append(diag("claim_repeats_title", where,
                               "claim must be a scientific statement, not the section title"))
        if len(title) > 110 or len(claim) > 180:
            errors.append(diag("message_too_dense", where, "shorten title/claim or split at an evidence boundary"))
        if role != "title":
            eid = slide.get("evidence_id")
            if not isinstance(eid, str) or not eid.strip():
                errors.append(diag("primary_evidence_id_missing", where + ".evidence_id", "page claim needs a source id"))
            elif eid in seen_eids:
                errors.append(diag("duplicate_eid", where + ".evidence_id", eid))
            else:
                seen_eids[eid] = where
            err = evidence_error(slide.get("claim_evidence"), where + ".claim_evidence")
            if err:
                errors.append(err)
            elif claim and slide["claim_evidence"].get("quote"):
                quote = slide["claim_evidence"]["quote"]
                for number in re.findall(r"(?<![\w])\d+(?:\.\d+)?%?", claim):
                    if number not in quote:
                        errors.append(diag("primary_number_not_in_source", where + ".claim",
                                           "numeric expression '%s' absent from primary quote" % number))
            # figure/table reference cross-check
            if paper and (figs or tabs):
                for m in re.finditer(r"(?:Fig(?:ure)?|Table)\s*(\d+)", claim + " " + title, re.I):
                    n = int(m.group(1))
                    token = m.group(0).lower()
                    if "table" in token and tabs and n not in tabs:
                        errors.append(diag("table_ref_not_found", where, "Table %d not in paper index" % n))
                    elif "fig" in token and figs and n not in figs:
                        errors.append(diag("figure_ref_not_found", where, "Fig %d not in paper index" % n))

        claims = slide.get("claims", [])
        if not isinstance(claims, list) or len(claims) > 4:
            errors.append(diag("claim_count", where + ".claims", "zero to four source-bound points; no paragraph dump"))
            claims = []
        for j, item in enumerate(claims):
            p = "%s.claims[%d]" % (where, j)
            if not isinstance(item, dict):
                errors.append(diag("claim_not_object", p, "claim object required"))
                continue
            ceid = item.get("eid")
            if not isinstance(ceid, str) or not ceid.strip():
                errors.append(diag("evidence_id_missing", p + ".eid", "stable evidence id required"))
            elif ceid in claim_ids:
                errors.append(diag("duplicate_claim_eid", p + ".eid", ceid))
            else:
                claim_ids.add(ceid)
            kind = item.get("kind", "qualitative")
            if kind == "qualitative":
                text = item.get("text")
                if not isinstance(text, str) or not text.strip() or len(text) > 170:
                    errors.append(diag("bullet_length", p + ".text", "concise nonempty bullet, max 170 chars"))
                if isinstance(text, str) and re.search(r"\d", text):
                    errors.append(diag("unstructured_number", p + ".text",
                                       "put numbers in a quantitative claim to check them against source"))
            elif kind == "quantitative":
                val = item.get("value")
                if isinstance(val, bool) or not isinstance(val, (int, float)) or not math.isfinite(val):
                    errors.append(diag("numeric_value_invalid", p + ".value", "finite numeric value required"))
                if not isinstance(item.get("unit"), str):
                    errors.append(diag("unit_missing", p + ".unit", "explicit unit required ('' if dimensionless)"))
                display = item.get("display", "")
                if not isinstance(display, str) or not display.strip():
                    errors.append(diag("numeric_display_invalid", p + ".display", "verbatim display string required"))
                else:
                    try:
                        if isinstance(val, (int, float)) and not math.isclose(float(display), float(val), rel_tol=0, abs_tol=0):
                            errors.append(diag("numeric_display_mismatch", p + ".display", "display must not change source value"))
                    except ValueError:
                        errors.append(diag("numeric_display_not_number", p + ".display", "display/value disagree"))
            err = evidence_error(item.get("evidence"), p + ".evidence")
            if err:
                errors.append(err)
            elif kind == "quantitative" and isinstance(item.get("display"), str) and item["display"] not in item["evidence"]["quote"]:
                errors.append(diag("numeric_not_verbatim", p + ".display", "display absent from source quote"))

        assets = slide.get("assets", [])
        if not isinstance(assets, list):
            assets = []
            errors.append(diag("assets_not_list", where + ".assets", "list required"))
        used_refs = set()
        for c in claims:
            if isinstance(c, dict):
                used_refs.update(x for x in (c.get("asset_refs") or []) if isinstance(x, str))
        for a in assets:
            if not isinstance(a, dict):
                errors.append(diag("asset_not_object", where + ".assets", "object required"))
                continue
            aid = a.get("id")
            kind = a.get("kind", "source_figure")
            if not isinstance(aid, str) or not aid or aid in asset_ids:
                errors.append(diag("bad_asset_id", where + ".assets", "unique asset id required"))
            else:
                asset_ids.add(aid)
            if kind == "schematic":
                warnings.append(diag("schematic_not_data", where + ".assets",
                                     "generator labels non-data schematic; do not present as empirical result"))
            if aid not in used_refs:
                errors.append(diag("asset_not_cited", where + ".assets",
                                   "image id must be cited by a claim's asset_refs"))
            err = evidence_error(a.get("evidence"), where + ".assets." + str(aid))
            if err:
                errors.append(err)
        for dangling in used_refs - asset_ids:
            errors.append(diag("dangling_asset_reference", where + ".claims",
                               "asset id not on this slide: " + dangling))

        # notes must add context, not repeat page text
        notes = slide.get("notes") or {}
        if role != "title":
            if not isinstance(notes, dict) or not any(
                    isinstance(notes.get(k), str) and notes.get(k).strip()
                    for k in ("transition", "emphasis", "backup", "limits")):
                errors.append(diag("speaker_notes_empty", where + ".notes",
                                   "provide transition/emphasis/backup, not just a title"))
            page_texts = [title, claim] + [claim_text(c) for c in claims if isinstance(c, dict)]
            for v in notes.values() if isinstance(notes, dict) else []:
                if isinstance(v, str) and v.strip() and v.strip() in page_texts:
                    errors.append(diag("notes_repeat_slide", where + ".notes",
                                       "notes must add context, not reproduce page text"))
        if role == "limitations" or (isinstance(notes, dict) and str(notes.get("limits", "")).strip()):
            found_limit = True

    for required in ("title", "problem", "method", "results", "conclusion"):
        if required not in roles:
            errors.append(diag("core_role_missing", "$.slides", "missing narrative role: " + required))
    if not found_limit:
        errors.append(diag("limitations_missing", "$.slides",
                           "need a limitations page or sourced notes.limits"))
    return errors, warnings


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("model")
    ap.add_argument("--out", required=True)
    ap.add_argument("--paper", default=None)
    args = ap.parse_args()
    model = load(args.model)
    paper = load(args.paper)
    errors, warnings = validate(model, args.model, paper)
    report = {
        "status": "fail" if errors else "pass",
        "model": args.model,
        "errors": errors,
        "warnings": warnings,
        "n_errors": len(errors),
        "n_warnings": len(warnings),
        "source_scope": "schema/layout/source-presence only; agent must inspect actual paper text",
    }
    os.makedirs(os.path.dirname(os.path.abspath(args.out)) or ".", exist_ok=True)
    with open(args.out, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print(json.dumps({"status": report["status"], "n_errors": len(errors),
                      "n_warnings": len(warnings), "out": args.out}, ensure_ascii=False))
    return 1 if errors else 0


if __name__ == "__main__":
    sys.exit(main())
