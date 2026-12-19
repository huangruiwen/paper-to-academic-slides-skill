#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Write an early, honest skeleton result.json mirroring the case output_contract.

Called FIRST in the run so that even a timeout/partial run leaves a valid result
with the real case_id, every contract field, and explicit three-category
uncertainty (material_missing / cannot_judge / run_failed). Later write_result.py
overwrites it with the full artifact-linked result.

Stdlib only.
"""
import argparse
import json
import os
import sys

CONTRACT_KEYS = ("output_contract", "outputContract", "output", "output_schema", "outputSchema")
CASE_ID_KEYS = ("case_id", "caseId", "id", "caseID")


def load(path):
    if path and os.path.isfile(path):
        with open(path, "r", encoding="utf-8-sig") as f:
            return json.load(f)
    return None


def find_case_id(case):
    if not isinstance(case, dict):
        return None
    for k in CASE_ID_KEYS:
        if isinstance(case.get(k), (str, int)):
            return case[k]
    inner = case.get("case")
    if isinstance(inner, dict):
        for k in CASE_ID_KEYS:
            if isinstance(inner.get(k), (str, int)):
                return inner[k]
    return None


def find_contract(case):
    if isinstance(case, dict):
        for k in CONTRACT_KEYS:
            if k in case:
                return case[k]
    return None


def contract_fields(contract):
    if isinstance(contract, dict):
        return list(contract.keys())
    if isinstance(contract, list):
        return [x for x in contract if isinstance(x, str)]
    return []


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", required=True)
    ap.add_argument("--work", default="/app/work")
    ap.add_argument("--output", default="/app/output")
    args = ap.parse_args()

    case = load(args.case) or {}
    case_id = find_case_id(case)
    contract = find_contract(case)
    fields = contract_fields(contract)

    os.makedirs(args.output, exist_ok=True)
    os.makedirs(args.work, exist_ok=True)

    result = {
        "case_id": case_id,
        "status": "partial",
        "stage": "initialized",
        "note": "Early skeleton written before full run; overwrite with write_result.py.",
        "output_contract": contract,
        "contract_fields": fields,
        "sources": [{"kind": "case", "path": args.case}],
        "uncertainty": [
            {"category": "run_failed", "note": "run not yet executed; deck not produced at init time"}
        ],
        "change_records": [],
        "deliverables": {},
        "presentation": {"pages": []},
        "limitations": [],
    }
    # Echo every contract field as null now so the contract shape is present.
    for name in fields:
        if name in result:
            continue
        result[name] = None

    out = os.path.join(args.output, "result.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print(json.dumps({"status": "ok", "case_id": case_id,
                      "contract_fields": fields, "out": out}, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    sys.exit(main())
