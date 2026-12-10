#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""probe_case.py -- input & template deep inspection.

Reads the runtime input (``/input/case.json``, ``task.md``, the paper PDF and
the target template PPTX) and emits four machine-readable files:

  * ``case_manifest.json``  -- resolved inputs, output_contract, case_id
  * ``template_schema.json`` -- slide size, masters/layouts/placeholders, theme
  * ``evidence_index.json`` -- per-page text, figure/table captions, crops
  * ``diagnostics.json``     -- anomaly checks + font availability + warnings

This script is the first, non-negotiable step of the SKILL. It is idempotent
and deterministic for a given input directory. It never overwrites the paper
or template; all outputs are written under the work directory.

Usage:
  python3 probe_case.py --input-dir /input --work-dir /app/work \
      [--assets-dir /app/work/extracted_assets] [--dpi 200]
"""

from __future__ import annotations

import argparse
import os
import re
import sys

# Allow running both from the skill scripts dir and when the cwd differs.
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import common  # noqa: E402
import ooxml  # noqa: E402
import pdf_io  # noqa: E402


def find_files(input_dir: str) -> dict:
    found = {"pdf": [], "template": [], "case": None, "task": None, "other": []}
    if not os.path.isdir(input_dir):
        return found
    for name in sorted(os.listdir(input_dir)):
        full = os.path.join(input_dir, name)
        if not os.path.isfile(full):
            continue
        low = name.lower()
        if low == "case.json":
            found["case"] = full
        elif low == "task.md" or low == "task.txt":
            found["task"] = full
        elif low.endswith(".pdf"):
            found["pdf"].append(full)
        elif low.endswith((".pptx", ".potx", ".ppt")):
            found["template"].append(full)
        else:
            found["other"].append(full)
    return found


def read_case(input_dir: str, case_path: str) -> dict:
    case = common.load_json(case_path, {}) or {}
    out = {
        "case_id": case.get("case_id") or case.get("id") or case.get("caseId"),
        "output_contract": case.get("output_contract") or case.get("outputContract") or {},
        "task_brief": case.get("task") or case.get("brief") or {},
        "page_limit": None,
        "audience": None,
        "duration_min": None,
        "raw_keys": sorted(case.keys()),
    }
    # common overrides present in fixed cases
    for k in ("page_limit", "max_pages", "slide_count"):
        if k in case:
            out["page_limit"] = case[k]
    for k in ("audience", "duration_min", "duration"):
        if k in case:
            out[k] = case[k]
    return out


def read_task(task_path: str) -> str:
    if not task_path or not os.path.exists(task_path):
        return ""
    with open(task_path, "r", encoding="utf-8", errors="replace") as fh:
        return fh.read()


def anomaly_checks(manifest: dict, template: dict, evidence: dict, fonts: dict) -> list:
    warnings = []
    for w in evidence.get("warnings", []):
        warnings.append("pdf:" + w)
    if evidence.get("encrypted"):
        warnings.append("PDF encrypted; expect degraded text extraction.")
    scanned = [p for p in evidence.get("pages", []) if p.get("likely_scanned")]
    if len(scanned) > max(1, int(0.5 * (evidence.get("n_pages") or 1))):
        warnings.append("PDF appears to be a scan (%d/%d pages have almost no text)."
                        % (len(scanned), evidence.get("n_pages") or 0))
    if template.get("n_layouts", 0) == 0:
        warnings.append("Template has no detectable slide layouts.")
    if not fonts.get("zh") and not fonts.get("latin"):
        warnings.append("fc-list unavailable; font rendering may fall back to defaults.")
    has_title = any(p.get("type") in ("title", "ctrTitle")
                    for L in template.get("layouts", []) for p in L.get("placeholders", []))
    if not has_title:
        warnings.append("No title placeholder found in template layouts.")
    return warnings


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Probe challenge input and template")
    ap.add_argument("--input-dir", required=True)
    ap.add_argument("--work-dir", required=True)
    ap.add_argument("--assets-dir", default=None)
    ap.add_argument("--dpi", type=int, default=200)
    args = ap.parse_args(argv)

    os.makedirs(args.work_dir, exist_ok=True)
    assets_dir = args.assets_dir or os.path.join(args.work_dir, "extracted_assets")

    found = find_files(args.input_dir)
    if not found["case"]:
        print("WARNING: no case.json found in input dir", file=sys.stderr)

    case = read_case(args.input_dir, found["case"])
    task_text = read_task(found["task"])

    # choose primary paper PDF (first sorted)
    pdf_path = found["pdf"][0] if found["pdf"] else None
    template_path = found["template"][0] if found["template"] else None

    template = {}
    if template_path and template_path.lower().endswith((".pptx", ".potx")):
        try:
            template = ooxml.read_template(template_path)
        except Exception as e:
            template = {"error": str(e), "n_layouts": 0, "layouts": [], "warnings": []}

    evidence = {}
    if pdf_path:
        evidence = pdf_io.analyze_pdf(pdf_path, assets_dir, dpi=args.dpi)

    fonts = common._font_map()
    diagnostics = {
        "anomalies": anomaly_checks(case, template, evidence, fonts),
        "fonts": {"zh_sample": fonts.get("zh", [])[:10],
                  "latin_sample": fonts.get("latin", [])[:10]},
        "tools": {
            "soffice": common.which("soffice") or common.which("libreoffice"),
            "pdftotext": common.which("pdftotext"),
            "pdfimages": common.which("pdfimages"),
            "pdftoppm": common.which("pdftoppm"),
            "fc-list": common.which("fc-list"),
        },
        "python": {
            "lxml": ooxml.HAS_LXML,
            "pypdf": pdf_io.HAS_PYPDF,
            "PIL": pdf_io.HAS_PIL,
            "python_pptx": False,
            "fitz": False,
        },
    }
    try:
        import pptx  # noqa: F401
        diagnostics["python"]["python_pptx"] = True
    except Exception:
        pass
    try:
        import fitz  # noqa: F401
        diagnostics["python"]["fitz"] = True
    except Exception:
        pass

    manifest = {
        "case_id": case["case_id"],
        "output_contract": case["output_contract"],
        "task_brief": case["task_brief"],
        "page_limit": case["page_limit"],
        "audience": case.get("audience"),
        "duration_min": case.get("duration_min"),
        "input": {
            "dir": os.path.abspath(args.input_dir),
            "case_json": found["case"],
            "task_md": found["task"],
            "pdf": pdf_path,
            "template": template_path,
            "other": found["other"],
        },
        "task_text": task_text[:4000],
        "task_text_len": len(task_text),
    }

    common.save_json(os.path.join(args.work_dir, "case_manifest.json"), manifest)
    common.save_json(os.path.join(args.work_dir, "template_schema.json"), template)
    common.save_json(os.path.join(args.work_dir, "evidence_index.json"), evidence)
    common.save_json(os.path.join(args.work_dir, "diagnostics.json"), diagnostics)

    # compact stdout summary for the Agent
    print("=== probe_case summary ===")
    print("case_id:", case["case_id"])
    print("pdf:", pdf_path, "| pages:", evidence.get("n_pages"))
    print("template:", template_path, "| layouts:", template.get("n_layouts"),
          "| slides:", template.get("n_slides"))
    print("figures found:", len(evidence.get("figures", [])),
          "| tables:", len(evidence.get("tables", [])))
    print("output_contract keys:", sorted(case["output_contract"].keys()) if isinstance(case["output_contract"], dict) else type(case["output_contract"]).__name__)
    print("anomalies:", len(diagnostics["anomalies"]))
    for w in diagnostics["anomalies"][:20]:
        print("  -", w)
    print("files written to", os.path.abspath(args.work_dir))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
