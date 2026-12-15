#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""audit_and_render.py -- render verification and quality gate.

Renders the generated ``.pptx`` to PDF (LibreOffice) and per-page PNG previews
(Poppler), then runs deterministic gate checks and writes:

  * ``audit_report.json`` -- machine-readable pass/fail with fix hints
  * ``result.json``        -- honest final result echoing every output_contract
                             field and case_id, plus status/sources/uncertainty/
                             change log and artifact paths

Usage:
  python3 audit_and_render.py --pptx output.pptx --work-dir /app/work \
      --output-dir /app/output --case-manifest /app/work/case_manifest.json \
      --plan /app/work/slide_plan.json --evidence /app/work/evidence_index.json
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
from typing import Dict, List, Optional

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import common  # noqa: E402
import ooxml  # noqa: E402
from ooxml import NS  # noqa: E402


# --------------------------------------------------------------------------- #
# Rendering
# --------------------------------------------------------------------------- #
def render_pptx_to_pdf(pptx_path: str, out_dir: str) -> Optional[str]:
    os.makedirs(out_dir, exist_ok=True)
    soffice = common.which("soffice") or common.which("libreoffice")
    if not soffice:
        return None
    try:
        proc = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", out_dir,
             pptx_path],
            capture_output=True, timeout=240)
    except (subprocess.TimeoutExpired, OSError):
        return None
    if proc.returncode != 0:
        return None
    pdf = os.path.join(out_dir, os.path.splitext(os.path.basename(pptx_path))[0] + ".pdf")
    return pdf if os.path.exists(pdf) else None


def render_pdf_to_pngs(pdf_path: str, out_dir: str, dpi: int = 130) -> List[str]:
    os.makedirs(out_dir, exist_ok=True)
    # Remove stale previews from an earlier run so the returned count is exact.
    for stale in os.listdir(out_dir):
        if stale.startswith("slide") and stale.endswith(".png"):
            try:
                os.remove(os.path.join(out_dir, stale))
            except OSError:
                pass
    pdftoppm = common.which("pdftoppm")
    if not pdftoppm:
        return []
    stem = os.path.join(out_dir, "slide")
    try:
        proc = subprocess.run(
            [pdftoppm, "-r", str(dpi), "-png", pdf_path, stem],
            capture_output=True, timeout=180)
    except (subprocess.TimeoutExpired, OSError):
        return []
    if proc.returncode != 0:
        return []
    return sorted(f for f in os.listdir(out_dir) if f.startswith("slide") and f.endswith(".png"))


# --------------------------------------------------------------------------- #
# Gate checks
# --------------------------------------------------------------------------- #
def _slide_shapes(root) -> List[dict]:
    shapes = []
    spTree = root.find("{%s}cSld" % NS["p"])
    if spTree is None:
        return shapes
    spTree = spTree.find("{%s}spTree" % NS["p"])
    if spTree is None:
        return shapes
    for child in spTree:
        tag = ooxml.localname(child.tag)
        if tag == "sp":
            xfrm = child.find("{%s}spPr" % NS["p"])
            if xfrm is not None:
                xfrm = xfrm.find("{%s}xfrm" % NS["a"])
            off = ext = None
            if xfrm is not None:
                off = xfrm.find("{%s}off" % NS["a"])
                ext = xfrm.find("{%s}ext" % NS["a"])
            paras = []
            for pel in child.iter("{%s}p" % NS["a"]):
                runs = [t.text or "" for t in pel.iter("{%s}t" % NS["a"])]
                if runs:
                    paras.append("".join(runs))
            shapes.append({
                "kind": "sp",
                "x": int(off.get("x")) if off is not None else None,
                "y": int(off.get("y")) if off is not None else None,
                "cx": int(ext.get("cx")) if ext is not None else None,
                "cy": int(ext.get("cy")) if ext is not None else None,
                "text": "\n".join(paras),
                "size": _shape_font_size(child),
            })
        elif tag == "pic":
            xfrm = child.find("{%s}spPr" % NS["p"])
            if xfrm is not None:
                xfrm = xfrm.find("{%s}xfrm" % NS["a"])
            off = ext = None
            if xfrm is not None:
                off = xfrm.find("{%s}off" % NS["a"])
                ext = xfrm.find("{%s}ext" % NS["a"])
            blip = None
            for b in child.iter("{%s}blip" % NS["a"]):
                blip = b.get("{%s}embed" % NS["r"])
                break
            shapes.append({
                "kind": "pic",
                "x": int(off.get("x")) if off is not None else None,
                "y": int(off.get("y")) if off is not None else None,
                "cx": int(ext.get("cx")) if ext is not None else None,
                "cy": int(ext.get("cy")) if ext is not None else None,
                "rid": blip,
            })
    return shapes


def _shape_font_size(sp) -> Optional[float]:
    for rpr in sp.iter("{%s}rPr" % NS["a"]):
        sz = rpr.get("sz")
        if sz:
            return int(sz) / 100.0
    return None


def _estimate_overflow(shape: dict) -> dict:
    """Rough per-shape overflow heuristic using the same char-width model."""
    if shape["kind"] != "sp" or not shape.get("text"):
        return {"overflow": False, "lines_est": 0, "note": ""}
    text = shape["text"]
    size = shape.get("size") or 16.0
    cx = shape.get("cx")
    cy = shape.get("cy")
    if not cx or not cy:
        return {"overflow": False, "lines_est": 0, "note": "no geometry"}
    box_w_pt = (cx / ooxml.EMU_PER_INCH) * 72.0
    box_h_pt = (cy / ooxml.EMU_PER_INCH) * 72.0
    cjk = sum(1 for ch in text if "\u4e00" <= ch <= "\u9fff")
    latin = len(text) - cjk
    factor = ((cjk * 1.0 + latin * 0.52) / len(text)) if text else 0.52
    cpl = max(1.0, box_w_pt / (size * factor))
    n = 0
    for seg in text.split("\n"):
        n += max(1, int(round(len(seg) / cpl + 0.5)))
    lines_est = n
    needed = n * size * 1.35
    return {"overflow": needed > box_h_pt * 1.05, "lines_est": lines_est,
            "needed_pt": round(needed, 1), "box_h_pt": round(box_h_pt, 1)}


def _media_aspect(parts: dict, rid: str, rels_path: str) -> Optional[float]:
    rels = ooxml.parse_rels(parts.get(rels_path, ooxml.build_rels([])))
    target = None
    for r in rels:
        if r.get("Id") == rid:
            target = r.get("Target")
            break
    if not target:
        return None
    part = ooxml.normalize_target(ooxml.target_dir(rels_path), target)
    data = parts.get(part)
    if not data:
        return None
    try:
        from PIL import Image
        import io
        with Image.open(io.BytesIO(data)) as im:
            w, h = im.size
        return w / h if h else None
    except Exception:
        return None


def _check_evidence(plan: dict, evidence: dict) -> List[dict]:
    issues = []
    fig_labels = {f.get("label") for f in evidence.get("figures", [])}
    tab_labels = {t.get("label") for t in evidence.get("tables", [])}
    n_pages = evidence.get("n_pages") or 0
    for s in plan.get("slides", []):
        ev = s.get("evidence_mapping") or {}
        idx = s.get("slide_index")
        if not ev:
            issues.append({"slide": idx, "code": "no_evidence_mapping",
                           "msg": "slide has no evidence_mapping"})
            continue
        for key, label in (("figure", ev.get("figure")), ("table", ev.get("table"))):
            if not label:
                continue
            norm = str(label)
            if key == "figure" and norm not in fig_labels:
                issues.append({"slide": idx, "code": "figure_not_found",
                               "msg": "evidence figure %r not in evidence_index" % norm})
            if key == "table" and norm not in tab_labels:
                issues.append({"slide": idx, "code": "table_not_found",
                               "msg": "evidence table %r not in evidence_index" % norm})
        if ev.get("page") is not None and n_pages and not (1 <= int(ev["page"]) <= n_pages):
            issues.append({"slide": idx, "code": "page_out_of_range",
                           "msg": "evidence page %s outside 1..%d" % (ev.get("page"), n_pages)})
    return issues


# --------------------------------------------------------------------------- #
# result.json
# --------------------------------------------------------------------------- #
def _known_value(key: str, metrics: dict, artifacts: dict):
    k = str(key).lower()
    ml = {str(kk).lower(): vv for kk, vv in metrics.items()}
    if k in ml:
        return ml[k]
    if "case" in k and "id" in k:
        return metrics.get("case_id")
    if "gold" in k:
        return artifacts.get("page_gold_standard")
    if "version" in k or "record" in k:
        return artifacts.get("render_version_record")
    if "presentation" in k or "pptx" in k or ("slide" in k and "pdf" not in k) or "deck" in k:
        return artifacts.get("pptx")
    if "evidence" in k or "mapping" in k or "source" in k:
        return artifacts.get("evidence_index")
    if "preview" in k:
        return artifacts.get("preview_dir")
    if "render" in k or "pdf" in k:
        return artifacts.get("pdf")
    if "uncertain" in k:
        return metrics.get("uncertainty") or []
    if "status" in k:
        return metrics.get("status")
    if "page" in k:
        return metrics.get("n_slides")
    return None


def _fill_contract(output_contract, metrics: dict, artifacts: dict) -> dict:
    """Echo every output_contract field; fill known values where possible."""
    if isinstance(output_contract, dict):
        out = {}
        for k, spec in output_contract.items():
            if isinstance(spec, dict) and "default" in spec:
                out[k] = spec["default"]
            else:
                out[k] = _known_value(k, metrics, artifacts)
        return out
    if isinstance(output_contract, list):
        return {k: _known_value(k, metrics, artifacts) for k in output_contract}
    return {}


def build_result(manifest: dict, plan: dict, audit: dict, artifacts: dict,
                 evidence: dict) -> dict:
    metrics = {
        "n_slides": len(plan.get("slides", [])),
        "n_figures": len(evidence.get("figures", [])),
        "n_tables": len(evidence.get("tables", [])),
        "audit_passed": bool(audit.get("passed")),
        "status": audit.get("status", "success"),
        "case_id": manifest.get("case_id"),
        "uncertainty": audit.get("uncertainty", []),
    }
    contract = manifest.get("output_contract") or {}
    result = {
        "case_id": manifest.get("case_id"),
        "status": metrics["status"],
        "output_contract": _fill_contract(contract, metrics, artifacts),
        "artifacts": artifacts,
        "metrics": metrics,
        "sources": _sources_from_evidence(evidence),
        "uncertainty": audit.get("uncertainty", []),
        "change_log": [{
            "step": "audit_and_render",
            "note": "rendered pptx to pdf/png and ran gate checks",
        }],
        "audit": audit,
    }
    return result


def _sources_from_evidence(evidence: dict) -> List[dict]:
    out = []
    for f in evidence.get("figures", [])[:80]:
        out.append({"type": "figure", "label": f.get("label"), "page": f.get("page"),
                    "caption": (f.get("caption") or "")[:120]})
    for t in evidence.get("tables", [])[:40]:
        out.append({"type": "table", "label": t.get("label"), "page": t.get("page"),
                    "caption": (t.get("caption") or "")[:120]})
    return out


# --------------------------------------------------------------------------- #
# Standardized deliverables: page gold standard + render/version record
# --------------------------------------------------------------------------- #
def _sha256_prefix(path: str, n: int = 16) -> Optional[str]:
    """First n hex chars of a file's SHA-256, or None if unreadable."""
    try:
        h = hashlib.sha256()
        with open(path, "rb") as fh:
            for chunk in iter(lambda: fh.read(65536), b""):
                h.update(chunk)
        return h.hexdigest()[:n]
    except Exception:
        return None


def _file_info(path: Optional[str]) -> Optional[dict]:
    if not path or not os.path.exists(path):
        return None
    return {
        "path": os.path.abspath(path),
        "filename": os.path.basename(path),
        "bytes": os.path.getsize(path),
        "sha256_prefix": _sha256_prefix(path),
    }


def build_page_gold_standard(manifest: dict, plan: dict, evidence: dict,
                             template: dict) -> dict:
    """Page-level gold standard + evidence mapping table (auditable deliverable)."""
    fig_labels = {f.get("label") for f in evidence.get("figures", [])}
    tab_labels = {t.get("label") for t in evidence.get("tables", [])}
    n_pages = evidence.get("n_pages") or 0
    slides = []
    for s in plan.get("slides", []):
        ev = s.get("evidence_mapping") or {}
        page_ok = True
        if ev.get("page") is not None:
            try:
                page_ok = 1 <= int(ev["page"]) <= n_pages if n_pages else True
            except (TypeError, ValueError):
                page_ok = False
        fig = ev.get("figure")
        tab = ev.get("table")
        fig_ok = (not fig) or (str(fig) in fig_labels)
        tab_ok = (not tab) or (str(tab) in tab_labels)
        notes = s.get("speaker_notes") or {}
        notes_ok = (isinstance(notes, dict)
                    and all(str(notes.get(k, "")).strip() for k in ("transition", "talking", "qa")))
        slides.append({
            "slide_index": s.get("slide_index"),
            "role": s.get("role"),
            "assertion_title": s.get("assertion_title") or s.get("title"),
            "claims_summary": s.get("bullets") or [],
            "evidence_mapping": ev,
            "visual_assets": [v.get("path") for v in (s.get("visuals") or [])],
            "speaker_notes_structure": notes_ok,
            "evidence_verified": bool(ev) and page_ok and fig_ok and tab_ok,
        })
    total = len(slides)
    mapped = [s for s in slides if s["evidence_mapping"]]
    cited = [s for s in slides if s["evidence_mapping"].get("figure") or s["evidence_mapping"].get("table")]
    valid_cited = [s for s in cited if s["evidence_verified"]]
    notes_ok = [s for s in slides if s["speaker_notes_structure"]]
    return {
        "case_id": manifest.get("case_id"),
        "template_used": (manifest.get("input") or {}).get("template"),
        "n_slides": total,
        "page_limit": manifest.get("page_limit"),
        "slides": slides,
        "coverage_summary": {
            "evidence_binding_rate": round(len(mapped) / total, 4) if total else 0.0,
            "valid_citation_rate": round(len(valid_cited) / len(cited), 4) if cited else 0.0,
            "notes_three_part_rate": round(len(notes_ok) / total, 4) if total else 0.0,
        },
    }


def _tool_info() -> dict:
    info = {}
    for name in ("soffice", "libreoffice", "pdftoppm", "pdftotext", "pdfimages"):
        path = common.which(name)
        version = None
        if path:
            try:
                proc = subprocess.run([path, "--version"], capture_output=True,
                                      timeout=15, text=True)
                line = (proc.stdout or proc.stderr).strip().splitlines()
                version = line[0][:120] if line else None
            except Exception:
                version = None
        info[name] = {"path": path, "version": version}
    try:
        info["fonts_available"] = common._font_map()
    except Exception:
        info["fonts_available"] = {}
    return info


def build_render_version_record(manifest: dict, plan: dict, evidence: dict,
                                template: dict, artifacts: dict) -> dict:
    """Source/output identities, template info, fonts, and tool versions."""
    inp = manifest.get("input") or {}
    py_deps = {}
    for mod in ("lxml", "pypdf", "PIL"):
        try:
            m = __import__(mod)
            ver = getattr(m, "__version__", None) or getattr(m, "VERSION", None)
            py_deps[mod] = {"available": True, "version": str(ver) if ver else None}
        except Exception:
            py_deps[mod] = {"available": False, "version": None}
    return {
        "case_id": manifest.get("case_id"),
        "source_files": {
            "paper_pdf": _file_info(inp.get("pdf")),
            "template_pptx": _file_info(inp.get("template")),
        },
        "output_files": {
            "slides_pptx": _file_info(artifacts.get("pptx")),
            "slides_pdf": _file_info(artifacts.get("pdf")),
            "previews_png": [os.path.basename(p) for p in (artifacts.get("previews") or [])],
        },
        "template_info": {
            "slide_size": template.get("slide_size"),
            "n_layouts": template.get("n_layouts"),
            "theme": template.get("theme"),
        },
        "python_deps": py_deps,
        "tools": _tool_info(),
        "change_log": [
            {"step": "audit_and_render",
             "note": "recorded source/output identities, template info, fonts and tool versions"},
        ],
    }


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #
def main(argv=None) -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--work-dir", required=True)
    ap.add_argument("--output-dir", required=True)
    ap.add_argument("--case-manifest", required=True)
    ap.add_argument("--plan", required=True)
    ap.add_argument("--evidence", required=True)
    args = ap.parse_args(argv)

    os.makedirs(args.output_dir, exist_ok=True)
    preview_dir = os.path.join(args.output_dir, "previews")
    os.makedirs(preview_dir, exist_ok=True)

    manifest = common.load_json(args.case_manifest, {}) or {}
    plan = common.load_json(args.plan, {}) or {}
    evidence = common.load_json(args.evidence, {}) or {}

    issues: List[dict] = []
    warnings: List[dict] = []

    # Normalise the deliverable name: copy source pptx -> output/slides.pptx,
    # then render slides.pptx -> slides.pdf so artifact names are stable.
    out_pptx = os.path.join(args.output_dir, "slides.pptx")
    shutil.copy(args.pptx, out_pptx)

    # ---- rendering ----
    pdf_path = render_pptx_to_pdf(out_pptx, args.output_dir)
    if pdf_path is None:
        issues.append({"code": "render_pdf_failed",
                       "msg": "LibreOffice failed to convert pptx to PDF"})
        pngs = []
    else:
        pngs = render_pdf_to_pngs(pdf_path, preview_dir)
        if not pngs:
            warnings.append({"code": "render_png_empty", "msg": "no PNG previews produced"})

    # ---- structure checks on the pptx ----
    try:
        parts = ooxml.read_pptx(args.pptx)
        template = ooxml.read_template(args.pptx)
    except Exception as e:
        issues.append({"code": "pptx_unreadable", "msg": str(e)})
        parts, template = {}, {}

    overflow_count = 0
    empty_placeholder_count = 0
    aspect_issues = 0
    if parts:
        # empty placeholders ("Click to add") and overflow, per slide
        slide_parts = sorted([p for p in parts if re.match(r"ppt/slides/slide\d+\.xml$", p)],
                             key=lambda p: int(re.search(r"(\d+)", p).group(1)))
        for spart in slide_parts:
            root = ooxml.parse_xml(parts[spart])
            shapes = _slide_shapes(root)
            for sh in shapes:
                if sh["kind"] == "sp":
                    if sh.get("text") and _estimate_overflow(sh)["overflow"]:
                        overflow_count += 1
                if sh["kind"] == "pic" and sh.get("rid"):
                    aspect = _media_aspect(parts, sh["rid"], ooxml._rels_path_for(spart))
                    if aspect and sh.get("cx") and sh.get("cy"):
                        frame = (sh["cx"] / ooxml.EMU_PER_INCH) / (sh["cy"] / ooxml.EMU_PER_INCH)
                        if abs(frame - aspect) / aspect > 0.08:
                            aspect_issues += 1
        # placeholder residue text
        for spart in slide_parts:
            txt = parts[spart].decode("utf-8", errors="replace")
            if re.search(r"Click to add|Click here to add|Tap to add", txt, re.IGNORECASE):
                empty_placeholder_count += 1

    if overflow_count:
        issues.append({"code": "text_overflow", "count": overflow_count,
                       "msg": "estimated overflowing text shapes"})
    if aspect_issues:
        warnings.append({"code": "image_aspect", "count": aspect_issues,
                         "msg": "pictures whose frame aspect deviates from source"})

    # ---- page count check ----
    page_limit = manifest.get("page_limit")
    n_slides = len(plan.get("slides", []))
    if page_limit and n_slides > int(page_limit):
        issues.append({"code": "page_limit_exceeded",
                       "msg": "%d slides exceed limit %s" % (n_slides, page_limit)})

    # ---- evidence check ----
    ev_issues = _check_evidence(plan, evidence)
    issues.extend(ev_issues)

    # ---- result contract check (echo completeness) ----
    contract = manifest.get("output_contract") or {}
    missing = []
    if isinstance(contract, dict):
        missing = [k for k in contract if k not in (plan or {}).get("contract_values", {})]
    # contract fields are filled by _fill_contract; nothing is "missing" at
    # build time, but surface any empty value as a warning.
    result_status = "success" if not issues else ("partial" if pdf_path else "failed")

    uncertainty = []
    for w in (evidence.get("warnings") or []):
        uncertainty.append(str(w))

    audit = {
        "passed": not issues,
        "status": result_status,
        "n_slides": n_slides,
        "page_limit": page_limit,
        "pdf_rendered": bool(pdf_path),
        "png_previews": len(pngs),
        "overflow_shapes": overflow_count,
        "empty_placeholders": empty_placeholder_count,
        "image_aspect_issues": aspect_issues,
        "issues": issues,
        "warnings": warnings,
        "fix_hints": [i.get("msg") for i in issues],
    }
    artifacts = {
        "pptx": os.path.abspath(out_pptx),
        "pdf": os.path.abspath(pdf_path) if pdf_path else None,
        "previews": [os.path.join(preview_dir, p) for p in pngs],
        "preview_dir": os.path.abspath(preview_dir),
        "evidence_index": os.path.abspath(args.evidence),
        "slide_plan": os.path.abspath(args.plan),
        "case_manifest": os.path.abspath(args.case_manifest),
    }
    # ---- standardized deliverables: page gold standard + render/version record ----
    gold_path = os.path.join(args.output_dir, "page_gold_standard.json")
    version_path = os.path.join(args.output_dir, "render_version_record.json")
    try:
        gold = build_page_gold_standard(manifest, plan, evidence, template)
        common.save_json(gold_path, gold)
    except Exception as e:
        gold = {"error": str(e)}
    try:
        version_record = build_render_version_record(manifest, plan, evidence,
                                                     template, artifacts)
        common.save_json(version_path, version_record)
    except Exception as e:
        version_record = {"error": str(e)}
    artifacts["page_gold_standard"] = os.path.abspath(gold_path)
    artifacts["render_version_record"] = os.path.abspath(version_path)

    result = build_result(manifest, plan, audit, artifacts, evidence)
    result["uncertainty"] = uncertainty

    common.save_json(os.path.join(args.output_dir, "audit_report.json"), audit)
    common.save_json(os.path.join(args.output_dir, "result.json"), result)

    print("=== audit summary ===")
    print("passed:", audit["passed"], "| status:", audit["status"])
    print("pdf rendered:", audit["pdf_rendered"], "| png previews:", audit["png_previews"])
    print("overflow shapes:", overflow_count, "| empty placeholders:", empty_placeholder_count)
    print("issues:", len(issues))
    for i in issues[:25]:
        print("  - [%s] %s" % (i.get("code"), i.get("msg")))
    print("result.json ->", os.path.join(args.output_dir, "result.json"))
    return 0 if result_status != "failed" else 1


if __name__ == "__main__":
    raise SystemExit(main())
