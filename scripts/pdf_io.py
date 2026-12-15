# -*- coding: utf-8 -*-
"""PDF reading and evidence extraction.

Dependency strategy (zero fragile dependencies)
-----------------------------------------------
* ``pypdf`` (pure Python) for page count and encryption detection.
* ``pdftotext`` (Poppler CLI) for text with page/word bounding boxes; this is
  the same ``pdf-text-tool`` the evaluation environment lists.
* ``pdfimages`` (Poppler CLI) for embedded raster images.
* ``pdftoppm`` (Poppler CLI) for high-DPI page renders used to crop figure and
  table regions (covers both raster and vector figures).

If a CLI tool is missing, the function degrades gracefully and reports a
structured warning instead of raising. The primary data structures are always
produced even when a sub-extraction is unavailable.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
from typing import Dict, List, Optional

try:
    from pypdf import PdfReader
    HAS_PYPDF = True
except Exception:  # pragma: no cover
    HAS_PYPDF = False

try:
    from PIL import Image
    HAS_PIL = True
except Exception:  # pragma: no cover
    HAS_PIL = False


def _which(tool: str) -> Optional[str]:
    return shutil.which(tool)


def run_cli(cmd: List[str], timeout: int = 120) -> dict:
    """Run a CLI tool and return a standard result dict (never raises)."""
    try:
        proc = subprocess.run(cmd, capture_output=True, timeout=timeout)
        return {"ok": proc.returncode == 0, "returncode": proc.returncode,
                "stdout": proc.stdout, "stderr": proc.stderr}
    except FileNotFoundError as e:
        return {"ok": False, "returncode": None, "stdout": b"",
                "stderr": ("tool not found: %s" % e).encode("utf-8")}
    except subprocess.TimeoutExpired:
        return {"ok": False, "returncode": None, "stdout": b"",
                "stderr": b"timeout"}


def pdf_page_count(path: str) -> Optional[int]:
    if HAS_PYPDF:
        try:
            return len(PdfReader(path).pages)
        except Exception:
            pass
    return None


def pdf_is_encrypted(path: str) -> Optional[bool]:
    if HAS_PYPDF:
        try:
            return bool(PdfReader(path).is_encrypted)
        except Exception:
            pass
    return None


def pdf_text_bbox(path: str) -> Optional[bytes]:
    r = run_cli([_which("pdftotext") or "pdftotext", "-bbox", path, "-"])
    return r["stdout"] if r["ok"] else None


def pdf_text_layout(path: str, first: Optional[int] = None, last: Optional[int] = None) -> Optional[str]:
    cmd = [_which("pdftotext") or "pdftotext", "-layout"]
    if first is not None:
        cmd += ["-f", str(first)]
    if last is not None:
        cmd += ["-l", str(last)]
    cmd += [path, "-"]
    r = run_cli(cmd)
    if not r["ok"]:
        return None
    return r["stdout"].decode("utf-8", errors="replace")


def pdf_images_list(path: str) -> Optional[bytes]:
    r = run_cli([_which("pdfimages") or "pdfimages", "-list", path])
    return r["stdout"] if r["ok"] else None


def pdf_render_page(path: str, page: int, out_png: str, dpi: int = 200) -> Optional[str]:
    cmd = [_which("pdftoppm") or "pdftoppm", "-f", str(page), "-l", str(page),
           "-r", str(dpi), "-png", "-singlefile", path, out_png]
    r = run_cli(cmd, timeout=180)
    if not r["ok"]:
        return None
    # pdftoppm appends .png (and possibly page suffix) to the given stem.
    cand = out_png + ".png"
    if os.path.exists(cand):
        return cand
    # fallback: find any file starting with stem
    d = os.path.dirname(out_png)
    base = os.path.basename(out_png)
    for f in sorted(os.listdir(d)):
        if f.startswith(base) and f.lower().endswith(".png"):
            return os.path.join(d, f)
    return None


# --------------------------------------------------------------------------- #
# Caption detection
# --------------------------------------------------------------------------- #
FIG_RE = re.compile(r"(?:^(?:Fig(?:ure)?\.?)\s*(\d+)\b)", re.IGNORECASE)
TABLE_RE = re.compile(r"(?:^(?:Table)\s*(\d+)\b)", re.IGNORECASE)
# A caption line: starts with "Figure/Fig/Table N" optionally followed by ".", ":"
CAPTION_LINE_RE = re.compile(
    r"^\s*(?:(Figure|Fig\.?)\s+(\d+)|(Table)\s+(\d+))\s*[:.\-—]?\s*(.*)$",
    re.IGNORECASE)


def _parse_bbox_xml(data: bytes) -> dict:
    """Parse pdftotext -bbox output into {page(int): {width_pt, height_pt,
    lines: [{y, x0, x1, text, words:[...]}]}}. Coordinates are PDF points;
    y is measured from the page top (Poppler bbox convention)."""
    out: Dict[int, dict] = {}
    try:
        import xml.etree.ElementTree as ET
        root = ET.fromstring(data)
    except Exception:
        return out

    cur_page = None
    for el in root.iter():
        tag = el.tag.split("}")[-1]
        if tag == "page":
            cur_page = int(round(float(el.get("width", "0"))))  # placeholder
            pageno = len(out) + 1
            out[pageno] = {"width_pt": float(el.get("width", "0")),
                           "height_pt": float(el.get("height", "0")),
                           "words": []}
        elif tag == "word" and el.get("xMin") is not None:
            pageno = len(out)
            if pageno in out:
                out[pageno]["words"].append({
                    "x0": float(el.get("xMin")), "y0": float(el.get("yMin")),
                    "x1": float(el.get("xMax")), "y1": float(el.get("yMax")),
                    "t": (el.text or ""),
                })
    return out


def _words_to_lines(words: List[dict], y_tol: float = 3.0) -> List[dict]:
    lines: List[dict] = []
    for w in sorted(words, key=lambda w: (w["y0"], w["x0"])):
        placed = False
        for ln in lines:
            if abs(ln["y0"] - w["y0"]) <= y_tol:
                ln["words"].append(w)
                ln["x0"] = min(ln["x0"], w["x0"])
                ln["x1"] = max(ln["x1"], w["x1"])
                ln["y0"] = min(ln["y0"], w["y0"])
                ln["y1"] = max(ln["y1"], w["y1"])
                placed = True
                break
        if not placed:
            lines.append({"x0": w["x0"], "x1": w["x1"], "y0": w["y0"], "y1": w["y1"],
                          "words": [w]})
    for ln in lines:
        ln["text"] = " ".join(w["t"] for w in sorted(ln["words"], key=lambda w: w["x0"]))
    return sorted(lines, key=lambda ln: ln["y0"])


def _pdf_to_px(pt_val: float, dpi: int, page_height_pt: float, page_height_px: int) -> int:
    # scale factor derived from rendered pixel size vs page points
    if page_height_pt <= 0:
        return int(pt_val * dpi / 72.0)
    scale = page_height_px / page_height_pt
    return int(round(pt_val * scale))


def _crop_region_between(lines: List[dict], caption_line: dict, page_top: float,
                         margin: float = 0.02) -> dict:
    """Estimate the figure/table region directly above a caption line.

    The region spans from just above the nearest preceding line (or the page
    top) down to the caption top, across the full text width (with a small
    margin). Returns a bbox in page-point coordinates {x0,y0,x1,y1}.

    Kept for backward compatibility; new calls should prefer
    ``_crop_region_for_caption`` which is direction-aware (figure body sits
    above its caption, table body sits below its caption).
    """
    above = [ln for ln in lines if ln["y1"] < caption_line["y0"] - 2]
    if above:
        prev = above[-1]
        y0 = prev["y1"]
    else:
        y0 = page_top
    y1 = caption_line["y0"]
    x0 = 0.0
    x1 = max((ln["x1"] for ln in lines), default=612.0)
    if y1 - y0 < 20:  # fallback if almost no gap
        y0 = max(0, y1 - 0.45 * (y1 - page_top))
    return {"x0": x0, "y0": y0, "x1": x1, "y1": y1}


def _is_body_paragraph(line: dict, max_text_width: float) -> bool:
    """Heuristic: a wide, long line is running prose, not an axis tick/legend."""
    width = line["x1"] - line["x0"]
    n_chars = len(line.get("text", ""))
    return width >= 0.62 * max_text_width and n_chars >= 40


def _crop_region_for_caption(lines: List[dict], caption_line: dict, is_fig: bool,
                             page_top: float = 0.0, page_bottom: float = 792.0) -> dict:
    """Direction-aware figure/table region around a caption.

    * is_fig=True: the figure body sits ABOVE the caption. Scan upward from the
      caption, skipping short/narrow in-figure axis labels and legend lines, until
      a main prose paragraph line (wide and long, >25pt away) or the page top.
      Cap height at 0.68 * page_height to avoid a whole-page miscrop.
    * is_fig=False: the table body sits BELOW the caption. Scan downward from the
      caption bottom until the next prose paragraph or another figure/table
      caption, or the page bottom. Cap height at 0.65 * page_height.

    Always returns a safe, clamped bbox in page-point coordinates {x0,y0,x1,y1}
    and never raises on missing/empty input.
    """
    x0 = 0.0
    x1 = max((ln["x1"] for ln in lines), default=612.0) if lines else 612.0
    page_top = float(page_top)
    page_bottom = float(page_bottom) if page_bottom and page_bottom > page_top else (page_top + 792.0)
    page_height = max(1.0, page_bottom - page_top)

    if not lines:
        if is_fig:
            return {"x0": x0, "y0": page_top, "x1": x1, "y1": caption_line["y0"]}
        return {"x0": x0, "y0": caption_line["y1"], "x1": x1, "y1": page_bottom}

    max_text_width = max((ln["x1"] - ln["x0"]) for ln in lines) or 612.0

    if is_fig:
        # figure above caption
        y1 = float(caption_line["y0"])
        above = sorted([ln for ln in lines if ln["y1"] < y1 - 2],
                       key=lambda ln: ln["y0"], reverse=True)
        y0 = page_top
        for ln in above:
            if ln["y0"] < page_top:
                continue
            dist = y1 - ln["y1"]
            if dist > 25 and _is_body_paragraph(ln, max_text_width):
                y0 = float(ln["y1"])
                break
        max_h = 0.68 * page_height
        if y1 - y0 > max_h:
            y0 = y1 - max_h
    else:
        # table below caption
        y0 = float(caption_line["y1"])
        below = sorted([ln for ln in lines if ln["y0"] > y0 + 2],
                       key=lambda ln: ln["y0"])
        y1 = page_bottom
        for ln in below:
            if ln["y1"] > page_bottom:
                continue
            if CAPTION_LINE_RE.match(ln.get("text", "")):
                y1 = float(ln["y0"])
                break
            if _is_body_paragraph(ln, max_text_width):
                y1 = float(ln["y0"])
                break
        max_h = 0.65 * page_height
        if y1 - y0 > max_h:
            y1 = y0 + max_h

    # final safety clamp (never empty, never out of page)
    y0 = max(page_top, min(y0, y1 - 8.0))
    y1 = min(page_bottom, max(y1, y0 + 8.0))
    return {"x0": x0, "y0": round(y0, 1), "x1": x1, "y1": round(y1, 1)}


def analyze_pdf(pdf_path: str, assets_dir: str, dpi: int = 200) -> dict:
    """Analyze a paper PDF and produce an evidence index.

    Returns a JSON-serialisable dict with page info, per-page text, detected
    figure/table captions (with cropped asset paths when possible), embedded
    raster images, and structured warnings.
    """
    result = {
        "pdf_path": pdf_path,
        "n_pages": pdf_page_count(pdf_path),
        "encrypted": pdf_is_encrypted(pdf_path),
        "pages": [],
        "figures": [],
        "tables": [],
        "images": [],
        "warnings": [],
        "text_chars_total": 0,
    }
    if result["encrypted"]:
        result["warnings"].append("PDF is encrypted; text extraction may be empty.")

    bbox_data = pdf_text_bbox(pdf_path)
    if bbox_data is None:
        result["warnings"].append("pdftotext unavailable; falling back to pypdf text only.")
    parsed = _parse_bbox_xml(bbox_data) if bbox_data else {}

    layout_text = pdf_text_layout(pdf_path)
    layout_pages = _split_layout_by_formfeed(layout_text) if layout_text else []

    # embedded images via pdfimages -list
    img_list = pdf_images_list(pdf_path)
    if img_list:
        for line in img_list.decode("utf-8", errors="replace").splitlines():
            # format: page num type width height color comp bpc enc interp objectID x-ppi y-ppi size ratio
            m = re.match(r"^\s*(\d+)\s+(\S+)\s+(\d+)\s+(\d+)\s+(\S+)\s+(\d+)\s+(\d+)\s+(\S+)\s+(\S+)\s+(\d+)", line)
            if m:
                result["images"].append({
                    "page": int(m.group(1)), "type": m.group(2),
                    "width_px": int(m.group(3)), "height_px": int(m.group(4)),
                })

    for pageno in range(1, (result["n_pages"] or 0) + 1):
        page_info = parsed.get(pageno, {"width_pt": 0, "height_pt": 0, "words": []})
        lines = _words_to_lines(page_info.get("words", []))
        text = layout_pages[pageno - 1] if pageno - 1 < len(layout_pages) else ""
        chars = sum(len(ln["text"]) for ln in lines)
        result["text_chars_total"] += chars
        result["pages"].append({
            "page": pageno,
            "width_pt": page_info.get("width_pt"),
            "height_pt": page_info.get("height_pt"),
            "n_lines": len(lines),
            "text_chars": chars,
            "text": text,
            "likely_scanned": chars < 20,
        })

        # caption detection
        for ln in lines:
            m = CAPTION_LINE_RE.match(ln["text"])
            if not m:
                continue
            is_fig = bool(m.group(1))
            number = m.group(2) if is_fig else m.group(4)
            cap_text = (m.group(5) or "").strip()
            item = {
                "page": pageno,
                "label": ("Fig. " if is_fig else "Table ") + number,
                "number": number,
                "caption": cap_text,
                "full_caption": ln["text"],
                "bbox_pt": {"x0": round(ln["x0"], 1), "y0": round(ln["y0"], 1),
                            "x1": round(ln["x1"], 1), "y1": round(ln["y1"], 1)},
                "crop_asset": None,
                "crop_ok": False,
            }
            # crop region around caption (direction-aware: figure body above,
            # table body below the caption line)
            try:
                page_h = page_info.get("height_pt") or 792.0
                region = _crop_region_for_caption(lines, ln, is_fig,
                                                  page_top=0.0, page_bottom=page_h)
                asset = _crop_and_save(pdf_path, pageno, region, assets_dir,
                                       "%s_p%d" % (item["label"].replace(" ", "_").replace(".", ""), pageno),
                                       dpi=dpi)
                if asset:
                    item["crop_asset"] = os.path.relpath(asset, start=os.path.dirname(assets_dir) or assets_dir)
                    item["crop_ok"] = True
                else:
                    item["crop_ok"] = False
            except Exception as e:  # pragma: no cover
                item["crop_error"] = str(e)
            (result["figures"] if is_fig else result["tables"]).append(item)

    return result


def _split_layout_by_formfeed(text: str) -> List[str]:
    pages = re.split(r"\f", text)
    return [p for p in pages]


def _crop_and_save(pdf_path: str, page: int, region_pt: dict, assets_dir: str,
                   stem: str, dpi: int = 200) -> Optional[str]:
    """Render the page and crop the region. Returns the saved PNG path."""
    if not HAS_PIL:
        return None
    os.makedirs(assets_dir, exist_ok=True)
    tmp = os.path.join(assets_dir, "_page_render")
    png = pdf_render_page(pdf_path, page, tmp, dpi=dpi)
    if not png:
        return None
    try:
        with Image.open(png) as im:
            W, H = im.size
            # scale factor points -> pixels using rendered page size
            # page points unknown here; assume 72pt/in exactly (pdftoppm uses this)
            scale = dpi / 72.0
            x0 = max(0, int(region_pt["x0"] * scale))
            y0 = max(0, int(region_pt["y0"] * scale))
            x1 = min(W, int(region_pt["x1"] * scale))
            y1 = min(H, int(region_pt["y1"] * scale))
            if x1 - x0 < 8 or y1 - y0 < 8:
                return None
            crop = im.crop((x0, y0, x1, y1)).convert("RGB")
            out = os.path.join(assets_dir, stem + ".png")
            crop.save(out, "PNG")
        return out
    except Exception:
        return None
    finally:
        try:
            os.remove(png)
        except OSError:
            pass


def summarize_for_llm(analysis: dict, max_figures: int = 60) -> dict:
    """A compact summary suitable for the Agent's context window."""
    return {
        "n_pages": analysis.get("n_pages"),
        "encrypted": analysis.get("encrypted"),
        "figures": analysis.get("figures", [])[:max_figures],
        "tables": analysis.get("tables", [])[:max_figures],
        "warnings": analysis.get("warnings", []),
        "text_chars_total": analysis.get("text_chars_total"),
    }
