#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""build_pptx.py -- template-compliant, overflow-safe slide synthesizer.

Consumes a structured ``slide_plan.json`` produced by the Agent (per the
SKILL.md contract) and the organizer-provided template ``.pptx``, and emits an
editable ``.pptx`` that:

  * reuses the template's own masters, layouts and theme (never rewrites them),
  * fills native title/body placeholders where the chosen layout provides them,
  * adds pictures and native tables inside a computed safe area,
  * applies Assertion-Evidence typography with anti-overflow font adaptation
    (a minimum readable size is enforced, and residual overflow is reported),
  * writes three-part speaker notes to each slide's notes pane.

Dependencies: Python standard library + lxml (see ooxml.py). No python-pptx.

Usage:
  python3 build_pptx.py --plan slide_plan.json --template template.pptx \
      --out output.pptx [--template-schema template_schema.json] \
      [--assets-base /app/work] [--notes]
"""

from __future__ import annotations

import argparse
import os
import re
import sys
from typing import Dict, List, Optional

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import common  # noqa: E402
import ooxml  # noqa: E402
from ooxml import inch, pt, NS, q, parse_xml, serialize_xml  # noqa: E402


# ---- default geometry (16:9) -------------------------------------------- #
DEFAULT_W = 12192000   # 13.333 in
DEFAULT_H = 6858000    # 7.5 in
MARGIN = 0.5           # inch
TITLE_TOP = 0.4
TITLE_H = 1.0
CONTENT_TOP = 1.55
FOOTER_H = 0.6
MIN_READABLE_PT = 12.0
DEFAULT_TITLE_PT = 26.0
DEFAULT_BODY_PT = 16.0

ROLE_DEFAULT_LAYOUT = {}


def _fragment(xml_str: str):
    """Parse a namespaced XML fragment (string) into an lxml element."""
    wrap = ('<wrap xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">%s</wrap>'
            % (NS["a"], NS["r"], NS["p"], xml_str))
    root = ooxml.parse_xml(wrap.encode("utf-8"))
    return root[0]


def _text_paras(items, size_pt: float, color=None, font=None,
                bullet: bool = False) -> List[dict]:
    paras = []
    for it in items:
        if isinstance(it, str):
            paras.append({"runs": [{"t": it, "sz": size_pt, "color": color, "font": font}],
                          "bullet": bullet})
        else:
            paras.append(it)
    return paras


# --------------------------------------------------------------------------- #
# Anti-overflow font sizing
# --------------------------------------------------------------------------- #
def _char_width_factor(text: str) -> float:
    """Average glyph width as a fraction of the point size."""
    cjk = sum(1 for ch in text if common.has_cjk(ch))
    latin = len(text) - cjk
    if latin + cjk == 0:
        return 0.52
    return (cjk * 1.0 + latin * 0.52) / (cjk + latin)


def fit_font_size(paragraphs: List[dict], box_cx_emu: int, box_cy_emu: int,
                  max_pt: float, min_pt: float = MIN_READABLE_PT) -> dict:
    """Choose the largest font size (<= max_pt) whose text fits the box.

    Returns {"size": pt, "fits": bool, "overflow": bool, "lines_est": int}.
    """
    if not paragraphs:
        return {"size": max_pt, "fits": True, "overflow": False, "lines_est": 0}
    box_w_in = box_cx_emu / ooxml.EMU_PER_INCH
    box_h_in = box_cy_emu / ooxml.EMU_PER_INCH
    box_w_pt = box_w_in * 72.0
    box_h_pt = box_h_in * 72.0

    def lines_for(size):
        total = 0
        for p in paragraphs:
            text = "".join(r.get("t", "") for r in (p.get("runs") or [])) or p.get("t", "")
            if not text:
                total += 0.5
                continue
            factor = _char_width_factor(text)
            cpl = max(1.0, box_w_pt / (size * factor))
            n = 0
            for seg in text.split("\n"):
                n += max(1, int(round(len(seg) / cpl + 0.5)))
            total += n + 0.35  # intra-paragraph breathing room
        return total

    size = max_pt
    # binary-search style: step down by 1pt until fits or hits minimum
    best = {"size": max_pt, "fits": False, "overflow": False, "lines_est": 0}
    while size >= min_pt:
        lines = lines_for(size)
        line_h = size * 1.35
        needed_h = lines * line_h
        if needed_h <= box_h_pt:
            best = {"size": size, "fits": True, "overflow": False,
                    "lines_est": int(round(lines))}
            return best
        best = {"size": size, "fits": False, "overflow": True,
                "lines_est": int(round(lines))}
        size -= 1.0
    return best


def _title_paras(title: str, size: float, color=None, font=None) -> List[dict]:
    return [{"runs": [{"t": title, "b": True, "sz": size, "color": color, "font": font}],
             "bullet": False, "align": "l"}]


# --------------------------------------------------------------------------- #
# Image sizing
# --------------------------------------------------------------------------- #
def _image_size(path: str) -> Optional[tuple]:
    try:
        from PIL import Image
        with Image.open(path) as im:
            return im.size  # (w, h)
    except Exception:
        return None


def _fit_box(img_w: int, img_h: int, box_w: int, box_h: int) -> tuple:
    scale = min(box_w / img_w, box_h / img_h)
    return int(img_w * scale), int(img_h * scale)


# --------------------------------------------------------------------------- #
# Layout selection
# --------------------------------------------------------------------------- #
def pick_layout(template: dict, role: str, preferred_idx: Optional[int]) -> int:
    if preferred_idx is not None and 0 <= preferred_idx < template.get("n_layouts", 0):
        return preferred_idx
    layouts = template.get("layouts", [])
    def has(types):
        for L in layouts:
            for p in L.get("placeholders", []):
                if p.get("type") in types:
                    return True
        return False
    if role in ("title", "cover", "section") and has(("ctrTitle", "title")):
        for i, L in enumerate(layouts):
            if any(p.get("type") == "ctrTitle" for p in L.get("placeholders", [])):
                return i
    if has(("title",)) and has(("body",)):
        for i, L in enumerate(layouts):
            types = {p.get("type") for p in L.get("placeholders", [])}
            if "title" in types and "body" in types:
                return i
    return 0


def _placeholder_pos(layout: dict, ph_type: str, slide_size: dict):
    for p in layout.get("placeholders", []):
        if p.get("type") == ph_type:
            x = p.get("x")
            y = p.get("y")
            cx = p.get("cx")
            cy = p.get("cy")
            if all(v is not None for v in (x, y, cx, cy)):
                return {"x": x, "y": y, "cx": cx, "cy": cy}
    return None


def _safe_area(slide_size: dict):
    w = slide_size.get("cx_emu", DEFAULT_W)
    h = slide_size.get("cy_emu", DEFAULT_H)
    return {
        "title": {"x": inch(MARGIN), "y": inch(TITLE_TOP),
                  "cx": w - 2 * inch(MARGIN), "cy": inch(TITLE_H)},
        "body": {"x": inch(MARGIN), "y": inch(CONTENT_TOP),
                 "cx": w - 2 * inch(MARGIN), "cy": h - inch(CONTENT_TOP) - inch(FOOTER_H)},
        "slide": {"w": w, "h": h},
    }


# --------------------------------------------------------------------------- #
# Slide builders
# --------------------------------------------------------------------------- #
def _add_media(parts: dict, src_path: str, counter: dict, rels: List[dict]) -> str:
    ext = os.path.splitext(src_path)[1].lstrip(".").lower() or "png"
    if ext not in ooxml.IMAGE_CONTENT_TYPE:
        ext = "png"
    counter["img"] += 1
    media_name = "image%d.%s" % (counter["img"], ext)
    with open(src_path, "rb") as fh:
        parts["ppt/media/" + media_name] = fh.read()
    ooxml.add_content_type_default(parts, ext, ooxml.IMAGE_CONTENT_TYPE[ext])
    rid = "rIdImg%d" % counter["img"]
    rels.append({"Id": rid, "Type": ooxml.REL_TYPE["image"], "Target": "../media/" + media_name})
    return rid


def _build_visuals(sp_children: List[str], visuals: List[dict], slide_size: dict,
                   parts: dict, rels: List[dict], counter: dict, sp_id: dict,
                   region_x: int, region_y: int, region_w: int, region_h: int,
                   warnings: List[str]) -> None:
    if not visuals:
        return
    n = len(visuals)
    gap = inch(0.15)
    per_w = int((region_w - (n - 1) * gap) / n)
    per_h = region_h
    cap_h = inch(0.5)  # room for up to two caption lines at 11pt
    for i, vis in enumerate(visuals):
        src = vis.get("path") or vis.get("src")
        if not src or not os.path.exists(src):
            warnings.append("visual path not found: %r" % (src,))
            continue
        cap = vis.get("caption") or vis.get("source")
        im = _image_size(src)
        x = region_x
        y = region_y
        cx = per_w
        cy = per_h
        # Reserve caption space so the caption stays inside the region.
        fit_h = max(int(per_h * 0.5), per_h - cap_h - inch(0.05)) if cap else per_h
        if im:
            iw, ih = im
            cx, cy = _fit_box(iw, ih, per_w, fit_h)
        sp_id["n"] += 1
        rid = _add_media(parts, src, counter, rels)
        x_abs = x + i * (per_w + gap) + max(0, (per_w - cx) // 2)
        sp_children.append(ooxml.build_picture(
            sp_id["n"], "Picture %d" % (i + 1), rid, x_abs, y, cx, cy,
            descr=vis.get("alt", "")))
        if cap:
            sp_id["n"] += 1
            cap_paras = _text_paras([str(cap)], 11.0, color="595959")
            sp_children.append(ooxml.build_tx_shape(
                sp_id["n"], "Source %d" % (i + 1), x + i * (per_w + gap),
                y + cy + inch(0.05), per_w, cap_h, cap_paras, size=11.0,
                color="595959"))


def _build_table(sp_children: List[str], table: dict, sp_id: dict,
                 x: int, y: int, cx: int, cy: int, color=None, font=None) -> None:
    rows = table.get("rows", [])
    if not rows:
        return
    ncols = max(len(r) for r in rows)
    widths = table.get("col_widths")
    if not widths or len(widths) != ncols:
        widths = [int(cx / ncols)] * ncols
    sp_id["n"] += 1
    sp_children.append(ooxml.build_table(
        sp_id["n"], table.get("name", "Table"), x, y, cx, cy,
        rows, widths, row_height=table.get("row_height", 420000),
        font_size=float(table.get("font_size", 13.0)),
        header_fill=table.get("header_fill", "D9E2F3"),
        band_fill=table.get("band_fill", "F2F2F2"),
        color=color, font=font))


def _build_speaker_notes(parts: dict, slide_part: str, notes: dict,
                         counter: dict, warnings: List[str]) -> str:
    """Create notesSlide part and wire it to the slide. Returns notes part name."""
    paras = []
    if isinstance(notes, dict):
        for key, label in (("transition", "[过渡衔接]"),
                           ("talking", "[核心口头阐述与强调点]"),
                           ("qa", "[问答防御与原文补充证据]")):
            text = notes.get(key)
            if text:
                paras.append({"runs": [{"t": label, "b": True, "sz": 12.0}], "bullet": False})
                paras.append({"runs": [{"t": str(text), "sz": 12.0}], "bullet": False})
    elif isinstance(notes, str) and notes.strip():
        paras.append({"runs": [{"t": notes, "sz": 12.0}], "bullet": False})
    if not paras:
        paras = [{"runs": [{"t": "（无备注）", "sz": 12.0}], "bullet": False}]
    counter["notes"] += 1
    notes_part = "ppt/notesSlides/notesSlide%d.xml" % counter["notes"]
    parts[notes_part] = ooxml.build_notes_slide_xml(paras)
    ooxml.add_content_type_override(parts, notes_part, ooxml.CONTENT_TYPES["notesSlide"])
    # notes -> slide relationship
    rel_path = "../slides/" + os.path.basename(slide_part)
    ooxml._ensure_rel_type(parts, notes_part, "rId1", ooxml.REL_TYPE["slide"], rel_path)
    # slide -> notes relationship
    ooxml._ensure_rel_type(parts, slide_part, "rId2", ooxml.REL_TYPE["notesSlide"],
                           "../notesSlides/" + os.path.basename(notes_part))
    return notes_part


def _build_slide_from_layout(parts: dict, template: dict, slide_size: dict,
                             slide: dict, counter: dict, warnings: List[str],
                             font: Optional[str], assets_base: str,
                             features: Optional[dict] = None) -> str:
    role = slide.get("role", "content")
    do_fit = bool((features or {}).get("font_fit", True))
    layout_idx = pick_layout(template, role, slide.get("layout_idx"))
    layout = template["layouts"][layout_idx]
    slide_no = counter["slide"] + 1
    counter["slide"] += 1
    slide_part = "ppt/slides/slide%d.xml" % slide_no

    safe = _safe_area(slide_size)
    sp_id = {"n": 1}
    sp_children: List[str] = []
    rels: List[dict] = [
        {"Id": "rId1", "Type": ooxml.REL_TYPE["slideLayout"],
         "Target": "../slideLayouts/" + os.path.basename(layout["part"])},
    ]

    title = slide.get("assertion_title") or slide.get("title") or ""
    bullets = slide.get("bullets") or []
    color = slide.get("color")
    body_color = slide.get("body_color") or color

    title_pos = _placeholder_pos(layout, "title", slide_size) or _placeholder_pos(layout, "ctrTitle", slide_size)
    if title_pos is None:
        title_pos = safe["title"]

    # ---- title ----
    if title:
        tbox = {"cx": title_pos["cx"], "cy": title_pos["cy"]}
        title_size = DEFAULT_TITLE_PT
        if do_fit:
            fit = fit_font_size(_title_paras(title, DEFAULT_TITLE_PT, color, font),
                                tbox["cx"], tbox["cy"], max_pt=DEFAULT_TITLE_PT,
                                min_pt=18.0)
            title_size = fit["size"]
            if fit["overflow"]:
                warnings.append("slide %d: title shrunk to %.1fpt (possible overflow)" % (slide_no, title_size))
        paras = _title_paras(title, title_size, color, font)
        has_title_ph = any(p.get("type") in ("title", "ctrTitle")
                           for p in layout.get("placeholders", []))
        if has_title_ph:
            ph_type = "title"
            ph_idx = None
            for p in layout.get("placeholders", []):
                if p.get("type") in ("title", "ctrTitle"):
                    ph_type = p.get("type")
                    ph_idx = p.get("idx")
                    break
            sp_id["n"] += 1
            sp_children.append(ooxml.build_placeholder_shape(
                sp_id["n"], "Title", ph_idx, ph_type,
                title_pos["x"], title_pos["y"], title_pos["cx"], title_pos["cy"],
                paras, size=title_size, color=color, font=font))
        else:
            sp_id["n"] += 1
            sp_children.append(ooxml.build_tx_shape(
                sp_id["n"], "Title", title_pos["x"], title_pos["y"],
                title_pos["cx"], title_pos["cy"], paras, size=title_size,
                color=color, font=font))

    # ---- body / content ----
    body_ph_type = "body"
    body_pos = _placeholder_pos(layout, "body", slide_size)
    if body_pos is None and role in ("title", "cover", "section"):
        sp_pos = _placeholder_pos(layout, "subTitle", slide_size)
        if sp_pos is not None:
            body_pos = sp_pos
            body_ph_type = "subTitle"
    if body_pos is None:
        body_pos = safe["body"]
    body_bottom = body_pos["y"] + body_pos["cy"]

    visuals = slide.get("visuals") or []
    table = slide.get("table")
    has_visuals = bool(visuals)
    has_table = bool(table)

    bullets_exist = bool(bullets)
    body_paras = _text_paras(bullets, DEFAULT_BODY_PT, body_color, font, bullet=True) if bullets_exist else []

    # Decide vertical split inside body box
    body_x = body_pos["x"]
    body_cx = body_pos["cx"]
    body_y = body_pos["y"]
    body_cy = body_pos["cy"]

    if has_visuals and bullets_exist:
        # top band for text (40%), bottom band for visuals (60%)
        text_h = int(body_cy * 0.40)
        vis_y = body_y + text_h + inch(0.1)
        vis_h = body_bottom - vis_y - inch(0.05)
        text_box = {"x": body_x, "y": body_y, "cx": body_cx, "cy": text_h}
    elif has_table and bullets_exist:
        text_h = int(body_cy * 0.45)
        vis_y = body_y + text_h + inch(0.1)
        vis_h = body_bottom - vis_y - inch(0.05)
        text_box = {"x": body_x, "y": body_y, "cx": body_cx, "cy": text_h}
    elif bullets_exist:
        text_box = {"x": body_x, "y": body_y, "cx": body_cx, "cy": body_cy}
    else:
        text_box = None
        vis_y = body_y
        vis_h = body_cy

    if text_box is not None and body_paras:
        body_size = DEFAULT_BODY_PT
        if do_fit:
            fit = fit_font_size(body_paras, text_box["cx"], text_box["cy"],
                                max_pt=DEFAULT_BODY_PT, min_pt=MIN_READABLE_PT)
            body_size = fit["size"]
            if fit["overflow"]:
                warnings.append("slide %d: body text overflows at %.1fpt minimum" % (slide_no, body_size))
        # rebuild paragraphs at chosen size
        body_paras = _text_paras(bullets, body_size, body_color, font, bullet=True)
        has_body_ph = any(p.get("type") == body_ph_type
                          for p in layout.get("placeholders", []))
        if has_body_ph:
            ph_idx = next(p.get("idx") for p in layout.get("placeholders", [])
                          if p.get("type") == body_ph_type)
            sp_id["n"] += 1
            sp_children.append(ooxml.build_placeholder_shape(
                sp_id["n"], "Content", ph_idx, body_ph_type,
                text_box["x"], text_box["y"], text_box["cx"], text_box["cy"],
                body_paras, size=body_size, color=body_color, font=font))
        else:
            sp_id["n"] += 1
            sp_children.append(ooxml.build_tx_shape(
                sp_id["n"], "Content", text_box["x"], text_box["y"],
                text_box["cx"], text_box["cy"], body_paras, size=body_size,
                color=body_color, font=font))

    if has_visuals:
        _build_visuals(sp_children, visuals, slide_size, parts, rels, counter,
                       sp_id, body_x, vis_y, body_cx, vis_h, warnings)
    if has_table:
        _build_table(sp_children, table, sp_id, body_x, vis_y, body_cx, vis_h,
                     color=body_color, font=font)

    # source/evidence footer line (small)
    ev = slide.get("evidence_mapping") or {}
    src_label = slide.get("source_label")
    if not src_label and ev:
        parts_ = []
        if ev.get("figure"):
            parts_.append(str(ev["figure"]))
        if ev.get("table"):
            parts_.append(str(ev["table"]))
        if ev.get("page"):
            parts_.append("p.%s" % ev["page"])
        if ev.get("section"):
            parts_.append(str(ev["section"]))
        if parts_:
            src_label = "Source: " + ", ".join(parts_)
    if src_label:
        sp_id["n"] += 1
        sp_children.append(ooxml.build_tx_shape(
            sp_id["n"], "EvidenceFooter", inch(MARGIN),
            slide_size.get("cy_emu", DEFAULT_H) - inch(0.42),
            slide_size.get("cx_emu", DEFAULT_W) - 2 * inch(MARGIN), inch(0.3),
            _text_paras([src_label], 10.5, color="7F7F7F"), size=10.5, color="7F7F7F"))

    slide_xml = ooxml.build_slide_xml(slide.get("name") or ("Slide %d" % slide_no),
                                      sp_children)
    parts[slide_part] = slide_xml
    parts[ooxml._rels_path_for(slide_part)] = ooxml.build_rels(rels)
    ooxml.register_slide(parts, slide_part, "rId%d" % (1000 + slide_no))

    notes = slide.get("speaker_notes") or slide.get("notes")
    if notes:
        _build_speaker_notes(parts, slide_part, notes, counter, warnings)
    return slide_part


# --------------------------------------------------------------------------- #
# Clone an existing starting slide
# --------------------------------------------------------------------------- #
def _shape_geometry(sp) -> Optional[dict]:
    """Read a shape's xfrm off/ext as EMU ints {x,y,cx,cy} (or None)."""
    xfrm = sp.find("{%s}spPr" % NS["p"])
    if xfrm is not None:
        xfrm = xfrm.find("{%s}xfrm" % NS["a"])
    if xfrm is None:
        return None
    off = xfrm.find("{%s}off" % NS["a"])
    ext = xfrm.find("{%s}ext" % NS["a"])
    try:
        return {"x": int(off.get("x")), "y": int(off.get("y")),
                "cx": int(ext.get("cx")), "cy": int(ext.get("cy"))}
    except (AttributeError, TypeError, ValueError):
        return None


def _set_shape_ext(sp, cx: int, cy: int) -> None:
    """Overwrite a shape's xfrm ext size (keeps its offset)."""
    xfrm = sp.find("{%s}spPr" % NS["p"])
    if xfrm is not None:
        xfrm = xfrm.find("{%s}xfrm" % NS["a"])
    if xfrm is not None:
        ext = xfrm.find("{%s}ext" % NS["a"])
        if ext is not None:
            ext.set("cx", str(int(cx)))
            ext.set("cy", str(int(cy)))


def _clear_slides(parts: dict) -> None:
    """Drop every registered starting slide (keeps masters/layouts/theme).

    Used when clone mode rebuilds the deck: the starting slides are replaced by
    freshly cloned parts, so their sldIdLst/rels entries must not linger and
    duplicate the first cloned slide.
    """
    pres = ooxml.parse_xml(parts["ppt/presentation.xml"])
    sldIdLst = pres.find("{%s}sldIdLst" % NS["p"])
    if sldIdLst is not None:
        for sld in list(sldIdLst.findall("{%s}sldId" % NS["p"])):
            sldIdLst.remove(sld)
    parts["ppt/presentation.xml"] = serialize_xml(pres)
    prels_path = "ppt/_rels/presentation.xml.rels"
    prels = ooxml.parse_rels(parts.get(prels_path, ooxml.build_rels([])))
    prels = [r for r in prels if r.get("Type") != ooxml.REL_TYPE["slide"]]
    parts[prels_path] = ooxml.build_rels(prels)


def _clone_slide(parts: dict, template: dict, slide_size: dict, slide: dict,
                 counter: dict, warnings: List[str], font: Optional[str],
                 assets_base: str, features: Optional[dict] = None) -> str:
    src_idx = slide.get("clone_slide_idx")
    src = template["slides"][src_idx]
    src_part = src["part"]
    do_fit = bool((features or {}).get("font_fit", True))

    counter["slide"] += 1
    slide_no = counter["slide"]
    slide_part = "ppt/slides/slide%d.xml" % slide_no

    # copy slide XML + rels + referenced media
    parts[slide_part] = parts[src_part]
    src_rels_path = ooxml._rels_path_for(src_part)
    src_rels = ooxml.parse_rels(parts.get(src_rels_path, ooxml.build_rels([])))
    new_rels = []
    for r in src_rels:
        if r.get("Type") == ooxml.REL_TYPE["notesSlide"]:
            continue
        new_rels.append(r)
    parts[ooxml._rels_path_for(slide_part)] = ooxml.build_rels(new_rels)

    # rewrite slide xml: fill title/body with anti-overflow sizing, split the
    # body band into 40% text / 60% visual when media is present, and append
    # an evidence footer (consistent with _build_slide_from_layout).
    root = ooxml.parse_xml(parts[slide_part])
    title = slide.get("assertion_title") or slide.get("title") or ""
    bullets = slide.get("bullets") or []
    color = slide.get("color")
    body_color = slide.get("body_color") or color
    visuals = slide.get("visuals") or []
    table = slide.get("table")
    has_visuals = bool(visuals)
    has_table = bool(table)
    has_media = has_visuals or has_table

    safe = _safe_area(slide_size)

    # locate title / body placeholder (fallback: first plain text box)
    title_sp = None
    body_sp = None
    txbox_sp = None
    for sp in root.iter("{%s}sp" % NS["p"]):
        ph = sp.find(".//{%s}ph" % NS["p"])
        if ph is not None:
            ptype = ph.get("type") or "body"
            if ptype in ("title", "ctrTitle"):
                title_sp = sp
            elif ptype == "body" and body_sp is None:
                body_sp = sp
        elif txbox_sp is None and sp.find("{%s}txBody" % NS["p"]) is not None:
            txbox_sp = sp

    def _replace_txbody(sp, paras, size, col, fnt):
        txbody = sp.find("{%s}txBody" % NS["p"])
        if txbody is None:
            return
        sp.remove(txbody)
        frag = _fragment(ooxml.build_text_body(paras, default_size=size,
                                               default_color=col, default_font=fnt))
        sp.append(frag)

    # ---- title (with anti-overflow sizing) ----
    if title and title_sp is not None:
        geom = _shape_geometry(title_sp) or {"x": safe["title"]["x"], "y": safe["title"]["y"],
                                             "cx": safe["title"]["cx"], "cy": safe["title"]["cy"]}
        title_size = DEFAULT_TITLE_PT
        if do_fit:
            fit = fit_font_size(_title_paras(title, DEFAULT_TITLE_PT, color, font),
                                geom["cx"], geom["cy"], max_pt=DEFAULT_TITLE_PT,
                                min_pt=18.0)
            title_size = fit["size"]
            if fit["overflow"]:
                warnings.append("slide %d: title shrunk to %.1fpt (possible overflow)" % (slide_no, title_size))
        _replace_txbody(title_sp, _title_paras(title, title_size, color, font),
                        title_size, color, font)

    # ---- body (placeholder or first text box) ----
    body_target = body_sp if body_sp is not None else txbox_sp
    body_geom = None
    if body_target is not None:
        body_geom = _shape_geometry(body_target) or {"x": safe["body"]["x"], "y": safe["body"]["y"],
                                                     "cx": safe["body"]["cx"], "cy": safe["body"]["cy"]}

    if bullets and body_target is not None:
        # when media is also present, keep 40% for text and 60% for media
        if has_media:
            text_h = int(body_geom["cy"] * 0.40)
            _set_shape_ext(body_target, body_geom["cx"], text_h)
            text_cy = text_h
        else:
            text_cy = body_geom["cy"]
        body_size = DEFAULT_BODY_PT
        if do_fit:
            fit = fit_font_size(_text_paras(bullets, DEFAULT_BODY_PT, body_color, font, bullet=True),
                                body_geom["cx"], text_cy, max_pt=DEFAULT_BODY_PT,
                                min_pt=MIN_READABLE_PT)
            body_size = fit["size"]
            if fit["overflow"]:
                warnings.append("slide %d: body text overflows at %.1fpt minimum" % (slide_no, body_size))
        _replace_txbody(body_target, _text_paras(bullets, body_size, body_color, font, bullet=True),
                        body_size, body_color, font)

    # ---- visuals / table in the lower band (below shrunk text) ----
    spTree = root.find("{%s}cSld" % NS["p"]).find("{%s}spTree" % NS["p"])
    rels = new_rels
    sp_id = {"n": 1000}
    body_x = body_geom["x"] if body_geom else safe["body"]["x"]
    body_y = body_geom["y"] if body_geom else safe["body"]["y"]
    body_cx = body_geom["cx"] if body_geom else safe["body"]["cx"]
    body_cy = body_geom["cy"] if body_geom else safe["body"]["cy"]
    body_bottom = body_y + body_cy
    if has_media:
        if bullets:
            vis_y = body_y + int(body_cy * 0.40) + inch(0.1)
        else:
            vis_y = body_y
        vis_h = body_bottom - vis_y - inch(0.05)
    else:
        vis_y = body_bottom
        vis_h = 0
    if has_visuals and vis_h > 0:
        sp_children = []
        _build_visuals(sp_children, visuals, slide_size, parts, rels, counter,
                       sp_id, body_x, vis_y, body_cx, vis_h, warnings)
        for child in sp_children:
            spTree.append(_fragment(child))
    if has_table and vis_h > 0:
        sp_children = []
        _build_table(sp_children, table, sp_id, body_x, vis_y, body_cx, vis_h,
                     color=body_color, font=font)
        for child in sp_children:
            spTree.append(_fragment(child))

    # ---- evidence footer (same as layout-based path) ----
    ev = slide.get("evidence_mapping") or {}
    src_label = slide.get("source_label")
    if not src_label and ev:
        parts_ = []
        if ev.get("figure"):
            parts_.append(str(ev["figure"]))
        if ev.get("table"):
            parts_.append(str(ev["table"]))
        if ev.get("page"):
            parts_.append("p.%s" % ev["page"])
        if ev.get("section"):
            parts_.append(str(ev["section"]))
        if parts_:
            src_label = "Source: " + ", ".join(parts_)
    if src_label:
        sp_id["n"] += 1
        spTree.append(_fragment(ooxml.build_tx_shape(
            sp_id["n"], "EvidenceFooter", inch(MARGIN),
            slide_size.get("cy_emu", DEFAULT_H) - inch(0.42),
            slide_size.get("cx_emu", DEFAULT_W) - 2 * inch(MARGIN), inch(0.3),
            _text_paras([src_label], 10.5, color="7F7F7F"), size=10.5, color="7F7F7F")))

    parts[slide_part] = serialize_xml(root)
    parts[ooxml._rels_path_for(slide_part)] = ooxml.build_rels(rels)
    ooxml.register_slide(parts, slide_part, "rId%d" % (1000 + slide_no))

    notes = slide.get("speaker_notes") or slide.get("notes")
    if notes:
        _build_speaker_notes(parts, slide_part, notes, counter, warnings)
    return slide_part


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #
def build(plan: dict, template_path: str, output_path: str,
          template_schema: Optional[dict] = None, assets_base: str = "",
          features: Optional[dict] = None) -> dict:
    parts = ooxml.read_pptx(template_path)
    template = template_schema if template_schema is not None else ooxml.read_template(template_path)
    slide_size = template.get("slide_size") or {
        "cx_emu": DEFAULT_W, "cy_emu": DEFAULT_H, "width_in": 13.333, "height_in": 7.5}

    font = plan.get("font")
    if not font:
        font = common.pick_font(plan.get("default_text", "") or "Latin text")
    color = plan.get("color")
    body_color = plan.get("body_color") or color

    # Resolve relative visual paths against assets_base (default: cwd).
    base_dir = assets_base or os.getcwd()
    for slide in plan.get("slides", []):
        for vis in (slide.get("visuals") or []):
            p = vis.get("path") or vis.get("src")
            if p and not os.path.isabs(p):
                vis["path"] = os.path.normpath(os.path.join(base_dir, p))
            elif p:
                vis["path"] = p

    counter = {"slide": 0, "img": 0, "notes": 0}
    warnings: List[str] = []
    built = []

    # In clone mode the starting slides are rewritten and replaced; clear their
    # registrations so the cloned parts do not duplicate the first slide.
    if any(s.get("clone_slide_idx") is not None for s in plan.get("slides", [])) \
            and template.get("n_slides"):
        _clear_slides(parts)

    for slide in plan.get("slides", []):
        role = slide.get("role", "content")
        if slide.get("clone_slide_idx") is not None and template.get("n_slides"):
            part = _clone_slide(parts, template, slide_size, slide, counter,
                                warnings, font, assets_base, features)
        else:
            part = _build_slide_from_layout(parts, template, slide_size, slide,
                                            counter, warnings, font, assets_base,
                                            features)
        built.append({"slide_index": slide.get("slide_index"),
                      "role": role, "part": part})

    ooxml.write_pptx(output_path, parts)
    return {"output": output_path, "n_slides": len(built), "slides": built,
            "warnings": warnings, "font": font, "color": color}


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="Build a template-compliant PPTX from a slide plan")
    ap.add_argument("--plan", required=True)
    ap.add_argument("--template", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--template-schema", default=None)
    ap.add_argument("--assets-base", default="")
    ap.add_argument("--notes", action="store_true", help=argparse.SUPPRESS)
    args = ap.parse_args(argv)

    plan = common.load_json(args.plan)
    if not plan:
        print("ERROR: empty or missing slide plan", file=sys.stderr)
        return 2
    schema = common.load_json(args.template_schema) if args.template_schema else None
    result = build(plan, args.template, args.out, template_schema=schema,
                   assets_base=args.assets_base)
    print("built:", result["output"], "| slides:", result["n_slides"])
    for w in result["warnings"]:
        print("  warning:", w)
    common.save_json(args.out + ".build_report.json", result)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
