# -*- coding: utf-8 -*-
"""Minimal, dependency-light OOXML (.pptx) reader/writer.

Design goals
------------
* Zero fragile dependencies: only the Python standard library plus ``lxml``
  (present in virtually every scientific Python environment; if missing the
  module still loads and reports it as unavailable rather than crashing).
* Deterministic XML generation: new slide parts are produced from string
  templates with explicit namespace prefixes, so PowerPoint/LibreOffice parse
  them reliably. Existing parts (presentation.xml, rels, content types) are
  edited with lxml and re-serialized.
* Template fidelity: the writer never rewrites masters, layouts, theme or
  background graphics. New slides are created by referencing an existing
  layout, or by cloning an existing starting slide.

This module is intentionally small: it implements exactly the subset of the
OOXML PresentationML vocabulary needed to build assertion-evidence slides
(title/body placeholders, text boxes, pictures, native tables, speaker notes).
"""

from __future__ import annotations

import copy
import io
import re
import zipfile
from typing import Dict, Iterable, List, Optional, Tuple

try:  # lxml is the preferred XML engine; it is nearly universal.
    from lxml import etree
    HAS_LXML = True
except Exception:  # pragma: no cover - fallback kept for extreme environments
    HAS_LXML = False
    import xml.etree.ElementTree as etree_mod  # noqa: F401


# --------------------------------------------------------------------------- #
# Namespaces
# --------------------------------------------------------------------------- #
NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

REL_TYPE = {
    "slide": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide",
    "slideLayout": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
    "slideMaster": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster",
    "notesSlide": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide",
    "image": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
    "theme": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme",
    "officeDocument": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument",
    "presProps": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps",
    "viewProps": "http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps",
}

CONTENT_TYPES = {
    "slide": "application/vnd.openxmlformats-officedocument.presentationml.slide+xml",
    "slideLayout": "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml",
    "slideMaster": "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml",
    "notesSlide": "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml",
    "theme": "application/vnd.openxmlformats-officedocument.theme+xml",
    "pres": "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
}

IMAGE_CONTENT_TYPE = {
    "png": "image/png",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "gif": "image/gif",
    "bmp": "image/bmp",
    "tif": "image/tiff",
    "tiff": "image/tiff",
    "svg": "image/svg+xml",
}

EMU_PER_INCH = 914400
EMU_PER_PT = 12700
EMU_PER_CM = 360000

PLACEHOLDER_TYPE = {
    "title": "title",
    "centeredTitle": "ctrTitle",
    "subtitle": "subTitle",
    "body": "body",
    "date": "dt",
    "footer": "ftr",
    "slideNumber": "sldNum",
    "picture": "pic",
    "table": "tbl",
    "chart": "chart",
    "media": "media",
    "clipArt": "clipArt",
    "orgChart": "dgm",
    "content": "obj",
}


def q(prefix: str, local: str) -> str:
    """Return a Clark-notation qualified name, e.g. q('a','off') -> '{...}off'."""
    return "{%s}%s" % (NS[prefix], local)


def xml_escape(text: str) -> str:
    return (
        text.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&apos;")
    )


def inch(value: float) -> int:
    return int(round(value * EMU_PER_INCH))


def cm(value: float) -> int:
    return int(round(value * EMU_PER_CM))


def pt(value: float) -> int:
    """Font size attribute value (hundredths of a point)."""
    return int(round(value * 100))


# --------------------------------------------------------------------------- #
# lxml helpers
# --------------------------------------------------------------------------- #
def parse_xml(data: bytes) -> object:
    if HAS_LXML:
        return etree.fromstring(data)
    raise RuntimeError("lxml is required to parse OOXML parts")


def serialize_xml(node: object) -> bytes:
    if HAS_LXML:
        return etree.tostring(node, xml_declaration=True, encoding="UTF-8", standalone=True)
    raise RuntimeError("lxml is required to serialize OOXML parts")


def qn(tag: object) -> str:
    """Local name of an element (namespace stripped)."""
    if HAS_LXML:
        return etree.QName(tag).localname if not isinstance(tag, str) else tag.split("}")[-1]
    return tag.split("}")[-1]


def localname(tag) -> str:
    return qn(tag)


# --------------------------------------------------------------------------- #
# ZIP read / write
# --------------------------------------------------------------------------- #
def read_pptx(path: str) -> Dict[str, bytes]:
    """Read a .pptx archive into {part_name: bytes}."""
    parts: Dict[str, bytes] = {}
    with zipfile.ZipFile(path, "r") as zf:
        for name in zf.namelist():
            if name.endswith("/"):
                continue
            parts[name] = zf.read(name)
    return parts


def write_pptx(path: str, parts: Dict[str, bytes]) -> None:
    """Write a .pptx archive deterministically (sorted, deflated)."""
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        for name in sorted(parts.keys()):
            zf.writestr(name, parts[name])


# --------------------------------------------------------------------------- #
# Rel / content-types editors
# --------------------------------------------------------------------------- #
def _rel_el(rid: str, rel_type: str, target: str, mode: Optional[str] = None) -> str:
    target = xml_escape(target)
    if mode:
        mode_attr = ' TargetMode="%s"' % mode
    else:
        mode_attr = ""
    return (
        '<Relationship Id="%s" Type="%s" Target="%s"%s/>'
        % (rid, rel_type, target, mode_attr)
    )


def parse_rels(data: bytes) -> List[dict]:
    root = parse_xml(data)
    out = []
    for el in root:
        if localname(el) == "Relationship":
            out.append({
                "Id": el.get("Id"),
                "Type": el.get("Type"),
                "Target": el.get("Target"),
                "TargetMode": el.get("TargetMode"),
            })
    return out


def build_rels(rels: List[dict]) -> bytes:
    lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    ]
    for r in rels:
        lines.append(_rel_el(r["Id"], r["Type"], r["Target"], r.get("TargetMode")))
    lines.append("</Relationships>")
    return ("\n".join(lines)).encode("utf-8")


def _ensure_rel_type(parts: Dict[str, bytes], part_name: str, rid: str,
                     rel_type: str, target: str) -> None:
    """Add a relationship to a part's .rels, creating the .rels if needed."""
    rels_name = _rels_path_for(part_name)
    rels = parse_rels(parts.get(rels_name, build_rels([])))
    if any(x["Id"] == rid for x in rels):
        return
    rels.append({"Id": rid, "Type": rel_type, "Target": target})
    parts[rels_name] = build_rels(rels)


def _rels_path_for(part_name: str) -> str:
    """ppt/slides/slide1.xml -> ppt/slides/_rels/slide1.xml.rels"""
    if "/" in part_name:
        head, tail = part_name.rsplit("/", 1)
        return "%s/_rels/%s.rels" % (head, tail)
    return "_rels/%s.rels" % part_name


def add_content_type_override(parts: Dict[str, bytes], part_name: str, ctype: str) -> None:
    ct_name = "[Content_Types].xml"
    root = parse_xml(parts[ct_name])
    # Remove any existing override for this part.
    ns_ct = NS["ct"]
    for ov in root.findall("{%s}Override" % ns_ct):
        if ov.get("PartName") == "/" + part_name:
            root.remove(ov)
    ov = etree.SubElement(root, "{%s}Override" % ns_ct)
    ov.set("PartName", "/" + part_name)
    ov.set("ContentType", ctype)
    parts[ct_name] = serialize_xml(root)


def add_content_type_default(parts: Dict[str, bytes], ext: str, ctype: str) -> None:
    ct_name = "[Content_Types].xml"
    root = parse_xml(parts[ct_name])
    ns_ct = NS["ct"]
    for d in root.findall("{%s}Default" % ns_ct):
        if d.get("Extension") == ext:
            return
    d = etree.SubElement(root, "{%s}Default" % ns_ct)
    d.set("Extension", ext)
    d.set("ContentType", ctype)
    parts[ct_name] = serialize_xml(root)


# --------------------------------------------------------------------------- #
# Presentation read (template introspection)
# --------------------------------------------------------------------------- #
def read_template(path: str) -> dict:
    """Return a structured template schema.

    The returned dict is JSON-serialisable and contains:
      - slide_size: {cx_emu, cy_emu, width_in, height_in}
      - masters: [{index, part, layouts: [...]}]
      - layouts: [{index, part, master_index, placeholders: [{idx,type,name,x,y,cx,cy}], name}]
      - slides: [{index, part, layout_index, texts: [...], shape_count}]
      - theme: {major_font, minor_font, colors: {...}}  (best effort)
    """
    parts = read_pptx(path)
    info = {"slide_size": {}, "masters": [], "layouts": [], "slides": [],
            "theme": {}, "warnings": []}

    default_pres = ("<p:presentation xmlns:p='%s'/>" % NS["p"]).encode("utf-8")
    pres_root = parse_xml(parts.get("ppt/presentation.xml", default_pres))
    sldsz = pres_root.find("{%s}sldSz" % NS["p"])
    if sldsz is not None:
        cx = int(sldsz.get("cx", "12192000"))
        cy = int(sldsz.get("cy", "6858000"))
        info["slide_size"] = {
            "cx_emu": cx, "cy_emu": cy,
            "width_in": round(cx / EMU_PER_INCH, 4),
            "height_in": round(cy / EMU_PER_INCH, 4),
        }

    # Map part name -> relationships.
    def rels_of(part_name: str) -> List[dict]:
        rp = _rels_path_for(part_name)
        return parse_rels(parts.get(rp, build_rels([])))

    pres_rels = rels_of("ppt/presentation.xml")

    # ---- masters ----
    masters = []
    for r in pres_rels:
        if r.get("Type") == REL_TYPE["slideMaster"]:
            tgt = r.get("Target", "")
            part = normalize_target("ppt", tgt)
            if part in parts:
                masters.append({"part": part, "rid": r["Id"]})

    master_by_part = {}
    for i, m in enumerate(masters):
        mroot = parse_xml(parts[m["part"]])
        m["index"] = i
        m["layouts"] = []
        mrel = rels_of(m["part"])
        for r in mrel:
            if r.get("Type") == REL_TYPE["slideLayout"]:
                lpart = normalize_target(target_dir(m["part"]), r.get("Target", ""))
                if lpart in parts:
                    m["layouts"].append({"part": lpart})
        master_by_part[m["part"]] = m
        info["masters"].append({
            "index": i, "part": m["part"],
            "layout_parts": [l["part"] for l in m["layouts"]],
        })

    # ---- layouts (flattened) ----
    layout_index = 0
    for m in masters:
        for l in m["layouts"]:
            lroot = parse_xml(parts[l["part"]])
            phs = _read_placeholders(lroot)
            # Layout name
            name = "layout%d" % layout_index
            csld = lroot.find("{%s}cSld" % NS["p"])
            if csld is not None:
                nm = csld.get("name")
                if nm:
                    name = nm
            info["layouts"].append({
                "index": layout_index,
                "part": l["part"],
                "master_index": m["index"],
                "name": name,
                "placeholders": phs,
            })
            layout_index += 1

    # ---- slides (starting deck) ----
    slide_order = []
    sldIdLst = pres_root.find("{%s}sldIdLst" % NS["p"])
    if sldIdLst is not None:
        for sld in sldIdLst.findall("{%s}sldId" % NS["p"]):
            slide_order.append(sld.get("{%s}id" % NS["r"]))

    slide_parts = []
    for r in pres_rels:
        if r.get("Type") == REL_TYPE["slide"]:
            part = normalize_target("ppt", r.get("Target", ""))
            if part in parts:
                slide_parts.append({"part": part, "rid": r["Id"]})

    for si, sp in enumerate(slide_parts):
        sroot = parse_xml(parts[sp["part"]])
        layout_part = None
        srel = rels_of(sp["part"])
        for r in srel:
            if r.get("Type") == REL_TYPE["slideLayout"]:
                layout_part = normalize_target(target_dir(sp["part"]), r.get("Target", ""))
        layout_idx = None
        for L in info["layouts"]:
            if L["part"] == layout_part:
                layout_idx = L["index"]
                break
        texts = []
        for t in sroot.iter("{%s}t" % NS["a"]):
            if t.text and t.text.strip():
                texts.append(t.text.strip())
        info["slides"].append({
            "index": si,
            "part": sp["part"],
            "rid": sp["rid"],
            "layout_index": layout_idx,
            "texts": texts[:30],
            "text_len": sum(len(x) for x in texts),
        })

    # ---- theme (best effort) ----
    theme_part = None
    for r in pres_rels:
        if r.get("Type") == REL_TYPE["theme"]:
            theme_part = normalize_target("ppt", r.get("Target", ""))
    if theme_part and theme_part in parts:
        info["theme"] = _read_theme(parts[theme_part])
    else:
        # try the first master's rels
        for m in masters:
            mrel = rels_of(m["part"])
            for r in mrel:
                if r.get("Type") == REL_TYPE["theme"]:
                    theme_part = normalize_target(target_dir(m["part"]), r.get("Target", ""))
                    break
            if theme_part:
                break
        if theme_part and theme_part in parts:
            info["theme"] = _read_theme(parts[theme_part])

    info["n_slides"] = len(info["slides"])
    info["n_layouts"] = len(info["layouts"])
    info["n_masters"] = len(info["masters"])
    return info


def _read_placeholders(root) -> List[dict]:
    phs = []
    for sp in root.iter("{%s}sp" % NS["p"]):
        ph_el = sp.find(".//{%s}ph" % NS["p"])
        if ph_el is None:
            continue
        xfrm = sp.find(".//{%s}xfrm" % NS["a"])
        off = xfrm.find("{%s}off" % NS["a"]) if xfrm is not None else None
        ext = xfrm.find("{%s}ext" % NS["a"]) if xfrm is not None else None
        cNvPr = sp.find(".//{%s}cNvPr" % NS["p"])
        phs.append({
            "idx": _int_or_none(ph_el.get("idx")),
            "type": ph_el.get("type") or "body",
            "name": cNvPr.get("name") if cNvPr is not None else "",
            "x": _int_or_none(off.get("x")) if off is not None else None,
            "y": _int_or_none(off.get("y")) if off is not None else None,
            "cx": _int_or_none(ext.get("cx")) if ext is not None else None,
            "cy": _int_or_none(ext.get("cy")) if ext is not None else None,
        })
    return phs


def _read_theme(data: bytes) -> dict:
    out = {"major_font": None, "minor_font": None, "colors": {}}
    try:
        root = parse_xml(data)
        for name, tag in [("major_font", "majorFont"), ("minor_font", "minorFont")]:
            for el in root.iter("{%s}%s" % (NS["a"], tag)):
                latin = el.find("{%s}latin" % NS["a"])
                if latin is not None and latin.get("typeface"):
                    out[name] = latin.get("typeface")
                    break
        for el in root.iter("{%s}clrScheme" % NS["a"]):
            for child in el:
                ln = localname(child)
                for srgb in child.iter("{%s}srgbClr" % NS["a"]):
                    if srgb.get("val"):
                        out["colors"][ln] = srgb.get("val")
                    break
    except Exception:
        pass
    return out


def _int_or_none(v):
    try:
        return int(v)
    except (TypeError, ValueError):
        return None


def normalize_target(base_dir: str, target: str) -> str:
    """Resolve a relative relationship target against a part directory."""
    if target.startswith("/"):
        return target.lstrip("/")
    if target.startswith("http"):
        return target
    if base_dir == "":
        return target
    parts = base_dir.split("/") + target.split("/")
    stack = []
    for seg in parts:
        if seg in ("", "."):
            continue
        if seg == "..":
            if stack:
                stack.pop()
            continue
        stack.append(seg)
    return "/".join(stack)


def target_dir(part_name: str) -> str:
    if "/" in part_name:
        return part_name.rsplit("/", 1)[0]
    return ""


# --------------------------------------------------------------------------- #
# XML generation for new slide parts
# --------------------------------------------------------------------------- #
def _decl() -> str:
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'


def _shape_header(nvsp_id: int, name: str, ph_idx: Optional[int], ph_type: str,
                  x: int, y: int, cx: int, cy: int, is_txbox: bool) -> str:
    if is_txbox:
        cnvsp = '<p:cNvSpPr txBox="1"/>'
    else:
        cnvsp = '<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
    if ph_idx is not None:
        ph = '<p:ph type="%s" idx="%d"/>' % (PLACEHOLDER_TYPE.get(ph_type, ph_type), ph_idx)
    else:
        ph = ""
    nvpr = '<p:nvPr>%s</p:nvPr>' % ph
    return ('<p:nvSpPr><p:cNvPr id="%d" name="%s"/>%s%s</p:nvSpPr>'
            % (nvsp_id, xml_escape(name), cnvsp, nvpr))


def _xfrm(x: int, y: int, cx: int, cy: int, rot: Optional[int] = None) -> str:
    rot_attr = ' rot="%d"' % rot if rot is not None else ""
    return (
        '<a:xfrm%s><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm>' % (rot_attr, x, y, cx, cy)
    )


def _solid_fill(hex_color: str) -> str:
    return ('<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % hex_color.lstrip("#").upper())


def _run(text: str, bold: bool = False, italic: bool = False, size_pt: float = 18.0,
         color: Optional[str] = None, font: Optional[str] = None, lang: str = "en-US") -> str:
    attrs = ' lang="%s"' % lang
    if bold:
        attrs += ' b="1"'
    if italic:
        attrs += ' i="1"'
    if size_pt:
        attrs += ' sz="%d"' % pt(size_pt)
    inner = ""
    if color:
        inner += '<a:solidFill><a:srgbClr val="%s"/></a:solidFill>' % color.lstrip("#").upper()
    if font:
        inner += '<a:latin typeface="%s"/><a:ea typeface="%s"/>' % (xml_escape(font), xml_escape(font))
    if inner:
        return '<a:r><a:rPr%s>%s</a:rPr><a:t>%s</a:t></a:r>' % (attrs, inner, xml_escape(text))
    return '<a:r><a:rPr%s/><a:t>%s</a:t></a:r>' % (attrs, xml_escape(text))


def _paragraph(runs_html: str, align: Optional[str] = None, bullet: bool = True,
               level: int = 0, space_before_pt: Optional[float] = None) -> str:
    ppr = '<a:pPr'
    if align:
        ppr += ' algn="%s"' % align
    if space_before_pt is not None:
        ppr += '><a:spcBef><a:spcPts val="%d"/></a:spcBef></a:pPr>' % pt(space_before_pt)
    elif bullet:
        ppr += ' lvl="%d"><a:buFont typeface="Arial" panose="020B0604020202020204"/><a:buChar char="&#8226;"/></a:pPr>' % level
    else:
        ppr += ' lvl="%d"><a:buNone/></a:pPr>' % level
    return '<a:p>%s%s</a:p>' % (ppr, runs_html)


def build_text_body(paras: List[dict], default_size: float = 18.0,
                    default_color: Optional[str] = None, default_font: Optional[str] = None,
                    wrap: bool = True, anchor: str = "t", tag: str = "p:txBody") -> str:
    """paras: list of paragraph dicts.

    Each paragraph: {"runs": [{"t": str, "b": bool, "i": bool, "sz": pt, "color": str,
    "font": str}, ...], "align": str, "bullet": bool, "level": int, "space_before": pt}

    ``tag`` selects the wrapper element: "p:txBody" for autoshapes/placeholders
    and "a:txBody" for DrawingML table cells.
    """
    bodypr = ('<a:bodyPr wrap="%s" anchor="%s" rtlCol="0"/><a:lstStyle/>'
              % ("square" if wrap else "none", anchor))
    out = [bodypr]
    for p in paras:
        runs = p.get("runs") or [{"t": p.get("t", "")}]
        runs_html = ""
        for r in runs:
            runs_html += _run(
                r.get("t", ""),
                bold=bool(r.get("b")),
                italic=bool(r.get("i")),
                size_pt=r.get("sz") or default_size,
                color=r.get("color") or default_color,
                font=r.get("font") or default_font,
            )
        out.append(_paragraph(
            runs_html,
            align=p.get("align"),
            bullet=p.get("bullet", False),
            level=p.get("level", 0),
            space_before_pt=p.get("space_before"),
        ))
    return '<%s>%s</%s>' % (tag, "".join(out), tag)


def build_tx_shape(sp_id: int, name: str, x: int, y: int, cx: int, cy: int,
                   paras: List[dict], size: float = 18.0, color: Optional[str] = None,
                   font: Optional[str] = None, fill: Optional[str] = None,
                   line: Optional[str] = None, anchor: str = "t") -> str:
    spPr = '<p:spPr>%s<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' % _xfrm(x, y, cx, cy)
    if fill:
        spPr += _solid_fill(fill)
    else:
        spPr += '<a:noFill/>'
    if line:
        spPr += '<a:ln w="6350"><a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:ln>' % line.lstrip("#").upper()
    else:
        spPr += "<a:ln/>"
    spPr += "</p:spPr>"
    return (
        "<p:sp>%s%s%s</p:sp>"
        % (_shape_header(sp_id, name, None, "body", x, y, cx, cy, is_txbox=True),
           spPr, build_text_body(paras, default_size=size, default_color=color,
                                 default_font=font, anchor=anchor))
    )


def build_placeholder_shape(sp_id: int, name: str, ph_idx: int, ph_type: str,
                            x: int, y: int, cx: int, cy: int, paras: List[dict],
                            size: float = 18.0, color: Optional[str] = None,
                            font: Optional[str] = None) -> str:
    spPr = '<p:spPr>%s<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln/></p:spPr>' % _xfrm(x, y, cx, cy)
    return (
        "<p:sp>%s%s%s</p:sp>"
        % (_shape_header(sp_id, name, ph_idx, ph_type, x, y, cx, cy, is_txbox=False),
           spPr, build_text_body(paras, default_size=size, default_color=color, default_font=font))
    )


def build_picture(sp_id: int, name: str, rid: str, x: int, y: int, cx: int, cy: int,
                  descr: str = "") -> str:
    return (
        '<p:pic><p:nvPicPr><p:cNvPr id="%d" name="%s" descr="%s"/>'
        '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
        '<p:blipFill><a:blip r:embed="%s"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        '<p:spPr>%s<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
        % (sp_id, xml_escape(name), xml_escape(descr), rid, _xfrm(x, y, cx, cy))
    )


def build_table(sp_id: int, name: str, x: int, y: int, cx: int, cy: int,
                rows: List[List[str]], col_widths: List[int], row_height: int = 400000,
                header_bold: bool = True, font_size: float = 14.0,
                header_fill: str = "D9E2F3", band_fill: str = "F2F2F2",
                color: Optional[str] = None, font: Optional[str] = None) -> str:
    ncols = len(col_widths)
    grid = ""
    for w in col_widths:
        grid += '<a:gridCol w="%d"/>' % w
    tbl_rows = ""
    for ri, row in enumerate(rows):
        cells = ""
        for ci in range(ncols):
            txt = row[ci] if ci < len(row) else ""
            is_hdr = ri == 0 and header_bold
            fill = header_fill if ri == 0 else (band_fill if ri % 2 == 0 else "FFFFFF")
            paras = [{"runs": [{"t": txt, "b": is_hdr, "sz": font_size,
                                "color": color, "font": font}], "bullet": False}]
            txbody = build_text_body(paras, default_size=font_size,
                                     default_color=color, default_font=font,
                                     anchor="ctr", tag="a:txBody")
            tc_pr = ('<a:tcPr marL="91440" marR="91440" marT="45720" marB="45720" anchor="ctr">'
                     '<a:solidFill><a:srgbClr val="%s"/></a:solidFill></a:tcPr>' % fill)
            cells += "<a:tc>%s%s</a:tc>" % (txbody, tc_pr)
        tbl_rows += '<a:tr h="%d">%s</a:tr>' % (row_height, cells)
    tblPr = ('<a:tblPr firstRow="%d" bandRow="%d">'
             '<a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr>'
             % (1 if header_bold else 0, 1))
    grid = '<a:tblGrid>%s</a:tblGrid>' % grid
    pxfrm = '<p:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></p:xfrm>' % (x, y, cx, cy)
    return (
        '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="%d" name="%s"/>'
        '<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
        '%s<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
        '<a:tbl>%s%s%s</a:tbl></a:graphicData></a:graphic></p:graphicFrame>'
        % (sp_id, xml_escape(name), pxfrm, tblPr, grid, tbl_rows)
    )


def build_slide_xml(name: str, sp_tree_children: List[str]) -> bytes:
    return (
        _decl()
        + '<p:sld xmlns:a="%s" xmlns:r="%s" xmlns:p="%s">'
        '<p:cSld name="%s"><p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
        '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '%s</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>'
        % (NS["a"], NS["r"], NS["p"], xml_escape(name), "".join(sp_tree_children))
    ).encode("utf-8")


def build_notes_slide_xml(paragraphs: List[dict]) -> bytes:
    body = build_text_body(paragraphs, default_size=14.0)
    return (
        _decl()
        + '<p:notes xmlns:a="%s" xmlns:r="%s" xmlns:p="%s"><p:cSld><p:spTree>'
        '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
        '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
        '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
        '<p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="8229600" cy="5943600"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>%s</p:sp>'
        '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>'
        % (NS["a"], NS["r"], NS["p"], body)
    ).encode("utf-8")


# --------------------------------------------------------------------------- #
# Presentation edit: register a new slide
# --------------------------------------------------------------------------- #
def register_slide(parts: Dict[str, bytes], slide_part: str, rid: str) -> None:
    """Add the slide to presentation.xml sldIdLst and rels, plus content types."""
    pres = parse_xml(parts["ppt/presentation.xml"])
    sldIdLst = pres.find("{%s}sldIdLst" % NS["p"])
    if sldIdLst is None:
        sldIdLst = etree.SubElement(pres, "{%s}sldIdLst" % NS["p"])
    max_id = 255
    for s in sldIdLst.findall("{%s}sldId" % NS["p"]):
        try:
            max_id = max(max_id, int(s.get("id")))
        except (TypeError, ValueError):
            pass
    new_id = max_id + 1
    sldId = etree.SubElement(sldIdLst, "{%s}sldId" % NS["p"])
    sldId.set("id", str(new_id))
    sldId.set("{%s}id" % NS["r"], rid)
    parts["ppt/presentation.xml"] = serialize_xml(pres)
    # presentation.xml.rels targets are relative to ppt/.
    rel_target = slide_part[len("ppt/"):] if slide_part.startswith("ppt/") else slide_part
    _ensure_rel_type(parts, "ppt/presentation.xml", rid, REL_TYPE["slide"], rel_target)
    add_content_type_override(parts, slide_part, CONTENT_TYPES["slide"])
