# -*- coding: utf-8 -*-
"""Shared helpers for the paper2slides tool chain.

No external dependencies beyond the Python standard library. Font discovery
shells out to ``fc-list`` (the ``font-discovery`` tool in the evaluation
environment) and degrades to a safe built-in fallback when it is absent.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
from typing import Dict, List, Optional, Tuple

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
SKILL_DIR = os.path.dirname(SCRIPT_DIR)

# Fonts known to exist in the evaluation environment (Noto CJK + DejaVu).
_FALLBACK_FONTS = {
    "zh": ["Noto Sans CJK SC", "Noto Serif CJK SC", "WenQuanYi Zen Hei"],
    "latin": ["DejaVu Sans", "Liberation Sans", "Arial"],
}


def load_json(path: str, default=None):
    if not path or not os.path.exists(path):
        return default
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def save_json(path: str, obj) -> str:
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(obj, fh, ensure_ascii=False, indent=2)
    return path


def resolve_path(base: str, *parts: str) -> str:
    """Join a path relative to base; absolute paths are returned unchanged."""
    if os.path.isabs(parts[0]) if parts else False:
        return os.path.join(*parts)
    return os.path.normpath(os.path.join(base, *parts))


def which(tool: str) -> Optional[str]:
    return shutil.which(tool)


def fc_list() -> List[str]:
    """Return sorted unique font family names via fc-list."""
    fc = which("fc-list")
    if not fc:
        return []
    try:
        out = subprocess.run([fc, "--format", "%{family}\n"], capture_output=True,
                             timeout=30).stdout.decode("utf-8", errors="replace")
    except Exception:
        return []
    names = sorted({ln.strip() for ln in out.splitlines() if ln.strip()})
    return names


_FONTS_CACHE: Optional[Dict[str, List[str]]] = None


def _font_map() -> Dict[str, List[str]]:
    global _FONTS_CACHE
    if _FONTS_CACHE is not None:
        return _FONTS_CACHE
    fams = fc_list()
    zh = [f for f in fams if any(k in f for k in ("CJK", "WenQuanYi", "Source Han", "SimSun", "SimHei", "PingFang", "Noto Sans SC", "Noto Serif SC"))]
    latin = [f for f in fams if any(k in f for k in ("DejaVu", "Liberation", "Arial", "Helvetica", "Noto Sans"))]
    _FONTS_CACHE = {"zh": zh, "latin": latin}
    return _FONTS_CACHE


def has_cjk(text: str) -> bool:
    return any("\u4e00" <= ch <= "\u9fff" for ch in text)


def pick_font(text: str, prefer: Optional[str] = None) -> str:
    """Pick a font that renders the text's script (CJK vs Latin)."""
    if prefer:
        fams = fc_list()
        if any(f.lower() == prefer.lower() or prefer.lower() in f.lower() for f in fams):
            return prefer
    fm = _font_map()
    pool = fm["zh"] if has_cjk(text) else fm["latin"]
    for f in pool:
        return f
    # absolute fallback
    return "DejaVu Sans" if not has_cjk(text) else "Noto Sans CJK SC"


def strip_path_prefix(path: str) -> str:
    return path


def text_script_flags(text: str) -> dict:
    return {
        "has_cjk": has_cjk(text),
        "len": len(text),
        "n_units": len(re.findall(r"\d+", text)),
    }
