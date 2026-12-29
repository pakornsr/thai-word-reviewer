"""
Thai + Mixed-Script Visual Width Estimator.

Uses real font `hmtx` advance width tables via fontTools when the referenced
font is installed locally, falling back to a calibrated Thai proportional
em-width model where Thai combining vowels/tone marks consume 0.0 em.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Dict, Optional, Tuple

try:
    from fontTools.ttLib import TTCollection, TTFont
    HAS_FONTTOOLS = True
except ImportError:
    HAS_FONTTOOLS = False

WJ = "\u2060"
ZWSP = "\u200b"
NBSP = "\u00a0"
BOM = "\ufeff"

INVISIBLE_BREAK_CONTROLS = {WJ, ZWSP, BOM}

THAI_COMBINING_MARKS = set(
    "\u0E31"
    "\u0E34\u0E35\u0E36\u0E37\u0E38\u0E39\u0E3A"
    "\u0E47\u0E48\u0E49\u0E4A\u0E4B\u0E4C\u0E4D\u0E4E"
)

_THAI_NARROW = set("เใไาำะๆฯงจขฃชซรลวส")
_THAI_WIDE = set("ฆฌญฎฏฐฑฒณธภฬฤฦฮ")
_LATIN_NARROW = set("ilIjtf1!|.,;:'`()[]{}")
_LATIN_WIDE = set("MWQGO@#%&")


def count_base_chars(text: str) -> int:
    """Count visible horizontal base glyphs (excluding combining marks & zero-width controls)."""
    n = 0
    for ch in text:
        if ch in THAI_COMBINING_MARKS or ch in INVISIBLE_BREAK_CONTROLS:
            continue
        n += 1
    return n


class ThaiWidthEstimator:
    """Measures rendered horizontal width of Thai + mixed strings in points."""

    def __init__(self) -> None:
        self._font_cache: Dict[str, Optional[Tuple[int, Dict[int, int]]]] = {}
        self._system_fonts: Optional[Dict[str, Path]] = None

    def _index_system_fonts(self) -> Dict[str, Path]:
        if self._system_fonts is not None:
            return self._system_fonts
        index: Dict[str, Path] = {}
        font_dirs = [
            Path("/System/Library/Fonts"),
            Path("/System/Library/Fonts/Supplemental"),
            Path("/Library/Fonts"),
            Path.home() / "Library/Fonts",
            Path("/usr/share/fonts"),
            Path("C:/Windows/Fonts"),
        ]
        for d in font_dirs:
            if not d.exists():
                continue
            try:
                for p in d.rglob("*"):
                    if p.suffix.lower() in {".ttf", ".otf", ".ttc"}:
                        key = re.sub(r"[\s_-]+", "", p.stem.lower())
                        index.setdefault(key, p)
            except Exception:
                continue
        self._system_fonts = index
        return index

    def _load_font_metrics(self, font_name: str) -> Optional[Tuple[int, Dict[int, int]]]:
        if not HAS_FONTTOOLS or not font_name:
            return None
        key = re.sub(r"[\s_-]+", "", font_name.lower())
        if key in self._font_cache:
            return self._font_cache[key]

        fonts = self._index_system_fonts()
        path = fonts.get(key)
        if not path:
            for k, p in fonts.items():
                if key in k or k in key:
                    path = p
                    break
        if not path:
            self._font_cache[key] = None
            return None

        try:
            if path.suffix.lower() == ".ttc":
                ttc = TTCollection(str(path))
                tt = ttc.fonts[0]
            else:
                tt = TTFont(str(path), lazy=True)
            upem = int(tt["head"].unitsPerEm)
            cmap = tt.getBestCmap() or {}
            hmtx = tt["hmtx"].metrics
            widths: Dict[int, int] = {}
            for cp, gname in cmap.items():
                if gname in hmtx:
                    widths[cp] = int(hmtx[gname][0])
            self._font_cache[key] = (upem, widths)
            return self._font_cache[key]
        except Exception:
            self._font_cache[key] = None
            return None

    def char_width_em(self, ch: str, font_name: str = "") -> float:
        if ch in THAI_COMBINING_MARKS or ch in INVISIBLE_BREAK_CONTROLS:
            return 0.0
        metrics = self._load_font_metrics(font_name) if font_name else None
        if metrics is not None:
            upem, widths = metrics
            adv = widths.get(ord(ch))
            if adv is not None:
                return adv / upem

        if ch in (" ", NBSP):
            return 0.28
        if "\u0E00" <= ch <= "\u0E7F":
            if ch in _THAI_NARROW:
                return 0.52
            if ch in _THAI_WIDE:
                return 0.72
            return 0.61
        if ch in _LATIN_NARROW:
            return 0.32
        if ch in _LATIN_WIDE:
            return 0.80
        if "A" <= ch <= "Z":
            return 0.68
        if "0" <= ch <= "9":
            return 0.56
        return 0.52

    def measure_pt(
        self, text: str, font_size_pt: float, font_name: str = "", bold: bool = False
    ) -> float:
        bold_factor = 1.05 if bold else 1.0
        total_em = sum(self.char_width_em(ch, font_name) for ch in text)
        return total_em * font_size_pt * bold_factor
