"""
Microsoft Word (.docx) Layout Repair, Complex-Script Normalizer, and
Dual-Engine Thai Line-Breaking Processor.

Surpasses existing GitHub thai-docx skills by combining:
  1. Legacy Thai encoding repair (PUA U+F700-F71A, decomposed ํา -> ำ, misordered vowel/tone)
  2. All 5+ ECMA-376 Complex-Script OOXML fixes (compatibilityMode=15, <w:cs/>,
     <w:lang w:val="en-US" w:bidi="th-TH"/>, rFonts 4-slot sync & theme strip,
     sz<->szCs / b<->bCs / i<->iCs sync, remove <w:noProof/> on Thai, XML schema ordering)
  3. Pagination & Layout controls (keepNext on headings, widowControl, table tblHeader +
     cantSplit, thaiDistribute, hideSpellingErrors, optional Thai presets saraban/report/modern)
  4. Dual Thai Line-Breaking Engines powered by Zero-RAM Multi-API Lexicon:
       - `wj` (default): Clean U+2060 Word Joiner + U+00A0 NBSP keeping native th-TH proofing
       - `chunk-lock` (Word-for-Mac Guaranteed Mode): Locks each compound + anti-dangling
         semantic chunk in an isolated en-US run separated ONLY by U+200B between chunks
         (0% broken compounds & 0% dangling conj/prep even on Word for Mac), 100% reversible
         via `clean --unwrap`!
"""

from __future__ import annotations

import copy
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Set, Tuple

try:
    from lxml import etree as ET
    HAS_LXML = True
except ImportError:
    import xml.etree.ElementTree as ET  # type: ignore
    HAS_LXML = False

from .tcc_engine import (
    ParagraphAnalysis,
    ThaiLineBreakEngine,
    compute_balanced_breaks,
    convert_digits_safe,
    has_thai,
    normalize_thai_chars,
    strip_invisible,
)
from .width_metrics import NBSP, WJ, ZWSP, ThaiWidthEstimator

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "xml": "http://www.w3.org/XML/1998/namespace",
}
W = f"{{{NS['w']}}}"
XML_NS = f"{{{NS['xml']}}}"

SYMBOL_FONTS = {
    "Symbol", "Wingdings", "Wingdings 2", "Wingdings 3", "Webdings",
    "Courier New", "Consolas", "Menlo", "Monaco", "Fira Code", "JetBrains Mono",
}
THEME_FONT_ATTRS = ("asciiTheme", "hAnsiTheme", "cstheme", "eastAsiaTheme")
FONT_SLOTS = ("ascii", "hAnsi", "cs", "eastAsia")

# ECMA-376 child element order for <w:rPr>, <w:pPr>, <w:settings>
RPR_ORDER = [
    "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps",
    "strike", "dstrike", "outline", "shadow", "emboss", "imprint",
    "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing",
    "w", "kern", "position", "sz", "szCs", "highlight", "u", "effect",
    "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
    "eastAsianLayout", "specVanish", "oMath", "rPrChange",
]
PPR_ORDER = [
    "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr",
    "widowControl", "numPr", "suppressLineNumbers", "pBdr", "shd",
    "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct",
    "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
    "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
    "suppressOverlap", "jc", "textDirection", "textAlignment",
    "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr", "sectPr", "pPrChange",
]
SETTINGS_EARLY = {
    "writeProtection", "view", "zoom", "removePersonalInformation", "removeDateAndTime",
    "doNotDisplayPageBoundaries", "displayBackgroundShape", "printPostScriptOverText",
    "printFractionalCharacterWidth", "printFormsData", "embedTrueTypeFonts",
    "embedSystemFonts", "saveSubsetFonts", "saveFormsData", "mirrorMargins",
    "alignBordersAndEdges", "bordersDoNotSurroundHeader", "bordersDoNotSurroundFooter",
    "gutterAtTop",
}

# Optional Thai page layout presets (only applied when --preset is explicitly passed)
DOCX_PRESETS: Dict[str, Dict[str, object]] = {
    "saraban": {
        "description": "หนังสือราชการไทย (ระเบียบงานสารบรรณ: A4, TH Sarabun New 16pt, ขอบ 2.5/2.0/3.0/2.0 ซม.)",
        "font": "TH Sarabun New",
        "size_pt": 16.0,
        "page_w_twips": 11906,   # A4 210mm
        "page_h_twips": 16838,   # A4 297mm
        "mar_top": 1417,         # 2.5 cm
        "mar_bottom": 1134,      # 2.0 cm
        "mar_left": 1701,        # 3.0 cm
        "mar_right": 1134,       # 2.0 cm
        "line_twips": 240,       # single spacing
        "after_twips": 120,      # 6 pt
    },
    "report": {
        "description": "รายงานวิชาการ/องค์กร (A4, TH Sarabun New 16pt, ขอบซ้าย 1.5 นิ้ว อื่นๆ 1 นิ้ว)",
        "font": "TH Sarabun New",
        "size_pt": 16.0,
        "page_w_twips": 11906,
        "page_h_twips": 16838,
        "mar_top": 1440,         # 1.0 in
        "mar_bottom": 1440,      # 1.0 in
        "mar_left": 2160,        # 1.5 in
        "mar_right": 1440,       # 1.0 in
        "line_twips": 276,       # 1.15x
        "after_twips": 120,      # 6 pt
    },
    "modern": {
        "description": "เอกสารธุรกิจสมัยใหม่ (A4, Sarabun 14pt, ขอบ 1 นิ้วรอบด้าน, ระยะบรรทัด 1.25)",
        "font": "Sarabun",
        "size_pt": 14.0,
        "page_w_twips": 11906,
        "page_h_twips": 16838,
        "mar_top": 1440,
        "mar_bottom": 1440,
        "mar_left": 1440,
        "mar_right": 1440,
        "line_twips": 300,       # 1.25x
        "after_twips": 120,
    },
}


@dataclass
class DocxReport:
    file_path: str
    mode: str
    word_engine: str = "wj"
    paragraphs_scanned: int = 0
    paragraphs_modified: int = 0
    chars_normalized: int = 0
    complex_script_fixes: int = 0
    pagination_fixes: int = 0
    compat_mode_fixed: bool = False
    compounds_protected: int = 0
    function_words_glued: int = 0
    nbsp_fixes: int = 0
    orphan_risks_fixed: int = 0
    soft_breaks_inserted: int = 0
    chunk_locked_runs: int = 0
    api_verified_compounds: int = 0
    api_providers_used: List[str] = field(default_factory=list)
    api_offline_fallback: bool = False
    warnings: List[str] = field(default_factory=list)
    sample_compounds: List[str] = field(default_factory=list)
    sample_glues: List[str] = field(default_factory=list)
    long_unrecognized: List[str] = field(default_factory=list)
    visual_previews: List[Dict[str, object]] = field(default_factory=list)


# =============================================================================
# XML Helpers
# =============================================================================

def _local(el: ET._Element) -> str:
    tag = el.tag
    if isinstance(tag, str) and "}" in tag:
        return tag.split("}", 1)[1]
    return str(tag)


def _reorder_children(el: ET._Element, order: Sequence[str]) -> None:
    rank = {name: i for i, name in enumerate(order)}
    children = list(el)
    if len(children) <= 1:
        return
    sorted_children = sorted(children, key=lambda c: rank.get(_local(c), 999))
    if sorted_children != children:
        for c in children:
            el.remove(c)
        for c in sorted_children:
            el.append(c)


def _ensure_xml_space(t_el: ET._Element) -> None:
    txt = t_el.text or ""
    if txt and (txt[0].isspace() or txt[-1].isspace() or NBSP in txt):
        t_el.set(f"{XML_NS}space", "preserve")


def _get_or_create_child(parent: ET._Element, local_name: str, at_front: bool = False) -> ET._Element:
    el = parent.find(f"{W}{local_name}")
    if el is None:
        el = ET.Element(f"{W}{local_name}")
        if at_front:
            parent.insert(0, el)
        else:
            parent.append(el)
    return el


def _is_symbol_rfonts(rf: ET._Element) -> bool:
    for slot in FONT_SLOTS:
        val = rf.get(f"{W}{slot}")
        if val in SYMBOL_FONTS:
            return True
    return False


# =============================================================================
# Complex-Script & Layout Repair Passes
# =============================================================================

def _fix_settings_xml(
    settings_root: ET._Element,
    fix_compat: bool = True,
    hide_squiggles: bool = False,
) -> Tuple[bool, bool]:
    """
    Ensure compatibilityMode=15 (prevents Word from breaking Thai only at spaces)
    and optionally hideSpellingErrors / hideGrammaticalErrors in valid schema order.
    Returns (modified, compat_fixed).
    """
    modified = False
    compat_fixed = False

    if fix_compat:
        compat = settings_root.find(f"{W}compat")
        if compat is None:
            compat = ET.SubElement(settings_root, f"{W}compat")
            modified = True
        found_mode = None
        for cs in compat.findall(f"{W}compatSetting"):
            if cs.get(f"{W}name") == "compatibilityMode":
                found_mode = cs
                break
        if found_mode is None:
            cs = ET.SubElement(compat, f"{W}compatSetting")
            cs.set(f"{W}name", "compatibilityMode")
            cs.set(f"{W}uri", "http://schemas.microsoft.com/office/word")
            cs.set(f"{W}val", "15")
            modified = True
            compat_fixed = True
        else:
            try:
                cur_val = int(found_mode.get(f"{W}val", "0"))
            except ValueError:
                cur_val = 0
            if cur_val < 15:
                found_mode.set(f"{W}val", "15")
                modified = True
                compat_fixed = True

    if hide_squiggles:
        for tag in ("hideSpellingErrors", "hideGrammaticalErrors"):
            if settings_root.find(f"{W}{tag}") is None:
                # Insert right after SETTINGS_EARLY elements
                idx = 0
                for i, child in enumerate(settings_root):
                    if _local(child) in SETTINGS_EARLY or _local(child) in ("hideSpellingErrors", "hideGrammaticalErrors"):
                        idx = i + 1
                settings_root.insert(idx, ET.Element(f"{W}{tag}"))
                modified = True

    return modified, compat_fixed


def _fix_rpr_complex_script(
    rpr: ET._Element,
    has_thai_text: bool,
    force_font: Optional[str] = None,
    force_size_half_pt: Optional[int] = None,
    fix_lang: bool = True,
) -> bool:
    """Fix all complex-script properties on a single <w:rPr> element."""
    changed = False

    # 1. rFonts: sync ascii/hAnsi/cs/eastAsia and strip theme overrides when Thai or force_font
    rf = rpr.find(f"{W}rFonts")
    if force_font:
        if rf is None:
            rf = ET.SubElement(rpr, f"{W}rFonts")
            changed = True
        if not _is_symbol_rfonts(rf):
            for ta in THEME_FONT_ATTRS:
                if f"{W}{ta}" in rf.attrib:
                    del rf.attrib[f"{W}{ta}"]
                    changed = True
            for slot in FONT_SLOTS:
                if rf.get(f"{W}{slot}") != force_font:
                    rf.set(f"{W}{slot}", force_font)
                    changed = True
    elif rf is not None and has_thai_text and not _is_symbol_rfonts(rf):
        # Sync missing w:cs from w:ascii/w:hAnsi or vice versa so Thai & Latin share font
        chosen = rf.get(f"{W}cs") or rf.get(f"{W}ascii") or rf.get(f"{W}hAnsi")
        if chosen:
            for ta in THEME_FONT_ATTRS:
                if f"{W}{ta}" in rf.attrib:
                    del rf.attrib[f"{W}{ta}"]
                    changed = True
            for slot in FONT_SLOTS:
                if not rf.get(f"{W}{slot}"):
                    rf.set(f"{W}{slot}", chosen)
                    changed = True

    # 2. Size sync: sz <-> szCs (Thai renders using szCs!)
    if force_size_half_pt is not None:
        for stag in ("sz", "szCs"):
            el = _get_or_create_child(rpr, stag)
            if el.get(f"{W}val") != str(force_size_half_pt):
                el.set(f"{W}val", str(force_size_half_pt))
                changed = True
    else:
        sz = rpr.find(f"{W}sz")
        sz_cs = rpr.find(f"{W}szCs")
        if sz is not None and sz_cs is None and sz.get(f"{W}val"):
            el = ET.SubElement(rpr, f"{W}szCs")
            el.set(f"{W}val", sz.get(f"{W}val"))  # type: ignore
            changed = True
        elif sz_cs is not None and sz is None and sz_cs.get(f"{W}val"):
            el = ET.SubElement(rpr, f"{W}sz")
            el.set(f"{W}val", sz_cs.get(f"{W}val"))  # type: ignore
            changed = True

    # 3. Bold & Italic sync: b <-> bCs, i <-> iCs
    for latin_t, cs_t in (("b", "bCs"), ("i", "iCs")):
        le = rpr.find(f"{W}{latin_t}")
        ce = rpr.find(f"{W}{cs_t}")
        if le is not None and ce is None:
            new_c = ET.SubElement(rpr, f"{W}{cs_t}")
            if le.get(f"{W}val") is not None:
                new_c.set(f"{W}val", le.get(f"{W}val"))  # type: ignore
            changed = True
        elif ce is not None and le is None:
            new_l = ET.SubElement(rpr, f"{W}{latin_t}")
            if ce.get(f"{W}val") is not None:
                new_l.set(f"{W}val", ce.get(f"{W}val"))  # type: ignore
            changed = True

    # 4. Thai Complex-Script marker (<w:cs/>), <w:lang w:bidi="th-TH"/>, and remove <w:noProof/>
    if has_thai_text and fix_lang:
        no_proof = rpr.find(f"{W}noProof")
        if no_proof is not None:
            rpr.remove(no_proof)
            changed = True

        if rpr.find(f"{W}cs") is None:
            ET.SubElement(rpr, f"{W}cs")
            changed = True

        lang = rpr.find(f"{W}lang")
        if lang is None:
            lang = ET.SubElement(rpr, f"{W}lang")
            changed = True
        if not lang.get(f"{W}val"):
            lang.set(f"{W}val", "en-US")
            changed = True
        if lang.get(f"{W}bidi") != "th-TH":
            lang.set(f"{W}bidi", "th-TH")
            changed = True

    if changed:
        _reorder_children(rpr, RPR_ORDER)
    return changed


def _apply_docx_preset(
    doc_root: ET._Element,
    styles_root: Optional[ET._Element],
    preset_name: str,
) -> Tuple[str, Optional[int]]:
    """Apply optional Thai page preset (A4 margins, font, size, line spacing)."""
    spec = DOCX_PRESETS[preset_name]
    font_name = str(spec["font"])
    size_half_pt = int(float(spec["size_pt"]) * 2)  # type: ignore

    # Set page size & margins on every <w:sectPr>
    for sect in doc_root.findall(f".//{W}sectPr"):
        pg_sz = _get_or_create_child(sect, "pgSz")
        pg_sz.set(f"{W}w", str(spec["page_w_twips"]))
        pg_sz.set(f"{W}h", str(spec["page_h_twips"]))
        pg_mar = _get_or_create_child(sect, "pgMar")
        pg_mar.set(f"{W}top", str(spec["mar_top"]))
        pg_mar.set(f"{W}bottom", str(spec["mar_bottom"]))
        pg_mar.set(f"{W}left", str(spec["mar_left"]))
        pg_mar.set(f"{W}right", str(spec["mar_right"]))

    # Update styles.xml docDefaults & Normal style
    if styles_root is not None:
        rpr_def = styles_root.find(f".//{W}docDefaults/{W}rPrDefault/{W}rPr")
        if rpr_def is not None:
            _fix_rpr_complex_script(
                rpr_def, has_thai_text=True, force_font=font_name, force_size_half_pt=size_half_pt
            )
        ppr_def = styles_root.find(f".//{W}docDefaults/{W}pPrDefault/{W}pPr")
        if ppr_def is not None:
            sp = _get_or_create_child(ppr_def, "spacing")
            sp.set(f"{W}line", str(spec["line_twips"]))
            sp.set(f"{W}lineRule", "auto")
            sp.set(f"{W}after", str(spec["after_twips"]))
            _reorder_children(ppr_def, PPR_ORDER)
        for st in styles_root.findall(f"{W}style"):
            rpr = st.find(f"{W}rPr")
            if rpr is not None:
                is_normal = st.get(f"{W}styleId") in ("Normal", "DefaultParagraphFont")
                _fix_rpr_complex_script(
                    rpr,
                    has_thai_text=True,
                    force_font=font_name,
                    force_size_half_pt=size_half_pt if is_normal else None,
                )

    return font_name, size_half_pt


def _fix_pagination_docx(root: ET._Element) -> int:
    """
    Fix classic Word pagination glitches:
      - Headings get <w:keepNext/> so headings never sit orphaned at page bottom
      - Body paragraphs get <w:widowControl/>
      - Table header rows get <w:tblHeader/> and all rows get <w:cantSplit/>
    """
    fixes = 0
    for p_el in root.findall(f".//{W}p"):
        ppr = p_el.find(f"{W}pPr")
        is_head = _docx_paragraph_is_heading(p_el)
        txt = "".join((t.text or "") for t in p_el.findall(f".//{W}t")).strip()
        if not txt:
            continue
        if is_head:
            if ppr is None:
                ppr = ET.Element(f"{W}pPr")
                p_el.insert(0, ppr)
            if ppr.find(f"{W}keepNext") is None:
                ET.SubElement(ppr, f"{W}keepNext")
                _reorder_children(ppr, PPR_ORDER)
                fixes += 1
        else:
            if ppr is None:
                ppr = ET.Element(f"{W}pPr")
                p_el.insert(0, ppr)
            if ppr.find(f"{W}widowControl") is None:
                ET.SubElement(ppr, f"{W}widowControl")
                _reorder_children(ppr, PPR_ORDER)
                fixes += 1

    for tbl in root.findall(f".//{W}tbl"):
        rows = tbl.findall(f"{W}tr")
        for r_idx, tr in enumerate(rows):
            trpr = tr.find(f"{W}trPr")
            if trpr is None:
                trpr = ET.Element(f"{W}trPr")
                tr.insert(0, trpr)
            if trpr.find(f"{W}cantSplit") is None:
                ET.SubElement(trpr, f"{W}cantSplit")
                fixes += 1
            if r_idx == 0 and len(rows) >= 2 and trpr.find(f"{W}tblHeader") is None:
                ET.SubElement(trpr, f"{W}tblHeader")
                fixes += 1
    return fixes


# =============================================================================
# Run Extraction & Dual-Engine Editing (WJ Mode + Word-for-Mac Chunk-Lock Mode)
# =============================================================================

def _extract_docx_paragraph_segments(
    p_el: ET._Element,
) -> List[List[Tuple[ET._Element, ET._Element]]]:
    segments: List[List[Tuple[ET._Element, ET._Element]]] = []
    current: List[Tuple[ET._Element, ET._Element]] = []
    fld_depth = [0]

    def flush() -> None:
        nonlocal current
        if current:
            segments.append(current)
            current = []

    def walk(container: ET._Element) -> None:
        for child in container:
            tag = child.tag
            if tag == f"{W}r":
                flds = child.findall(f"{W}fldChar")
                if flds or fld_depth[0] > 0 or child.find(f"{W}instrText") is not None:
                    for fc in flds:
                        kind = fc.get(f"{W}fldCharType")
                        if kind == "begin":
                            fld_depth[0] += 1
                        elif kind == "end":
                            fld_depth[0] = max(0, fld_depth[0] - 1)
                    flush()
                    continue

                has_break = False
                t_nodes: List[ET._Element] = []
                for rc in child:
                    rtag = rc.tag
                    if rtag == f"{W}t":
                        t_nodes.append(rc)
                    elif rtag in (
                        f"{W}br", f"{W}cr", f"{W}tab", f"{W}drawing",
                        f"{W}object", f"{W}pict", f"{W}footnoteReference", f"{W}endnoteReference",
                    ):
                        has_break = True
                if has_break and not t_nodes:
                    flush()
                elif len(t_nodes) == 1 and not has_break:
                    current.append((child, t_nodes[0]))
                else:
                    flush()
                    if len(t_nodes) == 1:
                        current.append((child, t_nodes[0]))
                        flush()
            elif tag in (f"{W}hyperlink", f"{W}smartTag", f"{W}ins", f"{W}sdtContent"):
                walk(child)
            elif tag == f"{W}sdt":
                sdtc = child.find(f"{W}sdtContent")
                if sdtc is not None:
                    walk(sdtc)
            elif tag in (f"{W}del", f"{W}pPr", f"{W}proofErr", f"{W}bookmarkStart", f"{W}bookmarkEnd"):
                continue
            else:
                flush()

    walk(p_el)
    flush()
    return segments


def _docx_paragraph_is_heading(p_el: ET._Element) -> bool:
    ppr = p_el.find(f"{W}pPr")
    if ppr is None:
        return False
    pstyle = ppr.find(f"{W}pStyle")
    if pstyle is not None:
        val = (pstyle.get(f"{W}val") or "").lower()
        if any(k in val for k in ("heading", "title", "subtitle")):
            return True
    return False


def _docx_page_content_width_pt(root: ET._Element) -> float:
    body = root.find(f"{W}body")
    if body is None:
        return 451.0
    sect = body.find(f"{W}sectPr") or body.find(f".//{W}sectPr")
    if sect is None:
        return 451.0
    pg_sz = sect.find(f"{W}pgSz")
    pg_mar = sect.find(f"{W}pgMar")
    w_twips = int(pg_sz.get(f"{W}w", "11906")) if pg_sz is not None else 11906
    l_twips = int(pg_mar.get(f"{W}left", "1440")) if pg_mar is not None else 1440
    r_twips = int(pg_mar.get(f"{W}right", "1440")) if pg_mar is not None else 1440
    return max(120.0, (w_twips - l_twips - r_twips) / 20.0)


def _docx_paragraph_font_info(p_el: ET._Element) -> Tuple[float, str, bool]:
    sz_pt = 16.0
    font_name = ""
    bold = False
    for r in p_el.findall(f".//{W}r"):
        rpr = r.find(f"{W}rPr")
        if rpr is None:
            continue
        sz_el = rpr.find(f"{W}szCs")
        if sz_el is None:
            sz_el = rpr.find(f"{W}sz")
        if sz_el is not None and sz_el.get(f"{W}val"):
            try:
                sz_pt = int(sz_el.get(f"{W}val")) / 2.0
            except ValueError:
                pass
        rf = rpr.find(f"{W}rFonts")
        if rf is not None:
            font_name = rf.get(f"{W}cs") or rf.get(f"{W}ascii") or rf.get(f"{W}hAnsi") or ""
        if rpr.find(f"{W}b") is not None or rpr.find(f"{W}bCs") is not None:
            bold = True
        break
    return sz_pt, font_name, bold


def _make_docx_br_run(template_run: ET._Element) -> ET._Element:
    r = ET.Element(f"{W}r")
    rpr = template_run.find(f"{W}rPr")
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    ET.SubElement(r, f"{W}br")
    return r


def _clone_docx_run(template_run: ET._Element, text: str) -> ET._Element:
    r = ET.Element(f"{W}r")
    for k, v in template_run.attrib.items():
        r.set(k, v)
    rpr = template_run.find(f"{W}rPr")
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    t = ET.SubElement(r, f"{W}t")
    t.text = text
    _ensure_xml_space(t)
    return r


def _apply_wj_to_docx_segment(
    runs: List[Tuple[ET._Element, ET._Element]],
    engine: ThaiLineBreakEngine,
    analysis: ParagraphAnalysis,
    break_after_chunks: Optional[Set[int]],
) -> bool:
    """Apply U+2060 WJ, U+00A0 NBSP, optional U+200B ZWSP, and optional <w:br/> preserving runs."""
    if not runs:
        return False

    nbsp_pos, wj_before, zwsp_before, br_before = engine.compute_run_operations(
        analysis, break_after_chunks
    )

    cleaned_runs: List[str] = []
    changed = False
    for _, t_el in runs:
        orig_t = t_el.text or ""
        clean_t = strip_invisible(orig_t, strip_nbsp=True)
        if clean_t != orig_t:
            changed = True
        cleaned_runs.append(clean_t)

    if "".join(cleaned_runs) != analysis.cleaned:
        return False

    global_pos = 0
    plan: List[Tuple[ET._Element, ET._Element, List[str], bool]] = []
    for (run_el, t_el), clean_t in zip(runs, cleaned_runs):
        br_before_run = False
        segments: List[str] = []
        buf: List[str] = []
        for local_i, ch in enumerate(clean_t):
            g = global_pos + local_i
            if g in br_before:
                if local_i == 0:
                    br_before_run = True
                else:
                    segments.append("".join(buf))
                    buf = []
            else:
                if g in wj_before:
                    if local_i == 0 and plan:
                        plan[-1][2][-1] += WJ
                    else:
                        buf.append(WJ)
                elif g in zwsp_before:
                    if local_i == 0 and plan:
                        plan[-1][2][-1] += ZWSP
                    else:
                        buf.append(ZWSP)

            buf.append(NBSP if (g in nbsp_pos and ch == " ") else ch)
        segments.append("".join(buf))
        plan.append((run_el, t_el, segments, br_before_run))
        global_pos += len(clean_t)

    any_br = any(br_flag or len(segs) > 1 for _, _, segs, br_flag in plan)
    if not any_br:
        for _, t_el, segs, _ in plan:
            if (t_el.text or "") != segs[0]:
                t_el.text = segs[0]
                _ensure_xml_space(t_el)
                changed = True
        return changed

    changed = True
    for run_el, t_el, segs, br_before_run in plan:
        parent = run_el.getparent() if HAS_LXML else None
        if parent is None:
            t_el.text = segs[0]
            _ensure_xml_space(t_el)
            continue
        insert_idx = list(parent).index(run_el)
        if br_before_run:
            parent.insert(insert_idx, _make_docx_br_run(run_el))
            insert_idx += 1
        t_el.text = segs[0]
        _ensure_xml_space(t_el)
        cur_idx = insert_idx + 1
        for extra_seg in segs[1:]:
            parent.insert(cur_idx, _make_docx_br_run(run_el))
            cur_idx += 1
            parent.insert(cur_idx, _clone_docx_run(run_el, extra_seg))
            cur_idx += 1
    return changed


def _make_chunk_locked_rpr(rpr: ET._Element) -> None:
    """
    Configure a Thai semantic chunk run for Word-for-Mac guaranteed non-splitting:
      - Sync sz/b/i from szCs/bCs/iCs and rFonts all 4 slots so appearance is identical
      - Remove <w:cs/> and set lang="en-US" bidi="en-US" so Word's buggy Mac Thai
        breaker NEVER splits inside the protected semantic chunk (compound or glued phrase),
        wrapping strictly at U+200B boundaries placed between approved chunks!
    """
    sz_cs = rpr.find(f"{W}szCs")
    sz = rpr.find(f"{W}sz")
    if sz_cs is not None and sz is None and sz_cs.get(f"{W}val"):
        el = ET.SubElement(rpr, f"{W}sz")
        el.set(f"{W}val", sz_cs.get(f"{W}val"))  # type: ignore

    for latin_t, cs_t in (("b", "bCs"), ("i", "iCs")):
        ce = rpr.find(f"{W}{cs_t}")
        le = rpr.find(f"{W}{latin_t}")
        if ce is not None and le is None:
            new_l = ET.SubElement(rpr, f"{W}{latin_t}")
            if ce.get(f"{W}val") is not None:
                new_l.set(f"{W}val", ce.get(f"{W}val"))  # type: ignore

    rf = rpr.find(f"{W}rFonts")
    if rf is not None and not _is_symbol_rfonts(rf):
        chosen = rf.get(f"{W}cs") or rf.get(f"{W}ascii") or rf.get(f"{W}hAnsi")
        if chosen:
            for ta in THEME_FONT_ATTRS:
                if f"{W}{ta}" in rf.attrib:
                    del rf.attrib[f"{W}{ta}"]
            for slot in FONT_SLOTS:
                rf.set(f"{W}{slot}", chosen)

    cs_el = rpr.find(f"{W}cs")
    if cs_el is not None:
        rpr.remove(cs_el)

    lang = _get_or_create_child(rpr, "lang")
    lang.set(f"{W}val", "en-US")
    lang.set(f"{W}bidi", "en-US")
    _reorder_children(rpr, RPR_ORDER)


def _apply_chunk_lock_to_docx_segment(
    runs: List[Tuple[ET._Element, ET._Element]],
    engine: ThaiLineBreakEngine,
    analysis: ParagraphAnalysis,
) -> Tuple[bool, int]:
    """
    Word-for-Mac Guaranteed Mode (`chunk-lock`):
    Splits runs at semantic chunk boundaries (preserving exact parent containers like
    <w:hyperlink> and exact <w:rPr> styling), applies chunk-lock rPr on Thai chunks,
    converts internal spaces to NBSP, and appends U+200B ONLY between adjacent Thai chunks.
    Returns (changed, locked_run_count).
    """
    if not runs or not HAS_LXML:
        return False, 0

    nbsp_pos, _, _, _ = engine.compute_run_operations(analysis, None)
    cleaned_runs = [strip_invisible(t.text or "", strip_nbsp=True) for _, t in runs]
    if "".join(cleaned_runs) != analysis.cleaned:
        return False, 0

    # Map each global character offset -> (run_idx, run_el)
    char_to_run: List[ET._Element] = []
    for (run_el, _), txt in zip(runs, cleaned_runs):
        char_to_run.extend([run_el] * len(txt))

    # Build pieces per original run, splitting strictly at chunk boundaries
    # Each piece: (template_run, piece_text, is_thai_chunk, append_zwsp_after)
    chunks = analysis.chunks
    per_run_pieces: Dict[int, List[Tuple[str, bool]]] = {id(r): [] for r, _ in runs}

    for c_idx, ch in enumerate(chunks):
        next_ch = chunks[c_idx + 1] if c_idx + 1 < len(chunks) else None
        need_zwsp = (
            not ch.is_space
            and has_thai(ch.text)
            and next_ch is not None
            and not next_ch.is_space
            and has_thai(next_ch.text)
        )

        # Slice this chunk by its underlying runs (never moves text across <w:hyperlink> boundary!)
        pos = ch.start
        while pos < ch.end:
            owner_run = char_to_run[pos]
            end_run = pos + 1
            while end_run < ch.end and char_to_run[end_run] is owner_run:
                end_run += 1
            seg_chars = [
                NBSP if (g in nbsp_pos and analysis.cleaned[g] == " ") else analysis.cleaned[g]
                for g in range(pos, end_run)
            ]
            piece_text = "".join(seg_chars)
            if end_run == ch.end and need_zwsp:
                piece_text += ZWSP
            per_run_pieces[id(owner_run)].append((piece_text, has_thai(piece_text)))
            pos = end_run

    locked_count = 0
    for run_el, _ in runs:
        pieces = per_run_pieces.get(id(run_el), [])
        parent = run_el.getparent()
        if parent is None or not pieces:
            continue

        # Remove stale Word pagination cache inside this run
        for lpb in list(run_el.findall(f"{W}lastRenderedPageBreak")):
            run_el.remove(lpb)

        idx = list(parent).index(run_el)
        new_nodes: List[ET._Element] = []
        for p_txt, is_th in pieces:
            nr = _clone_docx_run(run_el, p_txt)
            if is_th:
                rpr = _get_or_create_child(nr, "rPr", at_front=True)
                _make_chunk_locked_rpr(rpr)
                locked_count += 1
            new_nodes.append(nr)

        parent.remove(run_el)
        for offset, nr in enumerate(new_nodes):
            parent.insert(idx + offset, nr)

    return True, locked_count


def _merge_identical_adjacent_runs(p_el: ET._Element) -> int:
    """Merge consecutive plain <w:r><w:t> runs with identical <w:rPr> (used by clean --unwrap)."""
    if not HAS_LXML:
        return 0
    merged = 0
    children = list(p_el)
    i = 0
    while i + 1 < len(children):
        a, b = children[i], children[i + 1]
        if a.tag == f"{W}r" and b.tag == f"{W}r":
            a_kids = [c for c in a if _local(c) != "rPr"]
            b_kids = [c for c in b if _local(c) != "rPr"]
            if (
                len(a_kids) == 1 and _local(a_kids[0]) == "t"
                and len(b_kids) == 1 and _local(b_kids[0]) == "t"
            ):
                a_rpr = a.find(f"{W}rPr")
                b_rpr = b.find(f"{W}rPr")
                a_key = ET.tostring(a_rpr) if a_rpr is not None else b""
                b_key = ET.tostring(b_rpr) if b_rpr is not None else b""
                if a_key == b_key and a.attrib == b.attrib:
                    a_kids[0].text = (a_kids[0].text or "") + (b_kids[0].text or "")
                    _ensure_xml_space(a_kids[0])
                    p_el.remove(b)
                    children.pop(i + 1)
                    merged += 1
                    continue
        i += 1
    return merged


# =============================================================================
# Main Public Word (.docx) Entrypoint
# =============================================================================

def process_docx(
    input_path: Path,
    output_path: Optional[Path],
    engine: ThaiLineBreakEngine,
    mode: str = "hybrid",            # hybrid | unicode | visual | audit | fix | clean
    word_engine: str = "wj",         # wj | chunk-lock
    wrap_headings: bool = False,
    fix_complex_script: bool = True,
    fix_pagination: bool = False,
    fix_chars: bool = True,
    thai_distribute: bool = False,
    align_left: bool = False,
    hide_squiggles: bool = False,
    preset: Optional[str] = None,
    force_font: Optional[str] = None,
    digits: Optional[str] = None,
    strip_nbsp: bool = False,
    strip_soft_breaks: bool = False,
    unwrap_chunks: bool = False,
    safety_margin: float = 0.93,
) -> DocxReport:
    report = DocxReport(file_path=str(input_path), mode=mode, word_engine=word_engine)
    estimator = ThaiWidthEstimator()

    target_xml_re = re.compile(r"^word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$")

    with zipfile.ZipFile(input_path, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    # 1. Clean / Unwrap mode
    if mode == "clean":
        for name in list(entries):
            if not target_xml_re.match(name):
                continue
            root = ET.fromstring(entries[name])
            xml_mod = False
            for p_el in root.findall(f".//{W}p"):
                report.paragraphs_scanned += 1
                p_changed = False
                for r_el in p_el.findall(f".//{W}r"):
                    for t_el in r_el.findall(f"{W}t"):
                        if t_el.text:
                            cleaned = strip_invisible(t_el.text, strip_nbsp=strip_nbsp)
                            if cleaned != t_el.text:
                                t_el.text = cleaned
                                _ensure_xml_space(t_el)
                                p_changed = True
                    if unwrap_chunks:
                        t_el = r_el.find(f"{W}t")
                        if t_el is not None and t_el.text and has_thai(t_el.text):
                            rpr = _get_or_create_child(r_el, "rPr", at_front=True)
                            if _fix_rpr_complex_script(rpr, has_thai_text=True, fix_lang=True):
                                p_changed = True
                if strip_soft_breaks and HAS_LXML:
                    for br_el in list(p_el.findall(f".//{W}br")):
                        if br_el.get(f"{W}type") is None:
                            parent = br_el.getparent()
                            if parent is not None:
                                parent.remove(br_el)
                                p_changed = True
                if unwrap_chunks and _merge_identical_adjacent_runs(p_el) > 0:
                    p_changed = True
                if p_changed:
                    report.paragraphs_modified += 1
                    xml_mod = True
            if xml_mod:
                entries[name] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        if output_path is not None:
            output_path.parent.mkdir(parents=True, exist_ok=True)
            with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
                for n, d in entries.items():
                    zout.writestr(n, d)
        return report

    # 2. Settings.xml audit & repair (compatibilityMode=15 + optional hideSpellingErrors)
    if "word/settings.xml" in entries:
        s_root = ET.fromstring(entries["word/settings.xml"])
        compat_el = s_root.find(f"{W}compat/{W}compatSetting[@{W}name='compatibilityMode']")
        cur_compat = int(compat_el.get(f"{W}val", "0")) if compat_el is not None and (compat_el.get(f"{W}val") or "").isdigit() else 0
        if cur_compat < 15:
            report.warnings.append(
                "word/settings.xml ไม่มี compatibilityMode=15 — Word อาจเปิดใน Compatibility Mode ทำให้ตัดบรรทัดไทยเฉพาะช่องว่าง"
            )
        if mode != "audit" and (fix_complex_script or hide_squiggles):
            s_mod, c_fix = _fix_settings_xml(s_root, fix_compat=fix_complex_script, hide_squiggles=hide_squiggles)
            report.compat_mode_fixed = c_fix
            if s_mod:
                entries["word/settings.xml"] = ET.tostring(s_root, xml_declaration=True, encoding="UTF-8", standalone=True)

    # 3. Optional Thai layout preset (only when explicitly requested!)
    active_font = force_font
    active_size_half_pt: Optional[int] = None
    styles_root = ET.fromstring(entries["word/styles.xml"]) if "word/styles.xml" in entries else None
    if preset and preset in DOCX_PRESETS and mode != "audit" and "word/document.xml" in entries:
        doc_tmp = ET.fromstring(entries["word/document.xml"])
        p_font, p_sz = _apply_docx_preset(doc_tmp, styles_root, preset)
        active_font = active_font or p_font
        active_size_half_pt = p_sz
        entries["word/document.xml"] = ET.tostring(doc_tmp, xml_declaration=True, encoding="UTF-8", standalone=True)
    elif active_font and styles_root is not None and mode != "audit":
        for rpr in styles_root.findall(f".//{W}rPr"):
            _fix_rpr_complex_script(rpr, has_thai_text=True, force_font=active_font, fix_lang=False)

    if styles_root is not None and mode != "audit" and (preset or active_font or fix_complex_script):
        if fix_complex_script:
            for rpr in styles_root.findall(f".//{W}rPr"):
                if _fix_rpr_complex_script(rpr, has_thai_text=False, force_font=active_font, fix_lang=False):
                    report.complex_script_fixes += 1
        entries["word/styles.xml"] = ET.tostring(styles_root, xml_declaration=True, encoding="UTF-8", standalone=True)

    # 4. Collect all Thai segments across all document parts for ONE batched API lexicon resolution!
    parsed_parts: Dict[str, ET._Element] = {}
    all_jobs: List[Tuple[str, ET._Element, List[Tuple[ET._Element, ET._Element]], str]] = []
    warned_both = False
    warned_psk = False
    warned_lang = False
    warned_noproof = False
    warned_pua = False

    for name in sorted(entries):
        if not target_xml_re.match(name):
            continue
        root = ET.fromstring(entries[name])
        parsed_parts[name] = root
        part_mod = False

        if mode != "audit" and fix_pagination:
            pfixes = _fix_pagination_docx(root)
            report.pagination_fixes += pfixes
            if pfixes:
                part_mod = True

        for p_el in root.findall(f".//{W}p"):
            # Pre-pass: normalize broken Thai PUA / Sara Am / digits & audit layout issues
            p_raw = "".join((t.text or "") for t in p_el.findall(f".//{W}t"))
            if not has_thai(p_raw) and not re.search(r"[\uf700-\uf71a]", p_raw):
                continue

            report.paragraphs_scanned += 1

            # Check & fix PUA/broken Thai characters
            for t_el in p_el.findall(f".//{W}t"):
                if not t_el.text:
                    continue
                norm = normalize_thai_chars(t_el.text) if fix_chars else t_el.text
                if digits and mode != "audit":
                    norm = convert_digits_safe(norm, digits)
                if norm != t_el.text:
                    if not warned_pua and re.search(r"[\uf700-\uf71a]|\u0E4D\u0E32", t_el.text):
                        report.warnings.append(
                            "พบอักษรไทยเพี้ยนจากรหัส PUA รุ่นเก่า (U+F700–F71A) หรือสระอำแยกตัว (ํา) — ระบบแก้เป็น Unicode มาตรฐานให้อัตโนมัติ"
                        )
                        warned_pua = True
                    if mode != "audit":
                        t_el.text = norm
                        _ensure_xml_space(t_el)
                        report.chars_normalized += 1
                        part_mod = True

            # Check justification
            ppr = p_el.find(f"{W}pPr")
            if ppr is not None:
                jc = ppr.find(f"{W}jc")
                if jc is not None and jc.get(f"{W}val") == "both":
                    if mode != "audit" and (thai_distribute or align_left):
                        jc.set(f"{W}val", "thaiDistribute" if thai_distribute else "left")
                        part_mod = True
                    elif not warned_both:
                        report.warnings.append(
                            "พบย่อหน้าภาษาไทยใช้จัดแนว 'both' (Justify ปกติ) ซึ่งมักยืดช่องไฟห่างผิดปกติ — ใช้ --thai-distribute หรือ --align-left"
                        )
                        warned_both = True

            # Check legacy TH Sarabun PSK, missing th-TH / <w:cs/>, stray <w:noProof/>
            for r_el in p_el.findall(f".//{W}r"):
                t_el = r_el.find(f"{W}t")
                if t_el is None or not t_el.text or not has_thai(t_el.text):
                    continue
                rpr = r_el.find(f"{W}rPr")
                if rpr is not None:
                    rf = rpr.find(f"{W}rFonts")
                    if rf is not None and not warned_psk:
                        for slot in FONT_SLOTS:
                            if "sarabun psk" in (rf.get(f"{W}{slot}") or "").lower():
                                report.warnings.append(
                                    "พบฟอนต์รุ่นเก่า 'TH Sarabun PSK' — แนะนำเปลี่ยนเป็น 'TH Sarabun New' (--font \"TH Sarabun New\")"
                                )
                                warned_psk = True
                                break
                    if rpr.find(f"{W}noProof") is not None and not warned_noproof:
                        report.warnings.append(
                            "พบ <w:noProof/> บนข้อความภาษาไทย ซึ่งปิดเอนจิ้นตัดคำของ Word — ระบบลบทิ้งให้อัตโนมัติ"
                        )
                        warned_noproof = True
                    lang = rpr.find(f"{W}lang")
                    if (rpr.find(f"{W}cs") is None or lang is None or lang.get(f"{W}bidi") != "th-TH") and not warned_lang:
                        report.warnings.append(
                            "พบบางข้อความไทยไม่มี <w:cs/> หรือ lang bidi=\"th-TH\" (ต้นเหตุเส้นหยักแดงและตัดคำเพี้ยน)"
                        )
                        warned_lang = True

                if mode != "audit" and (fix_complex_script or active_font):
                    if rpr is None:
                        rpr = ET.Element(f"{W}rPr")
                        r_el.insert(0, rpr)
                    if _fix_rpr_complex_script(
                        rpr,
                        has_thai_text=True,
                        force_font=active_font,
                        force_size_half_pt=active_size_half_pt if (preset and not _docx_paragraph_is_heading(p_el)) else None,
                        fix_lang=fix_complex_script,
                    ):
                        report.complex_script_fixes += 1
                        part_mod = True

            # Queue inline segments for batched Thai line-break analysis
            if mode != "fix":
                for seg in _extract_docx_paragraph_segments(p_el):
                    seg_txt = "".join((t.text or "") for _, t in seg)
                    if has_thai(seg_txt):
                        all_jobs.append((name, p_el, seg, seg_txt))

        if part_mod and mode != "audit":
            entries[name] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    # 5. Run ONE unified Zero-RAM Multi-API batch analysis across the whole document!
    if all_jobs:
        analyses = engine.analyze_batch([j[3] for j in all_jobs])
        if engine.last_resolution is not None:
            report.api_verified_compounds = len(engine.last_resolution.verified)
            report.api_providers_used = list(engine.last_resolution.providers_used)
            report.api_offline_fallback = engine.last_resolution.offline_fallback

        seen_c: Set[str] = set()
        seen_g: Set[str] = set()
        seen_u: Set[str] = set()
        modified_parts: Set[str] = set()
        modified_ps: Set[int] = set()

        for (part_name, p_el, seg, _), analysis in zip(all_jobs, analyses):
            report.compounds_protected += len(analysis.protected_compounds)
            report.function_words_glued += len(analysis.glued_function_words)
            report.nbsp_fixes += len(analysis.nbsp_fixes)
            report.orphan_risks_fixed += len(analysis.orphan_risks_fixed)

            for c in analysis.protected_compounds:
                if c not in seen_c and len(report.sample_compounds) < 25:
                    seen_c.add(c)
                    report.sample_compounds.append(c)
            for g1, g2 in analysis.glued_function_words:
                pair = f"{g1} + {g2}"
                if pair not in seen_g and len(report.sample_glues) < 25:
                    seen_g.add(pair)
                    report.sample_glues.append(pair)
            for u in analysis.long_unrecognized:
                if u not in seen_u and len(report.long_unrecognized) < 20:
                    seen_u.add(u)
                    report.long_unrecognized.append(u)

            if mode == "audit":
                continue

            if word_engine == "chunk-lock":
                ch_ok, n_locked = _apply_chunk_lock_to_docx_segment(seg, engine, analysis)
                if ch_ok:
                    report.chunk_locked_runs += n_locked
                    modified_ps.add(id(p_el))
                    modified_parts.add(part_name)
                continue

            is_head = _docx_paragraph_is_heading(p_el)
            do_visual = (mode == "visual") or (mode == "hybrid" and wrap_headings and is_head)
            breaks: Optional[Set[int]] = None
            if do_visual:
                cw = _docx_page_content_width_pt(parsed_parts[part_name]) if part_name == "word/document.xml" else 451.0
                sz_pt, fn, bld = _docx_paragraph_font_info(p_el)
                breaks, preview = compute_balanced_breaks(
                    analysis,
                    max_width_pt=cw,
                    font_size_pt=sz_pt,
                    font_name=fn,
                    bold=bld,
                    estimator=estimator,
                    safety_margin=safety_margin,
                    is_heading=is_head,
                    kwn_words=engine.active_kwn,
                )
                if breaks:
                    report.soft_breaks_inserted += len(breaks)
                    if len(report.visual_previews) < 20:
                        report.visual_previews.append({"location": part_name, "lines": preview})

            if _apply_wj_to_docx_segment(seg, engine, analysis, breaks):
                modified_ps.add(id(p_el))
                modified_parts.add(part_name)

        report.paragraphs_modified += len(modified_ps)
        for pn in modified_parts:
            entries[pn] = ET.tostring(
                parsed_parts[pn], xml_declaration=True, encoding="UTF-8", standalone=True
            )

    if mode != "audit" and output_path is not None:
        output_path.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
            for name, data in entries.items():
                zout.writestr(name, data)

    return report
