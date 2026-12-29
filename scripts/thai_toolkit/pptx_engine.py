"""
Microsoft PowerPoint (.pptx) Layout Repair, Slide Overflow Audit,
Complex-Script Font/Language Normalizer, and Geometry-Aware Balanced
Thai Line-Breaking Engine.

First complete Thai PowerPoint Agent Skill engine on GitHub:
  - Repairs PUA (U+F700-F71A), decomposed ํา -> ำ, misordered vowel/tone marks
  - Syncs <a:cs typeface="..."/> with <a:latin>, tags lang="th-TH", disables
    harmful latinLnBrk="1" on Thai paragraphs
  - Slide layout polish (--fix-layout): enforces Thai-safe line spacing (>=118%
    so stacked Thai vowels/tone marks never collide vertically!) & safe top/bottom insets
  - Slide Overflow & Readability Audit: warns when wrapped Thai text height exceeds
    shape height `cy` or font size drops below 12pt
  - Resolves real box geometry through Shape -> slideLayout -> slideMaster placeholder
    inheritance, <a:bodyPr> insets, multi-column numCol, <a:normAutofit fontScale>,
    and table <a:gridCol> spans
  - Applies Zero-RAM Multi-API verified compound + anti-dangling wrapping with
    Knuth-Plass balanced <a:br/> (never spawning duplicate bullets, never leaving
    leading spaces after breaks) + U+2060 WJ + U+00A0 NBSP
"""

from __future__ import annotations

import copy
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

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
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
A = f"{{{NS['a']}}}"
P = f"{{{NS['p']}}}"
EMU_PER_PT = 12700.0


@dataclass
class PptxReport:
    file_path: str
    mode: str
    slides_scanned: int = 0
    paragraphs_scanned: int = 0
    paragraphs_modified: int = 0
    chars_normalized: int = 0
    layout_fixes: int = 0
    compounds_protected: int = 0
    function_words_glued: int = 0
    nbsp_fixes: int = 0
    orphan_risks_fixed: int = 0
    soft_breaks_inserted: int = 0
    overflow_warnings: int = 0
    api_verified_compounds: int = 0
    api_providers_used: List[str] = field(default_factory=list)
    api_offline_fallback: bool = False
    warnings: List[str] = field(default_factory=list)
    sample_compounds: List[str] = field(default_factory=list)
    sample_glues: List[str] = field(default_factory=list)
    long_unrecognized: List[str] = field(default_factory=list)
    visual_previews: List[Dict[str, object]] = field(default_factory=list)


# =============================================================================
# SlideLayout / SlideMaster Geometry & Style Resolution
# =============================================================================

def _resolve_rel_target(base_part: str, rel_target: str) -> str:
    joined = (Path(base_part).parent / rel_target).as_posix()
    parts: List[str] = []
    for p in joined.split("/"):
        if p == "..":
            if parts:
                parts.pop()
        elif p and p != ".":
            parts.append(p)
    return "/".join(parts)


def _find_rel_by_type(entries: Dict[str, bytes], part_path: str, type_suffix: str) -> Optional[str]:
    p = Path(part_path)
    rels_path = f"{p.parent.as_posix()}/_rels/{p.name}.rels"
    if rels_path not in entries:
        return None
    root = ET.fromstring(entries[rels_path])
    for rel in root:
        if (rel.get("Type") or "").endswith(type_suffix):
            target = rel.get("Target")
            if target:
                return _resolve_rel_target(part_path, target)
    return None


def _shape_placeholder_key(sp_el: ET._Element) -> Tuple[Optional[str], Optional[str]]:
    ph = sp_el.find(f".//{P}nvSpPr/{P}nvPr/{P}ph")
    return (ph.get("type"), ph.get("idx")) if ph is not None else (None, None)


def _find_matching_ph_shape(
    xml_root: Optional[ET._Element], ph_type: Optional[str], ph_idx: Optional[str]
) -> Optional[ET._Element]:
    if xml_root is None or (ph_type is None and ph_idx is None):
        return None
    best_type_match = None
    for sp in xml_root.findall(f".//{P}sp"):
        t, idx = _shape_placeholder_key(sp)
        if ph_idx is not None and idx == ph_idx:
            return sp
        if ph_type is not None and t == ph_type and best_type_match is None:
            best_type_match = sp
    return best_type_match


def _get_shape_ext_emu(
    sp_el: ET._Element,
    layout_root: Optional[ET._Element],
    master_root: Optional[ET._Element],
) -> Tuple[Optional[int], Optional[int]]:
    ext = sp_el.find(f"{P}spPr/{A}xfrm/{A}ext")
    if ext is not None and ext.get("cx"):
        return int(ext.get("cx")), int(ext.get("cy")) if ext.get("cy") else None
    ph_type, ph_idx = _shape_placeholder_key(sp_el)
    for anc in (layout_root, master_root):
        ref = _find_matching_ph_shape(anc, ph_type, ph_idx)
        if ref is not None:
            ext = ref.find(f"{P}spPr/{A}xfrm/{A}ext")
            if ext is not None and ext.get("cx"):
                return int(ext.get("cx")), int(ext.get("cy")) if ext.get("cy") else None
    return None, None


def _get_pptx_paragraph_metrics(
    p_el: ET._Element,
    tx_body: ET._Element,
    sp_el: Optional[ET._Element],
    layout_root: Optional[ET._Element],
    master_root: Optional[ET._Element],
    box_w_emu: Optional[int],
    is_table_cell: bool = False,
) -> Tuple[Optional[float], float, str, bool, bool]:
    body_pr = tx_body.find(f"{A}bodyPr")
    if body_pr is not None and body_pr.get("wrap") == "none":
        return None, 18.0, "", False, False
    if box_w_emu is None or box_w_emu <= 0:
        return None, 18.0, "", False, False

    l_ins = int(body_pr.get("lIns", "91440")) if body_pr is not None else 91440
    r_ins = int(body_pr.get("rIns", "91440")) if body_pr is not None else 91440
    num_col = int(body_pr.get("numCol", "1")) if body_pr is not None else 1
    spc_col = int(body_pr.get("spcCol", "0")) if body_pr is not None else 0

    font_scale = 1.0
    if body_pr is not None:
        norm_af = body_pr.find(f"{A}normAutofit")
        if norm_af is not None and norm_af.get("fontScale"):
            try:
                font_scale = int(norm_af.get("fontScale")) / 100000.0
            except ValueError:
                pass

    ppr = p_el.find(f"{A}pPr")
    mar_l = int(ppr.get("marL", "0")) if ppr is not None else 0
    mar_r = int(ppr.get("marR", "0")) if ppr is not None else 0
    lvl = int(ppr.get("lvl", "0")) if ppr is not None else 0

    inner_emu = box_w_emu - l_ins - r_ins
    if num_col > 1:
        inner_emu = (inner_emu - spc_col * (num_col - 1)) // num_col
    inner_emu -= (mar_l + mar_r)
    avail_pt = inner_emu / EMU_PER_PT
    if avail_pt < 40.0:
        return None, 18.0, "", False, False

    ph_type, ph_idx = _shape_placeholder_key(sp_el) if sp_el is not None else (None, None)
    is_heading = ph_type in {"title", "ctrTitle", "subTitle"}

    sz_hundredths: Optional[int] = None
    font_name = ""
    bold = False

    for r in p_el.findall(f"{A}r"):
        rpr = r.find(f"{A}rPr")
        if rpr is None:
            continue
        if sz_hundredths is None and rpr.get("sz"):
            try:
                sz_hundredths = int(rpr.get("sz"))
            except ValueError:
                pass
        if not font_name:
            for tag in (f"{A}cs", f"{A}latin", f"{A}ea"):
                fe = rpr.find(tag)
                if fe is not None and fe.get("typeface") and not fe.get("typeface").startswith("+"):
                    font_name = fe.get("typeface")
                    break
        if rpr.get("b") == "1":
            bold = True
        if sz_hundredths is not None:
            break

    if sz_hundredths is None and ppr is not None:
        dr = ppr.find(f"{A}defRPr")
        if dr is not None and dr.get("sz"):
            sz_hundredths = int(dr.get("sz"))

    lvl_tag = f"{A}lvl{min(max(lvl + 1, 1), 9)}pPr"
    if sz_hundredths is None:
        containers = [tx_body]
        if sp_el is not None:
            for anc in (layout_root, master_root):
                ref = _find_matching_ph_shape(anc, ph_type, ph_idx)
                if ref is not None:
                    tb = ref.find(f"{P}txBody")
                    if tb is not None:
                        containers.append(tb)
        for tb in containers:
            ls = tb.find(f"{A}lstStyle")
            if ls is not None:
                lp = ls.find(lvl_tag)
                if lp is not None:
                    dr = lp.find(f"{A}defRPr")
                    if dr is not None and dr.get("sz"):
                        sz_hundredths = int(dr.get("sz"))
                        break

    if sz_hundredths is None and master_root is not None:
        style_key = "titleStyle" if ph_type in {"title", "ctrTitle"} else (
            "bodyStyle" if ph_type in {"body", "obj", "subTitle"} else "otherStyle"
        )
        ts = master_root.find(f".//{P}txStyles/{P}{style_key}/{lvl_tag}/{A}defRPr")
        if ts is not None and ts.get("sz"):
            sz_hundredths = int(ts.get("sz"))

    if sz_hundredths is None:
        if ph_type in {"title", "ctrTitle"}:
            sz_hundredths = 4400
        elif ph_type == "subTitle":
            sz_hundredths = 2400
        elif is_table_cell:
            sz_hundredths = 1400
        else:
            sz_hundredths = 1800

    return avail_pt, (sz_hundredths / 100.0) * font_scale, font_name, bold, is_heading


# =============================================================================
# PowerPoint Layout & Complex-Script Repair Helpers
# =============================================================================

def _fix_pptx_paragraph_layout(
    p_el: ET._Element,
    tx_body: ET._Element,
    fix_lang: bool = True,
    fix_layout: bool = False,
    force_font: Optional[str] = None,
    min_thai_line_spacing_pct: int = 120000,  # 120% prevents Thai tone-mark clipping!
    align_left: bool = False,
) -> int:
    fixes = 0
    ppr = p_el.find(f"{A}pPr")

    # 1. Disable harmful latinLnBrk="1" (causes mid-word breaking in mixed Thai-English slides)
    if ppr is not None and ppr.get("latinLnBrk") == "1":
        ppr.set("latinLnBrk", "0")
        fixes += 1

    if align_left and ppr is not None and ppr.get("algn") in ("just", "dist", "thaiDist"):
        ppr.set("algn", "l")
        fixes += 1

    # 2. Thai-safe line spacing (>=120%) when --fix-layout is enabled so stacked above-vowels
    #    and tone marks (ผู้เชี่ยวชาญ, พื้นที่, ญี่ปุ่น) never clip vertically across lines!
    if fix_layout:
        if ppr is None:
            ppr = ET.Element(f"{A}pPr")
            p_el.insert(0, ppr)
        ln_spc = ppr.find(f"{A}lnSpc")
        if ln_spc is None:
            ln_spc = ET.SubElement(ppr, f"{A}lnSpc")
            sp_pct = ET.SubElement(ln_spc, f"{A}spcPct")
            sp_pct.set("val", str(min_thai_line_spacing_pct))
            fixes += 1
        else:
            sp_pct = ln_spc.find(f"{A}spcPct")
            if sp_pct is not None:
                try:
                    if int(sp_pct.get("val", "100000")) < min_thai_line_spacing_pct:
                        sp_pct.set("val", str(min_thai_line_spacing_pct))
                        fixes += 1
                except ValueError:
                    pass

        # Ensure safe top/bottom insets on bodyPr so tall tone marks don't clip at box edges
        body_pr = tx_body.find(f"{A}bodyPr")
        if body_pr is not None:
            for ins_attr in ("tIns", "bIns"):
                cur_v = body_pr.get(ins_attr)
                if cur_v is not None:
                    try:
                        if int(cur_v) < 45720:  # < 3.6 pt
                            body_pr.set(ins_attr, "45720")
                            fixes += 1
                    except ValueError:
                        pass

    # 3. Run-level Thai lang="th-TH" & <a:cs> font sync
    for r in p_el.findall(f"{A}r"):
        t = r.find(f"{A}t")
        if t is None or not t.text or not has_thai(t.text):
            continue
        rpr = r.find(f"{A}rPr")
        if rpr is None:
            rpr = ET.Element(f"{A}rPr")
            r.insert(0, rpr)
        if fix_lang and rpr.get("lang") != "th-TH":
            rpr.set("lang", "th-TH")
            fixes += 1
        if force_font:
            for ftag in (f"{A}latin", f"{A}ea", f"{A}cs"):
                fe = rpr.find(ftag)
                if fe is None:
                    fe = ET.SubElement(rpr, ftag)
                if fe.get("typeface") != force_font:
                    fe.set("typeface", force_font)
                    fixes += 1
        else:
            # Ensure <a:cs> mirrors explicit <a:latin> when missing
            latin = rpr.find(f"{A}latin")
            cs = rpr.find(f"{A}cs")
            if latin is not None and cs is None and latin.get("typeface") and not latin.get("typeface").startswith("+"):
                new_cs = ET.SubElement(rpr, f"{A}cs")
                new_cs.set("typeface", latin.get("typeface"))  # type: ignore
                fixes += 1

    return fixes


# =============================================================================
# Run Extraction & Soft-Break Application
# =============================================================================

def _extract_pptx_paragraph_segments(p_el: ET._Element) -> List[List[Tuple[ET._Element, ET._Element]]]:
    segments: List[List[Tuple[ET._Element, ET._Element]]] = []
    current: List[Tuple[ET._Element, ET._Element]] = []
    for child in p_el:
        if child.tag == f"{A}r":
            t_el = child.find(f"{A}t")
            if t_el is not None:
                current.append((child, t_el))
        elif child.tag in (f"{A}br", f"{A}fld"):
            if current:
                segments.append(current)
                current = []
    if current:
        segments.append(current)
    return segments


def _make_pptx_br(template_run: ET._Element) -> ET._Element:
    br = ET.Element(f"{A}br")
    rpr = template_run.find(f"{A}rPr")
    if rpr is not None:
        br.append(copy.deepcopy(rpr))
    return br


def _clone_pptx_run(template_run: ET._Element, text: str) -> ET._Element:
    r = ET.Element(f"{A}r")
    rpr = template_run.find(f"{A}rPr")
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    t = ET.SubElement(r, f"{A}t")
    t.text = text
    return r


def _apply_ops_to_pptx_segment(
    runs: List[Tuple[ET._Element, ET._Element]],
    engine: ThaiLineBreakEngine,
    analysis: ParagraphAnalysis,
    break_after_chunks: Optional[Set[int]],
) -> bool:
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
                changed = True
        return changed

    changed = True
    for run_el, t_el, segs, br_before_run in plan:
        parent = run_el.getparent() if HAS_LXML else None
        if parent is None:
            t_el.text = segs[0]
            continue
        insert_idx = list(parent).index(run_el)
        if br_before_run:
            parent.insert(insert_idx, _make_pptx_br(run_el))
            insert_idx += 1
        t_el.text = segs[0]
        cur_idx = insert_idx + 1
        for extra_seg in segs[1:]:
            parent.insert(cur_idx, _make_pptx_br(run_el))
            cur_idx += 1
            parent.insert(cur_idx, _clone_pptx_run(run_el, extra_seg))
            cur_idx += 1
    return changed


# =============================================================================
# Main Public PowerPoint (.pptx) Entrypoint
# =============================================================================

def process_pptx(
    input_path: Path,
    output_path: Optional[Path],
    engine: ThaiLineBreakEngine,
    mode: str = "hybrid",            # hybrid | unicode | visual | audit | fix | clean
    include_notes: bool = False,
    fix_lang: bool = True,
    fix_layout: bool = False,
    fix_chars: bool = True,
    force_font: Optional[str] = None,
    align_left: bool = False,
    digits: Optional[str] = None,
    reflow_existing_breaks: bool = False,
    strip_nbsp: bool = False,
    strip_soft_breaks: bool = False,
    safety_margin: float = 0.93,
) -> PptxReport:
    report = PptxReport(file_path=str(input_path), mode=mode)
    estimator = ThaiWidthEstimator()

    with zipfile.ZipFile(input_path, "r") as zin:
        entries = {name: zin.read(name) for name in zin.namelist()}

    slide_names = sorted(
        [n for n in entries if re.match(r"^ppt/slides/slide\d+\.xml$", n)],
        key=lambda s: int(re.search(r"(\d+)", Path(s).name).group(1)),  # type: ignore
    )
    report.slides_scanned = len(slide_names)
    notes_names = sorted([n for n in entries if re.match(r"^ppt/notesSlides/notesSlide\d+\.xml$", n)]) if include_notes else []
    diagram_names = sorted([n for n in entries if re.match(r"^ppt/diagrams/data\d+\.xml$", n)])

    all_targets = (
        [(s, "slide") for s in slide_names]
        + [(n, "notes") for n in notes_names]
        + [(d, "diagram") for d in diagram_names]
    )

    # 1. Clean mode
    if mode == "clean":
        for part_name, _ in all_targets:
            root = ET.fromstring(entries[part_name])
            xml_mod = False
            for p_el in root.findall(f".//{A}p"):
                report.paragraphs_scanned += 1
                p_changed = False
                for t_el in p_el.findall(f"{A}r/{A}t"):
                    if t_el.text:
                        cleaned = strip_invisible(t_el.text, strip_nbsp=strip_nbsp)
                        if cleaned != t_el.text:
                            t_el.text = cleaned
                            p_changed = True
                if strip_soft_breaks and HAS_LXML:
                    for br_el in list(p_el.findall(f"{A}br")):
                        p_el.remove(br_el)
                        p_changed = True
                if p_changed:
                    report.paragraphs_modified += 1
                    xml_mod = True
            if xml_mod:
                entries[part_name] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
        if output_path is not None:
            output_path.parent.mkdir(parents=True, exist_ok=True)
            with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
                for n, d in entries.items():
                    zout.writestr(n, d)
        return report

    # 2. Parse slides, fix PUA/layout/lang, and gather ALL Thai jobs across the entire deck
    #    for ONE unified Zero-RAM Multi-API lexicon batch call!
    parsed_parts: Dict[str, ET._Element] = {}
    anc_cache: Dict[str, ET._Element] = {}

    def get_anc(part: Optional[str]) -> Optional[ET._Element]:
        if not part or part not in entries:
            return None
        if part not in anc_cache:
            anc_cache[part] = ET.fromstring(entries[part])
        return anc_cache[part]

    # Job tuple:
    # (part_name, slide_label, shape_name, shape_h_pt, p_el, seg, seg_text, avail_w_pt, sz_pt, font_name, bold, is_head, allow_vis)
    all_jobs: List[Tuple[str, str, str, Optional[float], ET._Element, List[Tuple[ET._Element, ET._Element]], str, Optional[float], float, str, bool, bool, bool]] = []

    warned_latin_brk = False
    warned_psk = False
    warned_small_font = False
    warned_just = False

    for part_name, part_kind in all_targets:
        root = ET.fromstring(entries[part_name])
        parsed_parts[part_name] = root
        part_mod = False
        slide_label = Path(part_name).stem

        layout_root = None
        master_root = None
        if part_kind == "slide":
            lp = _find_rel_by_type(entries, part_name, "/slideLayout")
            layout_root = get_anc(lp)
            mp = _find_rel_by_type(entries, lp, "/slideMaster") if lp else None
            master_root = get_anc(mp)

        def inspect_txbody(
            tx_body: ET._Element,
            sp_el: Optional[ET._Element],
            w_emu: Optional[int],
            h_emu: Optional[int],
            shape_name: str,
            is_table: bool,
            allow_vis: bool,
        ) -> None:
            nonlocal part_mod, warned_latin_brk, warned_psk, warned_small_font, warned_just
            shape_h_pt = (h_emu / EMU_PER_PT) if h_emu else None

            for p_el in tx_body.findall(f"{A}p"):
                raw_p = "".join((t.text or "") for t in p_el.findall(f"{A}r/{A}t"))
                if not has_thai(raw_p) and not re.search(r"[\uf700-\uf71a]", raw_p):
                    continue

                report.paragraphs_scanned += 1

                # Normalize broken PUA/Sara Am/digits
                for t_el in p_el.findall(f"{A}r/{A}t"):
                    if not t_el.text:
                        continue
                    norm = normalize_thai_chars(t_el.text) if fix_chars else t_el.text
                    if digits and mode != "audit":
                        norm = convert_digits_safe(norm, digits)
                    if norm != t_el.text and mode != "audit":
                        t_el.text = norm
                        report.chars_normalized += 1
                        part_mod = True

                # Audit warnings
                ppr = p_el.find(f"{A}pPr")
                if ppr is not None:
                    if ppr.get("latinLnBrk") == "1" and not warned_latin_brk:
                        report.warnings.append(
                            f"พบ latinLnBrk=\"1\" ใน {slide_label} — อาจทำให้ PowerPoint ตัดกลางคำอังกฤษ/ผสมภาษาไทยผิดพลาด"
                        )
                        warned_latin_brk = True
                    if ppr.get("algn") in ("just", "dist") and not warned_just:
                        report.warnings.append(
                            f"พบการจัดแนว Justify/Distribute บนกล่องสไลด์ {slide_label} — แนะนำใช้ชิดซ้าย (--align-left) เพื่อให้จังหวะช่องไฟภาษาไทยสวยกว่า"
                        )
                        warned_just = True

                if mode != "audit" and (fix_lang or fix_layout or force_font or align_left):
                    lf = _fix_pptx_paragraph_layout(
                        p_el, tx_body,
                        fix_lang=fix_lang,
                        fix_layout=fix_layout,
                        force_font=force_font,
                        align_left=align_left,
                    )
                    if lf:
                        report.layout_fixes += lf
                        part_mod = True

                if reflow_existing_breaks and mode in ("hybrid", "visual") and HAS_LXML:
                    for br_el in list(p_el.findall(f"{A}br")):
                        p_el.remove(br_el)
                        part_mod = True

                avail_pt, sz_pt, font_name, bold, is_head = _get_pptx_paragraph_metrics(
                    p_el, tx_body, sp_el, layout_root, master_root, w_emu, is_table
                )
                if "sarabun psk" in font_name.lower() and not warned_psk:
                    report.warnings.append(
                        f"พบฟอนต์รุ่นเก่า 'TH Sarabun PSK' ใน {slide_label} — แนะนำเปลี่ยนเป็น 'TH Sarabun New' หรือ 'Sukhumvit Set'"
                    )
                    warned_psk = True
                if part_kind == "slide" and sz_pt < 12.0 and not warned_small_font:
                    report.warnings.append(
                        f"พบฟอนต์ขนาดเล็กมาก ({sz_pt:.1f}pt) บน {slide_label} ({shape_name}) — สไลด์ควรมีขนาด ≥ 14pt เพื่อให้อ่านง่าย"
                    )
                    warned_small_font = True

                if mode != "fix":
                    for seg in _extract_pptx_paragraph_segments(p_el):
                        seg_txt = "".join((t.text or "") for _, t in seg)
                        if has_thai(seg_txt):
                            all_jobs.append(
                                (part_name, slide_label, shape_name, shape_h_pt, p_el, seg, seg_txt, avail_pt, sz_pt, font_name, bold, is_head, allow_vis)
                            )

        if part_kind == "slide":
            for sp_el in root.findall(f".//{P}sp"):
                tx_body = sp_el.find(f"{P}txBody")
                if tx_body is None:
                    continue
                cnv = sp_el.find(f".//{P}cNvPr")
                sp_name = cnv.get("name", "Shape") if cnv is not None else "Shape"
                w_emu, h_emu = _get_shape_ext_emu(sp_el, layout_root, master_root)
                inspect_txbody(tx_body, sp_el, w_emu, h_emu, sp_name, is_table=False, allow_vis=True)

            for t_idx, tbl in enumerate(root.findall(f".//{A}tbl"), start=1):
                col_ws = [int(gc.get("w", "0")) for gc in tbl.findall(f"{A}tblGrid/{A}gridCol")]
                for tr in tbl.findall(f"{A}tr"):
                    c_idx = 0
                    for tc in tr.findall(f"{A}tc"):
                        gspan = int(tc.get("gridSpan", "1"))
                        if tc.get("hMerge") == "1" or tc.get("vMerge") == "1":
                            c_idx += gspan
                            continue
                        cw = sum(col_ws[c_idx : c_idx + gspan]) if col_ws else 0
                        tx_body = tc.find(f"{A}txBody")
                        if tx_body is not None:
                            inspect_txbody(tx_body, None, cw or None, None, f"Table{t_idx}", is_table=True, allow_vis=True)
                        c_idx += gspan
        else:
            for tx_body in root.findall(f".//{P}txBody") + root.findall(f".//{A}txBody"):
                inspect_txbody(tx_body, None, None, None, part_kind, is_table=False, allow_vis=False)

        if part_mod and mode != "audit":
            entries[part_name] = ET.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    # 3. Unified Zero-RAM Multi-API batch analysis across the whole presentation!
    if all_jobs:
        analyses = engine.analyze_batch([j[6] for j in all_jobs])
        if engine.last_resolution is not None:
            report.api_verified_compounds = len(engine.last_resolution.verified)
            report.api_providers_used = list(engine.last_resolution.providers_used)
            report.api_offline_fallback = engine.last_resolution.offline_fallback

        seen_c: Set[str] = set()
        seen_g: Set[str] = set()
        seen_u: Set[str] = set()
        modified_parts: Set[str] = set()
        modified_ps: Set[int] = set()
        # Track estimated total wrapped text height per shape for Overflow Audit!
        shape_est_height: Dict[Tuple[str, str], Tuple[float, float]] = {}  # (slide, shape) -> (used_pt, box_h_pt)

        for job, analysis in zip(all_jobs, analyses):
            part_name, slide_label, sp_name, shape_h_pt, p_el, seg, _, avail_pt, sz_pt, font_name, bold, is_head, allow_vis = job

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

            do_visual = allow_vis and avail_pt is not None and mode in ("hybrid", "visual", "audit")
            breaks: Optional[Set[int]] = None
            if do_visual and avail_pt is not None:
                breaks, preview = compute_balanced_breaks(
                    analysis,
                    max_width_pt=avail_pt,
                    font_size_pt=sz_pt,
                    font_name=font_name,
                    bold=bold,
                    estimator=estimator,
                    safety_margin=safety_margin,
                    is_heading=is_head,
                    kwn_words=engine.active_kwn,
                )
                if shape_h_pt is not None:
                    est_p_h = len(preview) * (sz_pt * 1.32)
                    key = (slide_label, sp_name)
                    prev_used, _ = shape_est_height.get(key, (0.0, shape_h_pt))
                    shape_est_height[key] = (prev_used + est_p_h, shape_h_pt)

                if breaks:
                    report.soft_breaks_inserted += len(breaks)
                    if len(report.visual_previews) < 40:
                        report.visual_previews.append(
                            {
                                "location": f"{slide_label}/{sp_name}",
                                "box_width_pt": round(avail_pt, 1),
                                "font_size_pt": round(sz_pt, 1),
                                "lines": preview,
                            }
                        )

            if mode == "audit":
                continue

            apply_breaks = breaks if mode in ("hybrid", "visual") else None
            if _apply_ops_to_pptx_segment(seg, engine, analysis, apply_breaks):
                modified_ps.add(id(p_el))
                modified_parts.add(part_name)

        # Slide Overflow Audit warnings
        for (sl, spn), (used_pt, box_h_pt) in shape_est_height.items():
            if used_pt > box_h_pt * 1.08:
                report.overflow_warnings += 1
                report.warnings.append(
                    f"[Overflow Risk] {sl} ({spn}): ข้อความประมาณ {used_pt:.0f}pt อาจล้นกรอบสูง {box_h_pt:.0f}pt — แนะนำลดขนาดฟอนต์หรือกระชับข้อความ"
                )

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
