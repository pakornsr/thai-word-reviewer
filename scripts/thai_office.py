#!/usr/bin/env python3
"""
thai_office.py — Unified Thai Word (.docx), PowerPoint (.pptx), and Plain Text
Line-Breaking, Layout Repair, Proofreading & Zero-RAM Multi-API Lexicon CLI.

Subcommands:
  audit    Inspect a .docx, .pptx, or text without modifying (shows layout warnings,
           API-verified compounds, dangling glue fixes, slide overflow & previews)
  wrap     Full Thai line-breaking + layout repair on .docx or .pptx (default hybrid)
  fix      Layout & Complex-Script OOXML repair only (no U+2060 / <a:br/> injection)
  text     Process plain Thai text ready to paste into Word or PowerPoint
  clean    Strip invisible Unicode controls (U+2060/U+200B/U+FEFF) and optionally
           unwrap chunk-locked Word runs, NBSP, or soft line breaks
  lexicon  Test/query the Zero-RAM Multi-API Thai Lexicon resolver directly
  spell    Run Thai spell check via official Longdo Spell Checker API (LONGDO_API_KEY)
"""

from __future__ import annotations

import argparse
import json
import sys
import zipfile
from pathlib import Path
from typing import List, Optional, Sequence

# Ensure scripts/ is on sys.path whether invoked as script or module
_SCRIPTS_DIR = Path(__file__).resolve().parent
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from thai_toolkit.docx_engine import DOCX_PRESETS, DocxReport, process_docx  # noqa: E402
from thai_toolkit.lexicon_api import (  # noqa: E402
    DEFAULT_STREAM_CC0_URLS,
    ZeroMemoryLexiconResolver,
    extract_document_candidates,
    query_longdo_spellcheck,
)
from thai_toolkit.pptx_engine import PptxReport, process_pptx  # noqa: E402
from thai_toolkit.tcc_engine import (  # noqa: E402
    ThaiLineBreakEngine,
    ThaiTokenizer,
    has_thai,
    load_grammar_config,
    process_plain_text,
)
from thai_toolkit.width_metrics import NBSP, WJ, ZWSP  # noqa: E402


def _build_engine(args: argparse.Namespace) -> ThaiLineBreakEngine:
    extra_protect = [
        p.strip() for p in (getattr(args, "protect", "") or "").split(",") if p.strip()
    ]
    custom_dict = Path(args.custom_dict) if getattr(args, "custom_dict", None) else None
    cfg = load_grammar_config(
        custom_dict_path=custom_dict,
        extra_protect=extra_protect,
        level=getattr(args, "level", "standard"),
        wj_level=getattr(args, "wj_level", "smart"),
        use_zwsp=getattr(args, "zwsp", False),
        max_chunk_chars=getattr(args, "max_chunk", 24),
        prevent_widow=not getattr(args, "no_widow_guard", False),
    )

    providers_arg = getattr(args, "api_providers", "") or ""
    providers = [p.strip() for p in providers_arg.split(",") if p.strip()] or None

    lexicon_url = getattr(args, "lexicon_url", None)
    stream_urls = (lexicon_url,) if lexicon_url else DEFAULT_STREAM_CC0_URLS
    cache_db = Path(args.cache_db) if getattr(args, "cache_db", None) else None

    resolver = ZeroMemoryLexiconResolver(
        providers=providers,
        offline=getattr(args, "offline", False),
        timeout=getattr(args, "api_timeout", 6.0),
        stream_urls=stream_urls,
        cache_db=cache_db,
    )
    tok = ThaiTokenizer(backend=getattr(args, "tokenizer", "auto"))
    return ThaiLineBreakEngine(cfg, tokenizer=tok, lexicon_resolver=resolver)


def _default_output_path(inp: Path, suffix_tag: str) -> Path:
    return inp.with_name(f"{inp.stem}_{suffix_tag}{inp.suffix}")


def _print_report(report: DocxReport | PptxReport, as_json: bool = False) -> None:
    if as_json:
        print(json.dumps(report.__dict__, ensure_ascii=False, indent=2))
        return

    kind = "DOCX" if isinstance(report, DocxReport) else "PPTX"
    print(f"=== Thai Office Reviewer Report ({kind} | mode={report.mode}) ===")
    print(f"File:                    {report.file_path}")
    if isinstance(report, PptxReport):
        print(f"Slides scanned:          {report.slides_scanned}")
    print(f"Thai paragraphs scanned: {report.paragraphs_scanned}")
    if report.mode != "audit":
        print(f"Paragraphs modified:     {report.paragraphs_modified}")
    if report.chars_normalized:
        print(f"Broken Thai chars fixed: {report.chars_normalized}")
    if isinstance(report, DocxReport):
        if report.complex_script_fixes:
            print(f"Complex-script fixes:    {report.complex_script_fixes}")
        if report.compat_mode_fixed:
            print("CompatibilityMode=15:    FIXED")
        if report.pagination_fixes:
            print(f"Pagination fixes:        {report.pagination_fixes}")
        if report.chunk_locked_runs:
            print(f"Chunk-locked runs (Mac): {report.chunk_locked_runs}")
    else:
        if report.layout_fixes:
            print(f"Slide layout/lang fixes: {report.layout_fixes}")
        if report.overflow_warnings:
            print(f"Overflow risks found:    {report.overflow_warnings}")

    print(f"Compounds protected:     {report.compounds_protected}")
    print(f"Function words glued:    {report.function_words_glued}")
    print(f"NBSP protections:        {report.nbsp_fixes}")
    print(f"Orphan/widow fixes:      {report.orphan_risks_fixed}")
    if report.soft_breaks_inserted:
        print(f"Balanced soft breaks:    {report.soft_breaks_inserted}")

    if report.api_providers_used or report.api_offline_fallback:
        status = (
            f"verified {report.api_verified_compounds} terms via {', '.join(report.api_providers_used)}"
            if report.api_providers_used
            else "offline fallback (grammar + ICU/TCC)"
        )
        print(f"Zero-RAM API Lexicon:    {status}")

    if report.sample_compounds:
        print("\nProtected compounds (sample):")
        print("  " + ", ".join(report.sample_compounds[:18]))

    if report.sample_glues:
        print("\nPrevented dangling words (sample):")
        print("  " + " | ".join(report.sample_glues[:12]))

    if report.long_unrecognized:
        print("\nLong unrecognized Thai terms (consider adding to --protect):")
        print("  " + ", ".join(report.long_unrecognized))

    if report.warnings:
        print("\nLayout & Typography Warnings:")
        for w in report.warnings:
            print(f"  [!] {w}")

    if report.visual_previews:
        print("\nVisual Line-Break Preview:")
        for item in report.visual_previews[:20]:
            loc = item.get("location", "")
            meta = f" (box={item['box_width_pt']}pt, font={item['font_size_pt']}pt)" if "box_width_pt" in item else ""
            print(f"  [{loc}{meta}]")
            for ln in item["lines"]:  # type: ignore
                print(f"    | {ln}")


def _add_common_args(p: argparse.ArgumentParser) -> None:
    p.add_argument("--level", choices=["light", "standard", "strict"], default="standard")
    p.add_argument("--wj-level", choices=["boundary", "smart", "strict"], default="smart")
    p.add_argument("--zwsp", action="store_true", help="Also insert U+200B between safe Thai chunks")
    p.add_argument("--protect", type=str, default="", help="Comma-separated custom terms/brands to protect")
    p.add_argument("--custom-dict", type=str, default=None, help="UTF-8 file with one protected term per line")
    p.add_argument("--max-chunk", type=int, default=24, help="Max base chars per glued chunk (default: 24)")
    p.add_argument("--no-widow-guard", action="store_true", help="Disable final <=5-char widow guard")
    p.add_argument("--tokenizer", choices=["auto", "node-icu", "aiforthai", "pythainlp", "builtin"], default="auto")
    p.add_argument("--safety-margin", type=float, default=0.93, help="Slide/visual width safety ratio (default: 0.93)")
    p.add_argument("--offline", action="store_true", help="Disable live API lexicon calls (offline mode)")
    p.add_argument(
        "--api-providers",
        type=str,
        default="",
        help="Comma-separated lexicon providers (default: wiktionary,wikipedia,stream-cc0,wikidata)",
    )
    p.add_argument("--lexicon-url", type=str, default=None, help="Override remote streaming CC0 wordlist URL")
    p.add_argument("--cache-db", type=str, default=None, help="Optional disk-only SQLite TTL cache path (never loaded into RAM)")
    p.add_argument("--api-timeout", type=float, default=6.0, help="Per-API HTTP timeout in seconds (default: 6.0)")


def _extract_plain_text_from_office(path: Path) -> List[str]:
    import xml.etree.ElementTree as ET
    texts: List[str] = []
    with zipfile.ZipFile(path, "r") as z:
        for name in sorted(z.namelist()):
            if name.endswith(".xml") and (
                name.startswith("word/document") or name.startswith("ppt/slides/slide")
            ):
                root = ET.fromstring(z.read(name))
                for p in root.iter():
                    if p.tag.endswith("}p"):
                        s = "".join(el.text or "" for el in p.iter() if el.tag.endswith("}t")).strip()
                        if s and has_thai(s):
                            texts.append(s)
    return texts


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = argparse.ArgumentParser(
        description="Thai Word (.docx) & PowerPoint (.pptx) Reviewer, Layout Repair, and Zero-RAM API Line-Break CLI"
    )
    sub = parser.add_subparsers(dest="cmd", required=True)

    # --- audit ---
    p_audit = sub.add_parser("audit", help="Read-only layout, typography, overflow & compound audit")
    p_audit.add_argument("input", nargs="?", help="Path to .docx or .pptx file")
    p_audit.add_argument("--text", type=str, help="Audit raw Thai text")
    p_audit.add_argument("--include-notes", action="store_true")
    p_audit.add_argument("--json", action="store_true")
    _add_common_args(p_audit)

    # --- wrap (full line-break + layout repair) ---
    p_wrap = sub.add_parser("wrap", help="Apply Thai line-breaking & layout repair to .docx or .pptx")
    p_wrap.add_argument("input", help="Path to .docx or .pptx file")
    p_wrap.add_argument("-o", "--output", help="Output path (default: <name>_ตรวจแก้.<ext>)")
    p_wrap.add_argument("--in-place", action="store_true")
    p_wrap.add_argument("--mode", choices=["hybrid", "unicode", "visual"], default="hybrid")
    p_wrap.add_argument("--word-engine", choices=["wj", "chunk-lock"], default="wj",
                        help="(Word) wj=U+2060+NBSP preserving th-TH; chunk-lock=Word-for-Mac guaranteed chunk isolation")
    p_wrap.add_argument("--preset", choices=sorted(DOCX_PRESETS.keys()), default=None,
                        help="(Word) Optional Thai layout preset: saraban, report, modern")
    p_wrap.add_argument("--font", type=str, default=None, help="Enforce Thai font across runs (e.g. 'TH Sarabun New')")
    p_wrap.add_argument("--fix-pagination", action="store_true", help="(Word) Add keepNext on headings, widowControl, table header/cantSplit")
    p_wrap.add_argument("--fix-layout", action="store_true", help="(PPTX) Enforce >=120% Thai-safe line spacing & top/bottom insets")
    p_wrap.add_argument("--thai-distribute", action="store_true", help="(Word) Upgrade 'both' justify to thaiDistribute")
    p_wrap.add_argument("--align-left", action="store_true", help="Upgrade justify to left alignment")
    p_wrap.add_argument("--hide-squiggles", action="store_true", help="(Word) Set hideSpellingErrors/hideGrammaticalErrors")
    p_wrap.add_argument("--wrap-headings", action="store_true", help="(Word) Also balance headings with <w:br/>")
    p_wrap.add_argument("--digits", choices=["thai", "arabic"], default=None, help="Convert digits safely (skipping URLs/code)")
    p_wrap.add_argument("--no-fix-cs", action="store_true", help="Skip Complex-Script / language repair")
    p_wrap.add_argument("--include-notes", action="store_true", help="(PPTX) Also process speaker notes")
    p_wrap.add_argument("--reflow-existing-breaks", action="store_true", help="(PPTX) Recompute existing <a:br/>")
    p_wrap.add_argument("--json", action="store_true")
    _add_common_args(p_wrap)

    # --- fix (layout & complex-script repair ONLY, no WJ/ZWSP/soft-break) ---
    p_fix = sub.add_parser("fix", help="Repair Thai OOXML complex-script, PUA chars & layout WITHOUT inserting joiners")
    p_fix.add_argument("input", help="Path to .docx or .pptx file")
    p_fix.add_argument("-o", "--output", help="Output path (default: <name>_fixed.<ext>)")
    p_fix.add_argument("--in-place", action="store_true")
    p_fix.add_argument("--preset", choices=sorted(DOCX_PRESETS.keys()), default=None)
    p_fix.add_argument("--font", type=str, default=None)
    p_fix.add_argument("--fix-pagination", action="store_true")
    p_fix.add_argument("--fix-layout", action="store_true")
    p_fix.add_argument("--thai-distribute", action="store_true")
    p_fix.add_argument("--align-left", action="store_true")
    p_fix.add_argument("--hide-squiggles", action="store_true")
    p_fix.add_argument("--digits", choices=["thai", "arabic"], default=None)
    p_fix.add_argument("--include-notes", action="store_true")
    p_fix.add_argument("--json", action="store_true")

    # --- text ---
    p_txt = sub.add_parser("text", help="Process plain Thai text ready to paste into Word or PowerPoint")
    p_txt.add_argument("input_text", nargs="?", help="Thai text string (or --file / stdin)")
    p_txt.add_argument("--file", type=str)
    p_txt.add_argument("-o", "--output", type=str)
    p_txt.add_argument("--mode", choices=["unicode", "hybrid", "visual", "clean"], default="unicode")
    p_txt.add_argument("--width", type=int, default=48)
    p_txt.add_argument("--digits", choices=["thai", "arabic"], default=None)
    p_txt.add_argument("--show-markers", action="store_true")
    p_txt.add_argument("--strip-nbsp", action="store_true")
    _add_common_args(p_txt)

    # --- clean ---
    p_clean = sub.add_parser("clean", help="Strip invisible joiners and optionally unwrap chunk-locked Word runs / soft breaks")
    p_clean.add_argument("input", help="Path to .docx or .pptx file")
    p_clean.add_argument("-o", "--output", help="Output path (default: <name>_clean.<ext>)")
    p_clean.add_argument("--in-place", action="store_true")
    p_clean.add_argument("--strip-nbsp", action="store_true")
    p_clean.add_argument("--strip-soft-breaks", action="store_true")
    p_clean.add_argument("--unwrap", action="store_true", help="(Word) Restore <w:cs/> + th-TH and merge chunk-locked runs")
    p_clean.add_argument("--json", action="store_true")

    # --- lexicon ---
    p_lex = sub.add_parser("lexicon", help="Query the Zero-RAM Multi-API Thai Lexicon resolver directly")
    p_lex.add_argument("text", help="Thai sentence or comma-separated candidate words to verify via live APIs")
    p_lex.add_argument("--api-providers", type=str, default="")
    p_lex.add_argument("--lexicon-url", type=str, default=None)
    p_lex.add_argument("--cache-db", type=str, default=None)
    p_lex.add_argument("--api-timeout", type=float, default=6.0)
    p_lex.add_argument("--json", action="store_true")

    # --- spell ---
    p_spell = sub.add_parser("spell", help="Check Thai spelling via official Longdo Spell Checker API (requires LONGDO_API_KEY)")
    p_spell.add_argument("input", nargs="?", help="Path to .docx or .pptx file")
    p_spell.add_argument("--text", type=str, help="Raw Thai text to spell check")
    p_spell.add_argument("--json", action="store_true")

    args = parser.parse_args(argv)

    if args.cmd == "lexicon":
        cfg = load_grammar_config()
        tok = ThaiTokenizer("auto")
        if "," in args.text:
            cands = {w.strip() for w in args.text.split(",") if w.strip()}
            sample = args.text
        else:
            toks = tok.tokenize_batch([args.text])
            cands = extract_document_candidates(toks, cfg.clause_connectors)
            sample = args.text
        providers = [p.strip() for p in args.api_providers.split(",") if p.strip()] or None
        stream_urls = (args.lexicon_url,) if args.lexicon_url else DEFAULT_STREAM_CC0_URLS
        resolver = ZeroMemoryLexiconResolver(
            providers=providers,
            timeout=args.api_timeout,
            stream_urls=stream_urls,
            cache_db=Path(args.cache_db) if args.cache_db else None,
        )
        res = resolver.resolve_candidates(cands, sample_text_for_ner=sample)
        if args.json:
            print(json.dumps(res.__dict__, ensure_ascii=False, indent=2))
        else:
            print(f"Candidates queried: {res.candidates_queried} ({res.elapsed_ms} ms)")
            print(f"Providers used:     {', '.join(res.providers_used) or 'none (offline)'}")
            if res.provider_errors:
                print(f"Provider errors:    {res.provider_errors}")
            print(f"Verified terms ({len(res.verified)}):")
            for term, src in sorted(res.verified.items()):
                print(f"  - {term}  [{src}]")
        return 0

    if args.cmd == "spell":
        blocks = [args.text] if args.text else (_extract_plain_text_from_office(Path(args.input)) if args.input else [])
        if not blocks:
            print("Provide a .docx/.pptx path or --text", file=sys.stderr)
            return 2
        all_issues = []
        for idx, blk in enumerate(blocks, start=1):
            issues = query_longdo_spellcheck(blk)
            for iss in issues:
                all_issues.append({"paragraph": idx, **iss.__dict__})
        if args.json:
            print(json.dumps(all_issues, ensure_ascii=False, indent=2))
        else:
            if not all_issues:
                print("ไม่พบข้อผิดพลาดการสะกด (หรือยังไม่ได้ตั้งค่า LONGDO_API_KEY ใน environment)")
            for item in all_issues:
                print(f"  [P{item['paragraph']}] {item['word']} -> {', '.join(item['suggestions'])}")
        return 0

    if args.cmd == "clean":
        inp = Path(args.input)
        out = inp if args.in_place else (Path(args.output) if args.output else _default_output_path(inp, "clean"))
        eng = ThaiLineBreakEngine(load_grammar_config(), lexicon_resolver=ZeroMemoryLexiconResolver(offline=True))
        ext = inp.suffix.lower()
        if ext == ".docx":
            rep = process_docx(
                inp, out, eng, mode="clean",
                strip_nbsp=args.strip_nbsp,
                strip_soft_breaks=args.strip_soft_breaks,
                unwrap_chunks=args.unwrap,
            )
        elif ext == ".pptx":
            rep = process_pptx(
                inp, out, eng, mode="clean",
                strip_nbsp=args.strip_nbsp,
                strip_soft_breaks=args.strip_soft_breaks,
            )
        else:
            print(f"Unsupported file type: {ext} (expected .docx or .pptx)", file=sys.stderr)
            return 2
        _print_report(rep, as_json=args.json)
        if not args.json:
            print(f"\nSaved: {out}")
        return 0

    if args.cmd == "fix":
        inp = Path(args.input)
        out = inp if args.in_place else (Path(args.output) if args.output else _default_output_path(inp, "fixed"))
        eng = ThaiLineBreakEngine(load_grammar_config(), lexicon_resolver=ZeroMemoryLexiconResolver(offline=True))
        ext = inp.suffix.lower()
        if ext == ".docx":
            rep = process_docx(
                inp, out, eng, mode="fix",
                fix_complex_script=True,
                fix_pagination=args.fix_pagination,
                thai_distribute=args.thai_distribute,
                align_left=args.align_left,
                hide_squiggles=args.hide_squiggles,
                preset=args.preset,
                force_font=args.font,
                digits=args.digits,
            )
        elif ext == ".pptx":
            rep = process_pptx(
                inp, out, eng, mode="fix",
                include_notes=args.include_notes,
                fix_lang=True,
                fix_layout=args.fix_layout,
                force_font=args.font,
                align_left=args.align_left,
                digits=args.digits,
            )
        else:
            print(f"Unsupported file type: {ext}", file=sys.stderr)
            return 2
        _print_report(rep, as_json=args.json)
        if not args.json:
            print(f"\nSaved: {out}")
        return 0

    eng = _build_engine(args)

    if args.cmd == "text":
        raw = Path(args.file).read_text(encoding="utf-8") if args.file else (
            args.input_text if args.input_text is not None else sys.stdin.read()
        )
        out_text, analyses = process_plain_text(
            raw, eng, mode=args.mode, width_chars=args.width,
            strip_nbsp=args.strip_nbsp, digits=args.digits,
        )
        if args.output:
            Path(args.output).write_text(out_text, encoding="utf-8")
            print(f"Saved: {args.output}")
        elif args.show_markers:
            res = eng.last_resolution
            if res:
                print(f"=== Zero-RAM API Lexicon: {len(res.verified)} verified via {', '.join(res.providers_used) or 'offline'} ({res.elapsed_ms} ms) ===")
            print("=== Semantic Chunks ===")
            for an in analyses:
                if an.chunks:
                    print(" | ".join(c.text for c in an.chunks if not c.is_space))
            print("\n=== Marked Output (· = U+2060 WJ, ␣ = U+00A0 NBSP, | = U+200B ZWSP) ===")
            print(out_text.replace(WJ, "·").replace(NBSP, "␣").replace(ZWSP, "|"))
        else:
            print(out_text)
        return 0

    if args.cmd == "audit":
        if args.text:
            an = eng.analyze(args.text)
            res = eng.last_resolution
            rep = DocxReport(
                file_path="<text>",
                mode="audit",
                paragraphs_scanned=1,
                compounds_protected=len(an.protected_compounds),
                function_words_glued=len(an.glued_function_words),
                nbsp_fixes=len(an.nbsp_fixes),
                orphan_risks_fixed=len(an.orphan_risks_fixed),
                api_verified_compounds=len(res.verified) if res else 0,
                api_providers_used=list(res.providers_used) if res else [],
                api_offline_fallback=res.offline_fallback if res else False,
                sample_compounds=an.protected_compounds,
                sample_glues=[f"{a} + {b}" for a, b in an.glued_function_words],
                long_unrecognized=an.long_unrecognized,
            )
            _print_report(rep, as_json=args.json)
            if not args.json:
                print("\nSemantic Chunks:")
                print("  " + " | ".join(c.text for c in an.chunks if not c.is_space))
            return 0

        if not args.input:
            print("Provide a .docx/.pptx path or --text", file=sys.stderr)
            return 2
        inp = Path(args.input)
        ext = inp.suffix.lower()
        if ext == ".docx":
            rep = process_docx(inp, None, eng, mode="audit", safety_margin=args.safety_margin)
        elif ext == ".pptx":
            rep = process_pptx(
                inp, None, eng, mode="audit",
                include_notes=args.include_notes, safety_margin=args.safety_margin,
            )
        else:
            print(f"Unsupported file type: {ext}", file=sys.stderr)
            return 2
        _print_report(rep, as_json=args.json)
        return 0

    if args.cmd == "wrap":
        inp = Path(args.input)
        out = inp if args.in_place else (Path(args.output) if args.output else _default_output_path(inp, "ตรวจแก้"))
        ext = inp.suffix.lower()
        if ext == ".docx":
            rep = process_docx(
                inp, out, eng,
                mode=args.mode,
                word_engine=args.word_engine,
                wrap_headings=args.wrap_headings,
                fix_complex_script=not args.no_fix_cs,
                fix_pagination=args.fix_pagination,
                thai_distribute=args.thai_distribute,
                align_left=args.align_left,
                hide_squiggles=args.hide_squiggles,
                preset=args.preset,
                force_font=args.font,
                digits=args.digits,
                safety_margin=args.safety_margin,
            )
        elif ext == ".pptx":
            rep = process_pptx(
                inp, out, eng,
                mode=args.mode,
                include_notes=args.include_notes,
                fix_lang=not args.no_fix_cs,
                fix_layout=args.fix_layout,
                force_font=args.font,
                align_left=args.align_left,
                digits=args.digits,
                reflow_existing_breaks=args.reflow_existing_breaks,
                safety_margin=args.safety_margin,
            )
        else:
            print(f"Unsupported file type: {ext}", file=sys.stderr)
            return 2
        _print_report(rep, as_json=args.json)
        if not args.json:
            print(f"\nSaved: {out}")
        return 0

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
