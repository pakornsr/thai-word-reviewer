"""
Thai Normalization, TCC-Safe Segmentation, Zero-RAM API-Backed Chunking Engine,
and Knuth-Plass Balanced Visual Line Breaker.
"""

from __future__ import annotations

import json
import re
import shutil
import subprocess
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, List, Optional, Sequence, Set, Tuple

from .lexicon_api import (
    LexiconResolution,
    ZeroMemoryLexiconResolver,
    extract_document_candidates,
    query_aiforthai_tlexplus,
)
from .width_metrics import (
    BOM,
    INVISIBLE_BREAK_CONTROLS,
    NBSP,
    THAI_COMBINING_MARKS,
    WJ,
    ZWSP,
    ThaiWidthEstimator,
    count_base_chars,
)

# =============================================================================
# Thai Character & Text Normalization (PUA U+F700-F71A, Sara Am, Tone Ordering)
# =============================================================================

THAI_RE = re.compile(r"[\u0E00-\u0E7F]")
THAI_ONLY_RE = re.compile(r"^[\u0E00-\u0E7F]+$")
NUMBER_RE = re.compile(r"^[+-]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?%?$")
THAI_DIGITS_RE = re.compile(r"^[๐-๙]+(?:[.,][๐-๙]+)?%?$")
LATIN_WORD_RE = re.compile(r"^[A-Za-z][A-Za-z0-9._/+&-]*$")
URL_OR_EMAIL_RE = re.compile(r"(?:https?://\S+|www\.\S+|\S+@\S+\.\S+)", re.IGNORECASE)

THAI_LEADING_VOWELS = set("\u0E40\u0E41\u0E42\u0E43\u0E44")
THAI_FOLLOW_ATTACH = set("\u0E30\u0E32\u0E33\u0E45\u0E46")
OPENING_PUNCT = set("([{“‘«\"'")
CLOSING_PUNCT = set(")]}”’»\"',.;:!?…")

# Legacy Private Use Area (WTT / old TH Sarabun / Angsana / Cordia Mac-Win PUA glyphs)
PUA_MAP: Dict[str, str] = {
    "\uf700": "\u0e10",  # ฐ without base
    "\uf701": "\u0e34", "\uf702": "\u0e35", "\uf703": "\u0e36", "\uf704": "\u0e37",
    "\uf705": "\u0e48", "\uf706": "\u0e49", "\uf707": "\u0e4a", "\uf708": "\u0e4b", "\uf709": "\u0e4c",
    "\uf70a": "\u0e48", "\uf70b": "\u0e49", "\uf70c": "\u0e4a", "\uf70d": "\u0e4b", "\uf70e": "\u0e4c",
    "\uf70f": "\u0e0d",  # ญ without base
    "\uf710": "\u0e31",  # ั
    "\uf711": "\u0e4d",  # ํ
    "\uf712": "\u0e47",  # ็
    "\uf713": "\u0e48", "\uf714": "\u0e49", "\uf715": "\u0e4a", "\uf716": "\u0e4b", "\uf717": "\u0e4c",
    "\uf718": "\u0e38", "\uf719": "\u0e39", "\uf71a": "\u0e3a",
}
_PUA_RE = re.compile("[" + "".join(PUA_MAP) + "]")

# Fix misordered tone mark before above/below vowel (e.g. ก่ี -> กี่, ปู่ -> ปู่)
_MISORDERED_TONE_VOWEL_RE = re.compile(r"([\u0E48-\u0E4B])([\u0E31\u0E34-\u0E3A])")
# Fix tone mark + nikahita + sara aa (e.g. นํ้า / น้ำ variants)
_DECOMPOSED_AM_RE = re.compile(r"([\u0E48-\u0E4B]?)\u0E4D\u0E32")
_DECOMPOSED_AM_TONE_AFTER_RE = re.compile(r"\u0E4D([\u0E48-\u0E4B])\u0E32")

_ARABIC_TO_THAI = str.maketrans("0123456789", "๐๑๒๓๔๕๖๗๘๙")
_THAI_TO_ARABIC = str.maketrans("๐๑๒๓๔๕๖๗๘๙", "0123456789")

# Standard Theeramunkong / PyThaiNLP Thai Character Cluster (TCC) regex
_TCC_PATTERNS = [
    r"เ[ก-ฮ]็[ก-ฮ]",
    r"เ[ก-ฮ][ก-ฮ]ี[่-๋]?ย",
    r"เ[ก-ฮ]ี[่-๋]?ย[ะ]?",
    r"เ[ก-ฮ]ื[่-๋]?อ[ะ]?",
    r"เ[ก-ฮ][ก-ฮ]?[่-๋]?า[ะ]?",
    r"เ[ก-ฮ][ก-ฮ]?[ิีึืุู]?[่-๋]?[ก-ฮ]์",
    r"เ[ก-ฮ][่-๋]?[ะาำ]?",
    r"แ[ก-ฮ]็[ก-ฮ]",
    r"แ[ก-ฮ][่-๋]?[ะ]?",
    r"โ[ก-ฮ][่-๋]?[ะ]?",
    r"[ใไ][ก-ฮ][่-๋]?",
    r"[ก-ฮ]ั[่-๋]?[ก-ฮ][ิุ]?์?",
    r"[ก-ฮ]็[ก-ฮ]?",
    r"[ก-ฮ][ิีึืุู][่-๋]?[ก-ฮ]?์",
    r"[ก-ฮ][ิีึืุู][่-๋]?",
    r"[ก-ฮ][่-๋]?[ะาำๅ]",
    r"[ก-ฮ][ิีึืุู]?[่-๋]?์",
    r"[ก-ฮ][่-๋]?[ก-ฮ]์",
    r"[ก-ฮ][่-๋]?",
    r".",
]
_TCC_RE = re.compile("|".join(_TCC_PATTERNS))

_THAI_ABBREV_RE = re.compile(
    r"(?:"
    r"พ\.ศ\.|ค\.ศ\.|ร\.ศ\.|จ\.ศ\.|"
    r"ม\.ค\.|ก\.พ\.|มี\.ค\.|เม\.ย\.|พ\.ค\.|มิ\.ย\.|"
    r"ก\.ค\.|ส\.ค\.|ก\.ย\.|ต\.ค\.|พ\.ย\.|ธ\.ค\.|"
    r"ตร\.กม\.|ตร\.ม\.|ตร\.ว\.|ลบ\.ม\.|กม\.|ซม\.|มม\.|กก\.|มก\.|มล\.|ชม\.|"
    r"บมจ\.|บจก\.|หจก\.|จก\.|รพ\.|สน\.|อบต\.|อบจ\.|กทม\.|"
    r"ศ\.ดร\.|รศ\.ดร\.|ผศ\.ดร\.|ดร\.|รศ\.|ผศ\.|ศ\.|อ\.|"
    r"นพ\.|พญ\.|ทพ\.|ทพญ\.|ภก\.|ภญ\.|สพ\.ญ\.|"
    r"พล\.ต\.อ\.|พล\.ต\.ท\.|พล\.ต\.ต\.|พ\.ต\.อ\.|พ\.ต\.ท\.|พ\.ต\.ต\.|"
    r"ร\.ต\.อ\.|ร\.ต\.ท\.|ร\.ต\.ต\.|พล\.อ\.|พล\.ท\.|พล\.ต\.|พ\.อ\.|พ\.ท\.|พ\.ต\.|"
    r"ม\.ร\.ว\.|ม\.ล\.|น\.ส\.|จ\.ส\.อ\.|"
    r"น\.|โทร\.|ถ\.|ซ\.|ต\.|จ\.|ม\.|ฯลฯ"
    r")"
)


def has_thai(text: str) -> bool:
    return bool(THAI_RE.search(text))


def strip_invisible(text: str, strip_nbsp: bool = False) -> str:
    out = text.replace(WJ, "").replace(ZWSP, "").replace(BOM, "")
    if strip_nbsp:
        out = out.replace(NBSP, " ")
    return out


def normalize_thai_chars(text: str) -> str:
    """
    Repair broken Thai encoding artifacts common in legacy Word/PowerPoint files:
      - Private Use Area glyphs (U+F700-U+F71A) -> standard Thai Unicode
      - Decomposed Sara Am (นิคหิต + า -> ำ) with proper tone-mark ordering
      - Misordered tone mark before above/below vowel -> consonant + vowel + tone
      - Duplicate consecutive identical tone marks / combining vowels
    """
    if not text:
        return text
    out = _PUA_RE.sub(lambda m: PUA_MAP[m.group()], text)
    out = _DECOMPOSED_AM_TONE_AFTER_RE.sub("\\1\u0E33", out)
    out = _DECOMPOSED_AM_RE.sub("\\1\u0E33", out)
    out = _MISORDERED_TONE_VOWEL_RE.sub(r"\2\1", out)
    return out


def convert_digits_safe(text: str, target: str) -> str:
    """Convert digits to 'thai' or 'arabic' while skipping URLs, emails, and Latin identifiers."""
    if target not in ("thai", "arabic") or not text:
        return text
    table = _ARABIC_TO_THAI if target == "thai" else _THAI_TO_ARABIC

    parts = re.split(r"(https?://\S+|www\.\S+|\S+@\S+\.\S+|[A-Za-z][A-Za-z0-9._/-]*)", text)
    out: List[str] = []
    for i, part in enumerate(parts):
        if i % 2 == 1:
            out.append(part)
        else:
            out.append(part.translate(table))
    return "".join(out)


def split_tcc(word: str) -> List[str]:
    """Split a Thai string into Thai Character Clusters (TCCs) without breaking grapheme clusters."""
    if not word:
        return []
    raw_clusters = _TCC_RE.findall(word)
    if len(raw_clusters) <= 1:
        return raw_clusters
    merged: List[str] = []
    for cl in raw_clusters:
        if merged and (
            cl.endswith("\u0E4C")
            or cl[0] in THAI_COMBINING_MARKS
            or cl[0] in THAI_FOLLOW_ATTACH
            or cl == "ๆ"
            or cl == "ฯ"
        ):
            merged[-1] += cl
        else:
            merged.append(cl)
    return merged


# =============================================================================
# Closed-Class Grammar Configuration (Tiny ~4 KB JSON, Zero Wordlist in RAM)
# =============================================================================

@dataclass
class GrammarConfig:
    keep_with_next_core: Set[str] = field(default_factory=set)
    keep_with_next_standard: Set[str] = field(default_factory=set)
    keep_with_next_strict: Set[str] = field(default_factory=set)
    keep_with_prev_always: Set[str] = field(default_factory=set)
    keep_with_prev_particles: Set[str] = field(default_factory=set)
    keep_with_prev_units: Set[str] = field(default_factory=set)
    titles: Set[str] = field(default_factory=set)
    ref_labels: Set[str] = field(default_factory=set)
    thai_months: Set[str] = field(default_factory=set)
    clause_connectors: Set[str] = field(default_factory=set)
    fixed_phrases: Set[str] = field(default_factory=set)
    extra_protect: Set[str] = field(default_factory=set)
    level: str = "standard"       # light | standard | strict
    wj_level: str = "smart"       # boundary | smart | strict
    use_zwsp: bool = False
    max_chunk_chars: int = 24
    prevent_widow: bool = True

    def active_keep_with_next(self) -> Set[str]:
        base = self.keep_with_next_core | self.titles | self.ref_labels
        if self.level == "light":
            return base
        if self.level == "strict":
            return base | self.keep_with_next_standard | self.keep_with_next_strict
        return base | self.keep_with_next_standard


def default_resources_dir() -> Path:
    return Path(__file__).resolve().parent.parent.parent / "resources"


def load_grammar_config(
    resources_dir: Optional[Path] = None,
    custom_dict_path: Optional[Path] = None,
    extra_protect: Sequence[str] = (),
    level: str = "standard",
    wj_level: str = "smart",
    use_zwsp: bool = False,
    max_chunk_chars: int = 24,
    prevent_widow: bool = True,
) -> GrammarConfig:
    rdir = resources_dir or default_resources_dir()
    data = json.loads((rdir / "thai_grammar_core.json").read_text(encoding="utf-8"))

    extra: Set[str] = set()
    if custom_dict_path and custom_dict_path.exists():
        for raw in custom_dict_path.read_text(encoding="utf-8").splitlines():
            s = raw.strip()
            if s and not s.startswith("#"):
                extra.add(s)
    for term in extra_protect:
        cleaned = term.strip()
        if cleaned:
            extra.add(cleaned)

    kwn = data.get("keep_with_next", {})
    kwp = data.get("keep_with_prev", {})
    return GrammarConfig(
        keep_with_next_core=set(kwn.get("core", [])),
        keep_with_next_standard=set(kwn.get("standard", [])),
        keep_with_next_strict=set(kwn.get("strict", [])),
        keep_with_prev_always=set(kwp.get("always", ["ๆ", "ฯ", "ฯลฯ"])),
        keep_with_prev_particles=set(kwp.get("particles", [])),
        keep_with_prev_units=set(kwp.get("units", [])),
        titles=set(data.get("titles", [])),
        ref_labels=set(data.get("ref_labels", [])),
        thai_months=set(data.get("thai_months", [])),
        clause_connectors=set(data.get("clause_connectors", [])),
        fixed_phrases=set(data.get("lexicalized_fixed_phrases", [])),
        extra_protect=extra,
        level=level,
        wj_level=wj_level,
        use_zwsp=use_zwsp,
        max_chunk_chars=max_chunk_chars,
        prevent_widow=prevent_widow,
    )


# =============================================================================
# 4-Tier Thai Tokenizer (Node ICU -> AI for Thai TLex+ -> PyThaiNLP -> Builtin)
# =============================================================================

class ThaiTokenizer:
    """Zero-bloat batched Thai tokenizer."""

    def __init__(self, backend: str = "auto", aiforthai_key: Optional[str] = None) -> None:
        self.aiforthai_key = aiforthai_key
        self.backend = self._resolve_backend(backend)
        self._pythainlp_tokenize = None
        if self.backend == "pythainlp":
            from pythainlp.tokenize import word_tokenize
            self._pythainlp_tokenize = word_tokenize

    @staticmethod
    def _resolve_backend(backend: str) -> str:
        if backend != "auto":
            return backend
        if shutil.which("node"):
            return "node-icu"
        try:
            import pythainlp  # noqa: F401
            return "pythainlp"
        except ImportError:
            return "builtin"

    def tokenize_batch(self, texts: Sequence[str]) -> List[List[str]]:
        if not texts:
            return []
        if self.backend == "node-icu":
            return self._tokenize_node_icu_batch(texts)
        if self.backend == "aiforthai":
            out: List[List[str]] = []
            for t in texts:
                if has_thai(t):
                    try:
                        toks = query_aiforthai_tlexplus(t, api_key=self.aiforthai_key)
                        if toks and "".join(toks) == t:
                            out.append(toks)
                            continue
                    except Exception:
                        pass
                out.append(self._tokenize_node_icu_batch([t])[0] if shutil.which("node") else self._tokenize_builtin(t))
            return out
        if self.backend == "pythainlp":
            return [list(self._pythainlp_tokenize(t, engine="newmm", keep_whitespace=True)) for t in texts]  # type: ignore
        return [self._tokenize_builtin(t) for t in texts]

    def _tokenize_node_icu_batch(self, texts: Sequence[str]) -> List[List[str]]:
        js = (
            "const fs = require('fs');"
            "const input = JSON.parse(fs.readFileSync(0, 'utf8'));"
            "const seg = new Intl.Segmenter('th', { granularity: 'word' });"
            "const out = input.map(t => [...seg.segment(t)].map(s => s.segment));"
            "process.stdout.write(JSON.stringify(out));"
        )
        try:
            proc = subprocess.run(
                ["node", "-e", js],
                input=json.dumps(list(texts), ensure_ascii=False),
                text=True,
                capture_output=True,
                check=True,
            )
            return json.loads(proc.stdout)
        except Exception:
            return [self._tokenize_builtin(t) for t in texts]

    def _tokenize_builtin(self, text: str) -> List[str]:
        tokens: List[str] = []
        parts = re.findall(r"[\u0E00-\u0E7F]+|\s+|[^\u0E00-\u0E7F\s]+", text)
        for part in parts:
            if not THAI_RE.search(part):
                tokens.append(part)
            else:
                tokens.extend(split_tcc(part))
        return tokens


# =============================================================================
# Core Linguistic Chunking Engine (Zero-RAM API-Backed)
# =============================================================================

@dataclass
class Chunk:
    subtokens: List[str]
    start: int
    end: int
    is_compound: bool = False
    has_glue_next: bool = False
    is_space: bool = False
    is_punct: bool = False
    glued_reasons: List[str] = field(default_factory=list)

    @property
    def text(self) -> str:
        return "".join(self.subtokens)

    @property
    def base_len(self) -> int:
        return count_base_chars(self.text)


@dataclass
class ParagraphAnalysis:
    original: str
    cleaned: str
    chunks: List[Chunk]
    protected_compounds: List[str] = field(default_factory=list)
    glued_function_words: List[Tuple[str, str]] = field(default_factory=list)
    nbsp_fixes: List[str] = field(default_factory=list)
    orphan_risks_fixed: List[str] = field(default_factory=list)
    long_unrecognized: List[str] = field(default_factory=list)


def _merge_atomic_patterns(text: str, tokens: List[str]) -> List[Tuple[str, int, int, List[str]]]:
    spans: List[Tuple[str, int, int]] = []
    pos = 0
    for tok in tokens:
        spans.append((tok, pos, pos + len(tok)))
        pos += len(tok)

    protected_intervals: List[Tuple[int, int]] = []
    for regex in (
        URL_OR_EMAIL_RE,
        _THAI_ABBREV_RE,
        re.compile(r"\d+(?:,\d{3})*(?:\.\d+)?%?"),
        re.compile(r"[๐-๙]+(?:\.[๐-๙]+)?%?"),
        re.compile(r"[A-Za-z]+(?:[-/_.][A-Za-z0-9]+)+"),
    ):
        for m in regex.finditer(text):
            protected_intervals.append((m.start(), m.end()))

    if not protected_intervals:
        return [(t, s, e, [t]) for t, s, e in spans]

    protected_intervals.sort()
    merged_iv: List[Tuple[int, int]] = []
    for s, e in protected_intervals:
        if merged_iv and s < merged_iv[-1][1]:
            merged_iv[-1] = (merged_iv[-1][0], max(merged_iv[-1][1], e))
        else:
            merged_iv.append((s, e))

    out: List[Tuple[str, int, int, List[str]]] = []
    iv_idx = 0
    i = 0
    n = len(spans)
    while i < n:
        tok, ts, te = spans[i]
        while iv_idx < len(merged_iv) and merged_iv[iv_idx][1] <= ts:
            iv_idx += 1
        if iv_idx < len(merged_iv):
            is_, ie = merged_iv[iv_idx]
            if is_ <= ts < ie:
                sub = [tok]
                cur_s, cur_e = ts, te
                j = i + 1
                while j < n and spans[j][1] < ie:
                    sub.append(spans[j][0])
                    cur_e = spans[j][2]
                    j += 1
                out.append((text[cur_s:cur_e], cur_s, cur_e, sub))
                i = j
                continue
        out.append((tok, ts, te, [tok]))
        i += 1
    return out


def _is_single_space(tok: str) -> bool:
    return tok == " " or tok == NBSP


def _is_number(tok: str) -> bool:
    return bool(NUMBER_RE.match(tok) or THAI_DIGITS_RE.match(tok))


def _is_punct_only(tok: str) -> bool:
    return bool(tok) and not tok.isspace() and all(not ch.isalnum() and not THAI_RE.match(ch) for ch in tok)


def _is_thai_word(tok: str) -> bool:
    return bool(tok) and bool(THAI_RE.search(tok)) and not tok.isspace()


def _is_open_punct(tok: str) -> bool:
    return len(tok) == 1 and tok in OPENING_PUNCT


def _is_close_punct(tok: str) -> bool:
    return len(tok) == 1 and tok in CLOSING_PUNCT


class ThaiLineBreakEngine:
    """
    Document-scoped Thai line-break engine powered by Zero-RAM Multi-API Lexicon.
    No static dictionary is held in RAM across runs; each document resolves only
    its own candidate compound n-grams on-demand.
    """

    def __init__(
        self,
        config: GrammarConfig,
        tokenizer: Optional[ThaiTokenizer] = None,
        lexicon_resolver: Optional[ZeroMemoryLexiconResolver] = None,
    ) -> None:
        self.config = config
        self.tokenizer = tokenizer or ThaiTokenizer(backend="auto")
        self.lexicon_resolver = lexicon_resolver or ZeroMemoryLexiconResolver()
        self.active_kwn = config.active_keep_with_next()
        self.last_resolution: Optional[LexiconResolution] = None

    def analyze_batch(self, texts: Sequence[str]) -> List[ParagraphAnalysis]:
        cleaned_list = [strip_invisible(t, strip_nbsp=True) for t in texts]
        tokenized_batch = self.tokenizer.tokenize_batch(cleaned_list)

        # Resolve ONLY the unique candidate compounds present in THIS document via live APIs
        candidates = extract_document_candidates(
            tokenized_batch,
            clause_connectors=self.config.clause_connectors,
        )
        # Filter out candidates already explicitly provided by user or tiny fixed phrases
        known_local = self.config.fixed_phrases | self.config.extra_protect
        to_query = candidates - known_local

        sample_text = "\n".join(c for c in cleaned_list if has_thai(c))[:3000]
        resolution = self.lexicon_resolver.resolve_candidates(to_query, sample_text_for_ner=sample_text)
        self.last_resolution = resolution

        # Ephemeral per-document compound set (discarded after this call returns!)
        ephemeral_compounds: Set[str] = known_local | set(resolution.verified.keys())

        # Include multi-token closed-class grammar words (e.g., เพื่อให้, ข้อที่, บทที่, วันที่, ล้านบาท)
        multi_match = set(ephemeral_compounds)
        for grp in (
            self.config.keep_with_next_core,
            self.config.keep_with_next_standard,
            self.config.ref_labels,
            self.config.titles,
            self.config.keep_with_prev_particles,
            self.config.keep_with_prev_units,
        ):
            for w in grp:
                if len(w) >= 3:
                    multi_match.add(w)

        max_mlen = max((len(w) for w in multi_match), default=0)

        results: List[ParagraphAnalysis] = []
        for orig, cleaned, toks in zip(texts, cleaned_list, tokenized_batch):
            results.append(
                self._analyze_tokenized(orig, cleaned, toks, ephemeral_compounds, multi_match, max_mlen)
            )
        return results

    def analyze(self, text: str) -> ParagraphAnalysis:
        return self.analyze_batch([text])[0]

    def _analyze_tokenized(
        self,
        original: str,
        cleaned: str,
        base_tokens: List[str],
        compounds: Set[str],
        multi_terms: Set[str],
        max_mlen: int,
    ) -> ParagraphAnalysis:
        if not cleaned or not has_thai(cleaned):
            ch = Chunk([cleaned], 0, len(cleaned)) if cleaned else None
            return ParagraphAnalysis(original=original, cleaned=cleaned, chunks=[ch] if ch else [])

        analysis = ParagraphAnalysis(original=original, cleaned=cleaned, chunks=[])
        atomic = _merge_atomic_patterns(cleaned, base_tokens)

        # Longest-match compound & multi-token glue word merging
        merged_chunks: List[Chunk] = []
        i = 0
        n = len(atomic)
        while i < n:
            tok_text, ts, te, sub = atomic[i]
            matched_end = -1
            matched_text = ""

            if not tok_text.isspace() and max_mlen > 0:
                acc = tok_text
                j = i + 1
                if acc in multi_terms:
                    matched_end = i
                    matched_text = acc
                while j < n and len(acc) < max_mlen:
                    nxt = atomic[j][0]
                    if nxt.isspace() and len(nxt) >= 2:
                        break
                    acc += nxt
                    if acc in multi_terms:
                        matched_end = j
                        matched_text = acc
                    j += 1

            if matched_end >= i:
                combined_subs: List[str] = []
                for k in range(i, matched_end + 1):
                    combined_subs.extend(atomic[k][3])
                end_pos = atomic[matched_end][2]
                is_multi_tok = matched_end > i or len(combined_subs) > 1
                is_real_compound = matched_text in compounds
                ch = Chunk(
                    subtokens=combined_subs,
                    start=ts,
                    end=end_pos,
                    is_compound=is_real_compound,
                    glued_reasons=[f"{'compound' if is_real_compound else 'multi'}:{matched_text}"],
                )
                merged_chunks.append(ch)
                if is_real_compound and (is_multi_tok or count_base_chars(matched_text) >= 6):
                    analysis.protected_compounds.append(matched_text)
                i = matched_end + 1
                continue

            ch = Chunk(
                subtokens=list(sub),
                start=ts,
                end=te,
                is_space=tok_text.isspace(),
                is_punct=_is_punct_only(tok_text),
            )
            if (
                _is_thai_word(tok_text)
                and THAI_ONLY_RE.match(tok_text)
                and count_base_chars(tok_text) >= 13
                and tok_text not in compounds
            ):
                analysis.long_unrecognized.append(tok_text)
            merged_chunks.append(ch)
            i += 1

        chunks = self._merge_structural_pairs(merged_chunks, analysis)
        chunks = self._apply_keep_with_next(chunks, analysis)
        chunks = self._apply_keep_with_prev(chunks, analysis)
        chunks = self._apply_punctuation_glue(chunks)
        if self.config.prevent_widow:
            chunks = self._prevent_paragraph_widow(chunks, analysis)

        analysis.chunks = chunks
        return analysis

    def _merge_two(self, a: Chunk, b: Chunk, reason: str, mark_glue_next: bool = False) -> Chunk:
        return Chunk(
            subtokens=a.subtokens + b.subtokens,
            start=a.start,
            end=b.end,
            is_compound=a.is_compound or b.is_compound,
            has_glue_next=a.has_glue_next or mark_glue_next,
            is_space=False,
            is_punct=False,
            glued_reasons=a.glued_reasons + b.glued_reasons + [reason],
        )

    def _merge_three_with_space(
        self, a: Chunk, sp: Chunk, b: Chunk, reason: str, mark_glue_next: bool = False
    ) -> Chunk:
        return Chunk(
            subtokens=a.subtokens + [NBSP] + b.subtokens,
            start=a.start,
            end=b.end,
            is_compound=a.is_compound or b.is_compound,
            has_glue_next=a.has_glue_next or mark_glue_next,
            is_space=False,
            is_punct=False,
            glued_reasons=a.glued_reasons + b.glued_reasons + [reason],
        )

    def _merge_structural_pairs(
        self, chunks: List[Chunk], analysis: ParagraphAnalysis
    ) -> List[Chunk]:
        units = self.config.keep_with_prev_units
        always_prev = self.config.keep_with_prev_always
        ref_labels = self.config.ref_labels
        titles = self.config.titles
        thai_months = self.config.thai_months

        out: List[Chunk] = []
        i = 0
        n = len(chunks)
        while i < n:
            cur = chunks[i]

            # 1) Maiyamok (ๆ) & Paiyan (ฯ / ฯลฯ) — W3C tlreq rule
            if cur.text in always_prev and out:
                if out[-1].is_space and _is_single_space(out[-1].text) and len(out) >= 2:
                    sp = out.pop()
                    prev = out.pop()
                    out.append(self._merge_three_with_space(prev, sp, cur, f"always_prev:{cur.text}"))
                    analysis.orphan_risks_fixed.append(f"{prev.text} {cur.text}")
                    analysis.nbsp_fixes.append(f"{prev.text} {cur.text}")
                    i += 1
                    continue
                elif not out[-1].is_space:
                    prev = out.pop()
                    out.append(self._merge_two(prev, cur, f"always_prev:{cur.text}"))
                    analysis.orphan_risks_fixed.append(f"{prev.text}{cur.text}")
                    i += 1
                    continue

            # 2) Reference labels & Titles (พ.ศ. 2569, ข้อที่ 1, ร้อยละ 25, ดร. สมชาย)
            if cur.text in ref_labels or cur.text in titles:
                if i + 2 < n and chunks[i + 1].is_space and _is_single_space(chunks[i + 1].text):
                    nxt = chunks[i + 2]
                    if not nxt.is_space and not nxt.is_punct:
                        if (cur.text in ref_labels and (_is_number(nxt.text) or nxt.base_len <= 10)) or (
                            cur.text in titles and nxt.base_len <= 14
                        ):
                            merged = self._merge_three_with_space(
                                cur, chunks[i + 1], nxt, f"label_title:{cur.text}"
                            )
                            analysis.nbsp_fixes.append(f"{cur.text} {nxt.text}")
                            if (
                                i + 4 < n
                                and chunks[i + 3].is_space
                                and _is_single_space(chunks[i + 3].text)
                                and (chunks[i + 4].text in units or chunks[i + 4].text in thai_months)
                            ):
                                merged = self._merge_three_with_space(
                                    merged, chunks[i + 3], chunks[i + 4], f"unit:{chunks[i + 4].text}"
                                )
                                analysis.nbsp_fixes.append(f"{nxt.text} {chunks[i + 4].text}")
                                out.append(merged)
                                i += 5
                                continue
                            out.append(merged)
                            i += 3
                            continue
                elif i + 1 < n and not chunks[i + 1].is_space and not chunks[i + 1].is_punct:
                    nxt = chunks[i + 1]
                    if cur.text in titles and nxt.base_len <= 14:
                        out.append(self._merge_two(cur, nxt, f"title:{cur.text}"))
                        i += 2
                        continue

            # 3) Numbers + Thai units / multipliers / Thai months
            if _is_number(cur.text):
                if i + 2 < n and chunks[i + 1].is_space and _is_single_space(chunks[i + 1].text):
                    nxt = chunks[i + 2]
                    if nxt.text in units or nxt.text in thai_months:
                        merged = self._merge_three_with_space(
                            cur, chunks[i + 1], nxt, f"num_unit:{nxt.text}"
                        )
                        analysis.nbsp_fixes.append(f"{cur.text} {nxt.text}")
                        if i + 3 < n and not chunks[i + 3].is_space and chunks[i + 3].text in units:
                            merged = self._merge_two(merged, chunks[i + 3], f"num_unit2:{chunks[i + 3].text}")
                            out.append(merged)
                            i += 4
                            continue
                        out.append(merged)
                        i += 3
                        continue
                    if nxt.text in {"ล้าน", "พันล้าน", "แสน", "หมื่น", "พัน", "ร้อย"} and i + 3 < n:
                        nxt2 = chunks[i + 3]
                        if nxt2.text in units:
                            m1 = self._merge_three_with_space(cur, chunks[i + 1], nxt, "num_mult")
                            m2 = self._merge_two(m1, nxt2, f"num_unit:{nxt2.text}")
                            analysis.nbsp_fixes.append(f"{cur.text} {nxt.text}{nxt2.text}")
                            out.append(m2)
                            i += 4
                            continue
                elif i + 1 < n and chunks[i + 1].text in units:
                    out.append(self._merge_two(cur, chunks[i + 1], f"num_unit:{chunks[i + 1].text}"))
                    i += 2
                    continue

            out.append(cur)
            i += 1
        return out

    def _apply_keep_with_next(
        self, chunks: List[Chunk], analysis: ParagraphAnalysis
    ) -> List[Chunk]:
        kwn = self.active_kwn
        max_len = self.config.max_chunk_chars
        cross_space_kwn = self.config.keep_with_next_core | self.config.titles | self.config.ref_labels

        result: List[Chunk] = []
        i = len(chunks) - 1
        while i >= 0:
            cur = chunks[i]
            cur_text = cur.text

            if cur_text in kwn and result:
                nxt = result[-1]
                if not nxt.is_space and not nxt.is_punct:
                    combined_len = cur.base_len + nxt.base_len
                    allow = combined_len <= max_len or (
                        cur_text in cross_space_kwn
                        and cur.base_len <= 5
                        and combined_len <= max_len + 8
                    )
                    if allow:
                        result.pop()
                        result.append(self._merge_two(cur, nxt, f"kwn:{cur_text}", mark_glue_next=True))
                        analysis.glued_function_words.append((cur_text, nxt.text))
                        i -= 1
                        continue
                elif (
                    nxt.is_space
                    and _is_single_space(nxt.text)
                    and len(result) >= 2
                    and cur_text in cross_space_kwn
                ):
                    target = result[-2]
                    if not target.is_space and not target.is_punct:
                        is_mixed_or_short = (
                            bool(LATIN_WORD_RE.match(target.text))
                            or _is_number(target.text)
                            or target.base_len <= 14
                        )
                        combined_len = cur.base_len + 1 + target.base_len
                        if is_mixed_or_short and combined_len <= max_len + 4:
                            sp = result.pop()
                            tgt = result.pop()
                            result.append(
                                self._merge_three_with_space(
                                    cur, sp, tgt, f"kwn_nbsp:{cur_text}", mark_glue_next=True
                                )
                            )
                            analysis.glued_function_words.append((cur_text, tgt.text))
                            analysis.nbsp_fixes.append(f"{cur_text} {tgt.text}")
                            i -= 1
                            continue

            result.append(cur)
            i -= 1

        result.reverse()
        return result

    def _apply_keep_with_prev(
        self, chunks: List[Chunk], analysis: ParagraphAnalysis
    ) -> List[Chunk]:
        particles = self.config.keep_with_prev_particles
        max_len = self.config.max_chunk_chars
        out: List[Chunk] = []

        for cur in chunks:
            if cur.text in particles and out:
                if not out[-1].is_space and not out[-1].is_punct:
                    if out[-1].base_len + cur.base_len <= max_len:
                        prev = out.pop()
                        out.append(self._merge_two(prev, cur, f"kwp:{cur.text}"))
                        analysis.orphan_risks_fixed.append(f"{prev.text}{cur.text}")
                        continue
                elif (
                    out[-1].is_space
                    and _is_single_space(out[-1].text)
                    and len(out) >= 2
                    and not out[-2].is_space
                    and not out[-2].is_punct
                    and out[-2].base_len + 1 + cur.base_len <= max_len
                ):
                    sp = out.pop()
                    prev = out.pop()
                    out.append(self._merge_three_with_space(prev, sp, cur, f"kwp_nbsp:{cur.text}"))
                    analysis.orphan_risks_fixed.append(f"{prev.text} {cur.text}")
                    analysis.nbsp_fixes.append(f"{prev.text} {cur.text}")
                    continue
            out.append(cur)
        return out

    def _apply_punctuation_glue(self, chunks: List[Chunk]) -> List[Chunk]:
        step1: List[Chunk] = []
        for cur in chunks:
            if _is_close_punct(cur.text) and step1 and not step1[-1].is_space:
                prev = step1.pop()
                step1.append(self._merge_two(prev, cur, "close_punct"))
            else:
                step1.append(cur)

        step2: List[Chunk] = []
        i = 0
        n = len(step1)
        while i < n:
            cur = step1[i]
            if _is_open_punct(cur.text) and i + 1 < n and not step1[i + 1].is_space:
                step2.append(self._merge_two(cur, step1[i + 1], "open_punct"))
                i += 2
                continue
            step2.append(cur)
            i += 1
        return step2

    def _prevent_paragraph_widow(
        self, chunks: List[Chunk], analysis: ParagraphAnalysis
    ) -> List[Chunk]:
        if len(chunks) < 2:
            return chunks
        last_idx = len(chunks) - 1
        while last_idx >= 0 and chunks[last_idx].is_space:
            last_idx -= 1
        if last_idx <= 0:
            return chunks
        last = chunks[last_idx]
        if last.base_len > 5 or last.is_punct:
            return chunks

        prev_idx = last_idx - 1
        if not chunks[prev_idx].is_space:
            prev = chunks[prev_idx]
            if prev.base_len + last.base_len <= self.config.max_chunk_chars + 2:
                merged = self._merge_two(prev, last, "widow_guard")
                analysis.orphan_risks_fixed.append(f"[widow] {prev.text}{last.text}")
                return chunks[:prev_idx] + [merged] + chunks[last_idx + 1 :]
        elif (
            _is_single_space(chunks[prev_idx].text)
            and prev_idx - 1 >= 0
            and not chunks[prev_idx - 1].is_space
        ):
            prev = chunks[prev_idx - 1]
            if prev.base_len + 1 + last.base_len <= self.config.max_chunk_chars:
                merged = self._merge_three_with_space(prev, chunks[prev_idx], last, "widow_guard_nbsp")
                analysis.orphan_risks_fixed.append(f"[widow] {prev.text} {last.text}")
                return chunks[: prev_idx - 1] + [merged] + chunks[last_idx + 1 :]
        return chunks

    # -------------------------------------------------------------------------
    # Rendering & Index Mapping
    # -------------------------------------------------------------------------

    def render_chunk_unicode(self, chunk: Chunk) -> str:
        if chunk.is_space:
            return chunk.text

        wj_level = self.config.wj_level
        parts: List[str] = []
        for sub in chunk.subtokens:
            if sub == NBSP or sub == " ":
                parts.append(NBSP)
                continue
            if not has_thai(sub):
                parts.append(sub)
                continue
            need_tcc = (wj_level == "strict" and THAI_ONLY_RE.match(sub)) or (
                wj_level == "smart"
                and chunk.is_compound
                and len(chunk.subtokens) == 1
                and THAI_ONLY_RE.match(sub)
                and count_base_chars(sub) >= 9
            )
            parts.append(WJ.join(split_tcc(sub)) if need_tcc else sub)

        out_pieces: List[str] = []
        for idx, piece in enumerate(parts):
            if idx > 0:
                prev_piece = parts[idx - 1]
                if (
                    prev_piece != NBSP
                    and piece != NBSP
                    and not (piece and piece[0] in CLOSING_PUNCT)
                    and not (prev_piece and prev_piece[-1] in OPENING_PUNCT)
                ):
                    out_pieces.append(WJ)
            out_pieces.append(piece)
        return "".join(out_pieces)

    def render_unicode_text(self, analysis: ParagraphAnalysis) -> str:
        if not analysis.chunks:
            return analysis.cleaned
        rendered: List[str] = []
        for idx, ch in enumerate(analysis.chunks):
            txt = self.render_chunk_unicode(ch)
            if (
                self.config.use_zwsp
                and idx > 0
                and not ch.is_space
                and not analysis.chunks[idx - 1].is_space
                and has_thai(txt)
                and has_thai(analysis.chunks[idx - 1].text)
            ):
                rendered.append(ZWSP)
            rendered.append(txt)
        return "".join(rendered)

    def compute_run_operations(
        self,
        analysis: ParagraphAnalysis,
        break_after_chunk_indices: Optional[Set[int]] = None,
    ) -> Tuple[Set[int], Set[int], Set[int], Set[int]]:
        """
        Map chunk protections back onto exact character indices of `analysis.cleaned`.
        Returns (nbsp_pos, wj_before, zwsp_before, br_before).
        """
        nbsp_pos: Set[int] = set()
        wj_before: Set[int] = set()
        zwsp_before: Set[int] = set()
        br_before: Set[int] = set()
        break_after = break_after_chunk_indices or set()

        cleaned = analysis.cleaned
        wj_level = self.config.wj_level

        for c_idx, ch in enumerate(analysis.chunks):
            if ch.is_space:
                continue

            pos = ch.start
            prev_was_space = False
            for s_idx, sub in enumerate(ch.subtokens):
                actual_len = 1 if sub == NBSP else len(sub)
                if sub == NBSP or sub == " ":
                    if pos < len(cleaned) and cleaned[pos] == " ":
                        nbsp_pos.add(pos)
                    prev_was_space = True
                    pos += actual_len
                    continue

                if (
                    s_idx > 0
                    and not prev_was_space
                    and pos > 0
                    and not (sub and sub[0] in CLOSING_PUNCT)
                    and not (cleaned[pos - 1] in OPENING_PUNCT)
                ):
                    wj_before.add(pos)

                if has_thai(sub) and THAI_ONLY_RE.match(sub):
                    need_tcc = (wj_level == "strict") or (
                        wj_level == "smart"
                        and ch.is_compound
                        and len(ch.subtokens) == 1
                        and count_base_chars(sub) >= 9
                    )
                    if need_tcc:
                        tccs = split_tcc(sub)
                        t_pos = pos
                        for t_idx, cl in enumerate(tccs):
                            if t_idx > 0:
                                wj_before.add(t_pos)
                            t_pos += len(cl)

                prev_was_space = False
                pos += actual_len

            if (
                self.config.use_zwsp
                and c_idx > 0
                and not analysis.chunks[c_idx - 1].is_space
                and has_thai(ch.text)
                and has_thai(analysis.chunks[c_idx - 1].text)
                and (c_idx - 1) not in break_after
            ):
                zwsp_before.add(ch.start)

        for b_idx in sorted(break_after):
            next_idx = b_idx + 1
            while next_idx < len(analysis.chunks) and analysis.chunks[next_idx].is_space:
                next_idx += 1
            if next_idx < len(analysis.chunks):
                target_pos = analysis.chunks[next_idx].start
                if target_pos > 0:
                    br_before.add(target_pos)
                    wj_before.discard(target_pos)
                    zwsp_before.discard(target_pos)

        return nbsp_pos, wj_before, zwsp_before, br_before


# =============================================================================
# Knuth-Plass Balanced Visual Line Breaker
# =============================================================================

def compute_balanced_breaks(
    analysis: ParagraphAnalysis,
    max_width_pt: float,
    font_size_pt: float,
    font_name: str = "",
    bold: bool = False,
    estimator: Optional[ThaiWidthEstimator] = None,
    safety_margin: float = 0.93,
    is_heading: bool = False,
    kwn_words: Optional[Set[str]] = None,
) -> Tuple[Set[int], List[str]]:
    """
    Knuth-Plass-style dynamic programming line breaker over semantic Thai chunks.
    Returns (chunk_indices_to_break_after, preview_lines).
    """
    chunks = analysis.chunks
    if not chunks or max_width_pt <= 0:
        return set(), [analysis.cleaned]

    est = estimator or ThaiWidthEstimator()
    eff_width = max_width_pt * safety_margin

    items: List[Tuple[int, Chunk, float, bool]] = []
    had_space = False
    for idx, ch in enumerate(chunks):
        if ch.is_space:
            had_space = True
            continue
        w = est.measure_pt(ch.text, font_size_pt, font_name, bold)
        items.append((idx, ch, w, had_space))
        had_space = False

    if not items:
        return set(), [analysis.cleaned]

    space_w = est.measure_pt(" ", font_size_pt, font_name, bold)

    def line_width(start_i: int, end_i: int) -> float:
        w = 0.0
        for k in range(start_i, end_i):
            if k > start_i and items[k][3]:
                w += space_w
            w += items[k][2]
        return w

    def line_base_chars(start_i: int, end_i: int) -> int:
        return sum(items[k][1].base_len for k in range(start_i, end_i))

    def line_text(start_i: int, end_i: int) -> str:
        s: List[str] = []
        for k in range(start_i, end_i):
            if k > start_i and items[k][3]:
                s.append(" ")
            s.append(items[k][1].text)
        return "".join(s)

    n = len(items)
    total_w = line_width(0, n)
    if total_w <= eff_width:
        return set(), [line_text(0, n)]

    min_lines = 1
    cur_w = 0.0
    for k in range(n):
        add = items[k][2] + (space_w if cur_w > 0 and items[k][3] else 0.0)
        if cur_w > 0 and cur_w + add > eff_width:
            min_lines += 1
            cur_w = items[k][2]
        else:
            cur_w += add

    balance_mode = is_heading or min_lines <= 4
    ideal_w = min(eff_width * 0.94, max(eff_width * 0.45, total_w / max(min_lines, 1)))

    INF = 1e18
    dp: List[float] = [INF] * (n + 1)
    prev: List[int] = [-1] * (n + 1)
    dp[0] = 0.0
    kwn = kwn_words or set()

    for j in range(1, n + 1):
        is_last_line = j == n
        for i in range(j - 1, -1, -1):
            w = line_width(i, j)
            if w > eff_width and j - i > 1:
                break

            if balance_mode:
                ratio_diff = ((ideal_w - w) if is_last_line else (w - ideal_w)) / eff_width
                weight = (110.0 if is_heading else 65.0) if is_last_line else (130.0 if is_heading else 85.0)
                cost = (ratio_diff ** 2) * weight
            else:
                cost = 0.0 if is_last_line else ((max(0.0, (eff_width - w) / eff_width)) ** 2) * 120.0

            if is_last_line and min_lines >= 2:
                bchars = line_base_chars(i, j)
                if bchars < 6 or w < eff_width * 0.24:
                    cost += 350.0
                elif bchars < 9 and w < eff_width * 0.32:
                    cost += 90.0

            if not is_last_line and w < eff_width * 0.35:
                cost += 120.0

            if not is_last_line:
                next_item = items[j]
                if next_item[3]:
                    cost -= 14.0
                if next_item[1].has_glue_next:
                    cost -= 10.0
                if items[j - 1][1].text in kwn:
                    cost += 500.0

            cost += 18.0
            total_cost = dp[i] + cost
            if total_cost < dp[j]:
                dp[j] = total_cost
                prev[j] = i

    ranges: List[Tuple[int, int]] = []
    cur = n
    while cur > 0:
        p = prev[cur]
        if p < 0:
            p = cur - 1
        ranges.append((p, cur))
        cur = p
    ranges.reverse()

    break_after_orig: Set[int] = set()
    preview_lines: List[str] = []
    for r_idx, (s, e) in enumerate(ranges):
        preview_lines.append(line_text(s, e))
        if r_idx < len(ranges) - 1:
            break_after_orig.add(items[e - 1][0])

    return break_after_orig, preview_lines


def process_plain_text(
    text: str,
    engine: ThaiLineBreakEngine,
    mode: str = "unicode",      # unicode | hybrid | visual | clean
    width_chars: int = 48,
    strip_nbsp: bool = False,
    normalize_chars: bool = True,
    digits: Optional[str] = None,
) -> Tuple[str, List[ParagraphAnalysis]]:
    if mode == "clean":
        return strip_invisible(text, strip_nbsp=strip_nbsp), []

    work = normalize_thai_chars(text) if normalize_chars else text
    if digits:
        work = convert_digits_safe(work, digits)

    lines = work.split("\n")
    analyses = engine.analyze_batch(lines)
    estimator = ThaiWidthEstimator()
    max_width_pt = width_chars * 8.54

    out_lines: List[str] = []
    for line, analysis in zip(lines, analyses):
        if not line.strip() or not has_thai(line):
            out_lines.append(line)
            continue
        if mode == "unicode":
            out_lines.append(engine.render_unicode_text(analysis))
        else:
            breaks, _ = compute_balanced_breaks(
                analysis,
                max_width_pt=max_width_pt,
                font_size_pt=14.0,
                estimator=estimator,
                safety_margin=0.98,
                is_heading=(len(analysis.cleaned) <= width_chars * 2.5),
                kwn_words=engine.active_kwn,
            )
            buf: List[str] = []
            for idx, ch in enumerate(analysis.chunks):
                if mode == "hybrid":
                    buf.append(engine.render_chunk_unicode(ch))
                else:
                    buf.append(ch.text.replace(" ", NBSP) if (NBSP in ch.subtokens) else ch.text)
                if idx in breaks:
                    buf.append("\n")
            out_lines.append(re.sub(r"\n[ ]+", "\n", "".join(buf)))

    return "\n".join(out_lines), analyses
