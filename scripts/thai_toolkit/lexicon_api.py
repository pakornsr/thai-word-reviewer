"""
Zero-RAM Multi-API Thai Lexicon & NLP Resolver.

Design principle:
  NEVER bundle or load huge static Thai dictionaries or multi-MB neural models
  into memory. Instead, extract only the unique candidate n-grams present in
  the current document (typically 40-200 terms, <10 KB) and resolve them
  on-demand across live public APIs:

  Free (No API Key Required):
    1. Thai Wiktionary MediaWiki API   (th.wiktionary.org/w/api.php, 50 terms/request)
    2. Thai Wikipedia MediaWiki API    (th.wikipedia.org/w/api.php, 50 terms/request)
    3. Wikidata Thai Entity API        (www.wikidata.org/w/api.php, selective fallback)
    4. O(1)-RAM Streaming CC0 Lexicon  (streams remote words_th.txt line-by-line,
                                        discarding non-matching lines immediately;
                                        peak lexicon RAM = ~64 bytes!)

  Optional (Activated automatically when ENV API key is set):
    5. NECTEC AI for Thai API          (AIFORTHAI_API_KEY: TLex+ segmentation & ThaiNER)
    6. Longdo Spell Checker API        (LONGDO_API_KEY: official JSON Thai spell check)

  Optional Disk-Only Cache:
    - SQLite file on disk (--cache-db) with TTL; NEVER loaded into RAM.
    - Default is completely stateless (no disk cache, no persistent memory).
"""

from __future__ import annotations

import concurrent.futures
import json
import os
import re
import sqlite3
import time
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass, field
from pathlib import Path
from typing import Dict, Iterable, List, Optional, Sequence, Set, Tuple

USER_AGENT = (
    "thai-word-reviewer/2.0 "
    "(https://github.com/pakornsr/thai-word-reviewer; zero-ram Thai lexicon resolver)"
)

DEFAULT_STREAM_CC0_URLS = (
    "https://raw.githubusercontent.com/PyThaiNLP/pythainlp/dev/pythainlp/corpus/words_th.txt",
)

THAI_ONLY_RE = re.compile(r"^[\u0E00-\u0E7F]+$")
THAI_CHAR_RE = re.compile(r"[\u0E00-\u0E7F]")

# Combining marks have zero visual base width
_COMBINING = set(
    "\u0E31\u0E34\u0E35\u0E36\u0E37\u0E38\u0E39\u0E3A"
    "\u0E47\u0E48\u0E49\u0E4A\u0E4B\u0E4C\u0E4D\u0E4E"
)


def _base_len(s: str) -> int:
    return sum(1 for ch in s if ch not in _COMBINING)


@dataclass
class LexiconResolution:
    """Result of resolving a document's candidate compounds via live APIs."""
    verified: Dict[str, str] = field(default_factory=dict)  # term -> provider source
    candidates_queried: int = 0
    providers_used: List[str] = field(default_factory=list)
    provider_errors: Dict[str, str] = field(default_factory=dict)
    cache_hits: int = 0
    elapsed_ms: int = 0
    offline_fallback: bool = False


@dataclass
class SpellIssue:
    word: str
    offset: int
    length: int
    suggestions: List[str] = field(default_factory=list)
    provider: str = "longdo"


# =============================================================================
# Optional Disk-Only SQLite TTL Cache (Zero RAM Resident Table)
# =============================================================================

class SQLiteDiskCache:
    """Stores term lookup results on disk only; never loads full table into memory."""

    def __init__(self, db_path: Path, ttl_seconds: int = 30 * 86400) -> None:
        self.db_path = db_path
        self.ttl_seconds = ttl_seconds
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        with self._connect() as conn:
            conn.execute(
                """
                CREATE TABLE IF NOT EXISTS lexicon_cache (
                    term TEXT PRIMARY KEY,
                    found INTEGER NOT NULL,
                    source TEXT NOT NULL,
                    expires_at INTEGER NOT NULL
                )
                """
            )

    def _connect(self) -> sqlite3.Connection:
        return sqlite3.connect(str(self.db_path), timeout=5.0)

    def get_many(self, terms: Sequence[str]) -> Dict[str, Tuple[bool, str]]:
        if not terms:
            return {}
        now = int(time.time())
        out: Dict[str, Tuple[bool, str]] = {}
        with self._connect() as conn:
            # Chunk into batches of 400 to respect SQLite SQL parameter limits
            for i in range(0, len(terms), 400):
                batch = terms[i : i + 400]
                placeholders = ",".join("?" for _ in batch)
                rows = conn.execute(
                    f"SELECT term, found, source FROM lexicon_cache "
                    f"WHERE term IN ({placeholders}) AND expires_at > ?",
                    (*batch, now),
                ).fetchall()
                for term, found, source in rows:
                    out[term] = (bool(found), source)
        return out

    def put_many(self, items: Iterable[Tuple[str, bool, str]]) -> None:
        exp = int(time.time()) + self.ttl_seconds
        rows = [(t, 1 if f else 0, src, exp) for t, f, src in items]
        if not rows:
            return
        with self._connect() as conn:
            conn.executemany(
                "INSERT OR REPLACE INTO lexicon_cache (term, found, source, expires_at) "
                "VALUES (?, ?, ?, ?)",
                rows,
            )


# =============================================================================
# Candidate Extraction (Strictly Document-Scoped, Tiny Memory)
# =============================================================================

def extract_document_candidates(
    tokenized_paragraphs: Sequence[Sequence[str]],
    clause_connectors: Set[str],
    max_ngram: int = 4,
    min_base_chars: int = 4,
    max_base_chars: int = 20,
    max_candidates: int = 350,
) -> Set[str]:
    """
    Generate unique candidate Thai compound n-grams from tokenized paragraphs.
    Memory is bounded strictly by the unique n-grams in the current document.
    """
    candidates: Set[str] = set()

    for tokens in tokenized_paragraphs:
        n = len(tokens)
        for i in range(n):
            t0 = tokens[i]
            if not t0 or not THAI_ONLY_RE.match(t0):
                continue
            # Never start a compound candidate with a bare clause conjunction/preposition
            # (e.g. และ, หรือ, แต่, ใน, ของ, ที่, ซึ่ง) unless it's a longer multi-token
            # phrase handled separately; prevents Wikipedia titles like "ใน..." false merges.
            if t0 in clause_connectors:
                continue

            acc = t0
            for span in range(2, max_ngram + 1):
                j = i + span - 1
                if j >= n:
                    break
                tj = tokens[j]
                if not tj or not THAI_ONLY_RE.match(tj):
                    break
                # Don't end a candidate compound on a bare trailing clause connector
                # (except multi-part forms like ขึ้นอยู่กับ, สอดคล้องกับ, ส่งผลให้, นำไปสู่)
                acc += tj
                bl = _base_len(acc)
                if bl > max_base_chars:
                    break
                if bl >= min_base_chars and tj not in {"และ", "หรือ", "แต่", "ใน", "ของ", "ซึ่ง", "ว่า", "หาก", "ถ้า", "เมื่อ", "เพื่อ", "สำหรับ"}:
                    candidates.add(acc)
                    if len(candidates) >= max_candidates:
                        return candidates
    return candidates


# =============================================================================
# Individual Live API Providers
# =============================================================================

def _http_get_json(url: str, headers: Optional[Dict[str, str]] = None, timeout: float = 6.0) -> dict:
    req_headers = {"User-Agent": USER_AGENT, "Accept": "application/json"}
    if headers:
        req_headers.update(headers)
    req = urllib.request.Request(url, headers=req_headers, method="GET")
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8", errors="replace"))


def _http_post_json(
    url: str,
    payload: dict,
    headers: Optional[Dict[str, str]] = None,
    as_form: bool = False,
    timeout: float = 8.0,
) -> dict:
    req_headers = {"User-Agent": USER_AGENT, "Accept": "application/json"}
    if as_form:
        data = urllib.parse.urlencode(payload).encode("utf-8")
        req_headers["Content-Type"] = "application/x-www-form-urlencoded"
    else:
        data = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        req_headers["Content-Type"] = "application/json"
    if headers:
        req_headers.update(headers)
    req = urllib.request.Request(url, data=data, headers=req_headers, method="POST")
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8", errors="replace"))


def query_mediawiki_batch(
    api_base: str,
    terms: Sequence[str],
    provider_name: str,
    timeout: float = 6.0,
    batch_size: int = 50,
) -> Dict[str, str]:
    """
    Query MediaWiki action=query (Thai Wiktionary or Thai Wikipedia) in batches of 50.
    Returns {term: provider_name} for every existing headword or valid redirect.
    """
    found: Dict[str, str] = {}
    if not terms:
        return found

    for i in range(0, len(terms), batch_size):
        batch = terms[i : i + batch_size]
        params = urllib.parse.urlencode(
            {
                "action": "query",
                "titles": "|".join(batch),
                "redirects": "1",
                "format": "json",
                "formatversion": "2",
            }
        )
        data = _http_get_json(f"{api_base}?{params}", timeout=timeout)
        q = data.get("query", {})

        # Map normalized/redirected titles back to original candidate terms
        norm_map: Dict[str, str] = {}
        for item in q.get("normalized", []):
            norm_map[item.get("to", "")] = item.get("from", "")

        redir_to_from: Dict[str, List[str]] = {}
        for item in q.get("redirects", []):
            src = item.get("from", "")
            dst = item.get("to", "")
            orig = norm_map.get(src, src)
            redir_to_from.setdefault(dst, []).append(orig)

        batch_set = set(batch)
        for page in q.get("pages", []):
            if page.get("missing") or page.get("invalid"):
                continue
            title = page.get("title", "")
            # Ignore obvious disambiguation pages on Wikipedia
            if "(แก้ความกำกวม)" in title:
                continue
            if title in batch_set:
                found[title] = provider_name
            orig_norm = norm_map.get(title)
            if orig_norm and orig_norm in batch_set:
                found[orig_norm] = provider_name
            for orig_r in redir_to_from.get(title, []):
                if orig_r in batch_set:
                    found[orig_r] = provider_name

    return found


def query_wikidata_terms(
    terms: Sequence[str],
    timeout: float = 5.0,
    max_queries: int = 8,
) -> Dict[str, str]:
    """
    Selectively and concurrently query Wikidata Thai entity labels for unresolved
    proper nouns / modern technical compounds (preferring clean 7-16 char compounds).
    """
    found: Dict[str, str] = {}
    # Prefer realistic compound lengths (7-16 chars) over long 4-gram sentence fragments
    selected = sorted(
        terms,
        key=lambda t: (0 if 7 <= len(t) <= 16 else 1, abs(len(t) - 11)),
    )[:max_queries]
    if not selected:
        return found

    def _lookup_one(term: str) -> Optional[str]:
        params = urllib.parse.urlencode(
            {
                "action": "wbsearchentities",
                "search": term,
                "language": "th",
                "strictlanguage": "1",
                "limit": "3",
                "format": "json",
            }
        )
        data = _http_get_json(f"https://www.wikidata.org/w/api.php?{params}", timeout=timeout)
        for hit in data.get("search", []):
            label = hit.get("label", "")
            match_txt = (hit.get("match") or {}).get("text", "")
            if label == term or match_txt == term:
                return term
        return None

    with concurrent.futures.ThreadPoolExecutor(max_workers=min(6, len(selected))) as pool:
        futs = [pool.submit(_lookup_one, t) for t in selected]
        for fut in concurrent.futures.as_completed(futs):
            try:
                matched = fut.result()
                if matched:
                    found[matched] = "wikidata"
            except Exception:
                continue
    return found


def stream_remote_cc0_lexicon(
    candidates: Set[str],
    urls: Sequence[str] = DEFAULT_STREAM_CC0_URLS,
    timeout: float = 8.0,
) -> Dict[str, str]:
    """
    TRUE O(1)-RAM STREAMING SET INTERSECTION:
    Streams remote CC0 Thai wordlists line-by-line from HTTP without ever storing
    the remote dictionary in memory. Keeps ONLY words matching `candidates` and
    terminates the HTTP stream early as soon as all candidates are resolved.
    """
    found: Dict[str, str] = {}
    if not candidates:
        return found

    pending = set(candidates)
    for url in urls:
        if not pending:
            break
        req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT}, method="GET")
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            for raw_line in resp:
                # Single-line streaming buffer (~40 bytes peak for dictionary entry)
                w = raw_line.decode("utf-8", errors="ignore").strip()
                if w and w in pending:
                    found[w] = "stream-cc0"
                    pending.discard(w)
                    if not pending:
                        break
    return found


def query_aiforthai_tlexplus(
    text: str,
    api_key: Optional[str] = None,
    timeout: float = 8.0,
) -> Optional[List[str]]:
    """
    Server-side NECTEC AI for Thai TLex+ word segmentation (zero local ML models).
    Requires AIFORTHAI_API_KEY env var or explicit api_key.
    """
    key = api_key or os.environ.get("AIFORTHAI_API_KEY", "").strip()
    if not key or not text.strip():
        return None
    data = _http_post_json(
        "https://api.aiforthai.in.th/tlexplus",
        {"text": text},
        headers={"Apikey": key},
        as_form=True,
        timeout=timeout,
    )
    tokens = data.get("tokens")
    if isinstance(tokens, list):
        return [str(t) for t in tokens if t]
    return None


def query_aiforthai_ner(
    text: str,
    api_key: Optional[str] = None,
    timeout: float = 8.0,
) -> Set[str]:
    """
    Server-side NECTEC AI for Thai Named Entity Recognition (ThaiNER).
    Extracts Person, Organization, Location, and Law names so they are protected
    automatically from breaking across lines.
    """
    key = api_key or os.environ.get("AIFORTHAI_API_KEY", "").strip()
    if not key or not text.strip():
        return set()
    params = urllib.parse.urlencode({"text": text[:3000]})
    data = _http_get_json(
        f"https://api.aiforthai.in.th/thainer-v2?{params}",
        headers={"Apikey": key},
        timeout=timeout,
    )
    entities: Set[str] = set()
    # Handle standard ThaiNER BIO tagged response formats
    if isinstance(data, dict):
        words = data.get("words") or data.get("tokens") or []
        tags = data.get("tags") or data.get("entities") or []
        if isinstance(words, list) and isinstance(tags, list) and len(words) == len(tags):
            buf: List[str] = []
            for w, tag in zip(words, tags):
                tag_s = str(tag)
                if tag_s.startswith("B-"):
                    if buf:
                        ent = "".join(buf).strip()
                        if len(ent) >= 3 and THAI_CHAR_RE.search(ent):
                            entities.add(ent)
                    buf = [str(w)]
                elif tag_s.startswith("I-") and buf:
                    buf.append(str(w))
                else:
                    if buf:
                        ent = "".join(buf).strip()
                        if len(ent) >= 3 and THAI_CHAR_RE.search(ent):
                            entities.add(ent)
                        buf = []
            if buf:
                ent = "".join(buf).strip()
                if len(ent) >= 3 and THAI_CHAR_RE.search(ent):
                    entities.add(ent)
    return entities


def query_longdo_spellcheck(
    text: str,
    api_key: Optional[str] = None,
    timeout: float = 8.0,
) -> List[SpellIssue]:
    """
    Official Longdo Spell Checker JSON API (POST https://api.longdo.com/spell-checker/proof).
    Requires LONGDO_API_KEY env var or explicit api_key.
    """
    key = api_key or os.environ.get("LONGDO_API_KEY", "").strip()
    if not key or not text.strip():
        return []
    data = _http_post_json(
        "https://api.longdo.com/spell-checker/proof",
        {"key": key, "text": text},
        as_form=False,
        timeout=timeout,
    )
    issues: List[SpellIssue] = []
    # Normalize common Longdo spell-checker JSON shapes
    raw_items = data.get("result") or data.get("errors") or data.get("data") or []
    if isinstance(raw_items, list):
        for item in raw_items:
            if not isinstance(item, dict):
                continue
            word = str(item.get("word") or item.get("text") or "")
            offset = int(item.get("offset") or item.get("index") or 0)
            length = int(item.get("length") or len(word))
            sugg = item.get("suggestions") or item.get("suggest") or []
            if isinstance(sugg, str):
                sugg = [sugg]
            issues.append(
                SpellIssue(
                    word=word,
                    offset=offset,
                    length=length,
                    suggestions=[str(s) for s in sugg],
                    provider="longdo",
                )
            )
    return issues


# =============================================================================
# Unified Zero-RAM Multi-API Orchestrator
# =============================================================================

class ZeroMemoryLexiconResolver:
    """
    Orchestrates parallel live-API verification of document-scoped Thai compound
    candidates with zero persistent in-RAM dictionary storage.
    """

    ALL_FREE_PROVIDERS = ("wiktionary", "wikipedia", "stream-cc0", "wikidata")

    def __init__(
        self,
        providers: Optional[Sequence[str]] = None,
        offline: bool = False,
        timeout: float = 6.0,
        stream_urls: Sequence[str] = DEFAULT_STREAM_CC0_URLS,
        cache_db: Optional[Path] = None,
        aiforthai_key: Optional[str] = None,
    ) -> None:
        self.providers = tuple(providers) if providers else self.ALL_FREE_PROVIDERS
        self.offline = offline
        self.timeout = timeout
        self.stream_urls = tuple(stream_urls)
        self.cache = SQLiteDiskCache(cache_db) if cache_db else None
        self.aiforthai_key = aiforthai_key or os.environ.get("AIFORTHAI_API_KEY", "").strip()

    def resolve_candidates(
        self,
        candidates: Set[str],
        sample_text_for_ner: str = "",
    ) -> LexiconResolution:
        t0 = time.monotonic()
        res = LexiconResolution(candidates_queried=len(candidates))
        if not candidates:
            return res
        if self.offline:
            res.offline_fallback = True
            res.elapsed_ms = int((time.monotonic() - t0) * 1000)
            return res

        remaining = set(candidates)

        # 1. Optional disk-only SQLite lookup (never held in RAM)
        if self.cache is not None:
            cached = self.cache.get_many(sorted(remaining))
            for term, (is_found, src) in cached.items():
                res.cache_hits += 1
                remaining.discard(term)
                if is_found:
                    res.verified[term] = f"disk-cache:{src}"

        if not remaining:
            res.elapsed_ms = int((time.monotonic() - t0) * 1000)
            return res

        # 2. Run fast batched providers concurrently (Wiktionary + Wikipedia + O(1) Streaming CC0 + optional ThaiNER)
        rem_list = sorted(remaining)
        newly_verified: Dict[str, str] = {}

        def _run_wiktionary() -> Dict[str, str]:
            return query_mediawiki_batch(
                "https://th.wiktionary.org/w/api.php",
                rem_list,
                "wiktionary",
                timeout=self.timeout,
            )

        def _run_wikipedia() -> Dict[str, str]:
            return query_mediawiki_batch(
                "https://th.wikipedia.org/w/api.php",
                rem_list,
                "wikipedia",
                timeout=self.timeout,
            )

        def _run_stream() -> Dict[str, str]:
            return stream_remote_cc0_lexicon(
                set(rem_list), urls=self.stream_urls, timeout=self.timeout + 2.0
            )

        def _run_aiforthai_ner() -> Dict[str, str]:
            ents = query_aiforthai_ner(
                sample_text_for_ner, api_key=self.aiforthai_key, timeout=self.timeout
            )
            return {e: "aiforthai-ner" for e in ents}

        tasks: Dict[str, object] = {}
        with concurrent.futures.ThreadPoolExecutor(max_workers=4) as pool:
            if "wiktionary" in self.providers:
                tasks["wiktionary"] = pool.submit(_run_wiktionary)
            if "wikipedia" in self.providers:
                tasks["wikipedia"] = pool.submit(_run_wikipedia)
            if "stream-cc0" in self.providers and self.stream_urls:
                tasks["stream-cc0"] = pool.submit(_run_stream)
            if self.aiforthai_key and sample_text_for_ner:
                tasks["aiforthai-ner"] = pool.submit(_run_aiforthai_ner)

            for name, fut in tasks.items():
                try:
                    hits = fut.result()  # type: ignore
                    res.providers_used.append(name)
                    for term, src in hits.items():
                        # Prefer dictionary sources over encyclopedia redirects
                        if term not in newly_verified or name in ("wiktionary", "stream-cc0", "aiforthai-ner"):
                            newly_verified[term] = src
                except Exception as exc:
                    res.provider_errors[name] = f"{type(exc).__name__}: {exc}"

        # 3. Selective Wikidata lookup ONLY for unresolved long terms (>= 8 base chars)
        unresolved = [t for t in rem_list if t not in newly_verified and _base_len(t) >= 8]
        if "wikidata" in self.providers and unresolved and res.providers_used:
            try:
                wd_hits = query_wikidata_terms(unresolved, timeout=self.timeout, max_queries=10)
                res.providers_used.append("wikidata")
                newly_verified.update(wd_hits)
            except Exception as exc:
                res.provider_errors["wikidata"] = f"{type(exc).__name__}: {exc}"

        # If every network provider failed, mark graceful offline fallback
        if not res.providers_used and res.provider_errors:
            res.offline_fallback = True

        res.verified.update(newly_verified)

        # 4. Update disk-only cache if enabled (only when at least one API succeeded)
        if self.cache is not None and res.providers_used:
            to_store: List[Tuple[str, bool, str]] = []
            for term in rem_list:
                if term in newly_verified:
                    to_store.append((term, True, newly_verified[term]))
                else:
                    to_store.append((term, False, "miss"))
            self.cache.put_many(to_store)

        res.elapsed_ms = int((time.monotonic() - t0) * 1000)
        return res
