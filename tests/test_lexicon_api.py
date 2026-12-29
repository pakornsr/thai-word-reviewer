"""Tests for Zero-RAM Multi-API Thai Lexicon Resolver."""

from __future__ import annotations

import io
import json
import sys
from pathlib import Path
from unittest.mock import patch

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

from thai_toolkit import lexicon_api as lex  # noqa: E402


class _FakeStreamResponse:
    """Simulates a huge streaming remote wordlist and tracks how many lines were read."""

    def __init__(self, lines: list[str]) -> None:
        self._lines = [f"{ln}\n".encode("utf-8") for ln in lines]
        self.lines_read = 0

    def __enter__(self):
        return self

    def __exit__(self, *args):
        return False

    def __iter__(self):
        for raw in self._lines:
            self.lines_read += 1
            yield raw


def test_extract_document_candidates_skips_clause_starters() -> None:
    toks = [["ความ", "รับ", "ผิด", "ชอบ", "ต่อ", "สังคม", "และ", "สิ่ง", "แวดล้อม"]]
    connectors = {"ต่อ", "และ", "ใน", "ของ"}
    cands = lex.extract_document_candidates(toks, clause_connectors=connectors)
    assert "ความรับผิดชอบ" in cands
    assert "สิ่งแวดล้อม" in cands
    assert "รับผิดชอบ" in cands
    # Must NOT generate candidates starting with bare conjunction/preposition
    assert not any(c.startswith("และ") or c.startswith("ต่อ") for c in cands)


def test_stream_cc0_early_exit_and_o1_memory() -> None:
    # Simulate 50,000-line remote wordlist where target words appear early
    fake_words = ["กบ", "สิ่งแวดล้อม", "ไก่", "ผู้ประกอบการ"] + [f"คำจำลอง{i}" for i in range(50000)]
    fake_resp = _FakeStreamResponse(fake_words)
    with patch("urllib.request.urlopen", return_value=fake_resp):
        found = lex.stream_remote_cc0_lexicon(
            {"สิ่งแวดล้อม", "ผู้ประกอบการ"},
            urls=("https://example.invalid/words_th.txt",),
        )
    assert found == {"สิ่งแวดล้อม": "stream-cc0", "ผู้ประกอบการ": "stream-cc0"}
    # Early exit! Stopped after reading just 4 lines out of 50,004!
    assert fake_resp.lines_read == 4


def test_mediawiki_batch_redirects_and_missing() -> None:
    fake_payload = {
        "query": {
            "redirects": [{"from": "ปัญญาประดิษฐ์ไทย", "to": "ปัญญาประดิษฐ์"}],
            "pages": [
                {"title": "ปัญญาประดิษฐ์", "pageid": 123},
                {"title": "ความรับผิดชอบ", "pageid": 456},
                {"title": "ไม่มีคำนี้จริง", "missing": True},
                {"title": "คำกำกวม (แก้ความกำกวม)", "pageid": 789},
            ],
        }
    }
    with patch.object(lex, "_http_get_json", return_value=fake_payload):
        hits = lex.query_mediawiki_batch(
            "https://th.wikipedia.org/w/api.php",
            ["ปัญญาประดิษฐ์ไทย", "ความรับผิดชอบ", "ไม่มีคำนี้จริง"],
            "wikipedia",
        )
    assert hits == {
        "ปัญญาประดิษฐ์ไทย": "wikipedia",
        "ความรับผิดชอบ": "wikipedia",
    }


def test_sqlite_disk_cache_roundtrip(tmp_path: Path) -> None:
    db = tmp_path / "lex.sqlite"
    cache = lex.SQLiteDiskCache(db, ttl_seconds=3600)
    cache.put_many([("สิ่งแวดล้อม", True, "wiktionary"), ("คำมั่ว", False, "miss")])
    got = cache.get_many(["สิ่งแวดล้อม", "คำมั่ว", "ยังไม่เคยค้น"])
    assert got == {
        "สิ่งแวดล้อม": (True, "wiktionary"),
        "คำมั่ว": (False, "miss"),
    }


def test_resolver_offline_fallback_graceful() -> None:
    resolver = lex.ZeroMemoryLexiconResolver(offline=True)
    res = resolver.resolve_candidates({"สิ่งแวดล้อม", "ผู้ประกอบการ"})
    assert res.offline_fallback is True
    assert res.verified == {}


def test_aiforthai_ner_bio_extraction() -> None:
    fake_ner = {
        "words": ["กรม", "ทาง", "หลวง", "ประกาศ", "ใน", "กรุงเทพ", "มหานคร"],
        "tags": ["B-ORG", "I-ORG", "I-ORG", "O", "O", "B-LOC", "I-LOC"],
    }
    with patch.object(lex, "_http_get_json", return_value=fake_ner):
        ents = lex.query_aiforthai_ner("กรมทางหลวงประกาศในกรุงเทพมหานคร", api_key="test-key")
    assert ents == {"กรมทางหลวง", "กรุงเทพมหานคร"}


def test_longdo_spellcheck_parsing() -> None:
    fake_resp = {
        "result": [
            {"word": "อนุญาติ", "offset": 4, "length": 7, "suggestions": ["อนุญาต"]}
        ]
    }
    with patch.object(lex, "_http_post_json", return_value=fake_resp):
        issues = lex.query_longdo_spellcheck("ขออนุญาติครับ", api_key="test-key")
    assert len(issues) == 1
    assert issues[0].word == "อนุญาติ"
    assert issues[0].suggestions == ["อนุญาต"]
