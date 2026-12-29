"""Tests for Thai normalization, TCC safety, compound/anti-dangling chunking & Knuth-Plass balance."""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

from thai_toolkit import lexicon_api as lex  # noqa: E402
from thai_toolkit import tcc_engine as tcc  # noqa: E402
from thai_toolkit.width_metrics import NBSP, WJ, ZWSP  # noqa: E402


class _MockResolver(lex.ZeroMemoryLexiconResolver):
    """Deterministic offline mock of the live Multi-API Lexicon for CI."""

    MOCK_API_TERMS = {
        "ความรับผิดชอบ": "wiktionary",
        "ความรับผิดชอบต่อสังคม": "wikipedia",
        "สิ่งแวดล้อม": "wiktionary",
        "ส่งเสริม": "wiktionary",
        "ผู้ประกอบการ": "wiktionary",
        "ผู้มีส่วนได้ส่วนเสีย": "wikipedia",
        "ต้นทุนการผลิต": "wikipedia",
        "การพัฒนา": "wiktionary",
        "ระยะยาว": "wiktionary",
        "งบประมาณ": "wiktionary",
        "เปอร์เซ็นต์": "wiktionary",
        "คำผสม": "wiktionary",
        "คำสันธาน": "wiktionary",
        "คำบุพบท": "wiktionary",
        "ท้ายบรรทัด": "wiktionary",
        "ภาษาไทย": "wikipedia",
        "เกิดประโยชน์": "wiktionary",
        "ล้านบาท": "wiktionary",
        "ร้อยละ": "wiktionary",
    }

    def __init__(self) -> None:
        super().__init__(offline=False)

    def resolve_candidates(self, candidates, sample_text_for_ner=""):
        verified = {c: self.MOCK_API_TERMS[c] for c in candidates if c in self.MOCK_API_TERMS}
        return lex.LexiconResolution(
            verified=verified,
            candidates_queried=len(candidates),
            providers_used=["mock-wiktionary", "mock-wikipedia"],
        )


def assert_tcc_safe(text: str) -> None:
    bad_before = tcc.THAI_LEADING_VOWELS
    bad_after = tcc.THAI_COMBINING_MARKS | tcc.THAI_FOLLOW_ATTACH
    for i, ch in enumerate(text):
        if ch in (WJ, ZWSP):
            if i > 0:
                assert text[i - 1] not in bad_before, f"Broken leading vowel in {text!r}"
            if i + 1 < len(text):
                assert text[i + 1] not in bad_after, f"Broken combining mark in {text!r}"


def test_normalize_thai_chars_pua_and_sara_am() -> None:
    # Legacy PUA glyphs (U+F70A = ่, U+F701 = ิ, U+F710 = ั) + decomposed ํา + misordered tone+vowel
    broken = "ก\uf701น ข\uf70aาว ท\u0e4d\u0e32งาน น\u0e4d\u0e49\u0e32 ก\u0e48\u0e35บาท"
    fixed = tcc.normalize_thai_chars(broken)
    assert fixed == "กิน ข่าว ทำงาน น้ำ กี่บาท"


def test_convert_digits_safe_preserves_urls_and_code() -> None:
    s = "ข้อ 1 ดูที่ https://example.com/v2/page3 จำนวน 250 บาท และ API2"
    thai_d = tcc.convert_digits_safe(s, "thai")
    assert "ข้อ ๑" in thai_d
    assert "๒๕๐ บาท" in thai_d
    assert "https://example.com/v2/page3" in thai_d
    assert "API2" in thai_d
    assert tcc.convert_digits_safe(thai_d, "arabic") == s


def test_compound_antidangling_maiyamok_and_idempotency() -> None:
    cfg = tcc.load_grammar_config(extra_protect=["แอนติกราวิตี้"])
    eng = tcc.ThaiLineBreakEngine(cfg, lexicon_resolver=_MockResolver())

    s1 = (
        "องค์กรต้องส่งเสริมการพัฒนาความรับผิดชอบต่อสังคมและสิ่งแวดล้อมต่าง ๆ "
        "เพื่อให้เกิดประโยชน์ในระยะยาวและลดต้นทุนการผลิตได้ถึง 25 เปอร์เซ็นต์ "
        "สำหรับ Word และ PowerPoint ใน พ.ศ. 2569 งบประมาณ 100 ล้านบาท ข้อที่ 1 ร้อยละ 25 ครับ"
    )
    out1, _ = tcc.process_plain_text(s1, eng, mode="unicode")
    assert_tcc_safe(out1)

    # Key protections
    assert f"ความ{WJ}รับ{WJ}ผิด{WJ}ชอบ" in out1
    assert f"และ{WJ}สิ่ง{WJ}แวดล้อม" in out1
    assert f"ต่าง{NBSP}ๆ" in out1
    assert f"ใน{WJ}ระยะ{WJ}ยาว" in out1
    assert f"25{NBSP}เปอร์เซ็นต์" in out1
    assert f"สำหรับ{NBSP}Word" in out1
    assert f"และ{NBSP}PowerPoint" in out1
    assert f"พ.ศ.{NBSP}2569" in out1
    assert f"100{NBSP}ล้าน{WJ}บาท" in out1
    assert f"ข้อ{WJ}ที่{NBSP}1" in out1
    assert f"ร้อย{WJ}ละ{NBSP}25" in out1

    # Idempotent
    out2, _ = tcc.process_plain_text(out1, eng, mode="unicode")
    assert out1 == out2

    # Clean round-trip
    cleaned, _ = tcc.process_plain_text(out1, eng, mode="clean", strip_nbsp=True)
    assert cleaned == s1


def test_visual_knuth_plass_no_dangling_endings() -> None:
    cfg = tcc.load_grammar_config()
    eng = tcc.ThaiLineBreakEngine(cfg, lexicon_resolver=_MockResolver())
    s = "องค์กรต้องส่งเสริมการพัฒนาความรับผิดชอบต่อสังคมและสิ่งแวดล้อมอย่างยั่งยืนเพื่อให้เกิดประโยชน์ในระยะยาวและลดต้นทุนการผลิตได้ถึง 25 เปอร์เซ็นต์"
    vis, _ = tcc.process_plain_text(s, eng, mode="visual", width_chars=34)
    lines = vis.splitlines()
    assert len(lines) >= 3
    for ln in lines:
        assert not ln.startswith(" ")
        assert not any(
            ln.endswith(bad)
            for bad in ("และ", "หรือ", "แต่", "ใน", "ต่อ", "ของ", "เพื่อ", "เพื่อให้", "สำหรับ")
        ), f"Dangling word at EOL: {ln!r}"
