"""Integration tests for Word (.docx) layout repair, Complex-Script fixes & dual line-break engines."""

from __future__ import annotations

import sys
import zipfile
from pathlib import Path
from lxml import etree as ET

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

from thai_toolkit import docx_engine as de  # noqa: E402
from thai_toolkit import tcc_engine as tcc  # noqa: E402
from thai_toolkit.width_metrics import NBSP, WJ, ZWSP  # noqa: E402
from test_tcc_and_wrapping import _MockResolver, assert_tcc_safe  # noqa: E402

W = f"{{{de.NS['w']}}}"


def _build_dirty_docx(path: Path) -> None:
    """Build a realistic broken Thai .docx missing compatMode=15, w:cs, szCs, with PUA chars & split runs."""
    ct = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
</Types>"""
    rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""
    settings = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="{de.NS['w']}">
  <w:zoom w:percent="100"/>
</w:settings>"""
    styles = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="{de.NS['w']}">
  <w:docDefaults>
    <w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/><w:sz w:val="28"/></w:rPr></w:rPrDefault>
    <w:pPrDefault><w:pPr/></w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:styleId="Normal"><w:rPr><w:sz w:val="28"/></w:rPr></w:style>
</w:styles>"""
    hdr = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="{de.NS['w']}">
  <w:p><w:r><w:t>รายงานประจำปี พ.ศ. 2569</w:t></w:r></w:p>
</w:hdr>"""
    doc = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{de.NS['w']}">
  <w:body>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/></w:pPr>
      <w:r><w:rPr><w:b/><w:sz w:val="36"/></w:rPr><w:t>แนวทางการพัฒนาองค์กร</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="both"/></w:pPr>
      <w:r><w:rPr><w:rFonts w:cs="TH Sarabun PSK"/><w:noProof/><w:sz w:val="32"/></w:rPr><w:t>องค์กรท\u0e4d\u0e32งานส่งเสริมความ</w:t></w:r>
      <w:r><w:rPr><w:sz w:val="32"/></w:rPr><w:t>รับผิด</w:t></w:r>
      <w:r><w:rPr><w:sz w:val="32"/></w:rPr><w:t>ชอบต่อสังคมและ</w:t></w:r>
      <w:r><w:rPr><w:b/><w:color w:val="C00000"/><w:sz w:val="32"/></w:rPr><w:t>สิ่งแวดล้อม</w:t></w:r>
      <w:r><w:rPr><w:sz w:val="32"/></w:rPr><w:t>ต่าง ๆ ในระยะยาว 25 เปอร์เซ็นต์</w:t></w:r>
    </w:p>
    <w:tbl>
      <w:tr><w:tc><w:p><w:r><w:t>หัวตาราง</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>งบประมาณสำหรับ Word และ PowerPoint 100 ล้านบาท</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
    <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
  </w:body>
</w:document>"""
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels)
        z.writestr("word/settings.xml", settings)
        z.writestr("word/styles.xml", styles)
        z.writestr("word/header1.xml", hdr)
        z.writestr("word/document.xml", doc)


def test_docx_audit_fix_wj_and_pagination(tmp_path: Path) -> None:
    src = tmp_path / "dirty.docx"
    out = tmp_path / "wrapped.docx"
    clean = tmp_path / "clean.docx"
    _build_dirty_docx(src)

    eng = tcc.ThaiLineBreakEngine(tcc.load_grammar_config(), lexicon_resolver=_MockResolver())

    # 1. Audit flags compatMode, PUA/Sara Am, both justify, TH Sarabun PSK, noProof, missing w:cs
    aud = de.process_docx(src, None, eng, mode="audit")
    assert len(aud.warnings) >= 5, f"Expected full OOXML audit warnings, got: {aud.warnings}"

    # 2. Wrap with full layout repair (saraban preset, pagination, thaiDistribute, hideSquiggles)
    rep = de.process_docx(
        src, out, eng, mode="hybrid", word_engine="wj",
        fix_complex_script=True, fix_pagination=True,
        thai_distribute=True, hide_squiggles=True, preset="saraban",
    )
    assert rep.compat_mode_fixed is True
    assert rep.chars_normalized >= 1
    assert rep.pagination_fixes >= 4

    with zipfile.ZipFile(out, "r") as z:
        s_root = ET.fromstring(z.read("word/settings.xml"))
        d_root = ET.fromstring(z.read("word/document.xml"))

    # Verify settings.xml has compatMode=15 and hideSpellingErrors
    cs = s_root.find(f"{W}compat/{W}compatSetting[@{W}name='compatibilityMode']")
    assert cs is not None and cs.get(f"{W}val") == "15"
    assert s_root.find(f"{W}hideSpellingErrors") is not None

    ps = d_root.findall(f".//{W}p")
    # Heading gets keepNext; body gets thaiDistribute + widowControl; table gets tblHeader + cantSplit
    assert ps[0].find(f"{W}pPr/{W}keepNext") is not None
    assert ps[1].find(f"{W}pPr/{W}jc").get(f"{W}val") == "thaiDistribute"
    assert ps[1].find(f"{W}pPr/{W}widowControl") is not None
    tbl = d_root.find(f".//{W}tbl")
    trs = tbl.findall(f"{W}tr")
    assert trs[0].find(f"{W}trPr/{W}tblHeader") is not None
    assert trs[1].find(f"{W}trPr/{W}cantSplit") is not None

    # No <w:noProof/> left on Thai runs; <w:cs/> & th-TH added; bCs & szCs synced!
    assert len(ps[1].findall(f".//{W}noProof")) == 0
    red_run = [r for r in ps[1].findall(f"{W}r") if r.find(f"{W}rPr/{W}color") is not None][0]
    assert red_run.find(f"{W}rPr/{W}bCs") is not None
    assert red_run.find(f"{W}rPr/{W}szCs") is not None
    assert red_run.find(f"{W}rPr/{W}cs") is not None
    assert red_run.find(f"{W}rPr/{W}lang").get(f"{W}bidi") == "th-TH"
    assert red_run.find(f"{W}t").text == f"สิ่ง{WJ}แวดล้อม"

    body_txt = "".join((t.text or "") for t in ps[1].findall(f".//{W}t"))
    assert_tcc_safe(body_txt)
    assert "ทำงาน" in body_txt  # decomposed ํา fixed to ำ
    assert f"ความ{WJ}รับ{WJ}ผิด{WJ}ชอบ" in body_txt
    assert f"และ{WJ}สิ่ง{WJ}แวดล้อม" in body_txt
    assert f"ต่าง{NBSP}ๆ" in body_txt
    assert f"25{NBSP}เปอร์เซ็นต์" in body_txt

    # 3. Clean round-trip restores normalized plain text identically
    de.process_docx(out, clean, eng, mode="clean", strip_nbsp=True)
    with zipfile.ZipFile(clean, "r") as zc:
        clean_body = "".join((t.text or "") for t in ET.fromstring(zc.read("word/document.xml")).findall(f".//{W}p")[1].findall(f".//{W}t"))
    assert clean_body == "องค์กรทำงานส่งเสริมความรับผิดชอบต่อสังคมและสิ่งแวดล้อมต่าง ๆ ในระยะยาว 25 เปอร์เซ็นต์"


def test_docx_word_for_mac_chunk_lock_and_unwrap(tmp_path: Path) -> None:
    src = tmp_path / "dirty.docx"
    locked = tmp_path / "locked.docx"
    unwrapped = tmp_path / "unwrapped.docx"
    _build_dirty_docx(src)

    eng = tcc.ThaiLineBreakEngine(tcc.load_grammar_config(), lexicon_resolver=_MockResolver())
    rep = de.process_docx(src, locked, eng, mode="hybrid", word_engine="chunk-lock")
    assert rep.chunk_locked_runs >= 5

    with zipfile.ZipFile(locked, "r") as z:
        d_root = ET.fromstring(z.read("word/document.xml"))
    body_p = d_root.findall(f".//{W}p")[1]
    runs = body_p.findall(f"{W}r")

    # Every chunk-locked Thai run uses en-US (no w:cs) so Word for Mac CANNOT break inside chunks!
    thai_runs = [r for r in runs if tcc.has_thai((r.find(f"{W}t").text or ""))]
    assert len(thai_runs) >= 4
    for r in thai_runs:
        assert r.find(f"{W}rPr/{W}cs") is None
        assert r.find(f"{W}rPr/{W}lang").get(f"{W}bidi") == "en-US"

    # ZWSP separates chunks, NEVER splits inside ความรับผิดชอบ or between และ and สิ่งแวดล้อม!
    full = "".join((t.text or "") for t in body_p.findall(f".//{W}t"))
    assert f"ความรับผิดชอบ" in full
    assert f"และสิ่งแวดล้อม" in full
    assert ZWSP in full

    # Clean --unwrap restores <w:cs/> + th-TH and removes ZWSP cleanly!
    de.process_docx(locked, unwrapped, eng, mode="clean", strip_nbsp=True, unwrap_chunks=True)
    with zipfile.ZipFile(unwrapped, "r") as zu:
        u_root = ET.fromstring(zu.read("word/document.xml"))
    u_body = u_root.findall(f".//{W}p")[1]
    u_txt = "".join((t.text or "") for t in u_body.findall(f".//{W}t"))
    assert ZWSP not in u_txt and WJ not in u_txt
    assert u_txt == "องค์กรทำงานส่งเสริมความรับผิดชอบต่อสังคมและสิ่งแวดล้อมต่าง ๆ ในระยะยาว 25 เปอร์เซ็นต์"
    assert any(l.get(f"{W}bidi") == "th-TH" for l in u_body.findall(f".//{W}lang"))
