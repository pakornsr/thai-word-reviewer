"""Integration tests for PowerPoint (.pptx) layout repair, overflow audit & balanced Thai wrapping."""

from __future__ import annotations

import sys
import zipfile
from pathlib import Path
from lxml import etree as ET

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

from thai_toolkit import pptx_engine as pe  # noqa: E402
from thai_toolkit import tcc_engine as tcc  # noqa: E402
from thai_toolkit.width_metrics import NBSP, WJ  # noqa: E402
from test_tcc_and_wrapping import _MockResolver, assert_tcc_safe  # noqa: E402

A = f"{{{pe.NS['a']}}}"
P = f"{{{pe.NS['p']}}}"


def _build_sample_pptx(path: Path) -> None:
    ct = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/notesSlides/notesSlide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>
</Types>"""
    rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>"""
    s1_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>"""
    l1_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>"""
    pres = f'<p:presentation xmlns:p="{pe.NS["p"]}" xmlns:a="{pe.NS["a"]}"><p:sldSz cx="12192000" cy="6858000"/></p:presentation>'
    layout = f"""<p:sldLayout xmlns:p="{pe.NS['p']}" xmlns:a="{pe.NS['a']}"><p:cSld><p:spTree>
      <p:sp>
        <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
        <p:spPr><a:xfrm><a:off x="600000" y="300000"/><a:ext cx="8229600" cy="1450000"/></a:xfrm></p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr sz="3600"/></a:lvl1pPr></a:lstStyle><a:p/></p:txBody>
      </p:sp>
    </p:spTree></p:cSld></p:sldLayout>"""
    master = f"""<p:sldMaster xmlns:p="{pe.NS['p']}" xmlns:a="{pe.NS['a']}"><p:cSld><p:spTree/></p:cSld>
      <p:txStyles><p:titleStyle><a:lvl1pPr><a:defRPr sz="3600"/></a:lvl1pPr></p:titleStyle></p:txStyles></p:sldMaster>"""

    # Note: Card 1 has latinLnBrk="1", tiny cy height (600000 EMU = 47pt -> triggers Overflow Risk!),
    #       decomposed ํา, bold blue สิ่งแวดล้อม, and normAutofit fontScale="95000"
    slide1 = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="{pe.NS['p']}" xmlns:a="{pe.NS['a']}">
  <p:cSld><p:spTree>
    <p:sp>
      <p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>
      <p:spPr/>
      <p:txBody><a:bodyPr/><a:p>
        <a:r><a:rPr b="1"><a:latin typeface="Sukhumvit Set"/></a:rPr><a:t>กลยุทธ์การพัฒนาองค์กรเพื่อการเติบโตอย่างยั่งยืนในอนาคต</a:t></a:r>
      </a:p></p:txBody>
    </p:sp>
    <p:sp>
      <p:nvSpPr><p:cNvPr id="3" name="Card 1"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
      <p:spPr><a:xfrm><a:off x="600000" y="1600000"/><a:ext cx="3657600" cy="600000"/></a:xfrm></p:spPr>
      <p:txBody>
        <a:bodyPr lIns="91440" rIns="91440" tIns="10000" bIns="10000"><a:normAutofit fontScale="95000"/></a:bodyPr>
        <a:p>
          <a:pPr marL="228600" indent="-228600" latinLnBrk="1" algn="just"><a:buChar char="•"/></a:pPr>
          <a:r><a:rPr sz="1600"/><a:t>องค์กรท\u0e4d\u0e32งานส่งเสริมการพัฒนาความรับผิดชอบต่อสังคมและ</a:t></a:r>
          <a:r><a:rPr sz="1600" b="1"><a:solidFill><a:srgbClr val="0055CC"/></a:solidFill></a:rPr><a:t>สิ่งแวดล้อม</a:t></a:r>
          <a:r><a:rPr sz="1600"/><a:t>ต่าง ๆ เพื่อให้เกิดประโยชน์ในระยะยาวสำหรับ Word และ PowerPoint</a:t></a:r>
        </a:p>
      </p:txBody>
    </p:sp>
    <p:graphicFrame><a:graphic><a:graphicData>
      <a:tbl>
        <a:tblGrid><a:gridCol w="2560320"/></a:tblGrid>
        <a:tr h="457200"><a:tc><a:txBody><a:bodyPr lIns="91440" rIns="91440"/>
          <a:p><a:r><a:rPr sz="1400"/><a:t>ลดต้นทุนการผลิตได้ถึง 25 เปอร์เซ็นต์ภายใน พ.ศ. 2569</a:t></a:r></a:p>
        </a:txBody></a:tc></a:tr>
      </a:tbl>
    </a:graphicData></a:graphic></p:graphicFrame>
  </p:spTree></p:cSld>
</p:sld>"""
    notes1 = f"""<p:notes xmlns:p="{pe.NS['p']}" xmlns:a="{pe.NS['a']}"><p:cSld><p:spTree>
      <p:sp><p:txBody><a:bodyPr/><a:p><a:r><a:t>รายละเอียดสำหรับผู้ประกอบการต่าง ๆ</a:t></a:r></a:p></p:txBody></p:sp>
    </p:spTree></p:cSld></p:notes>"""
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", rels)
        z.writestr("ppt/presentation.xml", pres)
        z.writestr("ppt/slides/slide1.xml", slide1)
        z.writestr("ppt/slides/_rels/slide1.xml.rels", s1_rels)
        z.writestr("ppt/slideLayouts/slideLayout1.xml", layout)
        z.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", l1_rels)
        z.writestr("ppt/slideMasters/slideMaster1.xml", master)
        z.writestr("ppt/notesSlides/notesSlide1.xml", notes1)


def test_pptx_audit_layout_repair_overflow_and_balanced_wrap(tmp_path: Path) -> None:
    src = tmp_path / "deck.pptx"
    out = tmp_path / "deck_wrapped.pptx"
    clean = tmp_path / "deck_clean.pptx"
    _build_sample_pptx(src)

    eng = tcc.ThaiLineBreakEngine(tcc.load_grammar_config(), lexicon_resolver=_MockResolver())

    # 1. Audit detects latinLnBrk, just align, AND Overflow Risk on Card 1!
    aud = pe.process_pptx(src, None, eng, mode="audit", include_notes=True)
    assert aud.slides_scanned == 1
    assert aud.overflow_warnings == 1
    assert any("Overflow Risk" in w for w in aud.warnings)
    assert any("latinLnBrk" in w for w in aud.warnings)

    # 2. Wrap with --fix-layout --align-left
    rep = pe.process_pptx(
        src, out, eng, mode="hybrid", include_notes=True,
        fix_lang=True, fix_layout=True, align_left=True,
    )
    assert rep.soft_breaks_inserted >= 2
    assert rep.layout_fixes >= 5
    assert rep.chars_normalized >= 1

    with zipfile.ZipFile(out, "r") as z:
        s1 = ET.fromstring(z.read("ppt/slides/slide1.xml"))
        n1 = ET.fromstring(z.read("ppt/notesSlides/notesSlide1.xml"))

    # Verify Title got <a:cs typeface="Sukhumvit Set"/> synced & lang="th-TH"
    title_sp = [sp for sp in s1.findall(f".//{P}sp") if sp.find(f".//{P}cNvPr").get("name") == "Title 1"][0]
    t_rpr = title_sp.find(f".//{A}r/{A}rPr")
    assert t_rpr.get("lang") == "th-TH"
    assert t_rpr.find(f"{A}cs").get("typeface") == "Sukhumvit Set"

    # Verify Card 1 fixed latinLnBrk="0", algn="l", lnSpc >= 120000, tIns >= 45720, kept 1 <a:p> bullet!
    card_sp = [sp for sp in s1.findall(f".//{P}sp") if sp.find(f".//{P}cNvPr").get("name") == "Card 1"][0]
    body_pr = card_sp.find(f"{P}txBody/{A}bodyPr")
    assert int(body_pr.get("tIns")) >= 45720
    card_ps = card_sp.findall(f"{P}txBody/{A}p")
    assert len(card_ps) == 1
    ppr = card_ps[0].find(f"{A}pPr")
    assert ppr.get("latinLnBrk") == "0"
    assert ppr.get("algn") == "l"
    assert int(ppr.find(f"{A}lnSpc/{A}spcPct").get("val")) >= 120000

    # Verify zero dangling glue words and zero leading spaces across <a:br/>
    lines = [""]
    for ch in card_ps[0]:
        if ch.tag == f"{A}r":
            txt = ch.find(f"{A}t").text or ""
            assert_tcc_safe(txt)
            lines[-1] += txt
        elif ch.tag == f"{A}br":
            lines.append("")
    assert len(lines) >= 3
    for ln in lines:
        plain = tcc.strip_invisible(ln)
        assert not plain.startswith(" ")
        assert not any(plain.rstrip().endswith(b) for b in ("และ", "หรือ", "แต่", "ใน", "ต่อ", "ของ", "เพื่อ", "เพื่อให้", "สำหรับ"))

    # Verify bold blue styling on สิ่งแวดล้อม preserved
    blue_runs = [r for r in card_ps[0].findall(f"{A}r") if r.find(f".//{A}srgbClr[@val='0055CC']") is not None]
    assert len(blue_runs) == 1
    assert blue_runs[0].find(f"{A}t").text == f"สิ่ง{WJ}แวดล้อม"

    # Verify speaker notes got Unicode protection ONLY (0 <a:br/>)
    assert len(n1.findall(f".//{A}br")) == 0
    assert f"ต่าง{NBSP}ๆ" in "".join((t.text or "") for t in n1.findall(f".//{A}t"))

    # 3. Clean round-trip restores exact normalized text
    pe.process_pptx(out, clean, eng, mode="clean", strip_nbsp=True, strip_soft_breaks=True)
    with zipfile.ZipFile(clean, "r") as zc:
        c_card = "".join((t.text or "") for t in ET.fromstring(zc.read("ppt/slides/slide1.xml")).findall(f".//{P}sp")[1].findall(f".//{A}t"))
    assert "ทำงาน" in c_card and WJ not in c_card and NBSP not in c_card
