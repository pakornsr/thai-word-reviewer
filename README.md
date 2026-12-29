# Thai Word & PowerPoint Reviewer (`thai-word-reviewer` v2)

[![CI](https://github.com/pakornsr/thai-word-reviewer/actions/workflows/ci.yml/badge.svg)](https://github.com/pakornsr/thai-word-reviewer/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-green.svg)](https://www.python.org/)

AI Agent Skill & CLI ครบวงจรสำหรับ **พิสูจน์อักษร ตรวจสำนวนราชการ จัดหน้า และตัดคำท้ายบรรทัดภาษาไทย** ที่รองรับทั้ง **Microsoft Word (`.docx`)**, **Microsoft PowerPoint (`.pptx`)** และ **ข้อความธรรมดา** — ขับเคลื่อนด้วย **Zero-RAM Multi-API Thai Lexicon** (ดึงคลังคำศัพท์สดจาก API ต่าง ๆ โดยไม่โหลดพจนานุกรมขนาดใหญ่เก็บในหน่วยความจำ)

---

## ทำไมจึงดีกว่าสกิลจัดเอกสารภาษาไทยตัวอื่นบน GitHub

| ความสามารถ | สกิลทั่วไปบน GitHub (`thai-docx-*`) | **`thai-word-reviewer` v2** |
| :--- | :---: | :---: |
| **รองรับ Microsoft Word (`.docx`)** | ✅ | ✅ ครบ (Complex-Script, PUA, Pagination, Presets, Dual Engine) |
| **รองรับ Microsoft PowerPoint (`.pptx`)** | ❌ ไม่มี | ✅ **เจ้าแรกครบชุด!** คำนวณความกว้างกล่อง/Layout/Master/Table + `normAutofit` + ตรวจข้อความล้นสไลด์ + จัดสมดุลบรรทัด `<a:br/>` |
| **ป้องกันคำสันธาน & บุพบทลอยท้ายบรรทัด** (`และ`, `หรือ`, `แต่`, `ใน`, `ของ`, `เพื่อ`, `ที่`, `สำหรับ Word`, `และ PowerPoint`) | ❌ ไม่มี | ✅ **มีกฎไวยากรณ์ไทยเฉพาะทาง** (ปรับระดับ `light` / `standard` / `strict`) + NBSP ข้ามไทย-อังกฤษ/ตัวเลข |
| **ป้องกันคำผสมขาด** (`ความรับผิดชอบ`, `ผู้ประกอบการ`, `สิ่งแวดล้อม`, ชื่อเฉพาะ) | ⚠️ ตัดแยกทีละคำหรือต้องยัด dict หลาย MB | ✅ **ยืนยันคำผสมสดผ่าน Multi-API** + TCC-safe `U+2060` + โหมด `chunk-lock` สำหรับ Word for Mac |
| **ป้องกัน `ๆ`, ตัวเลข+หน่วย (`100 ล้านบาท`, `พ.ศ. 2569`) และคำเดี่ยวท้ายย่อหน้า** | ❌ ไม่มี | ✅ อัตโนมัติตามหลักราชบัณฑิตฯ และ W3C `tlreq` |
| **คลังคำศัพท์ Zero-RAM (ไม่กิน Memory / ไม่พองรีโป)** | ❌ ยัดไฟล์ 2–6 MB โหลดเข้า RAM ทุกครั้ง | ✅ **Zero-RAM Streaming Multi-API** (Wiktionary + Wikipedia + Wikidata + O(1)-RAM Streaming CC0 + AI for Thai + Longdo) |
| **แก้บั๊ก OOXML ภาษาไทยครบทุกจุด** (`compatMode=15`, `<w:cs/>`, `szCs`/`bCs`, PUA `U+F700–F71A`, `ํา→ำ`, `latinLnBrk=0`, ระยะบรรทัดไทยบนสไลด์) | ⚠️ บางส่วน / เฉพาะ Word | ✅ **ครบทั้ง Word และ PowerPoint** |
| **สัญญาอนุญาตเชิงพาณิชย์สะอาด 100%** | ⚠️ บางเจ้าติดโมเดล `CC BY-NC-SA` | ✅ **MIT 100%** น้ำหนักเบา ใช้เชิงพาณิชย์ได้เสรี |

---

## สถาปัตยกรรม Zero-RAM Multi-API Thai Lexicon

แทนที่จะเก็บไฟล์พจนานุกรม 60,000+ คำหรือโมเดล ML หลายเมกะไบต์ไว้ในรีโปและโหลดเข้า RAM ทุกครั้งที่รัน `thai-word-reviewer` สกัดเฉพาะ **n-gram ผู้สมัครที่ปรากฏในเอกสารปัจจุบัน** (ปกติ 40–200 คำ, < 10 KB) แล้วตรวจสอบแบบขนานผ่าน API สด:

1. **Thai Wiktionary MediaWiki API** *(ฟรี ไม่ต้องใช้ Key)* — ยืนยันคำประสม คำกริยาประสม คำวิเศษณ์ (สูงสุด 50 คำ/request)
2. **Thai Wikipedia MediaWiki API** *(ฟรี ไม่ต้องใช้ Key)* — ยืนยันศัพท์เทคนิค ชื่อหน่วยงานราชการ กฎหมาย สถานที่ และคำเฉพาะสมัยใหม่ (สูงสุด 50 คำ/request)
3. **Wikidata Thai Entity API** *(ฟรี ไม่ต้องใช้ Key)* — ยืนยันชื่อแบรนด์/องค์กรสากลภาษาไทย
4. **O(1)-RAM Streaming CC0 Lexicon** *(ฟรี ไม่ต้องใช้ Key)* — สตรีมคลังคำ CC0 สาธารณะผ่าน HTTP **ทีละบรรทัด (~64 bytes ใน RAM)** คัดเฉพาะคำที่ตรงกับเอกสารปัจจุบันแล้วปิดสตรีมทันทีเมื่อเจอครบ
5. **NECTEC AI for Thai** *(เสริมเมื่อตั้ง `AIFORTHAI_API_KEY`)* — ตัดคำฝั่งเซิร์ฟเวอร์ (`TLex+`) + ดึงชื่อบุคคล/หน่วยงาน/สถานที่ (`ThaiNER`)
6. **Longdo Spell Checker API** *(เสริมเมื่อตั้ง `LONGDO_API_KEY`)* — ตรวจคำสะกดภาษาไทยแบบ JSON API ผ่านคำสั่ง `spell`

> ทำงานออฟไลน์ได้ด้วย (`--offline` หรือสลับอัตโนมัติเมื่อไม่มีอินเทอร์เน็ต) และมีแคชแบบ **Disk-Only SQLite** (`--cache-db`) ที่ไม่โหลดเข้าหน่วยความจำเมื่อต้องรันเอกสารจำนวนมาก

---

## วิธีติดตั้ง

### ติดตั้งเป็น AI Agent Skill (Antigravity / Claude Code / Codex / Cursor / Copilot)

```bash
git clone https://github.com/pakornsr/thai-word-reviewer.git
```

คัดลอกหรือ symlink โฟลเดอร์ `thai-word-reviewer` ไปไว้ในโฟลเดอร์ skills ของเครื่องมือที่ใช้งาน:

| เครื่องมือ | ตำแหน่งติดตั้ง (Global) | ตำแหน่งเฉพาะโปรเจกต์ |
| :--- | :--- | :--- |
| **Antigravity** | `~/.gemini/config/skills/thai-word-reviewer/` | `.agents/skills/thai-word-reviewer/` |
| **Claude Code** | `~/.claude/skills/thai-word-reviewer/` | `.claude/skills/thai-word-reviewer/` |
| **Codex** | `~/.codex/skills/thai-word-reviewer/` | `.agents/skills/thai-word-reviewer/` |
| **Cursor** | `~/.cursor/skills/thai-word-reviewer/` | `.cursor/skills/thai-word-reviewer/` |
| **GitHub Copilot** | `~/.copilot/skills/thai-word-reviewer/` | `.github/skills/thai-word-reviewer/` |

### ความต้องการของระบบ
- **Python 3.9+** (แนะนำ `lxml` และ `fonttools`; หากไม่มีจะ fallback ใช้ stdlib อัตโนมัติ)
- **Node.js 18+** (สำหรับ offline ICU `Intl.Segmenter('th')`; fallback เป็น PyThaiNLP หรือ built-in TCC อัตโนมัติ)

---

## ตัวอย่างการใช้งาน CLI

### 1. ตรวจสอบก่อนแก้ (`audit`) — ทั้ง Word และ PowerPoint
```bash
python3 scripts/thai_office.py audit report.docx
python3 scripts/thai_office.py audit presentation.pptx --include-notes
```

### 2. จัดหน้า + ตัดคำ Microsoft Word (`.docx`)
```bash
# ค่าเริ่มต้น (Hybrid): แก้ Complex-Script/PUA/compatMode=15 + ยึดคำผสม/คำสันธาน/บุพบทด้วย U+2060 + U+00A0
python3 scripts/thai_office.py wrap report.docx --fix-pagination --thai-distribute --protect "ชื่อโครงการ,ชื่อหน่วยงาน"

# โหมด Word for Mac รับประกันไม่ตัดกลางคำและไม่ให้คำเชื่อมลอย (ย้อนกลับได้ 100% ด้วย clean --unwrap)
python3 scripts/thai_office.py wrap report.docx --word-engine chunk-lock --fix-pagination

# จัดหน้าตาม Preset เอกสารราชการ (สารบรรณ) / รายงาน / สมัยใหม่
python3 scripts/thai_office.py wrap report.docx --preset saraban --fix-pagination --thai-distribute

# แก้เฉพาะ OOXML / ฟอนต์ / PUA / หน้ากระดาษ โดยไม่ใส่อักขระซ่อน
python3 scripts/thai_office.py fix report.docx --fix-pagination --thai-distribute
```

### 3. จัดหน้า + ตัดคำสมดุลสไลด์ Microsoft PowerPoint (`.pptx`)
```bash
# ค่าเริ่มต้น (Hybrid): แก้ PUA/lang=th-TH/latinLnBrk=0 + ปรับระยะบรรทัดไทย ≥120% + จัดสมดุลบรรทัด Knuth-Plass <a:br/>
python3 scripts/thai_office.py wrap slides.pptx --fix-layout --protect "ชื่อแบรนด์,ชื่อผลิตภัณฑ์"

# โหมดยืดหยุ่นล้วน (ไม่ใส่ <a:br/> เผื่อยืดหดกล่องข้อความภายหลัง)
python3 scripts/thai_office.py wrap slides.pptx --mode unicode --fix-layout
```

### 4. ข้อความธรรมดา & ทดสอบ API คลังคำศัพท์
```bash
# ข้อความพร้อม copy-paste ลง Word / PowerPoint
python3 scripts/thai_office.py text "องค์กรต้องส่งเสริมการพัฒนาความรับผิดชอบต่อสังคมและสิ่งแวดล้อมต่าง ๆ สำหรับ Word และ PowerPoint" --show-markers

# ทดสอบดึงคลังคำศัพท์สดจาก Multi-API แบบ Zero-RAM
python3 scripts/thai_office.py lexicon "องค์กรต้องส่งเสริมการพัฒนาความรับผิดชอบต่อสังคมและสิ่งแวดล้อมในยุคปัญญาประดิษฐ์"

# ตรวจคำสะกดผ่าน Longdo Spell Checker API (เมื่อตั้ง LONGDO_API_KEY)
LONGDO_API_KEY=your_key python3 scripts/thai_office.py spell report.docx
```

### 5. ล้างอักขระซ่อนและคืนสภาพไฟล์ (`clean`)
```bash
python3 scripts/thai_office.py clean report_ตรวจแก้.docx --unwrap --strip-nbsp
python3 scripts/thai_office.py clean slides_ตรวจแก้.pptx --strip-soft-breaks --strip-nbsp
```

---

## การทดสอบ (Tests)

```bash
pytest -q
```

---

## โครงสร้างไฟล์

- [SKILL.md](SKILL.md) — คู่มือหลักสำหรับ AI Agent (พิสูจน์อักษร + จัดหน้า + ตัดคำ Word & PowerPoint)
- [scripts/thai_office.py](scripts/thai_office.py) — CLI หลัก (`audit`, `wrap`, `fix`, `text`, `clean`, `lexicon`, `spell`)
- [scripts/thai_toolkit/lexicon_api.py](scripts/thai_toolkit/lexicon_api.py) — Zero-RAM Multi-API Thai Lexicon Resolver
- [scripts/thai_toolkit/tcc_engine.py](scripts/thai_toolkit/tcc_engine.py) — Thai normalizer, TCC splitter, anti-dangling chunker & Knuth-Plass breaker
- [scripts/thai_toolkit/docx_engine.py](scripts/thai_toolkit/docx_engine.py) — Word (`.docx`) layout repair & dual line-break engine
- [scripts/thai_toolkit/pptx_engine.py](scripts/thai_toolkit/pptx_engine.py) — PowerPoint (`.pptx`) geometry-aware layout repair, overflow audit & line-break engine
- [scripts/thai_toolkit/width_metrics.py](scripts/thai_toolkit/width_metrics.py) — Thai glyph width estimator (`fontTools` + calibrated proportional model)
- [resources/thai_grammar_core.json](resources/thai_grammar_core.json) — ตารางคำปิด (คำสันธาน บุพบท คำลงท้าย หน่วยนับ — ~4 KB เท่านั้น)
- [references/](references/) — เอกสารหลักการเรียงพิมพ์ภาษาไทย, OOXML และ Multi-API Lexicon
- [agents/openai.yaml](agents/openai.yaml) — เมทาดาทาสำหรับ Agent Skills / Codex UI

## License

MIT © 2026 [pakornsr](https://github.com/pakornsr)
