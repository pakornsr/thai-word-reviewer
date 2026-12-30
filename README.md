# Thai Word & PowerPoint Reviewer (`thai-word-reviewer` v2)

[![CI](https://github.com/pakornsr/thai-word-reviewer/actions/workflows/ci.yml/badge.svg)](https://github.com/pakornsr/thai-word-reviewer/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-green.svg)](https://www.python.org/)

AI Agent Skill และ CLI สำหรับพิสูจน์อักษร ตรวจสำนวนราชการ จัดหน้า และตัดคำท้ายบรรทัดภาษาไทย รองรับทั้ง Microsoft Word (`.docx`), Microsoft PowerPoint (`.pptx`) และข้อความธรรมดา โดยใช้คลังคำศัพท์แบบดึงสดผ่านหลาย API แทนการเก็บไฟล์พจนานุกรมขนาดใหญ่ไว้ใน repo หรือโหลดเข้า RAM

## เปรียบเทียบกับเครื่องมือ `thai-docx-*` ทั่วไป

| ความสามารถ | สกิลทั่วไป (`thai-docx-*`) | `thai-word-reviewer` v2 |
| :--- | :--- | :--- |
| รองรับ Word (`.docx`) | มี | มี (Complex-Script, PUA, Pagination, Presets, Dual Engine) |
| รองรับ PowerPoint (`.pptx`) | ไม่มี | มี (คำนวณความกว้างกล่อง/Layout/Master/Table, `normAutofit`, ตรวจข้อความล้นสไลด์, จัดสมดุลบรรทัด `<a:br/>`) |
| กันคำสันธานและบุพบทลอยท้ายบรรทัด (`และ`, `หรือ`, `แต่`, `ใน`, `ของ`, `เพื่อ`, `ที่`) | ไม่มี | มี (ปรับระดับ `light` / `standard` / `strict` และใส่ NBSP ข้ามไทย-อังกฤษหรือตัวเลข) |
| กันคำประสมขาดกลางคำ (`ความรับผิดชอบ`, `ผู้ประกอบการ`, `สิ่งแวดล้อม`, ชื่อเฉพาะ) | ตัดแยกคำหรือต้องฝัง dict หลาย MB | ยืนยันคำประสมผ่าน Multi-API, TCC-safe `U+2060` และโหมด `chunk-lock` สำหรับ Word for Mac |
| กัน `ๆ`, ตัวเลขกับหน่วย (`100 ล้านบาท`, `พ.ศ. 2569`) และคำเดี่ยวท้ายย่อหน้า | ไม่มี | มี ตามหลักราชบัณฑิตฯ และ W3C `tlreq` |
| คลังคำศัพท์ | ฝังไฟล์ 2–6 MB โหลดเข้า RAM | ดึงสดผ่าน Wiktionary, Wikipedia, Wikidata, สตรีม CC0, AI for Thai และ Longdo |
| แก้ปัญหา OOXML ภาษาไทย (`compatMode=15`, `<w:cs/>`, `szCs`/`bCs`, PUA `U+F700–F71A`, `ํา→ำ`, `latinLnBrk=0`, ระยะบรรทัดสไลด์) | บางส่วน หรือเฉพาะ Word | รองรับทั้ง Word และ PowerPoint |
| สัญญาอนุญาต | บางตัวติด `CC BY-NC-SA` | MIT |

## การดึงคลังคำศัพท์ (Multi-API Lexicon)

แทนที่จะเก็บพจนานุกรม 60,000+ คำหรือโมเดล ML ไว้ใน repo ตัวสคริปต์จะสกัดเฉพาะ n-gram ที่ปรากฏในเอกสารปัจจุบัน (ปกติ 40–200 คำ ขนาดไม่ถึง 10 KB) แล้วส่งตรวจผ่าน API แบบขนาน:

1. **Thai Wiktionary MediaWiki API** (ไม่ต้องใช้ key): ตรวจคำประสม คำกริยาประสม คำวิเศษณ์ (สูงสุด 50 คำต่อ request)
2. **Thai Wikipedia MediaWiki API** (ไม่ต้องใช้ key): ตรวจศัพท์เทคนิค ชื่อหน่วยงานราชการ กฎหมาย สถานที่ และคำเฉพาะ (สูงสุด 50 คำต่อ request)
3. **Wikidata Thai Entity API** (ไม่ต้องใช้ key): ตรวจชื่อแบรนด์และองค์กรภาษาไทย
4. **Streaming CC0 Lexicon** (ไม่ต้องใช้ key): อ่านคลังคำ CC0 ผ่าน HTTP ทีละบรรทัด (ใช้หน่วยความจำราว 64 bytes) เก็บเฉพาะคำที่ตรงกับเอกสารปัจจุบันแล้วปิดสตรีมทันทีเมื่อครบ
5. **NECTEC AI for Thai** (ตัวเลือก ตั้ง `AIFORTHAI_API_KEY`): ตัดคำผ่านเซิร์ฟเวอร์ (`TLex+`) และดึงชื่อบุคคล/หน่วยงาน/สถานที่ (`ThaiNER`)
6. **Longdo Spell Checker API** (ตัวเลือก ตั้ง `LONGDO_API_KEY`): ตรวจคำสะกดผ่านคำสั่ง `spell`

ทำงานแบบออฟไลน์ได้ด้วย (`--offline` หรือสลับเองเมื่อไม่มีอินเทอร์เน็ต) และมีแคช SQLite บนดิสก์ (`--cache-db`) สำหรับงานที่รันหลายเอกสาร

## การติดตั้ง

```bash
git clone https://github.com/pakornsr/thai-word-reviewer.git
```

คัดลอกหรือ symlink โฟลเดอร์ `thai-word-reviewer` ไปยังตำแหน่ง skills ของเครื่องมือที่ใช้:

| เครื่องมือ | Global | เฉพาะโปรเจกต์ |
| :--- | :--- | :--- |
| Antigravity | `~/.gemini/config/skills/thai-word-reviewer/` | `.agents/skills/thai-word-reviewer/` |
| Claude Code | `~/.claude/skills/thai-word-reviewer/` | `.claude/skills/thai-word-reviewer/` |
| Codex | `~/.codex/skills/thai-word-reviewer/` | `.agents/skills/thai-word-reviewer/` |
| Cursor | `~/.cursor/skills/thai-word-reviewer/` | `.cursor/skills/thai-word-reviewer/` |
| GitHub Copilot | `~/.copilot/skills/thai-word-reviewer/` | `.github/skills/thai-word-reviewer/` |

### สิ่งที่ต้องมี
- Python 3.9+ (แนะนำ `lxml` และ `fonttools` หากไม่มีจะใช้ stdlib แทน)
- Node.js 18+ (สำหรับ offline ICU `Intl.Segmenter('th')` หากไม่มีจะ fallback ไปใช้ PyThaiNLP หรือ TCC ในตัว)

## ตัวอย่างคำสั่ง CLI

### 1. ตรวจสอบก่อนแก้ (`audit`)
```bash
python3 scripts/thai_office.py audit report.docx
python3 scripts/thai_office.py audit presentation.pptx --include-notes
```

### 2. จัดหน้าและตัดคำ Word (`.docx`)
```bash
# ค่าเริ่มต้น (Hybrid): แก้ Complex-Script/PUA/compatMode=15 และยึดคำประสม คำสันธาน บุพบทด้วย U+2060 + U+00A0
python3 scripts/thai_office.py wrap report.docx --fix-pagination --thai-distribute --protect "ชื่อโครงการ,ชื่อหน่วยงาน"

# โหมด Word for Mac กันตัดกลางคำและคำเชื่อมลอย (ย้อนกลับได้ด้วย clean --unwrap)
python3 scripts/thai_office.py wrap report.docx --word-engine chunk-lock --fix-pagination

# จัดหน้าตาม Preset เอกสารราชการ (สารบรรณ) / รายงาน / สมัยใหม่
python3 scripts/thai_office.py wrap report.docx --preset saraban --fix-pagination --thai-distribute

# แก้เฉพาะ OOXML ฟอนต์ PUA และหน้ากระดาษ โดยไม่ใส่อักขระซ่อน
python3 scripts/thai_office.py fix report.docx --fix-pagination --thai-distribute
```

### 3. จัดหน้าและตัดคำ PowerPoint (`.pptx`)
```bash
# ค่าเริ่มต้น (Hybrid): แก้ PUA/lang=th-TH/latinLnBrk=0, ปรับระยะบรรทัดไทย >= 120% และจัดสมดุลบรรทัดด้วย <a:br/>
python3 scripts/thai_office.py wrap slides.pptx --fix-layout --protect "ชื่อแบรนด์,ชื่อผลิตภัณฑ์"

# โหมด unicode (ไม่ใส่ <a:br/> เผื่อแก้ไขขนาดกล่องข้อความภายหลัง)
python3 scripts/thai_office.py wrap slides.pptx --mode unicode --fix-layout
```

### 4. ข้อความธรรมดาและทดสอบ API คลังคำศัพท์
```bash
# ข้อความสำหรับนำไปวางใน Word / PowerPoint
python3 scripts/thai_office.py text "องค์กรต้องส่งเสริมการพัฒนาความรับผิดชอบต่อสังคมและสิ่งแวดล้อมต่าง ๆ สำหรับ Word และ PowerPoint" --show-markers

# ทดสอบดึงคลังคำศัพท์จาก Multi-API
python3 scripts/thai_office.py lexicon "องค์กรต้องส่งเสริมการพัฒนาความรับผิดชอบต่อสังคมและสิ่งแวดล้อมในยุคปัญญาประดิษฐ์"

# ตรวจคำสะกดผ่าน Longdo Spell Checker API (เมื่อตั้ง LONGDO_API_KEY)
LONGDO_API_KEY=your_key python3 scripts/thai_office.py spell report.docx
```

### 5. ล้างอักขระซ่อนและคืนสภาพไฟล์ (`clean`)
```bash
python3 scripts/thai_office.py clean report_ตรวจแก้.docx --unwrap --strip-nbsp
python3 scripts/thai_office.py clean slides_ตรวจแก้.pptx --strip-soft-breaks --strip-nbsp
```

## ทดสอบ

```bash
pytest -q
```

## โครงสร้างไฟล์

- [SKILL.md](SKILL.md) - คู่มือหลักสำหรับ AI Agent
- [scripts/thai_office.py](scripts/thai_office.py) - CLI หลัก (`audit`, `wrap`, `fix`, `text`, `clean`, `lexicon`, `spell`)
- [scripts/thai_toolkit/lexicon_api.py](scripts/thai_toolkit/lexicon_api.py) - ตัวดึงคลังคำศัพท์ผ่าน Multi-API
- [scripts/thai_toolkit/tcc_engine.py](scripts/thai_toolkit/tcc_engine.py) - ตัวปรับข้อความไทย, แยก TCC, จัดกลุ่มกันคำลอย และตัดบรรทัดแบบ Knuth-Plass
- [scripts/thai_toolkit/docx_engine.py](scripts/thai_toolkit/docx_engine.py) - เอนจินแก้โครงสร้างและตัดคำ Word (`.docx`)
- [scripts/thai_toolkit/pptx_engine.py](scripts/thai_toolkit/pptx_engine.py) - เอนจินแก้โครงสร้าง ตรวจข้อความล้น และตัดคำ PowerPoint (`.pptx`)
- [scripts/thai_toolkit/width_metrics.py](scripts/thai_toolkit/width_metrics.py) - ตัวประมาณความกว้างตัวอักษรไทย (`fontTools` และ proportional model)
- [resources/thai_grammar_core.json](resources/thai_grammar_core.json) - ตารางคำปิด (คำสันธาน บุพบท คำลงท้าย หน่วยนับ ขนาดประมาณ 4 KB)
- [references/](references/) - เอกสารอ้างอิงเรื่องการเรียงพิมพ์ภาษาไทย, OOXML และ Multi-API Lexicon
- [agents/openai.yaml](agents/openai.yaml) - metadata สำหรับ Agent Skills / Codex UI

## License

MIT © 2026 [pakornsr](https://github.com/pakornsr)
