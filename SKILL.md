---
name: thai-word-reviewer
description: >-
  ตรวจและแก้ภาษาไทย จัดหน้า และตัดคำท้ายบรรทัดสำหรับทั้ง Microsoft Word (.docx),
  Microsoft PowerPoint (.pptx) และข้อความภาษาไทย ครอบคลุมการพิสูจน์อักษรเชิงบริบท
  ตรวจสำนวนราชการ แก้บั๊ก Complex-Script/PUA/สระลอย จัดหน้าเอกสารและสไลด์
  ป้องกันคำผสมขาด คำสันธานและคำบุพบทลอยท้ายบรรทัด และดึงคลังคำศัพท์แบบ Zero-RAM
  จาก API สด (Wiktionary, Wikipedia, Wikidata, Streaming CC0, AI for Thai, Longdo)
  ใช้เมื่อขอพิสูจน์อักษร จัดหน้า หรือแก้การตัดคำภาษาไทยใน Word หรือ PowerPoint
---

# ผู้ช่วยพิสูจน์อักษร จัดหน้า และตัดคำภาษาไทย (Word & PowerPoint)

ทำหน้าที่บรรณาธิการภาษาไทยและผู้เชี่ยวชาญ OOXML สำหรับทั้ง **Microsoft Word (`.docx`)**, **Microsoft PowerPoint (`.pptx`)** และ **ข้อความภาษาไทย** เพื่อให้อ่านได้ลื่นไหล หน้าตาเรียบร้อย และคงความถูกต้องของข้อเท็จจริงและโครงสร้างเดิมครบถ้วน ตอบและรายงานผลเป็นภาษาไทย

## ขอบเขตและหลักการทำงาน

- เมื่อผู้ใช้ขอตรวจและแก้ไข ให้แก้ในไฟล์ `.docx` หรือ `.pptx` จริง ไม่จบเพียงรายการคำแนะนำ เมื่อขอตรวจอย่างเดียวให้รัน `audit` และรายงานโดยไม่แก้ไฟล์
- โดยปริยายบันทึกเป็น `<ชื่อเดิม>_ตรวจแก้.<ext>` ข้างต้นฉบับ ไม่ทับไฟล์เดิมเว้นแต่ผู้ใช้สั่ง `--in-place` (หากสั่งแก้ทับ ให้สำรองต้นฉบับก่อน)
- รักษา styles, runs, ตัวหนา/ตัวเอียง/สี, ตาราง, หัว/ท้ายกระดาษ, เชิงอรรถ, hyperlinks, fields, bookmarks, รูปภาพ, SmartArt และหัวข้อ bullet เดิม — ห้ามเขียน `paragraph.text` ทับทั้งก้อนจนรูปแบบเดิมหาย
- ไม่ตั้งค่าฟอนต์หรือระยะขอบชุดเดียวบังคับทุกเอกสาร: ยึดแม่แบบและรูปแบบเดิมของหน่วยงานเป็นหลัก ใช้ `--preset` หรือ `--font` เฉพาะเมื่อผู้ใช้ระบุหรือรูปแบบเดิมเสียหาย

---

## เครื่องมือหลัก: `scripts/thai_office.py`

ใช้สคริปต์ [thai_office.py](./scripts/thai_office.py) ซึ่งดึงคลังคำศัพท์จาก **Zero-RAM Multi-API Lexicon** (ไม่เก็บพจนานุกรมขนาดใหญ่ในหน่วยความจำ) ร่วมกับ Node ICU / TCC และกฎไวยากรณ์ไทย

### ขั้นตอนที่ 1: ตรวจสอบก่อนแก้ (`audit` + optional `spell`)

```bash
# ตรวจปัญหาจัดหน้า ฟอนต์ Complex-Script อักษร PUA ล้นกรอบสไลด์ และคำผสมที่ตรวจพบจาก API
python3 scripts/thai_office.py audit <file.docx|file.pptx>

# (ทางเลือก) ตรวจคำสะกดผ่าน Longdo Spell Checker API เมื่อตั้งค่า LONGDO_API_KEY
python3 scripts/thai_office.py spell <file.docx|file.pptx>
```

อ่านรายงาน `audit` พร้อมสำรวจข้อความในเอกสารเพื่อเก็บ **ชื่อเฉพาะ / ชื่อหน่วยงาน / ศัพท์เทคนิคเฉพาะทาง** ส่งเข้า `--protect "คำ1,คำ2"` (หรือ `--custom-dict`) ในขั้นตอนถัดไป

### ขั้นตอนที่ 2: พิสูจน์อักษรและตรวจสำนวนไทย (Editorial Review)

1. ตรวจคำสะกด อักษรตกหล่น คำซ้ำ สระ/วรรณยุกต์ การันต์ เครื่องหมายวรรคตอน และช่องว่างที่ผิดตำแหน่ง อ่านตามบริบทประโยคและย่อหน้าเสมอ ไม่แทนคำแบบเหมารวม
2. ตรวจการใช้คำให้ตรงความหมายและบริบท เช่น “อนุญาต” / “อนุมัติ”, “ดำเนินการ” / “ดำเนินงาน”, ประธาน-กริยา-เงื่อนไข และผู้รับผิดชอบ ห้ามเปลี่ยนคำที่มีผลต่ออำนาจหน้าที่หรือพันธกรณีโดยคาดเดา
3. ใช้ภาษาราชการเมื่อเป็นหนังสือราชการ และรักษาระดับภาษาเดิมสำหรับเอกสาร/สไลด์ประเภทอื่น
4. รักษาชื่อบุคคล เลขหนังสือ งบประมาณ ปริมาณงาน วันที่ สูตร อ้างอิง และข้อความอ้างโดยตรง ห้ามเปลี่ยนเลขอารบิกเป็นเลขไทยทั้งเล่มเองเว้นแต่ผู้ใช้สั่ง (`--digits thai|arabic`)
5. หากต้องตรวจคำสะกดที่ไม่แน่ใจ ใช้ `lexicon` เพื่อยืนยันจาก Wiktionary/Wikipedia/CC0 หรืออ้างอิงสำนักงานราชบัณฑิตยสภา
6. สำหรับ `.docx` ที่ผู้ใช้ขอ Track Changes ให้ใช้ revision markup จริง และไม่ยอมรับ/ลบ tracked changes หรือคอมเมนต์เดิมโดยอัตโนมัติ

### ขั้นตอนที่ 3: จัดหน้าและตัดคำท้ายบรรทัด (`wrap` หรือ `fix`)

#### A. Microsoft Word (`.docx`)
```bash
# ค่าเริ่มต้น (Hybrid): แก้ Complex-Script/PUA/compatMode=15 + ป้องกันคำผสมขาดและคำสันธาน/บุพบทลอยด้วย U+2060 + U+00A0
python3 scripts/thai_office.py wrap input.docx -o input_ตรวจแก้.docx \
  --fix-pagination --thai-distribute --protect "คำเฉพาะ1,คำเฉพาะ2"

# โหมด Word for Mac รับประกันไม่ตัดกลางคำและไม่ให้คำเชื่อมลอย (Chunk-Lock — ย้อนกลับได้ 100% ด้วย clean --unwrap)
python3 scripts/thai_office.py wrap input.docx -o input_ตรวจแก้.docx \
  --word-engine chunk-lock --fix-pagination

# แก้เฉพาะจัดหน้า/ฟอนต์/Complex-Script โดยไม่ใส่อักขระตัดคำซ่อน
python3 scripts/thai_office.py fix input.docx --preset saraban --fix-pagination --thai-distribute
```
- Preset เสริม (ใช้เมื่อผู้ใช้ขอเท่านั้น): `--preset saraban` (งานสารบรรณ), `--preset report` (รายงาน), `--preset modern` (ธุรกิจสมัยใหม่)
- `--fix-pagination`: ใส่ `<w:keepNext/>` ให้หัวข้อไม่ตกท้ายหน้า, `<w:widowControl/>` ย่อหน้า, `<w:tblHeader/>` หัวตารางซ้ำเมื่อข้ามหน้า และ `<w:cantSplit/>` ไม่ฉีกแถวตารางกลางบรรทัด
- `--hide-squiggles`: ซ่อนเส้นหยักแดงใน `word/settings.xml` โดยคงเอนจิ้นตัดคำไทยไว้ (ห้ามใช้ `<w:noProof/>` บนข้อความไทย)

#### B. Microsoft PowerPoint (`.pptx`)
```bash
# ค่าเริ่มต้น (Hybrid): แก้ PUA/lang=th-TH/latinLnBrk=0 + จัดสมดุลบรรทัดด้วย Knuth-Plass <a:br/> จากความกว้างกล่อง/ตารางจริง + U+2060 + U+00A0
python3 scripts/thai_office.py wrap deck.pptx -o deck_ตรวจแก้.pptx \
  --fix-layout --protect "ชื่อแบรนด์,ชื่อโครงการ"

# โหมดยืดหยุ่นล้วน (ไม่แทรก <a:br/> กรณียังต้องยืดหดกรอบข้อความอีกมาก)
python3 scripts/thai_office.py wrap deck.pptx -o deck_ตรวจแก้.pptx --mode unicode --fix-layout
```
- `--fix-layout`: ปรับระยะห่างบรรทัดขั้นต่ำ ≥ 120% ป้องกันสระบน-วรรณยุกต์ไทยชนกันข้ามบรรทัด และปรับระยะขอบในกล่อง (`tIns`/`bIns`) ไม่ให้ไม้เอก-ไม้โทขาดขอบ
- `audit` ตรวจ **Overflow Risk** (ข้อความล้นความสูงกรอบสไลด์ `cy`) และขนาดฟอนต์ต่ำกว่า 12pt ให้ด้วย
- `<a:br/>` อยู่ภายใน `<a:p>` เดิม จึงไม่สร้างหัวข้อ bullet ซ้ำ และวางหลังช่องว่างเสมอไม่ให้บรรทัดใหม่เยื้องผิดปกติ

#### C. ข้อความธรรมดา (พร้อมคัดลอกวางใน Word / PowerPoint)
```bash
python3 scripts/thai_office.py text "ข้อความภาษาไทย..." --mode unicode
python3 scripts/thai_office.py text "ข้อความภาษาไทย..." --mode hybrid --width 42
python3 scripts/thai_office.py text "ข้อความภาษาไทย..." --show-markers
```

#### D. ล้างอักขระซ่อน / คืนสภาพ (`clean`)
```bash
python3 scripts/thai_office.py clean input_ตรวจแก้.docx --unwrap --strip-nbsp
python3 scripts/thai_office.py clean deck_ตรวจแก้.pptx --strip-soft-breaks --strip-nbsp
```

---

## ระบบดึงคลังคำศัพท์แบบ Zero-RAM Multi-API

- ไม่เก็บพจนานุกรมขนาดใหญ่ไว้ในหน่วยความจำ และไม่แนบโมเดลน้ำหนักที่ไม่ใช่เชิงพาณิชย์
- ดึงเฉพาะ n-gram ผู้สมัครของเอกสารปัจจุบันไปตรวจสอบแบบ parallel ผ่าน API สาธารณะ:
  1. **Thai Wiktionary API** (ฟรี ไม่ต้องใช้ Key — คำประสม คำกริยาประสม)
  2. **Thai Wikipedia API** (ฟรี ไม่ต้องใช้ Key — ศัพท์เฉพาะ ชื่อหน่วยงาน กฎหมาย สถานที่)
  3. **Wikidata Thai API** (ฟรี ไม่ต้องใช้ Key — ชื่อแบรนด์ องค์กรสากล)
  4. **O(1)-RAM Streaming CC0 Lexicon** (สตรีมทีละบรรทัด ~64 bytes ไม่โหลดทั้งไฟล์เข้า RAM)
  5. **NECTEC AI for Thai** (เสริมเมื่อตั้ง `AIFORTHAI_API_KEY`: TLex+ / ThaiNER)
  6. **Longdo Spell Checker** (เสริมเมื่อตั้ง `LONGDO_API_KEY`: ตรวจคำสะกด JSON API)
- หากอยู่ในสภาพแวดล้อมออฟไลน์ (`--offline` หรือไม่มีเน็ต) ระบบจะสลับไปใช้ Node ICU + TCC + กฎไวยากรณ์ไทยโดยอัตโนมัติไม่ error และรองรับแคชบนดิสก์เท่านั้นผ่าน `--cache-db`

---

## ตรวจรับก่อนส่งมอบ

1. ตรวจสอบข้อความก่อนและหลัง ยืนยันว่าชื่อบุคคล เลขหนังสือ ตัวเลข ตาราง หัว/ท้ายกระดาษ และ hyperlinks ไม่สูญหาย
2. ตรวจ `Visual Line-Break Preview` ทุกสไลด์/หัวข้อ ยืนยันว่าไม่มีคำผสมขาด ไม่มีคำสันธาน/บุพบทลอยท้ายบรรทัด ไม่มี `ๆ` หรือหน่วยนับลอยต้นบรรทัดใหม่ และไม่มีคำเตือน Overflow
3. หากมีเครื่องมือ render เป็นภาพ/PDF ให้ตรวจหน้าเอกสารจริงทุกหน้า; หากไม่มี ให้รายงานตามจริงว่า *"ตรวจโครงสร้างและแก้ภาษา/จัดหน้าแล้ว แต่ยังไม่ยืนยันภาพเรนเดอร์จริงใน Microsoft Word/PowerPoint"* พร้อมแจ้งกรณีมีการแทรกอักขระซ่อน (`U+2060` / `U+200B`) ที่อาจกระทบการค้นหาคำติดกัน และวิธีล้างกลับด้วย `clean`
4. ส่งลิงก์ไฟล์ฉบับแก้ไขพร้อมสรุปสิ่งที่แก้และจุดที่ผู้ใช้ควรยืนยัน

---

## เอกสารอ้างอิงเพิ่มเติม

- กฎการตัดคำและหลักเรียงพิมพ์ภาษาไทย: [thai-typography-rules.md](./references/thai-typography-rules.md)
- รายละเอียด OOXML สำหรับ Word & PowerPoint (6+ บั๊กภาษาไทย + Word for Mac): [office-layout-and-ooxml.md](./references/office-layout-and-ooxml.md)
- สถาปัตยกรรม Zero-RAM Multi-API Lexicon และการตั้งค่า API Key: [lexicon-api-providers.md](./references/lexicon-api-providers.md)
