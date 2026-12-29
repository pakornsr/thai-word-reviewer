# Thai Typography & Line-Breaking Rules (หลักการตัดคำและเรียงพิมพ์ภาษาไทย)

Grounded in Royal Society guidelines (สำนักงานราชบัณฑิตยสภา) and W3C Thai Layout Requirements (`tlreq`).

## 1. Three Reading Disruptions Prevented

1. **Broken Compound Words (คำขาด / คำประสมแตก)**:
   - Compound nouns, compound verbs, fixed adverbials, technical terms, organizations, and proper nouns function as indivisible reading units (`ความรับผิดชอบ`, `ผู้ประกอบการ`, `สิ่งแวดล้อม`, `ส่งเสริม`, `ดำเนินการ`, `ระยะยาว`).
   - Productive prefixes (`การ-`, `ความ-`, `ผู้-`, `นัก-`, `ชาว-`, `ช่าง-`, `อย่าง-`, `น่า-`, `ไม่-`, `ไร้-`, `ปลอด-`, `กึ่ง-`) must stay glued to their head word.
2. **Dangling Function Words at Line End (คำสันธานและคำบุพบทลอยท้ายบรรทัด)**:
   - Conjunctions (`และ`, `หรือ`, `แต่`, `ทว่า`, `เพื่อ`, `เพื่อให้`, `ซึ่ง`, `ที่`, `เพราะ`, `เนื่องจาก`, `หาก`, `ถ้า`, `แม้ว่า`, `ดังนั้น`, `จึง`, …) and prepositions (`ใน`, `บน`, `ต่อ`, `กับ`, `ของ`, `จาก`, `ถึง`, `โดย`, `สำหรับ`, `ณ`, `ภายใต้`, `ระหว่าง`, …) point strictly forward and must stay glued to the following word.
   - Across mixed Thai–English or Thai–number boundaries (`ใน Word`, `และ PowerPoint`, `ของ Google`, `ถึง 50%`), convert the single space to `U+00A0` (NBSP). Never glue across double spaces or sentence punctuation.
3. **Orphaned Tails at Line Start (ตัวห้อยต้นบรรทัดใหม่ / คำโดดท้ายย่อหน้า)**:
   - **Maiyamok (`ๆ`, U+0E46)** and **Paiyan (`ฯ`, `ฯลฯ`)**: The space before `ๆ` (`ต่าง ๆ`, `เด็ก ๆ`) must be `U+00A0` (NBSP) per W3C `tlreq`.
   - **Numbers + Units & Dates**: `100 ล้านบาท`, `25 เปอร์เซ็นต์`, `พ.ศ. 2569`, `เวลา 09.30 น.`, `วันที่ 15 มกราคม`, `ข้อที่ 1`, `ร้อยละ 25` must keep labels/numbers attached to their values/units via `U+00A0`.
   - **Abbreviations with Dots**: `พ.ศ.`, `ค.ศ.`, `ดร.`, `ตร.ม.`, `ลบ.ม.`, `บมจ.`, `รพ.` never split mid-abbreviation.
   - **Final Particles & Widows**: Polite particles (`ครับ`, `ค่ะ`, `เป็นต้น`, `เท่านั้น`) and tiny paragraph-ending words (≤ 5 base chars) stay glued to the preceding chunk.

## 2. Thai Character Cluster (TCC) Safety

`U+2060` (WJ) and `U+200B` (ZWSP) must **never** split inside a Thai Character Cluster:
- Leading vowels (`เ แ โ ใ ไ`) stay attached to their base consonant.
- Combining marks (`ั ิ ี ึ ื ุ ู ็ ่ ้ ๊ ๋ ์ ํ`) and `ะ า ำ ๅ ๆ` stay attached to their syllable.
- `ั` (`รับ`, `กับ`) and `็` (`เป็น`, `เต็ม`) stay attached to their coda consonant.
- Silenced karan consonants (`สิทธิ์`, `สัตว์`, `ศาสตร์`, `เปอร์เซ็นต์`) stay attached to the preceding syllable.

## 3. Knuth-Plass Balanced Line-Breaking (Slides & Headings)

For PowerPoint text boxes, table cells, and Word headings:
- Prefer breaking at original Thai clause spaces (`' '`).
- Prefer starting the next line with a conjunction or preposition (`และ...`, `เพื่อ...`, `ใน...`, `สำหรับ...`).
- Balance 2–4 line blocks visually (avoiding 92%/8% ragged splits and tiny last-line widows).
- Guard maximum chunk length (`--max-chunk`, default 24 base chars) so narrow columns never suffer huge gaps.
