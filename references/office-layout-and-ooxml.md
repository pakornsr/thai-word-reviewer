# Word (.docx) & PowerPoint (.pptx) OOXML Layout & Complex-Script Reference

## 1. Six Classic OOXML Bugs Fixed Automatically

### Microsoft Word (`.docx`)
1. **Missing `compatibilityMode=15` in `word/settings.xml`**: Without it, Word opens files in Compatibility Mode and wraps Thai text **only at spaces**, causing giant right-margin gaps.
2. **Missing `<w:cs/>` and `<w:lang w:val="en-US" w:bidi="th-TH"/>`**: Libraries write runs as Latin by default, causing red spelling squiggles under every Thai word and disabling Thai line breaking.
3. **Mismatched Complex-Script Twins (`sz`/`szCs`, `b`/`bCs`, `i`/`iCs`, `rFonts`)**: Thai renders from `w:cs`, `w:szCs`, `w:bCs`, `w:iCs`. Leaving `w:*Theme` attributes overrides explicit Thai font settings.
4. **Stray `<w:noProof/>` on Thai Runs**: Turning off proofing on Thai text disables Word's Thai word breaker! To hide squiggles safely, use `word/settings.xml` `<w:hideSpellingErrors/>` (`--hide-squiggles`).
5. **Legacy PUA & Decomposed Thai Encoding**: Converts WTT/legacy font Private Use Area glyphs (`U+F700–U+F71A`), decomposed Sara Am (`\u0E4D\u0E32` → `ำ`), and misordered tone+vowel sequences (`ก่ี` → `กี่`) back to standard Unicode.
6. **Pagination Failures (`--fix-pagination`)**: Adds `<w:keepNext/>` on headings (no headings orphaned at page bottom), `<w:widowControl/>` on body paragraphs, and `<w:tblHeader/>` + `<w:cantSplit/>` on tables.

### Dual Word Line-Break Engines
- **`--word-engine wj` (Default)**: Preserves native `th-TH` proofing; injects TCC-safe `U+2060` (WJ) + `U+00A0` (NBSP). Ideal for Windows Word, Google Docs, and editable master files.
- **`--word-engine chunk-lock` (Word-for-Mac Guaranteed Mode)**: Word for Mac's built-in Thai breaker splits words incorrectly ~10–12% of the time and can override `U+2060` inside Thai-tagged runs. `chunk-lock` isolates each **compound + anti-dangling semantic chunk** in an `en-US` run (syncing `rFonts`/`sz`/`b`/`i` so visuals are 100% identical) with `U+200B` placed **strictly between approved chunks**, and clears stale `<w:lastRenderedPageBreak/>`. Fully reversible anytime with `clean --unwrap`.

---

## 2. Microsoft PowerPoint (`.pptx`) OOXML Specifics

1. **Complex-Script Font & Language Sync**: Mirrors `<a:cs typeface="..."/>` alongside `<a:latin>` and tags Thai runs with `lang="th-TH"`.
2. **`latinLnBrk="0"` Fix**: Disables PowerPoint's notorious `latinLnBrk="1"` setting that breaks Latin/mixed words mid-word inside Thai slides.
3. **Thai-Safe Line Spacing (`--fix-layout`)**: Sets minimum `lnSpc` ≥ 120% (`120000`) and safe `tIns`/`bIns` insets so stacked Thai vowels + tone marks (`ผู้เชี่ยวชาญ`, `พื้นที่`, `ญี่ปุ่น`) never collide vertically across lines or clip at box edges.
4. **Placeholder Geometry & Autofit Inheritance**: Resolves actual inner box width through Shape → `slideLayout` → `slideMaster`, subtracting `<a:bodyPr lIns/rIns>`, multi-column `numCol/spcCol`, paragraph `marL/marR`, scaling fonts by `<a:normAutofit fontScale>`, and summing table `<a:gridCol>` spans.
5. **Slide Overflow Audit**: Estimates total wrapped text height against shape height `cy` and reports `[Overflow Risk]` warnings before presentation!
6. **Bullet-Safe `<a:br/>`**: Inserts `<a:br/>` inside the same `<a:p>` (equivalent to `Shift+Enter`, never spawning extra bullets) and places breaks **after** breakable spaces so new lines never indent unexpectedly.

---

## 3. Font & Search Notes

- Avoid legacy **`TH Sarabun PSK`** (floating tone marks, broken bolding in modern Office). Prefer **`TH Sarabun New`**, **`Sarabun`**, **`Sukhumvit Set`**, **`Prompt`**, **`Kanit`**, **`IBM Plex Sans Thai`**, or **`Noto Sans Thai`**.
- Invisible joiners (`U+2060`, `U+200B`) can affect literal multi-word Find (`Cmd+F`/`Ctrl+F`) matches. Keep originals untouched (default output saves as `*_ตรวจแก้.<ext>`) or run `thai_office.py clean` anytime.
