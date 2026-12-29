# Zero-RAM Multi-API Thai Lexicon Architecture

Unlike traditional Thai document tools that bundle 2–6 MB of static wordlists or non-commercial neural weights (`CC BY-NC-SA`) and load 60,000+ words into memory on every invocation, `thai-word-reviewer` uses an **ephemeral, document-scoped, Zero-RAM Multi-API resolver** (`scripts/thai_toolkit/lexicon_api.py`).

## How It Works

1. Tokenize the document's Thai paragraphs via fast offline Node.js ICU (`Intl.Segmenter('th')`), AI for Thai `TLex+`, PyThaiNLP, or built-in TCC.
2. Extract **only** the unique contiguous 2–4 token Thai candidate spans present in the current document (`O(unique_doc_candidates)`, typically 40–200 terms, < 10 KB in memory).
3. Query live APIs in parallel (`ThreadPoolExecutor`) with polite per-request timeouts (`--api-timeout 6.0`), then **discard the ephemeral set** as soon as the document finishes.

## Supported Live API Providers

| Provider | Cost / Key | Mechanism | What It Verifies |
| :--- | :--- | :--- | :--- |
| **`wiktionary`** | Free, No Key | `th.wiktionary.org/w/api.php` (`action=query`, 50 terms/batch) | Thai dictionary words, compound nouns, compound verbs, idioms |
| **`wikipedia`** | Free, No Key | `th.wikipedia.org/w/api.php` (`action=query`, 50 terms/batch) | Modern technical compounds, government agencies, laws, places, organizations |
| **`wikidata`** | Free, No Key | `www.wikidata.org/w/api.php` (`wbsearchentities`, selective) | International brands, institutions, modern entities in Thai |
| **`stream-cc0`** | Free, No Key | HTTP line-by-line stream over PyThaiNLP CC0 `words_th.txt` (`--lexicon-url` configurable) | 62,000+ standard Thai words with **O(1) RAM (~64 bytes/line)** & early-exit! |
| **AI for Thai (`TLex+` / `ThaiNER`)** | Free tier (`AIFORTHAI_API_KEY`) | `api.aiforthai.in.th/tlexplus` & `/thainer-v2` | NECTEC server-side segmentation & Named Entity Recognition (People, Orgs, Places) |
| **Longdo Spell Checker** | Free tier (`LONGDO_API_KEY`) | `api.longdo.com/spell-checker/proof` | Official Thai spell-checking & correction suggestions (`thai_office.py spell`) |

## Optional ENV Variables

```bash
export AIFORTHAI_API_KEY="your_nectec_aiforthai_key"   # Optional: enables TLex+ & ThaiNER
export LONGDO_API_KEY="your_longdo_key"                # Optional: enables `spell` subcommand
```

## Privacy, Offline Mode & Disk-Only Cache

- **Sensitive / Confidential Documents**: Pass `--offline` so **zero text or candidate terms leave the machine**. The engine automatically falls back to offline Node ICU + TCC + closed-class grammar rules + `--protect` / `--custom-dict`.
- **High-Volume Batch Runs**: Pass `--cache-db ~/.cache/thai-word-reviewer.sqlite` to store term lookup results in a disk-only SQLite table (30-day TTL) that is queried via indexed `WHERE term IN (...)` and **never loaded into RAM**.
- **Default**: Stateless (no disk cache written, zero persistent memory).
