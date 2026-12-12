# Riječka Biblija — JSONL

The Riječka Biblija (Croatian, Textus Receptus / KJV tradition) as a verse-level JSONL database, converted from `source/Biblija_Rijecka.docx`. It is meant for lookup, retrieval and agentic translation work: one verse per line, stable IDs, KJV versification.

## Layout

```
data/
  bible.jsonl          all 66 books, canonical order (31,073 verses + 116 psalm titles)
  books/01_GEN.jsonl   one file per book (01_GEN … 66_REV); together they equal bible.jsonl
  books.json           book index: codes, Croatian/English names, chapter and verse counts
  front_matter.json    title page and the New Testament preface
  qa_report.md         every repair made during conversion, and the gaps left in the data
  qa_report.json       the same, machine-readable
scripts/
  convert.py           docx -> JSONL converter (rerunnable)
  manual_fixes.json    hand-checked fixes the converter applies (each with a note)
  validate.py          structure and versification checks
  kjv_versification.json  KJV verse counts per chapter, used to validate
source/
  Biblija_Rijecka.docx the original document
```

## Record schema

```json
{"id": "GEN.1.1", "book": "GEN", "book_num": 1, "book_name": "Stvaranje", "testament": "OT", "chapter": 1, "verse": 1, "type": "verse", "text": "U početku je Bog stvorio nebo i zemlju.", "egw_refs": "1:1 CT 185 Ed 134, 173; FE 409; …"}
{"id": "PSA.3.0", "book": "PSA", "book_num": 19, "book_name": "Psalam", "testament": "OT", "chapter": 3, "verse": 0, "type": "superscription", "text": "Psalam Davidov; kada je on bježao od svoga sina Abšaloma."}
{"id": "PSA.119.1", "book": "PSA", "book_num": 19, "book_name": "Psalam", "testament": "OT", "chapter": 119, "verse": 1, "type": "verse", "text": "Blagoslovljeni su oni koji su neokaljani na putu, …", "heading": "א ALEF"}
```

| Field | Meaning |
|---|---|
| `id` | `BOOK.CHAPTER.VERSE`, using USFM book codes (`GEN`, `1SA`, `PSA`, `JHN`, `REV` …) |
| `book`, `book_num` | USFM code and canonical position 1–66 |
| `book_name` | Croatian book name as headed in the source (`Stvaranje`, `Izlazak`, `Psalam`, `Djela apostola` …) |
| `testament` | `OT` or `NT` |
| `chapter`, `verse` | KJV numbering |
| `type` | `verse`, or `superscription` for a psalm title (stored as verse 0) |
| `text` | verse text |
| `heading` | optional: section heading printed before the verse (Psalter book divisions, the Psalm 119 acrostic letters) |
| `egw_refs` | optional: Ellen G. White cross-references printed in the source next to the verse (Genesis 1–4 and Numbers 1:1). Chapter-level references are in `books.json` under `chapter_egw_refs` |

## Quick use

```bash
# one verse
grep '"id": "JHN.3.16"' data/bible.jsonl

# a chapter, text only
jq -r 'select(.book=="ROM" and .chapter==8) | "\(.verse) \(.text)"' data/bible.jsonl
```

```python
import json
bible = {r["id"]: r for r in map(json.loads, open("data/bible.jsonl", encoding="utf-8"))}
print(bible["GEN.1.1"]["text"])
```

```sql
-- DuckDB
SELECT verse, text FROM read_json_auto('data/bible.jsonl') WHERE book = 'PSA' AND chapter = 23 ORDER BY verse;
```

## What to know about the text

The source document is an OCR conversion of a printed Bible. The conversion repairs the structure and is validated against KJV versification, but it is not a proofread edition.

- **Structure is complete except where the source itself is missing text.** Every chapter has exactly the KJV verses, with these exceptions, all in `data/qa_report.md`:
  - **Job 22 is not in the source document** (it goes from chapter 21 to 23), so the data has 1,188 chapters.
  - **Philippians 4:10** survives only as its last words ("vi, no niste imali prigodu.").
  - **Psalm 124:1** and **Ecclesiastes 2:1** lost their first (drop-cap) letter, and it could not be restored with confidence.
  - **3 John** has 15 verses: the source splits KJV 3 John 14 into 14–15, as many Greek-based editions do.
- **Repairs.** About 650 structural and OCR repairs were made: verses printed inside another verse's paragraph were split out, unnumbered or misnumbered verses were identified, a chapter printed twice (Revelation 2) was de-duplicated, chapter-initial drop-cap letters were restored, line-break hyphens were removed, and some clear OCR misreadings were corrected (`/e` → `je`, a lone `1` → `I`). Each one is listed in `data/qa_report.md`.
- **Checks.** Every verse's length was compared with its KJV counterpart to catch misplaced verse boundaries. Apart from Philippians 4:10, none falls outside 0.4–2.0× the KJV length. A word-level comparison with the source confirms that no text was dropped other than the duplicate chapter and the OCR artefacts listed in the report.
- **Word-level OCR errors remain** in the verse text, e.g. words glued together (`daje` for `da je`, `gaje` for `ga je`, `stoje` for `što je`) or misread letters. These are left as in the source because they cannot be fixed reliably without proofreading.
- Book names follow the source headings (title-cased), with two spelling corrections: `PJESME NAD PESMAMA` becomes `Pjesme nad pjesmama` and `FILIBLJANIMA` becomes `Filipljanima`. The raw heading is kept as `name_source` in `books.json`.

## Regenerating

```bash
pip install python-docx
python3 scripts/convert.py source/Biblija_Rijecka.docx data
python3 scripts/validate.py data          # optional KJV length check: pip install pythonbible pythonbible-kjv
```

To correct something the converter got wrong, add an entry to `scripts/manual_fixes.json` (`split`, `renumber`, `replace`, `fix_start`, `move_to_previous`, `move_to_title`) and rerun. The converter stops with an error if a fix no longer matches the text.
