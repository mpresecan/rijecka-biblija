#!/usr/bin/env python3
"""Convert the Riječka Biblija .docx into verse-level JSONL files.

Usage:
    python3 scripts/convert.py SOURCE.docx OUTPUT_DIR

Writes:
    OUTPUT_DIR/books/NN_CODE.jsonl   one file per book, one verse per line
    OUTPUT_DIR/bible.jsonl           all books concatenated, canonical order
    OUTPUT_DIR/books.json            book index (codes, names, chapter/verse counts)
    OUTPUT_DIR/front_matter.json     title page and the New Testament preface
    OUTPUT_DIR/qa_report.json        every repair and every remaining anomaly

Structure of the source document:
    * Each book starts with a "Heading 1" paragraph (e.g. "STVARANJE").
      "NOVI ZAVJET" is not a book: it is followed by the NT preface.
    * Chapters start with a paragraph "<n>glava/". In Genesis 1-4 (and Num 1)
      the text after the slash holds Ellen G. White chapter references.
    * Verses are paragraphs "<n> text". Genesis 1-4 use "Gene <c>:<v> text"
      followed by inline Ellen G. White references ("/1:1 CT 185 ...").
    * Rows of chapter links ("1 2 3 4 5 ...") are navigation and are dropped.
    * The source is an OCR/PDF conversion, so some verses are split across
      paragraphs, a few verse numbers were lost, and a few verses were merged.
      The resolver below repairs these using the KJV versification (which this
      Textus Receptus based translation follows) and logs every repair.
    * Cases the rules cannot settle are fixed by hand in manual_fixes.json
      (each checked against the KJV verse boundaries) and are logged too.
"""
import json
import re
import sys
import unicodedata
from pathlib import Path

import docx

HERE = Path(__file__).resolve().parent

BOOKS = [
    ("GEN", "Genesis"), ("EXO", "Exodus"), ("LEV", "Leviticus"), ("NUM", "Numbers"),
    ("DEU", "Deuteronomy"), ("JOS", "Joshua"), ("JDG", "Judges"), ("RUT", "Ruth"),
    ("1SA", "1 Samuel"), ("2SA", "2 Samuel"), ("1KI", "1 Kings"), ("2KI", "2 Kings"),
    ("1CH", "1 Chronicles"), ("2CH", "2 Chronicles"), ("EZR", "Ezra"), ("NEH", "Nehemiah"),
    ("EST", "Esther"), ("JOB", "Job"), ("PSA", "Psalms"), ("PRO", "Proverbs"),
    ("ECC", "Ecclesiastes"), ("SNG", "Song of Songs"), ("ISA", "Isaiah"), ("JER", "Jeremiah"),
    ("LAM", "Lamentations"), ("EZK", "Ezekiel"), ("DAN", "Daniel"), ("HOS", "Hosea"),
    ("JOL", "Joel"), ("AMO", "Amos"), ("OBA", "Obadiah"), ("JON", "Jonah"),
    ("MIC", "Micah"), ("NAM", "Nahum"), ("HAB", "Habakkuk"), ("ZEP", "Zephaniah"),
    ("HAG", "Haggai"), ("ZEC", "Zechariah"), ("MAL", "Malachi"), ("MAT", "Matthew"),
    ("MRK", "Mark"), ("LUK", "Luke"), ("JHN", "John"), ("ACT", "Acts"),
    ("ROM", "Romans"), ("1CO", "1 Corinthians"), ("2CO", "2 Corinthians"), ("GAL", "Galatians"),
    ("EPH", "Ephesians"), ("PHP", "Philippians"), ("COL", "Colossians"), ("1TH", "1 Thessalonians"),
    ("2TH", "2 Thessalonians"), ("1TI", "1 Timothy"), ("2TI", "2 Timothy"), ("TIT", "Titus"),
    ("PHM", "Philemon"), ("HEB", "Hebrews"), ("JAS", "James"), ("1PE", "1 Peter"),
    ("2PE", "2 Peter"), ("1JN", "1 John"), ("2JN", "2 John"), ("3JN", "3 John"),
    ("JUD", "Jude"), ("REV", "Revelation"),
]
# Book-name spelling fixes applied to the cleaned Croatian name (source heading kept as name_source).
NAME_FIXES = {"Pjesme nad pesmama": "Pjesme nad pjesmama", "Filibljanima": "Filipljanima"}
NON_BOOK_HEADINGS = {"NOVI ZAVJET"}

KJV = json.loads((HERE / "kjv_versification.json").read_text())
MANUAL = {}
for _fix in json.loads((HERE / "manual_fixes.json").read_text(encoding="utf-8"))["fixes"]:
    _b, _cv = _fix["ref"].split()
    MANUAL.setdefault((_b, int(_cv.split(":")[0])), []).append(_fix)

NAV_RE = re.compile(r"^\s*(?:[^\d\s][^\d]*?\s+)?1\s+2\s+3\s+4\s+5(?:\s+\d+)*\s*$")
CHAPTER_RE = re.compile(r"^(\d+)glava/(.*)$", re.S)
GENE_RE = re.compile(r"^Gene\s+(\d+):(\d+)\s*(.*)$", re.S)
NUM_RE = re.compile(r"^(\d+)\s*(.*)$", re.S)
EGW_SPLIT_RE = re.compile(r"\s*(?:/\s*\d+:\d+|(?<=\s)\d+:\d+(?=\s))")
# A trailing Ellen G. White reference such as "… rekavši: 1:1 PP 374".
EGW_TAIL_RE = re.compile(r"\s/?(\d+:\d+(?:\s*[-,]\s*\d+)*\s+\d*[A-Z][A-Za-z]{0,4}\s+\d.*)$")
UPPER = "A-ZČĆŽŠĐ"
LOWER = "a-zčćžšđ"
VERSE_START_RE = re.compile(rf"^[{UPPER}“‘\"«„(]")
PSALTER_BOOK_RE = re.compile(r"^(Prva|Druga|Treća|Četvrta|Peta) knjiga$")
HEBREW_RE = re.compile("[\u0590-\u05FF]")
# Real hyphenated compounds that happened to break at their hyphen.
KEEP_HYPHEN = {("amo", "tamo"), ("tamo", "amo"), ("gore", "dolje")}


class Log:
    def __init__(self):
        self.repairs = []    # changes made to the text or structure
        self.anomalies = []  # things left as-is that a human may want to check

    def repair(self, kind, ref, detail):
        self.repairs.append({"kind": kind, "ref": ref, "detail": detail})

    def anomaly(self, kind, ref, detail):
        self.anomalies.append({"kind": kind, "ref": ref, "detail": detail})


LOG = Log()


def norm_ws(t):
    t = t.replace("\u00ad", "").replace("\u00a0", " ").replace("\t", " ")
    return re.sub(r"\s+", " ", t).strip()


def clean_text(t, ref):
    """Deterministic clean-ups of OCR/typesetting artefacts. Every change is logged."""
    t = norm_ws(t)
    # Line-break hyphenation left inside a line: "najugojeni- jeg" -> "najugojenijeg".
    def _hy(m):
        if (m.group(1).lower(), m.group(2).lower()) in KEEP_HYPHEN:
            LOG.repair("dehyphenate", ref, m.group(0) + " -> " + m.group(1) + "-" + m.group(2))
            return m.group(1) + "-" + m.group(2)
        LOG.repair("dehyphenate", ref, m.group(0) + " -> " + m.group(1) + m.group(2))
        return m.group(1) + m.group(2)
    t = re.sub(rf"(\w*[{LOWER}])- ([{LOWER}]\w*)", _hy, t)
    # Stray asterisk inside a word: "gmi* že" -> "gmiže".
    def _ast(m):
        LOG.repair("stray_asterisk", ref, m.group(0) + " -> " + m.group(1) + m.group(2))
        return m.group(1) + m.group(2)
    t = re.sub(rf"([{LOWER}])\* ?([{LOWER}])", _ast, t)
    # OCR misread of "je" as "/e": "Bolji /e siromah" -> "Bolji je siromah".
    def _je(m):
        LOG.repair("ocr_slash_e", ref, repr(m.group(0)) + " -> ' je'")
        return " je"
    t = re.sub(r"\s*_?/e(?=[\s,.;:!?’”]|$)", _je, t)
    # ".]" read for "j": "ne ostavlja.] mi dušu" -> "ne ostavljaj mi dušu".
    def _j(m):
        LOG.repair("ocr_bracket_j", ref, repr(m.group(0)) + " -> 'j'")
        return "j"
    t = re.sub(r"\.\](?=\s)", _j, t)
    # The text spells out every number, so a lone "1"/"0" is an OCR misreading of the
    # word "I"/"i" (and) or "O"/"o" (about).
    def _digit_word(m):
        start = m.start() == 0 or re.search(r"[.!?:’”\"]\s*$", t[:m.start()])
        word = {"1": "I", "0": "O"}[m.group(1)]
        word = word if start else word.lower()
        LOG.repair("ocr_digit_word", ref, f"…{t[max(0, m.start() - 15):m.end() + 12]}… : '{m.group(1)}' -> '{word}'")
        return word
    t = re.sub(r"(?<![\w])([10])(?=\s+\w)", _digit_word, t)
    # Stray symbols at the edges of a verse: "# Bolje je …", "… podiže.’ *", "… pravednika. 11".
    edge = re.match(r"^[#*]\s+", t)
    if edge:
        LOG.repair("stray_symbol", ref, repr(edge.group(0)))
        t = t[edge.end():]
    edge = re.search(r"\s+(?:\*|\d+)$", t)
    if edge:
        LOG.repair("stray_symbol", ref, repr(edge.group(0)))
        t = t[:edge.start()]
    return t


def join_lines(prev, nxt, ref):
    """Join a verse with its continuation paragraph."""
    if prev.endswith("-") and re.match(rf"[{LOWER}]", nxt):
        LOG.repair("join_hyphenated_lines", ref, f"…{prev[-15:]} + {nxt[:15]}…")
        return prev[:-1] + nxt
    return prev + " " + nxt


def title_case(heading):
    words = heading.split()
    out, first_alpha = [], True
    for w in words:
        if w[0].isalpha() and first_alpha:
            out.append(w[0] + w[1:].lower())
            first_alpha = False
        else:
            out.append(w.lower())
    name = " ".join(out)
    return NAME_FIXES.get(name, name)


def read_paragraphs(path):
    d = docx.Document(path)
    return [(p.style.name, p.text) for p in d.paragraphs]


def segment(paras):
    """Split the document into front matter and books -> chapters -> raw items."""
    front = {"title_lines": [], "nt_preface": []}
    books = []
    book = None
    chapter = None
    mode = "title"
    for idx, (style, raw) in enumerate(paras):
        text = norm_ws(raw)
        if style == "Heading 1":
            if text in NON_BOOK_HEADINGS:
                mode, book, chapter = "nt_preface", None, None
                continue
            mode = "book"
            book = {"heading": text, "chapters": [], "pre_chapter": []}
            books.append(book)
            chapter = None
            continue
        if not text:
            continue
        if mode == "title":
            front["title_lines"].append(text)
            continue
        if mode == "nt_preface":
            front["nt_preface"].append(text)
            continue
        if NAV_RE.match(text):
            continue
        m = CHAPTER_RE.match(text)
        if m:
            chapter = {"printed": int(m.group(1)), "egw_refs": norm_ws(m.group(2)) or None,
                       "items": [], "para": idx}
            book["chapters"].append(chapter)
            continue
        if chapter is None:
            book["pre_chapter"].append((idx, text))
            continue
        m = GENE_RE.match(text)
        if m:
            c, v, rest = int(m.group(1)), int(m.group(2)), m.group(3)
            if c != chapter["printed"]:
                LOG.anomaly("gene_chapter_mismatch", f"para {idx}", text[:80])
            sm = EGW_SPLIT_RE.search(rest)
            refs = None
            if sm:
                refs = norm_ws(rest[sm.start():]).lstrip("/ ").strip()
                rest = rest[:sm.start()]
            chapter["items"].append({"kind": "num", "n": v, "text": rest, "egw": refs,
                                     "raw": text, "para": idx})
            continue
        m = NUM_RE.match(text)
        if m:
            rest, refs = m.group(2), None
            em = EGW_TAIL_RE.search(rest)
            if em:
                refs, rest = norm_ws(em.group(1)), rest[:em.start()]
            chapter["items"].append({"kind": "num", "n": int(m.group(1)), "text": rest,
                                     "egw": refs, "raw": text, "para": idx})
        else:
            chapter["items"].append({"kind": "free", "text": text, "raw": text, "para": idx})
    return front, books


def split_missing_chapters(code, chapters):
    """Detect a verse-number reset to 1 inside a chapter (lost chapter marker) and split there."""
    out = []
    for ch in chapters:
        items = ch["items"]
        start = 0
        last = 0
        for i, it in enumerate(items):
            if it["kind"] != "num":
                continue
            if it["n"] == 1 and last >= 2:
                nxt = next((x["n"] for x in items[i + 1:] if x["kind"] == "num"), None)
                if nxt == 2:
                    out.append(dict(ch, items=items[start:i]))
                    LOG.repair("missing_chapter_marker", f"{code} para {it['para']}",
                               "verse numbering restarts at 1 without a chapter marker; new chapter started")
                    ch = dict(ch, printed=None, egw_refs=None, para=it["para"])
                    start = i
                    last = 1
                    continue
            if it["n"] > last:
                last = it["n"]
        out.append(dict(ch, items=items[start:]))
    return out


def number_variants(k):
    """The verse number as printed, plus common OCR misreadings (1->l, 0->o/°)."""
    s = str(k)
    out = {s}
    for a, alts in (("1", "l"), ("0", "o°")):
        for v in list(out):
            for alt in alts:
                out.add(v.replace(a, alt))
    return sorted(out, key=lambda v: (v != s, v))


def find_embedded(text, k):
    """Find verse number k embedded inside another verse's text.

    Returns (start, end, add_I) where text[:start] stays with the host verse, text[end:] starts
    verse k, and add_I means the OCR glued the word "I" to the number as a trailing "1".
    """
    P = r"[.,;:!?”’\"»)]"
    for v in number_variants(k):
        num = re.escape(v)
        pats = [
            # "išla.13 Što", "sluge.181 vapit", "šezdeset;lo djece": punctuation glued to the number
            (rf"(?<={P}){num}(1?)\s+(?=[{UPPER}{LOWER}“‘\"«(”])", True),
            # "meso.’ 3 ”I govorahu", "Sotonu? \24 I ako": punctuation, space, number, capital
            (rf"(?<={P})\s[\\*|]?\s?{num}(1?)\s+(?=[{UPPER}{LOWER}“‘\"«(”])", False),
            # "…‘Mač Gospodinov!” 211 stajahu": punctuation, space, number+I, lowercase
            (rf"(?<={P})\s{num}(1)\s+(?=[{LOWER}])", False),
            # "iz daleke zemlje 42 (jer": a parenthesis after the number
            (rf"\s{num}()\s+(?=\()", False),
        ]
        for pat, _ in pats:
            m = re.search(pat, text)
            if m:
                return m.start(), m.end(), bool(m.group(1))
    return None


def apply_manual_fixes(code, cnum, verses):
    """Apply the hand-checked fixes from manual_fixes.json to one chapter (in file order)."""
    for fix in MANUAL.get((code, cnum), []):
        v = int(fix["ref"].split(":")[1])
        hosts = [x for x in verses if x["n"] == v]
        if len(hosts) != 1:
            sys.exit(f"manual fix {fix} : verse {v} not found exactly once")
        host = hosts[0]
        host["text"] = norm_ws(host["text"])
        have = {x["n"] for x in verses}
        if fix["op"] == "split":
            needle = fix.get("remove", "") + fix["at"]
            if host["text"].count(needle) != 1:
                sys.exit(f"manual fix {fix}: '{needle}' not found exactly once in: {host['text']}")
            if fix["new"] in have:
                sys.exit(f"manual fix {fix}: verse {fix['new']} already exists")
            idx = host["text"].index(needle)
            new_text = host["text"][idx + len(fix.get("remove", "")):]
            host["text"] = host["text"][:idx].rstrip()
            verses.append({"n": fix["new"], "text": new_text, "egw": None, "heading": None})
            verses.sort(key=lambda x: x["n"])
        elif fix["op"] == "renumber":
            if fix["to"] in have:
                sys.exit(f"manual fix {fix}: verse {fix['to']} already exists")
            host["n"] = fix["to"]
            verses.sort(key=lambda x: x["n"])
        elif fix["op"] == "replace":
            if host["text"].count(fix["from"]) != 1:
                sys.exit(f"manual fix {fix}: '{fix['from']}' not found exactly once in: {host['text']}")
            host["text"] = host["text"].replace(fix["from"], fix["to"])
        elif fix["op"] == "move_to_previous":
            prev = [x for x in verses if x["n"] == v - 1]
            if len(prev) != 1 or not host["text"].startswith(fix["text"]):
                sys.exit(f"manual fix {fix}: cannot move text: {host['text'][:60]}")
            prev[0]["text"] = norm_ws(prev[0]["text"]) + fix.get("join", " ") + fix["text"]
            rest = host["text"][len(fix["text"]):].lstrip()
            host["text"] = rest[len(fix.get("remove", "")):] if rest.startswith(fix.get("remove", "")) else rest
        elif fix["op"] == "move_to_title":
            if not host["text"].startswith(fix["text"]) or 0 in have:
                sys.exit(f"manual fix {fix}: cannot move title: {host['text'][:60]}")
            host["text"] = host["text"][len(fix["text"]):].lstrip()
            verses.insert(0, {"n": 0, "text": fix["text"], "egw": None, "heading": None})
        elif fix["op"] == "fix_start":
            if not host["text"].startswith(fix["from"]):
                sys.exit(f"manual fix {fix}: text does not start with '{fix['from']}': {host['text'][:40]}")
            host["text"] = fix["to"] + host["text"][len(fix["from"]):]
            host["initial_fixed"] = True
        else:
            sys.exit(f"unknown manual fix op {fix}")
        LOG.repair("manual_" + fix["op"], fix["ref"], fix["note"])
        if fix.get("flag"):
            LOG.anomaly(fix["flag"], f"{code} {cnum}:{fix.get('new', v)}", fix["note"])
    return verses


def chapter_text(ch):
    return " ".join(it["raw"] for it in ch["items"])


def number_chapters(code, chapters):
    """Give each chapter its number. Printed markers are trusted; gaps and duplicates are handled.

    Returns a list of (number, chapter) and the list of chapter numbers absent from the source.
    """
    import difflib
    out = []
    missing = []
    prev = 0
    for ch in chapters:
        printed = ch.get("printed")
        num = printed if printed is not None else prev + 1
        if out and num == prev:
            ratio = difflib.SequenceMatcher(None, chapter_text(out[-1][1]), chapter_text(ch)).quick_ratio()
            if ratio > 0.9:
                LOG.repair("duplicate_chapter_removed", f"{code} {num}",
                           f"chapter {num} appears twice in the source (similarity {ratio:.2f}); second copy dropped")
                continue
            LOG.anomaly("chapter_number_repeated", f"{code} {num}",
                        f"marker {num} repeated with different text; numbered {prev + 1}")
            num = prev + 1
        elif num > prev + 1:
            gap = list(range(prev + 1, num))
            missing.extend(gap)
            LOG.anomaly("missing_chapter", f"{code} {', '.join(map(str, gap))}",
                        f"chapter(s) {gap} are not in the source document (marker jumps from {prev} to {num})")
        elif num < prev:
            LOG.anomaly("chapter_out_of_order", f"{code} {num}", f"marker {num} after chapter {prev}")
        out.append((num, ch))
        prev = num
    return out, missing


def resolve_chapter(code, cnum, ch, expected):
    """Turn raw items into an ordered list of verses (dicts) for one chapter."""
    items = [dict(it) for it in ch["items"]]
    ref0 = f"{code} {cnum}"
    pre = {"superscription": [], "heading": None}

    # --- 1. choose which numbered paragraphs are real verse starts ---------------
    nums = [i for i, it in enumerate(items) if it["kind"] == "num"]
    last = 0
    for k, i in enumerate(nums):
        n = items[i]["n"]
        nxt = items[nums[k + 1]]["n"] if k + 1 < len(nums) else None
        if n == last + 1:
            last = n
            continue
        if n > last + 1 and (nxt is None or nxt > n) and (expected is None or n <= expected):
            last = n
            continue
        # OCR-garbled verse number for the next expected verse kv?
        kv = last + 1
        s = re.match(r"\d+", items[i]["raw"]).group(0)
        after = items[i]["raw"][len(s):]
        fits_next = (nxt is None and (expected is None or kv <= expected)) or (nxt is not None and nxt > kv)
        gap_fit = (nxt == kv + 1) or (nxt is None and expected == kv)
        fixed = None
        if fits_next and s == f"{kv}1" and re.match(rf"[\s,]", after):
            fixed = "I" + after          # "141, doista" -> verse 14 "I, doista"
        elif gap_fit or (fits_next and str(kv).endswith(s)):
            fixed = after                # "3° Kada", "0 No", "100 Od" sitting in a one-verse gap
            if str(kv) == s + "1" and re.match(r"\s*I\s", fixed):
                fixed = re.sub(r"^\s*I\s", "", fixed)  # "3 I Svećenik" = "31 Svećenik"
            fixed = re.sub(r"^[\s°*\\|,.:;_]+", "", fixed)
        if fixed is not None:
            LOG.repair("garbled_verse_number", f"{code} {cnum}:{kv}",
                       f"paragraph '{items[i]['raw'][:40]}…' read as verse {kv}")
            items[i] = dict(items[i], n=kv, text=fixed)
            last = kv
            continue
        # Not a plausible verse number here: keep the paragraph as text.
        LOG.repair("number_kept_as_text", f"{ref0}:{last}",
                    f"paragraph starting with '{n}' kept as continuation: {items[i]['raw'][:70]}")
        items[i] = {"kind": "free", "text": items[i]["raw"], "raw": items[i]["raw"], "para": items[i]["para"]}

    # --- 2. psalm superscriptions / headings before the first verse --------------
    verses = []  # list of dicts: n, text, egw, heading
    pending_heading = None
    i = 0
    if code == "PSA":
        while i < len(items) and items[i]["kind"] == "free":
            t = items[i]["text"]
            if HEBREW_RE.search(t):
                break  # Ps 119 acrostic letter: handled below as the heading of verse 1
            if PSALTER_BOOK_RE.match(t):
                pre["heading"] = t
            else:
                pre["superscription"].append(t)
            i += 1

    # --- 3. walk the chapter, filling verse gaps from unnumbered paragraphs ------
    def next_anchor(j):
        for x in range(j, len(items)):
            if items[x]["kind"] == "num":
                return x
        return None

    cur = None
    while i < len(items):
        it = items[i]
        if it["kind"] == "num":
            cur = {"n": it["n"], "text": it["text"], "egw": it.get("egw"), "heading": pending_heading}
            pending_heading = None
            verses.append(cur)
            i += 1
            continue
        # A run of free paragraphs until the next numbered verse.
        j = next_anchor(i)
        run = items[i:j] if j is not None else items[i:]
        prev_n = cur["n"] if cur else 0
        nb = items[j]["n"] if j is not None else (expected + 1 if expected else prev_n + 1)
        missing = max(0, nb - prev_n - 1)
        # Psalm 119 acrostic letter headings.
        texts = []
        for r in run:
            if code == "PSA" and HEBREW_RE.search(r["text"]):
                letter = "".join(ch_ for ch_ in r["text"] if not unicodedata.combining(ch_))
                texts.append(("heading", norm_ws(letter)))
            else:
                texts.append(("text", r["text"]))
        cand = [x for x, (kind, t) in enumerate(texts) if kind == "text" and VERSE_START_RE.match(t)]
        # A free line right after a verse is a continuation unless that verse ended a sentence.
        if missing and len(cand) > missing:
            def ends_sentence(x):
                prev_t = None
                for y in range(x - 1, -1, -1):
                    if texts[y][0] == "text":
                        prev_t = texts[y][1]
                        break
                if prev_t is None:
                    prev_t = cur["text"] if cur else ""
                return bool(re.search(r"[.!?:;”’\"»]\s*$", prev_t))
            ranked = sorted(cand, key=lambda x: (not ends_sentence(x), x))[:missing]
            LOG.anomaly("ambiguous_verse_start", f"{ref0}:{prev_n + 1}",
                        f"{len(cand)} candidate lines for {missing} missing verse(s); picked by punctuation")
            cand = sorted(ranked)
        text_lines = [x for x, (kind, _) in enumerate(texts) if kind == "text"]
        combined = norm_ws(" ".join(([cur["text"]] if cur else []) + [t for kind, t in texts if kind == "text"]))
        if missing and cur is not None and find_embedded(combined, prev_n + 1):
            # The missing verse is printed inside the previous paragraph ("… Izraela. 8 I reče …"):
            # the free lines are its continuation; step 4 splits it out.
            cand = []
        elif missing and len(cand) < missing and len(text_lines) == missing:
            # Every unnumbered line in the gap is a verse (some start lowercase mid-sentence).
            cand = text_lines
        starts = set(cand[:missing]) if missing else set()
        assigned = 0
        for x, (kind, t) in enumerate(texts):
            if kind == "heading":
                pending_heading = t
                continue
            if x in starts:
                n_new = prev_n + 1 + assigned
                assigned += 1
                junk = re.match(r"^[*\\|,.:;_°]+\s*(?:\d+°?\s+)?", t)
                if junk:
                    t = t[junk.end():]
                cur = {"n": n_new, "text": t, "egw": None, "heading": pending_heading}
                pending_heading = None
                verses.append(cur)
                LOG.repair("restored_verse_number", f"{code} {cnum}:{n_new}",
                           f"unnumbered paragraph taken as verse {n_new}: {t[:60]}")
            elif cur is None:
                LOG.anomaly("text_before_first_verse", ref0, t[:80])
                cur = {"n": 0, "text": t, "egw": None, "heading": None}
                verses.append(cur)
            else:
                cur["text"] = join_lines(norm_ws(cur["text"]), t, f"{code} {cnum}:{cur['n']}")
        i = j if j is not None else len(items)

    # --- 4. split verses that were merged into one paragraph ("išla.13 Što ...") --
    verses.sort(key=lambda v: v["n"])
    have = {v["n"] for v in verses}
    top = max(expected or 0, max(have) if have else 0)
    for k in range(1, top + 1):
        if k in have or (k - 1) not in have:
            continue
        host = next(v for v in verses if v["n"] == k - 1)
        m = find_embedded(host["text"], k)
        if m:
            start, end, add_i = m
            tail = ("I " if add_i else "") + host["text"][end:]
            host["text"] = host["text"][:start]
            verses.append({"n": k, "text": tail, "egw": None, "heading": None})
            have.add(k)
            verses.sort(key=lambda v: v["n"])
            LOG.repair("split_merged_verse", f"{code} {cnum}:{k}",
                       f"verse {k} was embedded in verse {k - 1}: …{host['text'][-25:]} | {k} {tail[:30]}…")

    return pre, verses


REPAIR_LABELS = {
    "split_merged_verse": "Verse printed inside the previous verse's paragraph, split out",
    "restored_verse_number": "Unnumbered paragraph identified as a missing verse",
    "garbled_verse_number": "OCR-garbled verse number read as the expected verse (e.g. '141' = 14 + 'I')",
    "dehyphenate": "Line-break hyphen removed inside a line ('najugojeni- jeg' -> 'najugojenijeg')",
    "join_hyphenated_lines": "Verse continued on the next paragraph after a hyphen",
    "ocr_slash_e": "OCR '/e' read as 'je'",
    "ocr_bracket_j": "OCR '.]' read as 'j'",
    "ocr_digit_word": "Lone '1'/'0' read as the word 'I'/'i' or 'O'/'o'",
    "stray_asterisk": "Stray '*' inside a word removed",
    "number_kept_as_text": "Paragraph starting with an out-of-sequence number kept as text (resolved later)",
    "stray_symbol": "Stray symbol at the start or end of a verse removed",
    "duplicate_chapter_removed": "Chapter printed twice in the source, second copy dropped",
    "manual_split": "Hand fix: verse split at the KJV verse boundary",
    "manual_renumber": "Hand fix: verse renumbered",
    "manual_replace": "Hand fix: OCR word corrected",
    "manual_fix_start": "Hand fix: chapter-initial drop-cap letter restored",
    "manual_move_to_title": "Hand fix: psalm title moved out of verse 1",
    "manual_move_to_previous": "Hand fix: words moved to the previous verse",
}


def markdown_report(report, index):
    from collections import Counter, defaultdict
    t = report["totals"]
    lines = ["# Conversion QA report", "",
             f"- Books: {t['books']}",
             f"- Chapters: {t['chapters']} (KJV: 1,189)",
             f"- Verses: {t['verses']:,} (KJV: {t['verses_kjv']:,})",
             f"- Psalm titles (verse 0): {t['superscriptions']}", "",
             "## Gaps and anomalies left in the data", ""]
    for a in report["anomalies"]:
        lines.append(f"- **{a['kind']}** — {a['ref']}: {a['detail']}")
    lines += ["", "## Repairs by type", "", "| Repair | Count |", "|---|---|"]
    for kind, n in Counter(r["kind"] for r in report["repairs"]).most_common():
        lines.append(f"| {REPAIR_LABELS.get(kind, kind)} | {n} |")
    lines += ["", "## All repairs", "",
              "Every change made to the source text or structure, grouped by type.", ""]
    groups = defaultdict(list)
    for r in report["repairs"]:
        groups[r["kind"]].append(r)
    for kind, items in groups.items():
        lines += [f"### {REPAIR_LABELS.get(kind, kind)} ({len(items)})", ""]
        for r in items:
            lines.append(f"- {r['ref']}: {r['detail']}")
        lines.append("")
    return "\n".join(lines) + "\n"


def main(src, outdir):
    paras = read_paragraphs(src)
    front, books = segment(paras)
    if len(books) != 66:
        sys.exit(f"expected 66 books, found {len(books)}: {[b['heading'] for b in books]}")

    outdir = Path(outdir)
    (outdir / "books").mkdir(parents=True, exist_ok=True)
    index = []
    all_lines = []
    for bnum, (book, (code, name_en)) in enumerate(zip(books, BOOKS), start=1):
        name = title_case(book["heading"])
        testament = "OT" if bnum <= 39 else "NT"
        for idx, t in book["pre_chapter"]:
            LOG.anomaly("text_before_first_chapter", code, t[:80])
        chapters, missing_chapters = number_chapters(code, split_missing_chapters(code, book["chapters"]))
        kjv = KJV[code]
        if len(chapters) + len(missing_chapters) != len(kjv):
            LOG.anomaly("chapter_count", code, f"{len(chapters)} chapters (KJV {len(kjv)})")
        records = []
        chapter_refs = {}
        verse_count = 0
        for cnum, ch in chapters:
            if ch.get("egw_refs"):
                chapter_refs[str(cnum)] = ch["egw_refs"]
            expected = kjv[cnum - 1] if cnum <= len(kjv) else None
            pre, verses = resolve_chapter(code, cnum, ch, expected)
            if pre["superscription"] or pre["heading"]:
                # Psalm titles are kept as verse 0 (KJV versification does not number them).
                verses.insert(0, {"n": 0, "text": " ".join(pre["superscription"]), "egw": None,
                                  "heading": pre["heading"]})
            verses = apply_manual_fixes(code, cnum, verses)
            ref = f"{code}.{cnum}"
            for v in [v for v in verses if v["n"] == 0]:
                rec = {"id": f"{ref}.0", "book": code, "book_num": bnum, "book_name": name,
                       "testament": testament, "chapter": cnum, "verse": 0, "type": "superscription",
                       "text": clean_text(v["text"], f"{code} {cnum}:0")}
                if v.get("heading"):
                    rec["heading"] = v["heading"]
                records.append(rec)
            verses = [v for v in verses if v["n"] != 0]
            nums = [v["n"] for v in verses]
            if expected is not None:
                miss = sorted(set(range(1, expected + 1)) - set(nums))
                extra = sorted(set(nums) - set(range(1, expected + 1)))
                if miss:
                    LOG.anomaly("missing_verses", f"{code} {cnum}", f"missing {miss} (KJV has {expected})")
                if extra:
                    note = (" — the source splits KJV 3 John 14 into 14-15, as many Greek-based editions do"
                            if code == "3JN" else "")
                    LOG.anomaly("extra_verses", f"{code} {cnum}", f"extra {extra} (KJV has {expected}){note}")
            dups = sorted({n for n in nums if nums.count(n) > 1})
            if dups:
                LOG.anomaly("duplicate_verses", f"{code} {cnum}", f"duplicated {dups}")
            for v in verses:
                vref = f"{code} {cnum}:{v['n']}"
                text = clean_text(v["text"], vref)
                if not text:
                    LOG.anomaly("empty_verse", vref, "")
                if v["n"] == 1 and re.match(rf"[{LOWER}]", text):
                    LOG.anomaly("lost_initial_letter", vref,
                                f"first verse starts lowercase (drop-cap letter missing in source): {text[:40]}")
                rec = {"id": f"{ref}.{v['n']}", "book": code, "book_num": bnum, "book_name": name,
                       "testament": testament, "chapter": cnum, "verse": v["n"], "type": "verse",
                       "text": text}
                if v.get("heading"):
                    rec["heading"] = v["heading"]
                if v.get("egw"):
                    rec["egw_refs"] = v["egw"]
                records.append(rec)
                verse_count += 1
        fname = f"{bnum:02d}_{code}.jsonl"
        with open(outdir / "books" / fname, "w", encoding="utf-8") as f:
            for r in records:
                f.write(json.dumps(r, ensure_ascii=False) + "\n")
        all_lines.extend(records)
        entry = {"book_num": bnum, "code": code, "name": name, "name_source": book["heading"],
                 "name_en": name_en, "testament": testament, "chapters": len(chapters),
                 "verses": verse_count, "verses_kjv": sum(kjv), "file": f"books/{fname}"}
        if missing_chapters:
            entry["missing_chapters"] = missing_chapters
        if chapter_refs:
            entry["chapter_egw_refs"] = chapter_refs
        index.append(entry)

    with open(outdir / "bible.jsonl", "w", encoding="utf-8") as f:
        for r in all_lines:
            f.write(json.dumps(r, ensure_ascii=False) + "\n")
    (outdir / "books.json").write_text(json.dumps(index, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    (outdir / "front_matter.json").write_text(json.dumps(front, ensure_ascii=False, indent=2) + "\n",
                                               encoding="utf-8")
    report = {
        "totals": {
            "books": len(index),
            "chapters": sum(b["chapters"] for b in index),
            "verses": sum(b["verses"] for b in index),
            "verses_kjv": sum(b["verses_kjv"] for b in index),
            "superscriptions": sum(1 for r in all_lines if r["type"] == "superscription"),
        },
        "repairs": LOG.repairs,
        "anomalies": LOG.anomalies,
    }
    (outdir / "qa_report.json").write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n",
                                            encoding="utf-8")
    (outdir / "qa_report.md").write_text(markdown_report(report, index), encoding="utf-8")
    print(json.dumps(report["totals"], ensure_ascii=False))
    from collections import Counter
    print("repairs:", dict(Counter(r["kind"] for r in LOG.repairs)))
    print("anomalies:", dict(Counter(a["kind"] for a in LOG.anomalies)))


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
