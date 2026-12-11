#!/usr/bin/env python3
"""Check the JSONL data: structure, versification, and (optionally) verse lengths against the KJV.

Usage:
    python3 scripts/validate.py data

The length check needs `pip install pythonbible pythonbible-kjv`; without it only the
structural checks run. A verse whose length is far from its KJV counterpart usually means
a verse boundary in the wrong place.
"""
import glob
import json
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent


def main(data):
    data = Path(data)
    kjv_counts = json.loads((HERE / "kjv_versification.json").read_text())
    recs = [json.loads(line) for line in open(data / "bible.jsonl", encoding="utf-8")]
    problems = []

    ids = [r["id"] for r in recs]
    if len(ids) != len(set(ids)):
        problems.append("duplicate ids")
    order = [(r["book_num"], r["chapter"], r["verse"]) for r in recs]
    if order != sorted(order):
        problems.append("records are not in canonical order")
    joined = []
    for f in sorted(glob.glob(str(data / "books" / "*.jsonl"))):
        joined += open(f, encoding="utf-8").read().splitlines()
    if joined != open(data / "bible.jsonl", encoding="utf-8").read().splitlines():
        problems.append("books/*.jsonl do not add up to bible.jsonl")
    for r in recs:
        if not r["text"] or r["text"] != r["text"].strip():
            problems.append(f"{r['id']}: empty or untrimmed text")
        if re.search(r"\d", r["text"]):
            problems.append(f"{r['id']}: digit in text (the translation spells numbers out)")

    have = {}
    for r in recs:
        if r["type"] == "verse":
            have.setdefault((r["book"], r["chapter"]), set()).add(r["verse"])
    known_gaps = {("JOB", 22)}
    for code, chapters in kjv_counts.items():
        for c, n in enumerate(chapters, start=1):
            got = have.get((code, c), set())
            if (code, c) in known_gaps and not got:
                continue
            missing = sorted(set(range(1, n + 1)) - got)
            extra = sorted(got - set(range(1, n + 1)))
            if missing:
                problems.append(f"{code} {c}: missing verses {missing}")
            if extra and not (code == "3JN" and extra == [15]):
                problems.append(f"{code} {c}: extra verses {extra}")

    try:
        import pythonbible as pb
        books = dict(zip(kjv_counts.keys(), list(pb.Book)[:66]))
        outliers = []
        for r in recs:
            if r["type"] != "verse":
                continue
            try:
                k = pb.get_verse_text(pb.get_verse_id(books[r["book"]], r["chapter"], r["verse"]),
                                      version=pb.Version.KING_JAMES)
            except Exception:
                continue
            ratio = len(r["text"]) / max(1, len(re.sub(r"[\[\]]", "", k)))
            if ratio < 0.4 or ratio > 2.0:
                outliers.append(f"{r['id']} ratio {ratio:.2f}: {r['text'][:70]}")
        print(f"length check: {len(outliers)} verses outside 0.4-2.0x the KJV length")
        for o in outliers:
            print("  ", o)
    except ImportError:
        print("length check skipped (pip install pythonbible pythonbible-kjv)")

    print(f"{len(recs)} records checked")
    if problems:
        print("PROBLEMS:")
        for p in problems:
            print("  ", p)
        sys.exit(1)
    print("structure OK")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "data")
