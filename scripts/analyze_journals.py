#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
سكربت إحصاء الأسماء الفريدة في data/raw_mentions.jsonl وحساب التشابه اللفظي بينها
تمهيدًا لبناء خريطة التوحيد data/canonical_map.json.
"""

import json
import re
from collections import Counter, defaultdict
from difflib import SequenceMatcher
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
RAW_PATH = ROOT / "data" / "raw_mentions.jsonl"

AR_DIACRITICS_RE = re.compile(r"[\u0610-\u061A\u064B-\u065F\u0670\u06D6-\u06ED\u0640]")
PREFIX_RE = re.compile(r"^(مجلة|صحيفة|جريدة|نشرة|حوليات|حولية|دورية|الصحيفة|المجلة|النشرة|الحوليات)\s+")
PARENS_RE = re.compile(r"\s*\([^)]*\)\s*")


def norm_ar(s: str) -> str:
    s = AR_DIACRITICS_RE.sub("", s or "")
    s = s.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    s = s.replace("ى", "ي").replace("ة", "ه")
    s = re.sub(r"[^\w\s\u0600-\u06FF]", " ", s)
    s = re.sub(r"\s+", " ", s).strip().casefold()
    return s


def core_ar(s: str) -> str:
    s = PARENS_RE.sub(" ", s or "")
    s = norm_ar(s)
    s = PREFIX_RE.sub("", s).strip()
    if s.startswith("ال"):
        s_no_al = s[2:]
        if len(s_no_al) >= 4:
            return s_no_al
    return s


def extract_latin(s: str) -> str:
    parts = re.findall(r"[A-Za-zÀ-ÖØ-öø-ÿ][A-Za-zÀ-ÖØ-öø-ÿ0-9\s.,'’&:/-]{1,}", s or "")
    cleaned = [re.sub(r"\s+", " ", p).strip(" .,;:-()[]") for p in parts]
    cleaned = [c for c in cleaned if len(c) >= 2]
    return " | ".join(cleaned)


def main():
    rows = [json.loads(l) for l in RAW_PATH.open("r", encoding="utf-8") if l.strip()]
    ar_counts = Counter()
    aw_counts = Counter()
    ar_to_aw = defaultdict(Counter)
    ar_to_cl = defaultdict(Counter)
    ar_to_latin = defaultdict(Counter)

    for r in rows:
        ar = str(r.get("journal_name_ar", "")).strip()
        aw = str(r.get("journal_name_as_written", "")).strip()
        cl = str(r.get("country_or_language", "")).strip()
        ar_counts[ar] += 1
        aw_counts[aw] += 1
        ar_to_aw[ar][aw] += 1
        ar_to_cl[ar][cl] += 1
        lat = extract_latin(aw) or extract_latin(ar)
        if lat:
            ar_to_latin[ar][lat] += 1

    print(f"Total mentions: {len(rows)}")
    print(f"Unique journal_name_ar: {len(ar_counts)}")
    print(f"Unique journal_name_as_written: {len(aw_counts)}")

    # Group by core_ar
    core_groups = defaultdict(list)
    for ar, cnt in ar_counts.items():
        c = core_ar(ar)
        core_groups[c].append((ar, cnt))

    multi_core = [(c, items) for c, items in core_groups.items() if len(items) > 1]
    multi_core.sort(key=lambda x: -sum(i[1] for i in x[1]))

    print(f"\nCore-normalized groups with >1 variant: {len(multi_core)}")
    for c, items in multi_core[:80]:
        tot = sum(i[1] for i in items)
        items_str = " || ".join(f"{a}({n})" for a, n in sorted(items, key=lambda z: -z[1]))
        print(f"  [{tot:3d}] {c} => {items_str}")

    # Find high-similarity pairs among distinct core_ar (for items with total >= 2 or top 400)
    top_ars = [ar for ar, _ in ar_counts.most_common(450)]
    sim_pairs = []
    for i in range(len(top_ars)):
        a = top_ars[i]
        ca = core_ar(a)
        for j in range(i + 1, len(top_ars)):
            b = top_ars[j]
            cb = core_ar(b)
            if ca == cb:
                continue
            if abs(len(ca) - len(cb)) > 12:
                continue
            ratio = SequenceMatcher(None, ca, cb).ratio()
            if ratio >= 0.78:
                sim_pairs.append((ratio, a, ar_counts[a], b, ar_counts[b]))

    sim_pairs.sort(key=lambda x: (-x[0], -(x[2] + x[4])))
    print(f"\nHigh-similarity pairs (>=0.78 among top 450): {len(sim_pairs)}")
    for ratio, a, na, b, nb in sim_pairs[:100]:
        print(f"  {ratio:.2f} | {a}({na})  <-->  {b}({nb})")


if __name__ == "__main__":
    main()
