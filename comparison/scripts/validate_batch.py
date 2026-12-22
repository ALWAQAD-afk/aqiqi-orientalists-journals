#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Validate comparison batch JSONL files against Badawi and Aqiqi sources."""

import argparse
import json
import re
import sys
from collections import Counter
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent.parent
DEFAULT_BADAWI = REPO_ROOT / "data" / "mawsuah_entries.jsonl"
DEFAULT_AQIQI = REPO_ROOT / "data" / "aqiqi_pages.jsonl"

REQUIRED_TOP_KEYS = {
    "entity_id",
    "arabic_name",
    "latin_name",
    "dates",
    "match_status",
    "sources",
    "discrepancies",
    "badawi_unique",
    "aqiqi_unique",
    "stance_comparison",
    "specialist_notes",
}

REQUIRED_DISC_KEYS = {
    "type",
    "field",
    "badawi_quote",
    "aqiqi_quote",
    "assessment",
    "pdf_verified",
}

VALID_MATCH_STATUS = {"both", "badawi_only", "aqiqi_only"}
VALID_DISC_TYPES = {"date", "title", "role", "fact", "orthography", "framing"}
FOOTER_RE = re.compile(r"الجزء:\s*\d+\s*-\s*الصفحة:\s*\d+")


def norm_ws(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip()


def load_badawi(path: Path) -> dict[str, dict]:
    records = {}
    with path.open("r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            rec = json.loads(line)
            records[rec["id"]] = rec
    return records


def load_aqiqi(path: Path) -> dict[tuple[int, int], dict]:
    pages = {}
    with path.open("r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            rec = json.loads(line)
            pages[(int(rec["volume"]), int(rec["page"]))] = rec
    return pages


def is_nonempty_str(val) -> bool:
    return isinstance(val, str) and bool(val.strip())


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Validate comparison batch JSONL schema and verbatim quotes."
    )
    parser.add_argument("jsonl_path", type=Path, help="Path to comparison JSONL file")
    parser.add_argument("--expected-count", type=int, default=None)
    parser.add_argument("--start-idx", type=int, default=None)
    parser.add_argument("--end-idx", type=int, default=None)
    parser.add_argument("--badawi", type=Path, default=DEFAULT_BADAWI)
    parser.add_argument("--aqiqi", type=Path, default=DEFAULT_AQIQI)
    parser.add_argument(
        "--addendum",
        action="store_true",
        help="Validate rescued bleed-over sub-entries (allow duplicate parent badawi id and subset word_count).",
    )
    parser.add_argument(
        "--skip-idx",
        type=int,
        action="append",
        default=[],
        help="Indices to exclude from expected sequential range (e.g. 222).",
    )
    args = parser.parse_args()

    errors: list[str] = []
    warnings: list[str] = []

    if not args.jsonl_path.exists():
        print(f"ERROR: file not found: {args.jsonl_path}")
        return 1

    badawi_db = load_badawi(args.badawi)
    aqiqi_db = load_aqiqi(args.aqiqi)

    raw_lines = args.jsonl_path.read_text(encoding="utf-8").splitlines()
    entries: list[tuple[int, dict]] = []
    for lineno, line in enumerate(raw_lines, start=1):
        if not line.strip():
            continue
        try:
            obj = json.loads(line)
        except json.JSONDecodeError as exc:
            errors.append(f"Line {lineno}: invalid JSON: {exc}")
            continue
        if not isinstance(obj, dict):
            errors.append(f"Line {lineno}: JSON root must be an object")
            continue
        entries.append((lineno, obj))

    if args.expected_count is not None and len(entries) != args.expected_count:
        errors.append(
            f"Entry count mismatch: got {len(entries)}, expected {args.expected_count}"
        )

    expected_indices = None
    if args.start_idx is not None and args.end_idx is not None:
        skip_set = set(args.skip_idx or [])
        expected_indices = [
            i for i in range(args.start_idx, args.end_idx + 1) if i not in skip_set
        ]
        if len(entries) != len(expected_indices):
            errors.append(
                f"Range count mismatch: got {len(entries)}, expected {len(expected_indices)} ({args.start_idx}..{args.end_idx}, skip={sorted(skip_set)})"
            )

    match_counts: Counter[str] = Counter()
    disc_type_counts: Counter[str] = Counter()
    total_discs = 0
    total_badawi_unique = 0
    total_aqiqi_unique = 0
    total_quotes_checked = 0
    total_quotes_passed = 0
    seen_entity_ids: set[str] = set()
    seen_badawi_ids: set[str] = set()

    for pos, (lineno, rec) in enumerate(entries):
        prefix = f"Line {lineno} ({rec.get('entity_id', '?')})"

        keys = set(rec.keys())
        missing = REQUIRED_TOP_KEYS - keys
        extra = keys - REQUIRED_TOP_KEYS
        if missing:
            errors.append(f"{prefix}: missing top-level keys: {sorted(missing)}")
        if extra:
            errors.append(f"{prefix}: unexpected top-level keys: {sorted(extra)}")

        eid = rec.get("entity_id")
        if not is_nonempty_str(eid):
            errors.append(f"{prefix}: entity_id must be a non-empty string")
        elif eid in seen_entity_ids:
            errors.append(f"{prefix}: duplicate entity_id {eid}")
        else:
            seen_entity_ids.add(eid)

        if expected_indices is not None and pos < len(expected_indices):
            exp_idx = expected_indices[pos]
            exp_eid = f"cmp_{exp_idx:03d}"
            if eid != exp_eid:
                errors.append(f"{prefix}: expected entity_id {exp_eid}, got {eid}")

        for sk in ("arabic_name", "latin_name"):
            if not is_nonempty_str(rec.get(sk)):
                errors.append(f"{prefix}: {sk} must be a non-empty string")
        if not isinstance(rec.get("dates"), str):
            errors.append(f"{prefix}: dates must be a string")

        ms = rec.get("match_status")
        if ms not in VALID_MATCH_STATUS:
            errors.append(f"{prefix}: invalid match_status: {ms!r}")
        else:
            match_counts[ms] += 1

        # Sources validation
        sources = rec.get("sources")
        b_src = None
        a_pages_objs: list[dict] = []
        if not isinstance(sources, dict) or set(sources.keys()) != {"badawi", "aqiqi"}:
            errors.append(f"{prefix}: sources must be dict with keys badawi and aqiqi")
        else:
            b_meta = sources["badawi"]
            a_meta = sources["aqiqi"]

            if not isinstance(b_meta, dict) or set(b_meta.keys()) != {
                "id",
                "sections",
                "word_count",
            }:
                errors.append(
                    f"{prefix}: sources.badawi must have keys id, sections, word_count"
                )
            else:
                bid = b_meta["id"]
                if not args.addendum:
                    if bid in seen_badawi_ids:
                        errors.append(f"{prefix}: duplicate sources.badawi.id {bid}")
                    else:
                        seen_badawi_ids.add(bid)

                if expected_indices is not None and pos < len(expected_indices):
                    exp_bid = f"badawi_{expected_indices[pos]:03d}"
                    if bid != exp_bid:
                        errors.append(
                            f"{prefix}: expected sources.badawi.id {exp_bid}, got {bid}"
                        )

                b_src = badawi_db.get(bid)
                if b_src is None:
                    errors.append(f"{prefix}: unknown badawi id {bid!r}")
                else:
                    exp_sec = f"{b_src['start_section']}-{b_src['end_section']}"
                    if b_meta["sections"] != exp_sec:
                        errors.append(
                            f"{prefix}: sources.badawi.sections mismatch: got {b_meta['sections']!r}, expected {exp_sec!r}"
                        )
                    bwc = b_meta["word_count"]
                    if args.addendum:
                        if (
                            not isinstance(bwc, int)
                            or isinstance(bwc, bool)
                            or not (0 < bwc <= b_src["word_count"])
                        ):
                            errors.append(
                                f"{prefix}: addendum sources.badawi.word_count must satisfy 0 < wc <= {b_src['word_count']}, got {bwc!r}"
                            )
                    elif bwc != b_src["word_count"]:
                        errors.append(
                            f"{prefix}: sources.badawi.word_count mismatch: got {bwc!r}, expected {b_src['word_count']!r}"
                        )

            if not isinstance(a_meta, dict) or set(a_meta.keys()) != {
                "volume",
                "pages",
                "word_count",
            }:
                errors.append(
                    f"{prefix}: sources.aqiqi must have keys volume, pages, word_count"
                )
            else:
                vol = a_meta["volume"]
                pgs = a_meta["pages"]
                wc = a_meta["word_count"]

                if ms == "both":
                    if vol not in {1, 2, 3} or isinstance(vol, bool):
                        errors.append(
                            f"{prefix}: sources.aqiqi.volume must be 1, 2, or 3 for match_status='both', got {vol!r}"
                        )
                    if not isinstance(pgs, list) or not pgs:
                        errors.append(
                            f"{prefix}: sources.aqiqi.pages must be a non-empty list of ints for match_status='both'"
                        )
                    else:
                        for pg in pgs:
                            if not isinstance(pg, int) or isinstance(pg, bool):
                                errors.append(
                                    f"{prefix}: page entry must be int, got {pg!r}"
                                )
                                continue
                            p_obj = aqiqi_db.get((vol, pg))
                            if p_obj is None:
                                errors.append(
                                    f"{prefix}: Aqiqi page ({vol}, {pg}) not found in source"
                                )
                            else:
                                a_pages_objs.append(p_obj)
                    if not isinstance(wc, int) or isinstance(wc, bool) or wc <= 0:
                        errors.append(
                            f"{prefix}: sources.aqiqi.word_count must be positive int for match_status='both', got {wc!r}"
                        )
                elif ms == "badawi_only":
                    if vol is not None:
                        errors.append(
                            f"{prefix}: sources.aqiqi.volume must be null for badawi_only, got {vol!r}"
                        )
                    if pgs != []:
                        errors.append(
                            f"{prefix}: sources.aqiqi.pages must be [] for badawi_only, got {pgs!r}"
                        )
                    if wc != 0 or isinstance(wc, bool):
                        errors.append(
                            f"{prefix}: sources.aqiqi.word_count must be 0 for badawi_only, got {wc!r}"
                        )

        # Lists & text fields
        for lk in ("badawi_unique", "aqiqi_unique", "specialist_notes"):
            val = rec.get(lk)
            if not isinstance(val, list):
                errors.append(f"{prefix}: {lk} must be a list")
            else:
                for i, item in enumerate(val):
                    if not is_nonempty_str(item):
                        errors.append(
                            f"{prefix}: {lk}[{i}] must be a non-empty string"
                        )
                if lk == "badawi_unique":
                    total_badawi_unique += len(val)
                elif lk == "aqiqi_unique":
                    total_aqiqi_unique += len(val)

        if not is_nonempty_str(rec.get("stance_comparison")):
            errors.append(f"{prefix}: stance_comparison must be a non-empty string")

        discs = rec.get("discrepancies")
        if not isinstance(discs, list):
            errors.append(f"{prefix}: discrepancies must be a list")
            continue

        if ms == "badawi_only":
            if discs != []:
                errors.append(
                    f"{prefix}: discrepancies must be [] for badawi_only, got {len(discs)} items"
                )
            if rec.get("aqiqi_unique") != []:
                errors.append(
                    f"{prefix}: aqiqi_unique must be [] for badawi_only, got {len(rec.get('aqiqi_unique', []))} items"
                )

        # Prepare Badawi normalized haystacks
        b_haystacks: list[str] = []
        if b_src is not None:
            b_haystacks = [
                norm_ws(b_src.get("body", "")),
                norm_ws(b_src.get("arabic_name", "")),
                norm_ws(b_src.get("latin_name", "")),
                norm_ws(b_src.get("dates", "")),
                norm_ws(
                    f"{b_src.get('arabic_name', '')} {b_src.get('latin_name', '')} {b_src.get('dates', '')}"
                ),
            ]

        a_single_haystacks = [norm_ws(p["text"]) for p in a_pages_objs]
        a_joined_no_footer = norm_ws(
            " ".join(FOOTER_RE.sub("", p["text"]) for p in a_pages_objs)
        )

        for i, d in enumerate(discs):
            total_discs += 1
            d_prefix = f"{prefix} discrepancies[{i}]"
            if not isinstance(d, dict):
                errors.append(f"{d_prefix}: must be a dict")
                continue

            dkeys = set(d.keys())
            d_missing = REQUIRED_DISC_KEYS - dkeys
            d_extra = dkeys - REQUIRED_DISC_KEYS
            if d_missing:
                errors.append(f"{d_prefix}: missing keys: {sorted(d_missing)}")
            if d_extra:
                errors.append(f"{d_prefix}: unexpected keys: {sorted(d_extra)}")

            dtype = d.get("type")
            if dtype not in VALID_DISC_TYPES:
                errors.append(f"{d_prefix}: invalid type {dtype!r}")
            else:
                disc_type_counts[dtype] += 1

            if d.get("pdf_verified") is not False:
                errors.append(
                    f"{d_prefix}: pdf_verified must be boolean false, got {d.get('pdf_verified')!r}"
                )

            for fk in ("field", "badawi_quote", "aqiqi_quote", "assessment"):
                if not is_nonempty_str(d.get(fk)):
                    errors.append(f"{d_prefix}: {fk} must be a non-empty string")

            bq = d.get("badawi_quote")
            if is_nonempty_str(bq) and b_src is not None:
                total_quotes_checked += 1
                nbq = norm_ws(bq)
                if any(nbq in h for h in b_haystacks):
                    total_quotes_passed += 1
                else:
                    errors.append(
                        f"{d_prefix}: badawi_quote NOT FOUND verbatim in {b_src['id']}: {nbq!r}"
                    )

            aq = d.get("aqiqi_quote")
            if is_nonempty_str(aq) and a_pages_objs:
                total_quotes_checked += 1
                naq = norm_ws(aq)
                if any(naq in h for h in a_single_haystacks):
                    total_quotes_passed += 1
                elif naq in a_joined_no_footer:
                    warnings.append(
                        f"{d_prefix}: aqiqi_quote spans across pages (not single-page verbatim): {naq!r}"
                    )
                    errors.append(
                        f"{d_prefix}: aqiqi_quote spans across pages; use a single-page verbatim quote: {naq!r}"
                    )
                else:
                    errors.append(
                        f"{d_prefix}: aqiqi_quote NOT FOUND verbatim in Aqiqi pages {rec['sources']['aqiqi']['pages']}: {naq!r}"
                    )

    print("=== VALIDATION SUMMARY ===")
    print(f"File: {args.jsonl_path}")
    print(f"Total valid JSON entries parsed: {len(entries)}")
    print(
        f"Match status: both={match_counts['both']}, badawi_only={match_counts['badawi_only']}, aqiqi_only={match_counts['aqiqi_only']}"
    )
    print(f"Total discrepancies: {total_discs}")
    print(f"Discrepancies by type: {dict(sorted(disc_type_counts.items()))}")
    print(f"Total badawi_unique items: {total_badawi_unique}")
    print(f"Total aqiqi_unique items: {total_aqiqi_unique}")
    print(f"Verbatim quotes passed: {total_quotes_passed}/{total_quotes_checked}")
    print(f"Warnings: {len(warnings)}")
    for w in warnings:
        print(f"  WARN: {w}")
    print(f"Errors: {len(errors)}")
    for e in errors:
        print(f"  ERROR: {e}")

    return 0 if not errors else 1


if __name__ == "__main__":
    sys.exit(main())
