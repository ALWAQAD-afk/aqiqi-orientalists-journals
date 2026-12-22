#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Merge all 11 validated comparison JSONL files into:
1. comparison/master_comparison.jsonl (282 entries with source_batch)
2. comparison/thematic_entries.json (4 isolated non-biographical Badawi entries)
3. comparison/output/comparison_report.xlsx (6-sheet styled RTL OOXML workbook, zero deps)
4. comparison/site/index.html (single-file fast RTL interactive explorer)
"""

import html
import json
import re
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from pathlib import Path
from xml.sax.saxutils import escape as xml_escape

REPO_ROOT = Path(__file__).resolve().parent.parent.parent
COMP_DIR = REPO_ROOT / "comparison"
BATCHES_DIR = COMP_DIR / "batches"
VALIDATOR = COMP_DIR / "scripts" / "validate_batch.py"
BADAWI_PATH = REPO_ROOT / "data" / "mawsuah_entries.jsonl"

MASTER_OUT = COMP_DIR / "master_comparison.jsonl"
THEMATIC_OUT = COMP_DIR / "thematic_entries.json"
XLSX_OUT = COMP_DIR / "output" / "comparison_report.xlsx"
SITE_OUT = COMP_DIR / "site" / "index.html"

BATCH_SPECS = [
    ("batch_01", "batch_01.jsonl", ["--expected-count", "30", "--start-idx", "1", "--end-idx", "30"]),
    ("batch_01_addendum", "batch_01_addendum.jsonl", ["--expected-count", "6", "--addendum"]),
    ("batch_02", "batch_02.jsonl", ["--expected-count", "30", "--start-idx", "31", "--end-idx", "60"]),
    ("batch_03", "batch_03.jsonl", ["--expected-count", "30", "--start-idx", "61", "--end-idx", "90"]),
    ("batch_04", "batch_04.jsonl", ["--expected-count", "30", "--start-idx", "91", "--end-idx", "120"]),
    ("batch_02_04_addendum", "batch_02_04_addendum.jsonl", ["--expected-count", "17", "--addendum"]),
    ("batch_05", "batch_05.jsonl", ["--expected-count", "30", "--start-idx", "121", "--end-idx", "150"]),
    ("batch_06", "batch_06.jsonl", ["--expected-count", "30", "--start-idx", "151", "--end-idx", "180"]),
    ("batch_07", "batch_07.jsonl", ["--expected-count", "30", "--start-idx", "181", "--end-idx", "210"]),
    ("batch_08", "batch_08.jsonl", ["--expected-count", "29", "--start-idx", "211", "--end-idx", "240", "--skip-idx", "222"]),
    ("batch_05_08_addendum", "batch_05_08_addendum.jsonl", ["--expected-count", "20", "--addendum"]),
]

BATCH_LABELS_AR = {
    "batch_01": "الدفعة 01 (001–030)",
    "batch_01_addendum": "ملحق الدفعة 01 (6 تراجم)",
    "batch_02": "الدفعة 02 (031–060)",
    "batch_03": "الدفعة 03 (061–090)",
    "batch_04": "الدفعة 04 (091–120)",
    "batch_02_04_addendum": "ملحق الدفعات 02–04 (17 ترجمة)",
    "batch_05": "الدفعة 05 (121–150)",
    "batch_06": "الدفعة 06 (151–180)",
    "batch_07": "الدفعة 07 (181–210)",
    "batch_08": "الدفعة 08 (211–240 عدا 222)",
    "batch_05_08_addendum": "ملحق الدفعات 05–08 (20 ترجمة)",
}

DISC_TYPE_ORDER = ["date", "fact", "orthography", "title", "role", "framing"]
DISC_TYPE_AR = {
    "date": "تاريخ",
    "title": "عنوان",
    "role": "منصب ودور",
    "fact": "واقعة",
    "orthography": "رسم إملائي",
    "framing": "نبرة وتأطير",
}

MATCH_AR = {
    "both": "مشترك في الكتابين",
    "badawi_only": "منفرد ببدوي",
    "aqiqi_only": "منفرد بالعقيقي",
}

CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def norm_ws(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip()


def clean_xml(val) -> str:
    if val is None:
        return ""
    return CTRL_RE.sub("", str(val))


def col_letter(idx: int) -> str:
    res = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res = chr(65 + rem) + res
    return res


def format_aqiqi_ref(a: dict) -> str:
    if not a or a.get("volume") is None:
        return "غير موجود"
    pgs = a.get("pages") or []
    if not pgs:
        return f"ج{a['volume']}"
    if len(pgs) == 1:
        return f"ج{a['volume']} ص{pgs[0]}"
    return f"ج{a['volume']} ص{pgs[0]}–{pgs[-1]}" if pgs == list(range(pgs[0], pgs[-1] + 1)) else f"ج{a['volume']} ص{', '.join(str(p) for p in pgs)}"


def classify_note(note: str) -> str:
    if note.startswith("ترجمة متسللة") or "ترجمة متسللة" in note[:40]:
        return "ترجمة متسللة معزولة"
    if note.startswith("مادة موضوعية") or "مادة موضوعية متسللة" in note[:40]:
        return "مادة موضوعية معزولة"
    if any(k in note for k in ("badawi_222", "تداخل سطور", "OCR", "مسح ضوئي", "تلف سطري", "إبدال صفحات", "مبتور", "خلل رقمي", "اضطراب تنضيدي", "نسخة مكررة")):
        return "خلل نصي ورقمي"
    return "ملاحظة تحقيق للمختصين"


# ============================================================================
# 1. VALIDATE ALL 11 FILES & MERGE MASTER JSONL
# ============================================================================
def validate_and_merge() -> tuple[list[dict], list[dict], dict]:
    print("=== Step 1: Validating all 11 batch/addendum files ===")
    master_records: list[dict] = []
    batch_stats: list[dict] = []
    seen_eids: set[str] = set()
    grand = Counter()
    grand_types = Counter()
    sum_quotes_passed = 0
    sum_quotes_total = 0

    for batch_key, fname, val_args in BATCH_SPECS:
        fpath = BATCHES_DIR / fname
        if not fpath.exists():
            raise FileNotFoundError(f"Missing batch file: {fpath}")
        res = subprocess.run(
            [sys.executable, str(VALIDATOR), str(fpath), *val_args],
            capture_output=True,
            text=True,
        )
        if res.returncode != 0:
            raise RuntimeError(f"Validation FAILED for {fname}:\n{res.stdout}\n{res.stderr}")

        q_passed = q_total = warnings = errors = 0
        for ln in res.stdout.splitlines():
            if ln.startswith("Verbatim quotes passed:"):
                a, b = ln.split(": ", 1)[1].split("/")
                q_passed, q_total = int(a), int(b)
            elif ln.startswith("Warnings:"):
                warnings = int(ln.split(": ", 1)[1])
            elif ln.startswith("Errors:"):
                errors = int(ln.split(": ", 1)[1])
        if warnings != 0 or errors != 0 or q_passed != q_total:
            raise RuntimeError(
                f"Strict check failed for {fname}: quotes={q_passed}/{q_total}, warnings={warnings}, errors={errors}"
            )

        rows = [json.loads(l) for l in fpath.read_text(encoding="utf-8").splitlines() if l.strip()]
        b_ms = Counter()
        b_dt = Counter()
        b_bu = b_au = b_disc = b_notes = 0

        for r in rows:
            eid = r["entity_id"]
            if eid in seen_eids:
                raise ValueError(f"Duplicate entity_id detected across batches: {eid}")
            seen_eids.add(eid)

            # Insert source_batch immediately after entity_id for clean readability
            ordered = {"entity_id": eid, "source_batch": batch_key}
            for k, v in r.items():
                if k != "entity_id":
                    ordered[k] = v
            master_records.append(ordered)

            b_ms[r["match_status"]] += 1
            b_disc += len(r["discrepancies"])
            for d in r["discrepancies"]:
                b_dt[d["type"]] += 1
            b_bu += len(r["badawi_unique"])
            b_au += len(r["aqiqi_unique"])
            b_notes += len(r["specialist_notes"])

        b_stat = {
            "batch": batch_key,
            "label": BATCH_LABELS_AR[batch_key],
            "file": fname,
            "total": len(rows),
            "both": b_ms["both"],
            "badawi_only": b_ms["badawi_only"],
            "aqiqi_only": b_ms["aqiqi_only"],
            "discrepancies": b_disc,
            "by_type": {t: b_dt[t] for t in DISC_TYPE_ORDER},
            "badawi_unique": b_bu,
            "aqiqi_unique": b_au,
            "specialist_notes": b_notes,
            "quotes_passed": q_passed,
            "quotes_total": q_total,
            "warnings": warnings,
            "errors": errors,
        }
        batch_stats.append(b_stat)
        grand["total"] += len(rows)
        grand["both"] += b_ms["both"]
        grand["badawi_only"] += b_ms["badawi_only"]
        grand["aqiqi_only"] += b_ms["aqiqi_only"]
        grand["discrepancies"] += b_disc
        grand["badawi_unique"] += b_bu
        grand["aqiqi_unique"] += b_au
        grand["specialist_notes"] += b_notes
        grand_types.update(b_dt)
        sum_quotes_passed += q_passed
        sum_quotes_total += q_total
        print(f"  OK {fname:28s} | n={len(rows):2d} | both={b_ms['both']:2d} b={b_ms['badawi_only']:2d} | disc={b_disc:3d} | q={q_passed}/{q_total}")

    assert len(master_records) == 282, f"Expected 282 master records, got {len(master_records)}"
    assert len(seen_eids) == 282, "Duplicate entity_ids!"
    assert grand["total"] == sum(s["total"] for s in batch_stats) == 282
    assert grand["discrepancies"] == sum(grand_types.values())
    assert sum_quotes_passed == sum_quotes_total == grand["discrepancies"] * 2

    # Write master_comparison.jsonl
    MASTER_OUT.write_text(
        "\n".join(json.dumps(r, ensure_ascii=False) for r in master_records) + "\n",
        encoding="utf-8",
        newline="\n",
    )

    main_count = sum(s["total"] for s in batch_stats if "addendum" not in s["batch"])
    add_count = sum(s["total"] for s in batch_stats if "addendum" in s["batch"])

    summary = {
        "total_entries": grand["total"],
        "main_entries": main_count,
        "addendum_entries": add_count,
        "batch_files": len(BATCH_SPECS),
        "both": grand["both"],
        "badawi_only": grand["badawi_only"],
        "aqiqi_only": grand["aqiqi_only"],
        "discrepancies": grand["discrepancies"],
        "by_type": {t: grand_types[t] for t in DISC_TYPE_ORDER},
        "badawi_unique": grand["badawi_unique"],
        "aqiqi_unique": grand["aqiqi_unique"],
        "specialist_notes": grand["specialist_notes"],
        "quotes_passed": sum_quotes_passed,
        "quotes_total": sum_quotes_total,
        "excluded_corrupt_header": "badawi_222",
        "thematic_entries_count": 4,
    }
    print(f"Wrote {MASTER_OUT} ({len(master_records)} entries, {MASTER_OUT.stat().st_size:,} bytes)")
    return master_records, batch_stats, summary


# ============================================================================
# 2. BUILD THEMATIC ENTRIES JSON (4 ISOLATED ARTICLES)
# ============================================================================
def build_thematic_entries() -> list[dict]:
    print("\n=== Step 2: Extracting 4 isolated thematic entries from Badawi source ===")
    badawi = {}
    with BADAWI_PATH.open(encoding="utf-8") as f:
        for ln in f:
            if ln.strip():
                r = json.loads(ln)
                badawi[r["id"]] = r

    def slice_lines(bid: str, s: int, e: int | None) -> str:
        ls = badawi[bid]["body"].splitlines()
        end_i = len(ls) if e is None else e + 1
        txt = "\n".join(ls[s:end_i]).strip()
        assert norm_ws(txt) in norm_ws(badawi[bid]["body"]), f"Verbatim check failed for {bid} L{s}..L{e}"
        return txt

    b077 = badawi["badawi_077"]
    b161 = badawi["badawi_161"]
    b170 = badawi["badawi_170"]
    b204 = badawi["badawi_204"]

    t01_txt = slice_lines("badawi_077", 140, None)
    t02_txt = slice_lines("badawi_161", 152, None)
    t03_txt = slice_lines("badawi_170", 39, None)
    t04_sub1 = slice_lines("badawi_204", 38, 174)
    t04_sub2 = slice_lines("badawi_204", 175, 208)
    t04_sub3 = slice_lines("badawi_204", 209, None)
    t04_full = slice_lines("badawi_204", 38, None)

    entries = [
        {
            "thematic_id": "thematic_01",
            "title_ar": "الجمعيات الآسيوية / الاستشراقية",
            "title_latin": "Sociétés Asiatiques / Orientalist Societies",
            "host_badawi_id": "badawi_077",
            "host_entity_id": "cmp_077",
            "host_arabic_name": "جريف (صاحب مدخل بدوي المدمج فيه إدوارد جلازر)",
            "source_batch": "batch_03",
            "sections": f"{b077['start_section']}-{b077['end_section']}",
            "line_range": "L140-L210",
            "word_count": len(t01_txt.split()),
            "summary": "مدخل موضوعي مستقل يوثّق نشأة الجمعيات العلمية الأوروبية المعنية بدراسات الشرق، وفي مقدمتها الجمعية الآسيوية الفرنسية بباريس (1822) وإصدارها المجلة الآسيوية وكراساتها، والجمعية الملكية الآسيوية بلندن (1824)، وفهرس مجلة الجمعية الشرقية الألمانية (ZDMG).",
            "key_topics": ["الجمعية الآسيوية الفرنسية", "المجلة الآسيوية (JA)", "الجمعية الملكية الآسيوية", "الجمعية الشرقية الألمانية (ZDMG)"],
            "aqiqi_cross_reference": "توزّع العقيقي في ذكر الجمعيات العلمية والدوريات داخل مقدمات فصول الدول (انظر خصوصًا ج1 ص91، ج2 ص438، ج2 ص479، ج2 ص497).",
            "sub_articles": [],
            "verbatim_text": t01_txt,
        },
        {
            "thematic_id": "thematic_02",
            "title_ar": "القرآن (طبعاته في أوروبا، فهارسه، ترجماته الأولى)",
            "title_latin": "Alcoran / Early European Editions, Concordances & Translations",
            "host_badawi_id": "badawi_161",
            "host_entity_id": "cmp_161",
            "host_arabic_name": "غاستون فييت (Gaston Wiet)",
            "source_batch": "batch_06",
            "sections": f"{b161['start_section']}-{b161['end_section']}",
            "line_range": "L152-L411",
            "word_count": len(t02_txt.split()),
            "summary": "دراسة ببليوغرافية موسعة ومستقلة عقب مراجع غاستون فييت (ص 438–445 من الموسوعة) موزعة على ثلاثة محاور: (أ) أقدم طبعات النص العربي للقرآن في أوروبا (البندقية، رافيوس، ماراشي، فلوجل) ومقارنتها بأقدم الطبعات في العالم الإسلامي، (ب) فهارس القرآن (مثل «مفتاح كنوز القرآن» لكاظم بك)، (ج) الترجمات الأوروبية الأولى (ببلياندر، أريفابيني، شفيجر، وغيرها).",
            "key_topics": ["طبعة البندقية", "مطبعة پاتافيا / ماراشي", "نشرة فلوجل", "فهارس القرآن", "الترجمة اللاتينية لببلياندر", "الترجمات الأوروبية الأولى"],
            "aqiqi_cross_reference": "يتناول العقيقي جهود طباعة القرآن وترجماته متفرقةً في تراجم المستشرقين والمطابع الشرقية (انظر مثلًا ج1 ص352 وتراجم ببلياندر وماراشي وهنكلمان).",
            "sub_articles": [
                {"title_ar": "أ ـ طبعات القرآن في أوروبا ومقارنتها بالطبعات الإسلامية", "line_range": "L155-L260", "word_count": len(slice_lines("badawi_161", 155, 260).split())},
                {"title_ar": "ب ـ فهارس القرآن", "line_range": "L261-L290", "word_count": len(slice_lines("badawi_161", 261, 290).split())},
                {"title_ar": "ج ـ ترجمات القرآن الأولى إلى اللغات الأوروبية", "line_range": "L291-L411", "word_count": len(slice_lines("badawi_161", 291, None).split())},
            ],
            "verbatim_text": t02_txt,
        },
        {
            "thematic_id": "thematic_03",
            "title_ar": "كلية فورت وليم في كلكتا",
            "title_latin": "College of Fort William in Calcutta",
            "host_badawi_id": "badawi_170",
            "host_entity_id": "cmp_170",
            "host_arabic_name": "فريتس كرنكوف (Fritz Krenkow)",
            "source_batch": "batch_06",
            "sections": f"{b170['start_section']}-{b170['end_section']}",
            "line_range": "L039-L132",
            "word_count": len(t03_txt.split()),
            "summary": "مقالة مؤسسية متكاملة تسللت بعد مراجع فريتس كرنكوف (ص 475–477) ترصد إنشاء شركة شرقي الهند لكلية فورت وليم في كلكتا لتدريب موظفيها على العربية والفارسية والسنسكريتية، وأبرز أساتذتها (وليم كاري، ماثيو لومسدن، والأساتذة الهنود) ومطبوعاتها (مثل مقامات الحريري ومختارات الفارسية) ثم تراجع دورها منذ عشرينيات القرن التاسع عشر.",
            "key_topics": ["شركة شرقي الهند", "وليم كاري", "ماثيو لومسدن", "مطبوعات كلكتا العربية والفارسية", "الأساتذة الهنود"],
            "aqiqi_cross_reference": "وردت إشارات إلى كلية فورت وليم في فصل الاستشراق البريطاني بالهند عند العقيقي (انظر ج2 ص405، ج2 ص414، ج2 ص452).",
            "sub_articles": [],
            "verbatim_text": t03_txt,
        },
        {
            "thematic_id": "thematic_04",
            "title_ar": "مواد المطبعة العربية والمعجمَين اللاتيني-العربيين",
            "title_latin": "Early Arabic Printing & Glossarium Latino-Arabicum / Vocabulista in Arabico",
            "host_badawi_id": "badawi_204",
            "host_entity_id": "cmp_204",
            "host_arabic_name": "إميل مسكريه (Émile Masqueray)",
            "source_batch": "batch_07",
            "sections": f"{b204['start_section']}-{b204['end_section']}",
            "line_range": "L038-L371",
            "word_count": len(t04_full.split()),
            "summary": "ثلاث مواد موضوعية متعاقبة تسللت في ذيل مدخل إميل مسكريه (ص 550–563) تؤرخ لنشأة المطبعة العربية في أوروبا (المطبعة الميدتشية بروما بقيادة رايموندي ومطبعة سافاري دي بريف ورافلنجيوس وكرستن)، ثم تدرس معجمين تأسيسيين من العصور الوسطى: Glossarium Latino-Arabicum (مخطوط ليدن 231، نشرة زايبولد) وVocabulista in Arabico (مخطوط الركارديانا بفلورنسا 217، نشرة سكيابارلي).",
            "key_topics": ["المطبعة الميدتشية", "جيوفاني باتيستا رايموندي", "سافاري دي بريف", "Glossarium Latino-Arabicum", "Vocabulista in Arabico", "زايبولد وسكيابارلي وفوك"],
            "aqiqi_cross_reference": "يتعرض العقيقي للمطبعة الميدتشية وأعمال رايموندي والمخطوطات الشرقية في إيطاليا ضمن حديثه عن المكتبات والمطابع (ج1 ص349، ج1 ص350، ج1 ص353، ج3 ص1040، ج3 ص1043).",
            "sub_articles": [
                {
                    "title_ar": "أولية المطبعة العربية في أوروبا (المطبعة الميدتشية وغيرها)",
                    "title_latin": "Early Arabic Printing in Europe (Typographia Medicea)",
                    "line_range": "L038-L174",
                    "word_count": len(t04_sub1.split()),
                    "verbatim_text": t04_sub1,
                },
                {
                    "title_ar": "المعجم اللاتيني - العربي الأول",
                    "title_latin": "Glossarium Latino-Arabicum",
                    "line_range": "L175-L208",
                    "word_count": len(t04_sub2.split()),
                    "verbatim_text": t04_sub2,
                },
                {
                    "title_ar": "المعجم اللاتيني - العربي الثاني",
                    "title_latin": "Vocabulista in Arabico",
                    "line_range": "L209-L371",
                    "word_count": len(t04_sub3.split()),
                    "verbatim_text": t04_sub3,
                },
            ],
            "verbatim_text": t04_full,
        },
    ]

    THEMATIC_OUT.write_text(
        json.dumps(entries, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    for e in entries:
        print(f"  OK {e['thematic_id']} ({e['host_badawi_id']}): {e['title_ar']} — {e['word_count']}w, {len(e['sub_articles'])} sub")
    print(f"Wrote {THEMATIC_OUT} ({len(entries)} entries, {THEMATIC_OUT.stat().st_size:,} bytes)")
    return entries


# ============================================================================
# 3. BUILD STYLED RTL OOXML EXCEL WORKBOOK (6 SHEETS, ZERO DEPENDENCIES)
# ============================================================================
# Style indices in cellXfs:
# 0: default
# 1: table header (white bold on #1E3A5F, center/center, wrap, RTL)
# 2: body text right (white, thin #D4CEC2 border, right/top, wrap, RTL)
# 3: body text right zebra (#F8F6F1)
# 4: body number/center (white)
# 5: body number/center zebra (#F8F6F1)
# 6: totals/summary row label (bold on #E9F0F4, right/center)
# 7: totals/summary row num (bold on #E9F0F4, center/center)
# 8: section title banner (bold 12pt #1E3A5F on #EFECE4, right/center)
# 9: KPI value (bold 14pt #1F4E5F on #FFFFFF, center/center)
# 10: semantic badge date (#FEF3C7, ink #78350F, center/top)
# 11: semantic badge title (#E0F2FE, ink #0C4A6E, center/top)
# 12: semantic badge role (#DCFCE7, ink #14532D, center/top)
# 13: semantic badge fact (#FFE4E6, ink #881337, center/top)
# 14: semantic badge orthography (#F1F5F9, ink #334155, center/top)
# 15: semantic badge framing (#FDE68A, ink #713F12, center/top)
# 16: status badge both (#DCFCE7, ink #14532D, center/top)
# 17: status badge badawi_only (#FEF3C7, ink #78350F, center/top)
# 18: note tag bleed-over (#FFE4E6, ink #881337, center/top)
# 19: note tag thematic (#E0F2FE, ink #0C4A6E, center/top)

DISC_STYLE = {
    "date": 10,
    "title": 11,
    "role": 12,
    "fact": 13,
    "orthography": 14,
    "framing": 15,
}


def build_styles_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="10">'
        '<font><sz val="10"/><color rgb="FF19232D"/><name val="Arial"/></font>'
        '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Arial"/></font>'
        '<font><b/><sz val="10"/><color rgb="FF19232D"/><name val="Arial"/></font>'
        '<font><b/><sz val="12"/><color rgb="FF1E3A5F"/><name val="Arial"/></font>'
        '<font><b/><sz val="13"/><color rgb="FF1F4E5F"/><name val="Arial"/></font>'
        '<font><b/><sz val="10"/><color rgb="FF78350F"/><name val="Arial"/></font>'
        '<font><b/><sz val="10"/><color rgb="FF0C4A6E"/><name val="Arial"/></font>'
        '<font><b/><sz val="10"/><color rgb="FF14532D"/><name val="Arial"/></font>'
        '<font><b/><sz val="10"/><color rgb="FF881337"/><name val="Arial"/></font>'
        '<font><b/><sz val="10"/><color rgb="FF334155"/><name val="Arial"/></font>'
        '</fonts>'
        '<fills count="12">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FF1E3A5F"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF8F6F1"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE9F0F4"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFEFECE4"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFEF3C7"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE0F2FE"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFFE4E6"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFDE68A"/><bgColor indexed="64"/></patternFill></fill>'
        '</fills>'
        '<borders count="3">'
        '<border><left/><right/><top/><bottom/><diagonal/></border>'
        '<border>'
        '<left style="thin"><color rgb="FFD4CEC2"/></left>'
        '<right style="thin"><color rgb="FFD4CEC2"/></right>'
        '<top style="thin"><color rgb="FFD4CEC2"/></top>'
        '<bottom style="thin"><color rgb="FFD4CEC2"/></bottom>'
        '<diagonal/>'
        '</border>'
        '<border>'
        '<left style="thin"><color rgb="FF1E3A5F"/></left>'
        '<right style="thin"><color rgb="FF1E3A5F"/></right>'
        '<top style="medium"><color rgb="FF1E3A5F"/></top>'
        '<bottom style="medium"><color rgb="FF1E3A5F"/></bottom>'
        '<diagonal/>'
        '</border>'
        '</borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="20">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        # 1: header
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/></xf>'
        # 2: body text right
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="top" wrapText="1" readingOrder="2"/></xf>'
        # 3: body text right zebra
        '<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="top" wrapText="1" readingOrder="2"/></xf>'
        # 4: body center/num
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1" readingOrder="2"/></xf>'
        # 5: body center/num zebra
        '<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1" readingOrder="2"/></xf>'
        # 6: totals label
        '<xf numFmtId="0" fontId="2" fillId="4" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>'
        # 7: totals num
        '<xf numFmtId="0" fontId="2" fillId="4" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/></xf>'
        # 8: section banner
        '<xf numFmtId="0" fontId="3" fillId="5" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1" readingOrder="2"/></xf>'
        # 9: KPI value
        '<xf numFmtId="0" fontId="4" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/></xf>'
        # 10: date badge
        '<xf numFmtId="0" fontId="5" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1" readingOrder="2"/></xf>'
        # 11: title badge
        '<xf numFmtId="0" fontId="6" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1" readingOrder="2"/></xf>'
        # 12: role badge
        '<xf numFmtId="0" fontId="7" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1" readingOrder="2"/></xf>'
        # 13: fact badge
        '<xf numFmtId="0" fontId="8" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1" readingOrder="2"/></xf>'
        # 14: orthography badge
        '<xf numFmtId="0" fontId="9" fillId="10" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1" readingOrder="2"/></xf>'
        # 15: framing badge
        '<xf numFmtId="0" fontId="5" fillId="11" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1" readingOrder="2"/></xf>'
        # 16: both status
        '<xf numFmtId="0" fontId="7" fillId="8" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1" readingOrder="2"/></xf>'
        # 17: badawi_only status
        '<xf numFmtId="0" fontId="5" fillId="6" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1" readingOrder="2"/></xf>'
        # 18: bleed-over note tag
        '<xf numFmtId="0" fontId="8" fillId="9" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1" readingOrder="2"/></xf>'
        # 19: thematic note tag
        '<xf numFmtId="0" fontId="6" fillId="7" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="top" wrapText="1" readingOrder="2"/></xf>'
        '</cellXfs>'
        '</styleSheet>'
    )


def write_xlsx(sheets: list[dict], out_path: Path) -> None:
    out_path.parent.mkdir(parents=True, exist_ok=True)
    sst: list[str] = []
    sst_map: dict[str, int] = {}

    def add_str(val) -> int:
        s = clean_xml(val)
        if s not in sst_map:
            sst_map[s] = len(sst)
            sst.append(s)
        return sst_map[s]

    sheet_xmls: list[str] = []
    for sh in sheets:
        name = sh["name"]
        if len(name) > 31:
            raise ValueError(f"Excel sheet name exceeds 31 chars ({len(name)}): {name}")
        widths = sh["widths"]
        rows = sh["rows"]  # list of dict: {"cells": [(val, style_idx), ...], "height": optional}
        cols_xml = ["<cols>"]
        for i, w in enumerate(widths, start=1):
            cols_xml.append(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>')
        cols_xml.append("</cols>")

        rows_xml = ["<sheetData>"]
        for r_idx, row in enumerate(rows, start=1):
            ht_attr = f' ht="{row["height"]}" customHeight="1"' if row.get("height") else ""
            c_xml = []
            for c_idx, (val, st) in enumerate(row["cells"], start=1):
                ref = f"{col_letter(c_idx)}{r_idx}"
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    c_xml.append(f'<c r="{ref}" s="{st}"><v>{val}</v></c>')
                elif val == "" or val is None:
                    c_xml.append(f'<c r="{ref}" s="{st}"/>')
                else:
                    si = add_str(val)
                    c_xml.append(f'<c r="{ref}" t="s" s="{st}"><v>{si}</v></c>')
            rows_xml.append(f'<row r="{r_idx}"{ht_attr}>{"".join(c_xml)}</row>')
        rows_xml.append("</sheetData>")

        merge_xml = ""
        if sh.get("merges"):
            m_items = "".join(f'<mergeCell ref="{m}"/>' for m in sh["merges"])
            merge_xml = f'<mergeCells count="{len(sh["merges"])}">{m_items}</mergeCells>'

        pane_xml = ""
        if sh.get("freeze_row", 0) > 0:
            fy = sh["freeze_row"]
            pane_xml = f'<pane ySplit="{fy}" topLeftCell="A{fy + 1}" activePane="bottomLeft" state="frozen"/>'

        af_xml = ""
        if sh.get("autofilter_ref"):
            af_xml = f'<autoFilter ref="{sh["autofilter_ref"]}"/>'

        sheet_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<sheetViews><sheetView rightToLeft="1" workbookViewId="0">{pane_xml}</sheetView></sheetViews>'
            '<sheetFormatPr defaultRowHeight="19"/>'
            + "".join(cols_xml)
            + "".join(rows_xml)
            + af_xml
            + merge_xml
            + '</worksheet>'
        )
        sheet_xmls.append(sheet_xml)

    sst_items = "".join(f'<si><t xml:space="preserve">{xml_escape(s)}</t></si>' for s in sst)
    shared_strings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(sst)}" uniqueCount="{len(sst)}">'
        f'{sst_items}</sst>'
    )

    wb_sheets = "".join(
        f'<sheet name="{xml_escape(sh["name"])}" sheetId="{i}" r:id="rId{i}"/>'
        for i, sh in enumerate(sheets, start=1)
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets>{wb_sheets}</sheets>'
        '</workbook>'
    )

    n = len(sheets)
    wb_rels = [
        f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
        for i in range(1, n + 1)
    ]
    wb_rels.append(f'<Relationship Id="rId{n+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>')
    wb_rels.append(f'<Relationship Id="rId{n+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>')
    wb_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(wb_rels)
        + '</Relationships>'
    )
    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '</Relationships>'
    )
    ct_overrides = [
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>',
    ] + [
        f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(1, n + 1)
    ]
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        + "".join(ct_overrides)
        + '</Types>'
    )

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", wb_rels_xml)
        zf.writestr("xl/styles.xml", build_styles_xml())
        zf.writestr("xl/sharedStrings.xml", shared_strings_xml)
        for i, sxml in enumerate(sheet_xmls, start=1):
            zf.writestr(f"xl/worksheets/sheet{i}.xml", sxml)


def build_excel(master: list[dict], batch_stats: list[dict], summary: dict, thematic: list[dict]) -> None:
    print("\n=== Step 3: Generating 6-sheet RTL Excel workbook ===")

    # ---- Sheet 1: ملخص إحصائي ----
    s1_rows = []
    s1_merges = []
    def add_banner(text: str, cols: int = 14):
        rnum = len(s1_rows) + 1
        cells = [(text, 8)] + [("", 8)] * (cols - 1)
        s1_rows.append({"cells": cells, "height": 28})
        s1_merges.append(f"A{rnum}:{col_letter(cols)}{rnum}")

    # Title banner
    rnum = 1
    s1_rows.append({"cells": [("تقرير المقارنة العلمية الموثقة: «موسوعة المستشرقين» لبدوي × «المستشرقون» للعقيقي", 1)] + [("", 1)] * 13, "height": 34})
    s1_merges.append("A1:N1")
    s1_rows.append({"cells": [("الإصدار الختامي الشامل للدفعات 01–08 والملاحق الثلاثة — تحقق حرفي 100% من الاقتباسات (pdf_verified = false بانتظار مطابقة النسخة المصورة)", 8)] + [("", 8)] * 13, "height": 22})
    s1_merges.append("A2:N2")
    s1_rows.append({"cells": [("", 0)] * 14, "height": 10})

    # KPI Row
    kpis = [
        ("إجمالي التراجم", summary["total_entries"]),
        ("التراجم الأصلية", summary["main_entries"]),
        ("تراجم الملاحق", summary["addendum_entries"]),
        ("مشترك في الكتابين", summary["both"]),
        ("منفرد ببدوي", summary["badawi_only"]),
        ("إجمالي التناقضات", summary["discrepancies"]),
        ("انفرادات بدوي", summary["badawi_unique"]),
        ("انفرادات العقيقي", summary["aqiqi_unique"]),
        ("اقتباسات متحققة", f"{summary['quotes_passed']}/{summary['quotes_total']}"),
        ("ملاحظات المختصين", summary["specialist_notes"]),
        ("مواد موضوعية معزولة", summary["thematic_entries_count"]),
        ("نسبة التحقق", "100%"),
        ("عدد الملفات", summary["batch_files"]),
        ("أخطاء التدقيق", 0),
    ]
    s1_rows.append({"cells": [(lbl, 1) for lbl, _ in kpis], "height": 30})
    s1_rows.append({"cells": [(val, 9) for _, val in kpis], "height": 30})
    s1_rows.append({"cells": [("", 0)] * 14, "height": 10})

    # Batch breakdown table
    add_banner("أولًا: الإحصاء التفصيلي لكل دفعة وملحق (11 ملفًا)", 14)
    b_headers = [
        "الملف / الدفعة", "الإجمالي", "مشترك", "بدوي فقط", "العقيقي فقط",
        "التناقضات", "تاريخ", "عنوان", "منصب ودور", "واقعة", "رسم إملائي", "نبرة وتأطير",
        "انفرادات بدوي", "انفرادات العقيقي",
    ]
    s1_rows.append({"cells": [(h, 1) for h in b_headers], "height": 28})
    for idx, b in enumerate(batch_stats):
        z = idx % 2 == 1
        st_lbl = 3 if z else 2
        st_num = 5 if z else 4
        s1_rows.append({
            "cells": [
                (b["label"], st_lbl),
                (b["total"], st_num),
                (b["both"], st_num),
                (b["badawi_only"], st_num),
                (b["aqiqi_only"], st_num),
                (b["discrepancies"], st_num),
                (b["by_type"]["date"], st_num),
                (b["by_type"]["title"], st_num),
                (b["by_type"]["role"], st_num),
                (b["by_type"]["fact"], st_num),
                (b["by_type"]["orthography"], st_num),
                (b["by_type"]["framing"], st_num),
                (b["badawi_unique"], st_num),
                (b["aqiqi_unique"], st_num),
            ],
            "height": 21,
        })
    s1_rows.append({
        "cells": [
            ("الإجمالي الكلي", 6),
            (summary["total_entries"], 7),
            (summary["both"], 7),
            (summary["badawi_only"], 7),
            (summary["aqiqi_only"], 7),
            (summary["discrepancies"], 7),
            (summary["by_type"]["date"], 7),
            (summary["by_type"]["title"], 7),
            (summary["by_type"]["role"], 7),
            (summary["by_type"]["fact"], 7),
            (summary["by_type"]["orthography"], 7),
            (summary["by_type"]["framing"], 7),
            (summary["badawi_unique"], 7),
            (summary["aqiqi_unique"], 7),
        ],
        "height": 25,
    })
    s1_rows.append({"cells": [("", 0)] * 14, "height": 10})

    # Discrepancy type distribution table
    add_banner("ثانيًا: توزيع أنواع التناقضات الموثقة", 14)
    s1_rows.append({"cells": [("نوع التناقض", 1), ("الرمز البرمجي", 1), ("العدد", 1), ("النسبة المئوية", 1), ("دلالة التصنيف العلمي", 1)] + [("", 1)] * 9, "height": 25})
    s1_merges.append(f"E{len(s1_rows)}:N{len(s1_rows)}")
    type_desc = {
        "date": "تباين في سنوات الميلاد أو الوفاة أو تواريخ التعيين والرحلات ونشر الأعمال.",
        "fact": "اختلاف موضوعي في واقعة تاريخية أو مكان أو رحلة أو نسبة كتاب أو حدث علمي.",
        "orthography": "تباين في ضبط الاسم العربي أو اللاتيني أو تصحيف OCR ومطابع.",
        "title": "تفاوت في عناوين المؤلفات أو ترجماتها أو نسبة عنوان لمؤلف.",
        "role": "اختلاف في الصفة العلمية أو الكرسي الأكاديمي أو المنصب الديني أو الإداري.",
        "framing": "تباين في النبرة والتأطير والتقويم (محايد، مادح، نقدي أو سجالي).",
    }
    for idx, t in enumerate(DISC_TYPE_ORDER):
        cnt = summary["by_type"][t]
        pct = f"{(cnt / summary['discrepancies']) * 100:.1f}%"
        z = idx % 2 == 1
        rn = len(s1_rows) + 1
        s1_rows.append({
            "cells": [
                (DISC_TYPE_AR[t], DISC_STYLE[t]),
                (t, 5 if z else 4),
                (cnt, 5 if z else 4),
                (pct, 5 if z else 4),
                (type_desc[t], 3 if z else 2),
            ] + [("", 3 if z else 2)] * 9,
            "height": 22,
        })
        s1_merges.append(f"E{rn}:N{rn}")
    s1_rows.append({"cells": [("", 0)] * 14, "height": 10})

    # Top 15 orientalists by discrepancy count
    add_banner("ثالثًا: أكثر 15 مستشرقًا تسجيلًا للتناقضات بين المصدرين", 14)
    s1_rows.append({"cells": [("الترتيب", 1), ("entity_id", 1), ("المستشرق (عربي)", 1), ("الاسم اللاتيني", 1), ("الدفعة", 1), ("عدد التناقضات", 1), ("انفراد بدوي", 1), ("انفراد العقيقي", 1), ("إحالة العقيقي", 1)] + [("", 1)] * 5, "height": 25})
    s1_merges.append(f"I{len(s1_rows)}:N{len(s1_rows)}")
    top15 = sorted(master, key=lambda r: (-len(r["discrepancies"]), r["entity_id"]))[:15]
    for rank, r in enumerate(top15, start=1):
        z = rank % 2 == 0
        rn = len(s1_rows) + 1
        s1_rows.append({
            "cells": [
                (rank, 5 if z else 4),
                (r["entity_id"], 5 if z else 4),
                (r["arabic_name"], 3 if z else 2),
                (r["latin_name"], 3 if z else 2),
                (r["source_batch"], 5 if z else 4),
                (len(r["discrepancies"]), 5 if z else 4),
                (len(r["badawi_unique"]), 5 if z else 4),
                (len(r["aqiqi_unique"]), 5 if z else 4),
                (format_aqiqi_ref(r["sources"]["aqiqi"]), 3 if z else 2),
            ] + [("", 3 if z else 2)] * 5,
            "height": 21,
        })
        s1_merges.append(f"I{rn}:N{rn}")
    s1_rows.append({"cells": [("", 0)] * 14, "height": 10})

    # Methodological notes
    add_banner("رابعًا: ضوابط المنهجية وحالات العزل الخاص", 14)
    m_notes = [
        "1. عُزل السجل المكسور الفارغ badawi_222 (عنوان لاتيني MAXIM، 0 كلمة، ناتج عن شطر اسم مكسيميليان هابشت في المسح الضوئي) من الدفعة batch_08.jsonl ووُثّق في cmp_221 وcmp_221a.",
        "2. أنقِذت 43 ترجمة متسللة في ثلاثة ملاحق مستقلة (batch_01_addendum: 6، batch_02_04_addendum: 17، batch_05_08_addendum: 20) ليبلغ المجموع الكلي 282 ترجمة علمية دون أي تكرار في entity_id.",
        "3. عُزلت 4 مواد موضوعية غير شخصية في ملف thematic_entries.json وورقة الملاحظات (الجمعيات الآسيوية، القرآن، كلية فورت وليم، مواد المطبعة العربية والمعجمين).",
        f"4. جرى التحقق الآلي من كل اقتباس في badawi_quote وaqiqi_quote حرفيًّا داخل ملفي المصدر ({summary['quotes_passed']:,}/{summary['quotes_total']:,} اقتباسًا مطابقًا بنسبة 100%) مع إبقاء حقل pdf_verified بقيمة false تمهيدًا للمطابقة مع المصوّرة الورقية.",
        "5. جرى ضبط اسم الورقة السادسة إلى «ملاحظات وتحقيق ومواد موضوعية» (28 حرفًا) التزامًا بحد Excel الأقصى لأسماء الأوراق (31 حرفًا).",
    ]
    for mn in m_notes:
        rn = len(s1_rows) + 1
        s1_rows.append({"cells": [(mn, 2)] + [("", 2)] * 13, "height": 28})
        s1_merges.append(f"A{rn}:N{rn}")

    sheet1 = {
        "name": "ملخص إحصائي",
        "widths": [28, 12, 11, 11, 12, 11, 10, 10, 12, 10, 12, 12, 13, 14],
        "rows": s1_rows,
        "merges": s1_merges,
        "freeze_row": 0,
    }

    # ---- Sheet 2: المشتركون ومنفردو بدوي ----
    s2_headers = [
        "entity_id", "الدفعة", "الاسم العربي", "الاسم اللاتيني", "التواريخ", "حالة المطابقة",
        "معرّف بدوي", "فقرات بدوي", "كلمات بدوي", "مجلد العقيقي", "صفحات العقيقي", "كلمات العقيقي",
        "عدد التناقضات", "انفرادات بدوي", "انفرادات العقيقي", "عدد الملاحظات", "مقارنة النبرة والتقويم",
    ]
    s2_rows = [{"cells": [(h, 1) for h in s2_headers], "height": 28}]
    for i, r in enumerate(master):
        z = i % 2 == 1
        st_r = 3 if z else 2
        st_c = 5 if z else 4
        b = r["sources"]["badawi"]
        a = r["sources"]["aqiqi"]
        ms = r["match_status"]
        ms_style = 16 if ms == "both" else 17
        pgs_str = ", ".join(str(p) for p in a["pages"]) if a["pages"] else "—"
        s2_rows.append({
            "cells": [
                (r["entity_id"], st_c),
                (r["source_batch"], st_c),
                (r["arabic_name"], st_r),
                (r["latin_name"], st_r),
                (r["dates"], st_c),
                (MATCH_AR[ms], ms_style),
                (b["id"], st_c),
                (b["sections"], st_c),
                (b["word_count"], st_c),
                (a["volume"] if a["volume"] is not None else "—", st_c),
                (pgs_str, st_c),
                (a["word_count"], st_c),
                (len(r["discrepancies"]), st_c),
                (len(r["badawi_unique"]), st_c),
                (len(r["aqiqi_unique"]), st_c),
                (len(r["specialist_notes"]), st_c),
                (r["stance_comparison"], st_r),
            ],
        })
    sheet2 = {
        "name": "المشتركون ومنفردو بدوي",
        "widths": [12, 20, 24, 26, 14, 17, 13, 12, 11, 12, 14, 12, 12, 12, 13, 12, 52],
        "rows": s2_rows,
        "freeze_row": 1,
        "autofilter_ref": f"A1:{col_letter(len(s2_headers))}{len(s2_rows)}",
    }

    # ---- Sheet 3: التناقضات الموثقة ----
    s3_headers = [
        "م", "entity_id", "الدفعة", "المستشرق (عربي)", "المستشرق (لاتيني)",
        "نوع التناقض", "الحقل", "اقتباس بدوي الحرفي", "اقتباس العقيقي الحرفي",
        "التقييم العلمي", "التحقق من PDF",
    ]
    s3_rows = [{"cells": [(h, 1) for h in s3_headers], "height": 28}]
    seq = 0
    for r in master:
        for d in r["discrepancies"]:
            seq += 1
            z = seq % 2 == 0
            st_r = 3 if z else 2
            st_c = 5 if z else 4
            dt = d["type"]
            s3_rows.append({
                "cells": [
                    (seq, st_c),
                    (r["entity_id"], st_c),
                    (r["source_batch"], st_c),
                    (r["arabic_name"], st_r),
                    (r["latin_name"], st_r),
                    (DISC_TYPE_AR[dt], DISC_STYLE[dt]),
                    (d["field"], st_r),
                    (d["badawi_quote"], st_r),
                    (d["aqiqi_quote"], st_r),
                    (d["assessment"], st_r),
                    ("لا (false)", st_c),
                ],
            })
    sheet3 = {
        "name": "التناقضات الموثقة",
        "widths": [7, 11, 19, 22, 23, 14, 22, 42, 42, 46, 12],
        "rows": s3_rows,
        "freeze_row": 1,
        "autofilter_ref": f"A1:{col_letter(len(s3_headers))}{len(s3_rows)}",
    }

    # ---- Sheet 4: انفرادات بدوي ----
    s4_headers = ["م", "entity_id", "الدفعة", "المستشرق (عربي)", "المستشرق (لاتيني)", "حالة المطابقة", "التفصيل الموثق عند بدوي"]
    s4_rows = [{"cells": [(h, 1) for h in s4_headers], "height": 28}]
    seq = 0
    for r in master:
        ms = r["match_status"]
        ms_style = 16 if ms == "both" else 17
        for item in r["badawi_unique"]:
            seq += 1
            z = seq % 2 == 0
            s4_rows.append({
                "cells": [
                    (seq, 5 if z else 4),
                    (r["entity_id"], 5 if z else 4),
                    (r["source_batch"], 5 if z else 4),
                    (r["arabic_name"], 3 if z else 2),
                    (r["latin_name"], 3 if z else 2),
                    (MATCH_AR[ms], ms_style),
                    (item, 3 if z else 2),
                ],
            })
    sheet4 = {
        "name": "انفرادات بدوي",
        "widths": [7, 11, 20, 24, 26, 17, 78],
        "rows": s4_rows,
        "freeze_row": 1,
        "autofilter_ref": f"A1:{col_letter(len(s4_headers))}{len(s4_rows)}",
    }

    # ---- Sheet 5: انفرادات العقيقي ----
    s5_headers = ["م", "entity_id", "الدفعة", "المستشرق (عربي)", "المستشرق (لاتيني)", "إحالة العقيقي", "التفصيل الموثق عند العقيقي"]
    s5_rows = [{"cells": [(h, 1) for h in s5_headers], "height": 28}]
    seq = 0
    for r in master:
        aref = format_aqiqi_ref(r["sources"]["aqiqi"])
        for item in r["aqiqi_unique"]:
            seq += 1
            z = seq % 2 == 0
            s5_rows.append({
                "cells": [
                    (seq, 5 if z else 4),
                    (r["entity_id"], 5 if z else 4),
                    (r["source_batch"], 5 if z else 4),
                    (r["arabic_name"], 3 if z else 2),
                    (r["latin_name"], 3 if z else 2),
                    (aref, 5 if z else 4),
                    (item, 3 if z else 2),
                ],
            })
    sheet5 = {
        "name": "انفرادات العقيقي",
        "widths": [7, 11, 20, 24, 26, 18, 78],
        "rows": s5_rows,
        "freeze_row": 1,
        "autofilter_ref": f"A1:{col_letter(len(s5_headers))}{len(s5_rows)}",
    }

    # ---- Sheet 6: ملاحظات وتحقيق ومواد موضوعية (28 chars <= 31) ----
    s6_headers = ["م", "الفئة", "المعرّف / المصدر", "الدفعة", "العنوان / المستشرق", "التفاصيل والملاحظة التحقيقية", "الإحالة / الصلة بالعقيقي"]
    s6_rows = [{"cells": [(h, 1) for h in s6_headers], "height": 28}]
    seq = 0
    for r in master:
        aref = format_aqiqi_ref(r["sources"]["aqiqi"])
        for note in r["specialist_notes"]:
            seq += 1
            z = seq % 2 == 0
            cat = classify_note(note)
            cat_style = 18 if "متسللة" in cat else (19 if "موضوعية" in cat else (10 if "خلل" in cat else (5 if z else 4)))
            s6_rows.append({
                "cells": [
                    (seq, 5 if z else 4),
                    (cat, cat_style),
                    (f"{r['entity_id']} / {r['sources']['badawi']['id']}", 5 if z else 4),
                    (r["source_batch"], 5 if z else 4),
                    (r["arabic_name"], 3 if z else 2),
                    (note, 3 if z else 2),
                    (aref, 5 if z else 4),
                ],
            })

    # Separator banner for the 4 isolated thematic entries
    s6_merges = []
    sep_row = len(s6_rows) + 1
    s6_rows.append({"cells": [("المواد الموضوعية الأربع المعزولة من «موسوعة المستشرقين» (مستقلة في thematic_entries.json)", 8)] + [("", 8)] * 6, "height": 26})
    s6_merges.append(f"A{sep_row}:G{sep_row}")

    for t in thematic:
        seq += 1
        sub_info = ""
        if t["sub_articles"]:
            sub_info = "\nالمواد الفرعية:\n" + "\n".join(
                f"- {sa['title_ar']} ({sa['line_range']}، {sa['word_count']} كلمة)" for sa in t["sub_articles"]
            )
        detail = f"{t['summary']}\nعدد الكلمات: {t['word_count']} كلمة | السطور: {t['line_range']} | فقرات المصدر: {t['sections']}{sub_info}"
        s6_rows.append({
            "cells": [
                (seq, 4),
                ("مادة موضوعية مستقلة", 19),
                (f"{t['thematic_id']} / {t['host_badawi_id']}", 4),
                (t["source_batch"], 4),
                (f"{t['title_ar']}\n({t['title_latin']})", 2),
                (detail, 2),
                (t["aqiqi_cross_reference"], 2),
            ],
        })

    sheet6 = {
        "name": "ملاحظات وتحقيق ومواد موضوعية",
        "widths": [7, 22, 18, 20, 28, 72, 34],
        "rows": s6_rows,
        "merges": s6_merges,
        "freeze_row": 1,
        "autofilter_ref": f"A1:{col_letter(len(s6_headers))}{sep_row - 1}",
    }

    sheets = [sheet1, sheet2, sheet3, sheet4, sheet5, sheet6]
    write_xlsx(sheets, XLSX_OUT)

    # Self-verify XLSX archive and XML validity
    with zipfile.ZipFile(XLSX_OUT, "r") as zf:
        names = zf.namelist()
        for nm in names:
            if nm.endswith(".xml") or nm.endswith(".rels"):
                ET.fromstring(zf.read(nm))
        wb_xml = ET.fromstring(zf.read("xl/workbook.xml"))
        ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
        wb_sheet_names = [el.attrib["name"] for el in wb_xml.findall(".//m:sheet", ns)]
        assert len(wb_sheet_names) == 6, f"Expected 6 sheets, got {len(wb_sheet_names)}"
        for sn in wb_sheet_names:
            assert len(sn) <= 31, f"Sheet name > 31 chars: {sn}"
        for i in range(1, 7):
            sxml = ET.fromstring(zf.read(f"xl/worksheets/sheet{i}.xml"))
            sv = sxml.find(".//m:sheetView", ns)
            assert sv is not None and sv.attrib.get("rightToLeft") == "1", f"Sheet {i} missing rightToLeft=1"
    print(f"Wrote & XML-verified {XLSX_OUT} ({XLSX_OUT.stat().st_size:,} bytes)")
    print(f"  Sheets ({len(sheets)}): " + " | ".join(f"{s['name']} ({len(s['rows'])} rows)" for s in sheets))


# ============================================================================
# 4. BUILD SINGLE-FILE RTL INTERACTIVE PORTAL (comparison/site/index.html)
# ============================================================================
def build_html_site(master: list[dict], batch_stats: list[dict], summary: dict, thematic: list[dict]) -> None:
    print("\n=== Step 4: Building single-file RTL interactive site ===")
    SITE_OUT.parent.mkdir(parents=True, exist_ok=True)

    payload = {
        "summary": summary,
        "batches": batch_stats,
        "entries": master,
        "thematic": thematic,
    }
    json_blob = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")

    html_doc = f"""<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>المقارنة العلمية الموثقة: موسوعة المستشرقين (بدوي) × المستشرقون (العقيقي)</title>
<meta name="description" content="بوابة تفاعلية محلية للمختصين تعرض مقارنة موثقة حرفيًّا لـ 282 ترجمة و4 مواد موضوعية بين موسوعة المستشرقين لعبد الرحمن بدوي والمستشرقون لنجيب العقيقي.">
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 64 64'%3E%3Crect width='64' height='64' rx='12' fill='%231f4e5f'/%3E%3Ctext x='50%25' y='55%25' dominant-baseline='middle' text-anchor='middle' font-family='serif' font-size='34' font-weight='bold' fill='%23f7f4ee'%3E%D9%85%3C/text%3E%3C/svg%3E">
<style>
  :root {{
    --bg: #f7f4ee;
    --surface: #ffffff;
    --surface-soft: #faf8f4;
    --ink: #19232d;
    --muted: #596572;
    --border: #ddd6c9;
    --border-strong: #c8bfb0;
    --accent: #1f4e5f;
    --accent-dark: #163a47;
    --accent-soft: #eaf1f4;
    --ochre: #9c6b2f;
    --ochre-soft: #fbf3e4;

    --t-date-bg: #fef3c7; --t-date-fg: #78350f;
    --t-title-bg: #e0f2fe; --t-title-fg: #0c4a6e;
    --t-role-bg: #dcfce7; --t-role-fg: #14532d;
    --t-fact-bg: #ffe4e6; --t-fact-fg: #881337;
    --t-orth-bg: #eef2f6; --t-orth-fg: #334155;
    --t-fram-bg: #fde68a; --t-fram-fg: #713f12;

    --radius: 8px;
    --shadow: 0 1px 3px rgba(25, 35, 45, 0.05), 0 4px 14px rgba(25, 35, 45, 0.03);
    --font-serif: "Amiri", "Traditional Arabic", "Noto Naskh Arabic", "Times New Roman", serif;
    --font-sans: "IBM Plex Sans Arabic", "Noto Sans Arabic", "Segoe UI", Tahoma, sans-serif;
  }}

  * {{ box-sizing: border-box; }}
  html {{ scroll-behavior: smooth; }}
  body {{
    margin: 0;
    background: var(--bg);
    color: var(--ink);
    font-family: var(--font-sans);
    line-height: 1.65;
    font-size: 15px;
  }}

  .container {{
    max-width: 1320px;
    margin: 0 auto;
    padding: 0 20px;
  }}

  /* Header */
  .site-header {{
    background: var(--surface);
    border-bottom: 1px solid var(--border);
    padding: 28px 0 22px;
  }}
  .header-inner {{
    display: flex;
    flex-wrap: wrap;
    justify-content: space-between;
    align-items: flex-end;
    gap: 16px;
  }}
  .site-header h1 {{
    margin: 0 0 6px;
    font-family: var(--font-serif);
    font-size: clamp(1.55rem, 2.5vw, 2.15rem);
    line-height: 1.3;
    color: var(--ink);
    letter-spacing: -0.01em;
  }}
  .site-subtitle {{
    margin: 0;
    color: var(--muted);
    font-size: 0.96rem;
    max-width: 780px;
  }}
  .header-meta {{
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    font-size: 0.84rem;
    color: var(--muted);
  }}
  .meta-chip {{
    background: var(--surface-soft);
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 5px 11px;
    white-space: nowrap;
  }}
  .meta-chip strong {{ color: var(--accent); }}

  /* Stats & Distribution */
  .overview {{
    margin: 20px 0 18px;
  }}
  .kpi-grid {{
    display: grid;
    grid-template-columns: repeat(4, minmax(0, 1fr));
    gap: 10px;
    margin-bottom: 14px;
  }}
  .kpi-card {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 12px 14px;
    box-shadow: var(--shadow);
  }}
  .kpi-val {{
    font-size: 1.55rem;
    font-weight: 700;
    color: var(--accent);
    line-height: 1.2;
    font-variant-numeric: tabular-nums;
  }}
  .kpi-lbl {{
    font-size: 0.82rem;
    color: var(--muted);
    margin-top: 3px;
  }}
  .kpi-sub {{
    font-size: 0.74rem;
    color: var(--ochre);
    margin-top: 2px;
  }}

  .dist-panel {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 14px 18px;
    box-shadow: var(--shadow);
  }}
  .dist-header {{
    display: flex;
    flex-wrap: wrap;
    justify-content: space-between;
    align-items: center;
    gap: 8px;
    margin-bottom: 12px;
  }}
  .dist-header h2 {{
    margin: 0;
    font-size: 0.96rem;
    color: var(--ink);
  }}
  .dist-hint {{
    font-size: 0.8rem;
    color: var(--muted);
  }}
  .dist-grid {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(230px, 1fr));
    gap: 10px 18px;
  }}
  .dist-row {{
    cursor: pointer;
    padding: 4px 6px;
    border-radius: 6px;
    border: 1px solid transparent;
    transition: background 0.15s ease, border-color 0.15s ease;
  }}
  .dist-row:hover {{
    background: var(--surface-soft);
    border-color: var(--border);
  }}
  .dist-row.active {{
    background: var(--accent-soft);
    border-color: var(--accent);
  }}
  .dist-top {{
    display: flex;
    justify-content: space-between;
    font-size: 0.84rem;
    margin-bottom: 4px;
  }}
  .dist-top .lbl {{ font-weight: 600; }}
  .dist-top .num {{ color: var(--muted); font-variant-numeric: tabular-nums; }}
  .bar-track {{
    height: 8px;
    background: #ece7dc;
    border-radius: 99px;
    overflow: hidden;
  }}
  .bar-fill {{
    height: 100%;
    border-radius: 99px;
  }}

  /* Collapsible batch summary */
  details.batch-details {{
    margin-top: 12px;
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    overflow: hidden;
  }}
  details.batch-details summary {{
    cursor: pointer;
    padding: 10px 16px;
    font-weight: 600;
    font-size: 0.9rem;
    color: var(--accent);
    list-style: none;
    display: flex;
    justify-content: space-between;
    align-items: center;
  }}
  details.batch-details summary::-webkit-details-marker {{ display: none; }}
  details.batch-details summary::after {{ content: "▾"; transition: transform 0.2s; }}
  details.batch-details[open] summary::after {{ transform: rotate(180deg); }}
  .table-scroll {{
    overflow-x: auto;
    border-top: 1px solid var(--border);
  }}
  table.stats-table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 0.83rem;
  }}
  table.stats-table th, table.stats-table td {{
    padding: 7px 10px;
    border-bottom: 1px solid var(--border);
    text-align: center;
    white-space: nowrap;
  }}
  table.stats-table th:first-child, table.stats-table td:first-child {{
    text-align: right;
  }}
  table.stats-table th {{
    background: var(--accent);
    color: #fff;
    font-weight: 600;
  }}
  table.stats-table tbody tr:nth-child(even) {{ background: var(--surface-soft); }}
  table.stats-table tbody tr.total-row {{
    background: var(--accent-soft);
    font-weight: 700;
  }}

  /* Tabs */
  .tabs-bar {{
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    margin: 22px 0 14px;
    border-bottom: 1px solid var(--border);
    padding-bottom: 10px;
  }}
  .tab-btn {{
    border: 1px solid var(--border);
    background: var(--surface);
    color: var(--ink);
    padding: 9px 18px;
    border-radius: 6px;
    font-family: inherit;
    font-size: 0.93rem;
    font-weight: 600;
    cursor: pointer;
    transition: all 0.15s ease;
  }}
  .tab-btn:hover {{ background: var(--surface-soft); border-color: var(--border-strong); }}
  .tab-btn.active {{
    background: var(--accent);
    color: #fff;
    border-color: var(--accent);
  }}
  .tab-count {{
    display: inline-block;
    margin-right: 6px;
    font-size: 0.8rem;
    opacity: 0.85;
    font-variant-numeric: tabular-nums;
  }}

  /* Filter Toolbar */
  .filter-bar {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 14px 16px;
    margin-bottom: 16px;
    box-shadow: var(--shadow);
  }}
  .filter-grid {{
    display: grid;
    grid-template-columns: minmax(220px, 2fr) repeat(auto-fit, minmax(150px, 1fr));
    gap: 10px;
    align-items: end;
  }}
  .field label {{
    display: block;
    font-size: 0.79rem;
    color: var(--muted);
    font-weight: 600;
    margin-bottom: 4px;
  }}
  .field input, .field select {{
    width: 100%;
    padding: 8px 10px;
    border: 1px solid var(--border-strong);
    border-radius: 6px;
    font-family: inherit;
    font-size: 0.9rem;
    background: #fff;
    color: var(--ink);
  }}
  .field input:focus, .field select:focus {{
    outline: 2px solid var(--accent);
    outline-offset: 1px;
    border-color: var(--accent);
  }}
  .filter-actions {{
    display: flex;
    flex-wrap: wrap;
    justify-content: space-between;
    align-items: center;
    gap: 10px;
    margin-top: 12px;
    padding-top: 10px;
    border-top: 1px solid var(--border);
  }}
  .results-info {{
    font-size: 0.88rem;
    color: var(--muted);
  }}
  .results-info strong {{ color: var(--ink); }}
  .btn-group {{ display: flex; gap: 8px; flex-wrap: wrap; }}
  .btn {{
    padding: 7px 14px;
    border-radius: 6px;
    font-family: inherit;
    font-size: 0.86rem;
    font-weight: 600;
    cursor: pointer;
    border: 1px solid var(--border-strong);
    background: var(--surface);
    color: var(--ink);
    transition: background 0.15s;
  }}
  .btn:hover {{ background: var(--surface-soft); }}
  .btn-primary {{
    background: var(--accent);
    border-color: var(--accent);
    color: #fff;
  }}
  .btn-primary:hover {{ background: var(--accent-dark); }}

  /* Badges */
  .badge {{
    display: inline-block;
    padding: 2px 9px;
    border-radius: 99px;
    font-size: 0.76rem;
    font-weight: 600;
    white-space: nowrap;
  }}
  .badge-both {{ background: var(--t-role-bg); color: var(--t-role-fg); }}
  .badge-badawi_only {{ background: var(--t-date-bg); color: var(--t-date-fg); }}
  .badge-date {{ background: var(--t-date-bg); color: var(--t-date-fg); }}
  .badge-title {{ background: var(--t-title-bg); color: var(--t-title-fg); }}
  .badge-role {{ background: var(--t-role-bg); color: var(--t-role-fg); }}
  .badge-fact {{ background: var(--t-fact-bg); color: var(--t-fact-fg); }}
  .badge-orthography {{ background: var(--t-orth-bg); color: var(--t-orth-fg); }}
  .badge-framing {{ background: var(--t-fram-bg); color: var(--t-fram-fg); }}
  .badge-batch {{ background: var(--surface-soft); color: var(--muted); border: 1px solid var(--border); }}
  .badge-id {{ background: var(--accent-soft); color: var(--accent); font-family: monospace; direction: ltr; unicode-bidi: isolate; }}

  /* Entry cards */
  .entries-list {{
    display: flex;
    flex-direction: column;
    gap: 12px;
  }}
  .entry-card {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    box-shadow: var(--shadow);
    overflow: hidden;
  }}
  .entry-summary {{
    width: 100%;
    text-align: right;
    background: transparent;
    border: 0;
    padding: 14px 18px;
    cursor: pointer;
    font-family: inherit;
    color: var(--ink);
    display: grid;
    grid-template-columns: 1fr auto;
    gap: 12px;
    align-items: center;
    transition: background 0.15s;
  }}
  .entry-summary:hover {{ background: var(--surface-soft); }}
  .entry-title-row {{
    display: flex;
    flex-wrap: wrap;
    align-items: baseline;
    gap: 8px 12px;
  }}
  .entry-ar {{
    font-family: var(--font-serif);
    font-size: 1.24rem;
    font-weight: 700;
    color: var(--ink);
  }}
  .entry-lat {{
    font-size: 0.9rem;
    color: var(--muted);
    direction: ltr;
    unicode-bidi: isolate;
  }}
  .entry-dates {{
    font-size: 0.85rem;
    color: var(--ochre);
    font-weight: 600;
    direction: ltr;
    unicode-bidi: isolate;
  }}
  .entry-meta-row {{
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 6px;
    margin-top: 7px;
  }}
  .entry-stats {{
    display: flex;
    gap: 10px;
    align-items: center;
    flex-wrap: wrap;
    justify-content: flex-end;
    font-size: 0.82rem;
    color: var(--muted);
  }}
  .entry-stat-pill {{
    background: var(--surface-soft);
    border: 1px solid var(--border);
    padding: 3px 9px;
    border-radius: 6px;
    white-space: nowrap;
  }}
  .entry-stat-pill strong {{ color: var(--ink); }}
  .chevron {{
    font-size: 1rem;
    color: var(--accent);
    transition: transform 0.2s;
  }}
  .entry-card.open .chevron {{ transform: rotate(180deg); }}

  .entry-body {{
    border-top: 1px solid var(--border);
    padding: 18px;
    background: #fcfbf8;
  }}
  .source-strip {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(260px, 1fr));
    gap: 10px;
    margin-bottom: 16px;
  }}
  .source-box {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 10px 14px;
    font-size: 0.86rem;
  }}
  .source-box strong {{ color: var(--accent); display: block; margin-bottom: 3px; }}
  .stance-box {{
    background: var(--accent-soft);
    border: 1px solid #c9dce3;
    border-radius: 6px;
    padding: 11px 14px;
    margin-bottom: 16px;
    font-size: 0.91rem;
  }}
  .stance-box strong {{ color: var(--accent-dark); }}

  .section-h3 {{
    margin: 16px 0 9px;
    font-size: 0.96rem;
    color: var(--accent-dark);
    border-bottom: 1px solid var(--border);
    padding-bottom: 4px;
  }}

  /* Side-by-side quote cards */
  .disc-list {{
    display: flex;
    flex-direction: column;
    gap: 10px;
  }}
  .disc-card {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 12px 14px;
  }}
  .disc-head {{
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 8px;
    margin-bottom: 9px;
    font-size: 0.88rem;
  }}
  .disc-field {{ font-weight: 700; color: var(--ink); }}
  .disc-parent {{
    margin-right: auto;
    font-size: 0.82rem;
    color: var(--muted);
  }}
  .quotes-grid {{
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 10px;
    margin-bottom: 9px;
  }}
  .quote-col {{
    background: var(--surface-soft);
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 9px 12px;
    font-family: var(--font-serif);
    font-size: 0.98rem;
    line-height: 1.7;
  }}
  .quote-label {{
    font-family: var(--font-sans);
    font-size: 0.75rem;
    font-weight: 700;
    color: var(--accent);
    margin-bottom: 4px;
    display: block;
  }}
  .quote-col.aqiqi .quote-label {{ color: var(--ochre); }}
  .assessment {{
    font-size: 0.87rem;
    color: var(--ink);
    background: #fff;
    padding-top: 6px;
    border-top: 1px dashed var(--border);
  }}
  .assessment strong {{ color: var(--accent); }}
  .pdf-tag {{
    font-size: 0.74rem;
    color: var(--muted);
    margin-right: 6px;
  }}

  /* Unique facts two-column */
  .unique-grid {{
    display: grid;
    grid-template-columns: 1fr 1fr;
    gap: 12px;
    margin-top: 6px;
  }}
  .unique-col {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 12px 14px;
  }}
  .unique-col h4 {{
    margin: 0 0 8px;
    font-size: 0.9rem;
    color: var(--accent);
  }}
  .unique-col.aqiqi h4 {{ color: var(--ochre); }}
  .unique-col ul {{
    margin: 0;
    padding-right: 18px;
    font-size: 0.88rem;
  }}
  .unique-col li {{ margin-bottom: 5px; }}
  .empty-note {{ font-size: 0.85rem; color: var(--muted); font-style: italic; }}

  /* Specialist notes */
  .notes-list {{
    display: flex;
    flex-direction: column;
    gap: 7px;
    margin: 0;
    padding: 0;
    list-style: none;
  }}
  .note-item {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 9px 12px;
    font-size: 0.87rem;
  }}
  .note-item.bleed {{
    background: #fff5f5;
    border-color: #f1c6cb;
  }}
  .note-item.thematic {{
    background: #f0f8fc;
    border-color: #c2dff0;
  }}
  .note-item.defect {{
    background: #fffbeb;
    border-color: #f2dfb1;
  }}

  /* Thematic cards */
  .thematic-card {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 20px 22px;
    margin-bottom: 16px;
    box-shadow: var(--shadow);
  }}
  .thematic-card h3 {{
    margin: 0 0 4px;
    font-family: var(--font-serif);
    font-size: 1.4rem;
    color: var(--ink);
  }}
  .thematic-lat {{
    font-size: 0.88rem;
    color: var(--muted);
    direction: ltr;
    unicode-bidi: isolate;
    margin-bottom: 10px;
  }}
  .thematic-meta {{
    display: flex;
    flex-wrap: wrap;
    gap: 8px;
    margin-bottom: 12px;
    font-size: 0.82rem;
  }}
  .topics-wrap {{
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
    margin: 10px 0 12px;
  }}
  .topic-chip {{
    background: var(--ochre-soft);
    color: #6b4719;
    border: 1px solid #ead8b8;
    border-radius: 99px;
    padding: 2px 10px;
    font-size: 0.8rem;
  }}
  details.verbatim-box {{
    margin-top: 12px;
    border: 1px solid var(--border);
    border-radius: 6px;
    background: var(--surface-soft);
  }}
  details.verbatim-box summary {{
    cursor: pointer;
    padding: 9px 14px;
    font-weight: 600;
    font-size: 0.88rem;
    color: var(--accent);
  }}
  .verbatim-text {{
    padding: 12px 16px;
    border-top: 1px solid var(--border);
    white-space: pre-wrap;
    font-family: var(--font-serif);
    font-size: 1rem;
    line-height: 1.85;
    max-height: 460px;
    overflow-y: auto;
    background: #fff;
  }}

  /* Pagination */
  .pagination {{
    display: flex;
    flex-wrap: wrap;
    justify-content: center;
    align-items: center;
    gap: 8px;
    margin: 22px 0 36px;
  }}
  .page-info {{
    font-size: 0.88rem;
    color: var(--muted);
    padding: 0 10px;
  }}

  .site-footer {{
    background: var(--surface);
    border-top: 1px solid var(--border);
    padding: 18px 0;
    margin-top: 28px;
    font-size: 0.84rem;
    color: var(--muted);
    text-align: center;
  }}

  .hidden {{ display: none !important; }}
  .empty-state {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: var(--radius);
    padding: 32px;
    text-align: center;
    color: var(--muted);
  }}

  @media (max-width: 820px) {{
    .kpi-grid {{ grid-template-columns: repeat(2, minmax(0, 1fr)); }}
    .quotes-grid, .unique-grid {{ grid-template-columns: 1fr; }}
    .entry-summary {{ grid-template-columns: 1fr; }}
    .entry-stats {{ justify-content: flex-start; }}
    .filter-grid {{ grid-template-columns: 1fr 1fr; }}
  }}
  @media (max-width: 520px) {{
    .filter-grid {{ grid-template-columns: 1fr; }}
    .container {{ padding: 0 12px; }}
  }}
</style>
</head>
<body>

<header class="site-header">
  <div class="container">
    <div class="header-inner">
      <div>
        <h1>المقارنة العلمية الموثقة: «موسوعة المستشرقين» × «المستشرقون»</h1>
        <p class="site-subtitle">بوابة بحث وتحقيق محلية للمختصين تقابل تراجم عبد الرحمن بدوي بموسوعة نجيب العقيقي اقتباسًا حرفيًّا، مع عزل التراجم المتسللة والمواد الموضوعية.</p>
      </div>
      <div class="header-meta">
        <span class="meta-chip"><strong>282</strong> ترجمة مدققة</span>
        <span class="meta-chip"><strong>100%</strong> اقتباسات حرفية</span>
        <span class="meta-chip"><strong>0</strong> أخطاء تدقيق</span>
      </div>
    </div>
  </div>
</header>

<main class="container">
  <section class="overview" aria-label="الملخص الإحصائي الكلي">
    <div class="kpi-grid" id="kpi-grid"></div>
    <div class="dist-panel">
      <div class="dist-header">
        <h2>توزيع التناقضات الموثقة حسب النوع</h2>
        <span class="dist-hint">اضغط على أي نوع لتصفية التراجم والتناقضات مباشرةً</span>
      </div>
      <div class="dist-grid" id="dist-grid"></div>
    </div>

    <details class="batch-details" id="batch-summary-details">
      <summary>جدول التفصيل الكامل للدفعات والملاحق الـ 11 (اضغط للفتح أو الإغلاق)</summary>
      <div class="table-scroll">
        <table class="stats-table" id="batch-stats-table"></table>
      </div>
    </details>
  </section>

  <nav class="tabs-bar" aria-label="أقسام البوابة">
    <button type="button" class="tab-btn active" id="tab-entries" data-tab="entries">التراجم والمقارنات <span class="tab-count" id="tab-entries-count"></span></button>
    <button type="button" class="tab-btn" id="tab-discs" data-tab="discs">سجل التناقضات الموثقة <span class="tab-count" id="tab-discs-count"></span></button>
    <button type="button" class="tab-btn" id="tab-thematic" data-tab="thematic">المواد الموضوعية المعزولة <span class="tab-count" id="tab-thematic-count"></span></button>
  </nav>

  <section class="filter-bar" id="filter-bar" aria-label="أدوات البحث والتصفية">
    <div class="filter-grid">
      <div class="field">
        <label for="search-input">بحث شامل (عربي مطبَّع، لاتيني، اقتباس، حقل، تقييم، ملاحظة)</label>
        <input id="search-input" type="search" placeholder="مثال: بروكلمان، فهرس، 1854، نلينو، LITTMANN...">
      </div>
      <div class="field">
        <label for="filter-match">حالة المطابقة</label>
        <select id="filter-match">
          <option value="all">جميع الحالات</option>
          <option value="both">مشترك في الكتابين</option>
          <option value="badawi_only">منفرد ببدوي</option>
        </select>
      </div>
      <div class="field">
        <label for="filter-disc-type">نوع التناقض</label>
        <select id="filter-disc-type">
          <option value="all">جميع الأنواع</option>
          <option value="date">تاريخ (date)</option>
          <option value="fact">واقعة (fact)</option>
          <option value="orthography">رسم إملائي (orthography)</option>
          <option value="title">عنوان (title)</option>
          <option value="role">منصب ودور (role)</option>
          <option value="framing">نبرة وتأطير (framing)</option>
        </select>
      </div>
      <div class="field">
        <label for="filter-author">التغطية / المؤلف</label>
        <select id="filter-author">
          <option value="all">الكل</option>
          <option value="badawi_unique">ينفرد بدوي بتفاصيل</option>
          <option value="aqiqi_unique">ينفرد العقيقي بتفاصيل</option>
          <option value="has_discs">تضم تناقضات موثقة</option>
          <option value="has_notes">تضم ملاحظات تحقيق للمختصين</option>
          <option value="addendum_only">تراجم الملاحق المستدرَكة فقط</option>
        </select>
      </div>
      <div class="field">
        <label for="filter-batch">الدفعة المصدرية</label>
        <select id="filter-batch">
          <option value="all">كل الدفعات والملاحق (11)</option>
        </select>
      </div>
      <div class="field" id="sort-field-wrap">
        <label for="filter-sort">ترتيب النتائج</label>
        <select id="filter-sort">
          <option value="default">الترتيب التسلسلي الأصلي</option>
          <option value="discs_desc">الأكثر تناقضات</option>
          <option value="ar_asc">الاسم العربي (أ–ي)</option>
          <option value="lat_asc">الاسم اللاتيني (A–Z)</option>
          <option value="bwc_desc">الأطول عند بدوي</option>
          <option value="awc_desc">الأطول عند العقيقي</option>
        </select>
      </div>
    </div>
    <div class="filter-actions">
      <div class="results-info" id="results-info">جارٍ التحميل...</div>
      <div class="btn-group">
        <button type="button" class="btn" id="btn-expand-page" title="فتح أو طي جميع بطاقات الصفحة الحالية">فتح الكل بالصفحة</button>
        <button type="button" class="btn" id="btn-export-csv">تصدير النتائج CSV</button>
        <button type="button" class="btn btn-primary" id="btn-reset">إعادة ضبط المرشّحات</button>
      </div>
    </div>
  </section>

  <section id="view-entries" aria-label="قائمة التراجم">
    <div class="entries-list" id="entries-container"></div>
    <div class="pagination" id="entries-pagination"></div>
  </section>

  <section id="view-discs" class="hidden" aria-label="سجل التناقضات">
    <div class="disc-list" id="discs-container"></div>
    <div class="pagination" id="discs-pagination"></div>
  </section>

  <section id="view-thematic" class="hidden" aria-label="المواد الموضوعية المعزولة">
    <div id="thematic-container"></div>
  </section>
</main>

<footer class="site-footer">
  <div class="container">
    مستودع المقارنة العلمية (مجلد <code>comparison/</code>) — جميع الاقتباسات مدققة آليًّا حرفيًّا داخل <code>mawsuah_entries.jsonl</code> و<code>aqiqi_pages.jsonl</code> · قيمة <code>pdf_verified = false</code> بانتظار المراجعة على الطبعة المصوّرة.
  </div>
</footer>

<script id="app-data" type="application/json">{json_blob}</script>
<script>
(function() {{
  "use strict";
  const DATA = JSON.parse(document.getElementById("app-data").textContent);
  const SUMMARY = DATA.summary;
  const BATCHES = DATA.batches;
  const ENTRIES = DATA.entries;
  const THEMATIC = DATA.thematic;

  const DISC_ORDER = ["date", "fact", "orthography", "title", "role", "framing"];
  const DISC_AR = {{
    date: "تاريخ",
    title: "عنوان",
    role: "منصب ودور",
    fact: "واقعة",
    orthography: "رسم إملائي",
    framing: "نبرة وتأطير"
  }};
  const DISC_COLOR = {{
    date: "#d97706",
    fact: "#be123c",
    orthography: "#475569",
    title: "#0284c7",
    role: "#15803d",
    framing: "#b45309"
  }};
  const MATCH_AR = {{
    both: "مشترك في الكتابين",
    badawi_only: "منفرد ببدوي",
    aqiqi_only: "منفرد بالعقيقي"
  }};
  const BATCH_MAP = Object.fromEntries(BATCHES.map(b => [b.batch, b.label]));

  function esc(str) {{
    if (str === null || str === undefined) return "";
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }}

  function normAr(s) {{
    return (s || "")
      .toString()
      .toLowerCase()
      .replace(/[\\u064B-\\u065F\\u0670\\u0640]/g, "")
      .replace(/[أإآٱ]/g, "ا")
      .replace(/ة/g, "ه")
      .replace(/ى/g, "ي")
      .replace(/پ/g, "ب")
      .replace(/گ/g, "ك")
      .replace(/چ/g, "ج")
      .replace(/\\s+/g, " ")
      .trim();
  }}

  function fmtNum(n) {{
    return Number(n).toLocaleString("en-US");
  }}

  function fmtAqiqiRef(a) {{
    if (!a || a.volume === null || a.volume === undefined) return "غير موجود";
    const pgs = a.pages || [];
    if (!pgs.length) return "ج" + a.volume;
    if (pgs.length === 1) return "ج" + a.volume + " ص" + pgs[0];
    let contig = true;
    for (let i = 1; i < pgs.length; i++) if (pgs[i] !== pgs[i - 1] + 1) {{ contig = false; break; }}
    return "ج" + a.volume + " ص" + (contig ? (pgs[0] + "–" + pgs[pgs.length - 1]) : pgs.join(", "));
  }}

  // Precompute normalized search blobs & flat discrepancy list
  const FLAT_DISCS = [];
  ENTRIES.forEach((e, idx) => {{
    e._order = idx;
    e._discTypes = new Set(e.discrepancies.map(d => d.type));
    e._search = normAr([
      e.entity_id, e.source_batch, e.arabic_name, e.latin_name, e.dates,
      e.sources.badawi.id, e.stance_comparison,
      ...e.badawi_unique, ...e.aqiqi_unique, ...e.specialist_notes,
      ...e.discrepancies.flatMap(d => [d.field, d.badawi_quote, d.aqiqi_quote, d.assessment, d.type, DISC_AR[d.type]])
    ].join(" "));
    e.discrepancies.forEach((d, di) => {{
      FLAT_DISCS.push({{
        entry: e,
        disc: d,
        key: e.entity_id + "#" + di,
        _search: normAr([
          e.entity_id, e.source_batch, e.arabic_name, e.latin_name,
          d.type, DISC_AR[d.type], d.field, d.badawi_quote, d.aqiqi_quote, d.assessment
        ].join(" "))
      }});
    }});
  }});

  // State
  const state = {{
    tab: "entries",
    search: "",
    match: "all",
    discType: "all",
    author: "all",
    batch: "all",
    sort: "default",
    entryPage: 1,
    discPage: 1,
    pageSizeEntries: 24,
    pageSizeDiscs: 40,
    openIds: new Set()
  }};

  // Populate Overview KPIs
  function renderOverview() {{
    const kpis = [
      {{ lbl: "إجمالي التراجم المدققة", val: fmtNum(SUMMARY.total_entries), sub: SUMMARY.main_entries + " أصلية + " + SUMMARY.addendum_entries + " مستدرَكة" }},
      {{ lbl: "المشترك في الكتابين", val: fmtNum(SUMMARY.both), sub: ((SUMMARY.both / SUMMARY.total_entries) * 100).toFixed(1) + "% من الإجمالي" }},
      {{ lbl: "منفرد ببدوي", val: fmtNum(SUMMARY.badawi_only), sub: "عقيقي: 0 ترجمة" }},
      {{ lbl: "التناقضات الموثقة", val: fmtNum(SUMMARY.discrepancies), sub: "6 تصنيفات علمية" }},
      {{ lbl: "اقتباسات حرفية متحققة", val: "100%", sub: fmtNum(SUMMARY.quotes_passed) + " / " + fmtNum(SUMMARY.quotes_total) }},
      {{ lbl: "انفرادات بدوي", val: fmtNum(SUMMARY.badawi_unique), sub: "تفصيل موثق" }},
      {{ lbl: "انفرادات العقيقي", val: fmtNum(SUMMARY.aqiqi_unique), sub: "تفصيل موثق" }},
      {{ lbl: "مواد موضوعية معزولة", val: fmtNum(SUMMARY.thematic_entries_count), sub: "مستقلة عن التراجم" }}
    ];
    document.getElementById("kpi-grid").innerHTML = kpis.map(k =>
      `<div class="kpi-card"><div class="kpi-val">${{esc(k.val)}}</div><div class="kpi-lbl">${{esc(k.lbl)}}</div><div class="kpi-sub">${{esc(k.sub)}}</div></div>`
    ).join("");

    // Distribution bars
    const maxCnt = Math.max(...DISC_ORDER.map(t => SUMMARY.by_type[t]));
    document.getElementById("dist-grid").innerHTML = DISC_ORDER.map(t => {{
      const c = SUMMARY.by_type[t];
      const pct = ((c / SUMMARY.discrepancies) * 100).toFixed(1);
      const w = ((c / maxCnt) * 100).toFixed(1);
      const act = state.discType === t ? " active" : "";
      return `<div class="dist-row${{act}}" data-disc-type="${{t}}" role="button" tabindex="0">
        <div class="dist-top"><span class="lbl">${{DISC_AR[t]}} <small style="color:var(--muted)">(${{t}})</small></span><span class="num">${{fmtNum(c)}} · ${{pct}}%</span></div>
        <div class="bar-track"><div class="bar-fill" style="width:${{w}}%;background:${{DISC_COLOR[t]}}"></div></div>
      </div>`;
    }}).join("");

    document.querySelectorAll("#dist-grid .dist-row").forEach(el => {{
      const trigger = () => {{
        const t = el.getAttribute("data-disc-type");
        state.discType = (state.discType === t) ? "all" : t;
        document.getElementById("filter-disc-type").value = state.discType;
        state.entryPage = 1;
        state.discPage = 1;
        if (state.tab === "thematic") switchTab("entries");
        renderAll();
      }};
      el.addEventListener("click", trigger);
      el.addEventListener("keydown", ev => {{ if (ev.key === "Enter" || ev.key === " ") {{ ev.preventDefault(); trigger(); }} }});
    }});
  }}

  function renderBatchTable() {{
    const headers = ["الدفعة / الملحق", "العدد", "مشترك", "بدوي فقط", "التناقضات", "تاريخ", "واقعة", "رسم إملائي", "عنوان", "منصب ودور", "نبرة وتأطير", "انفراد بدوي", "انفراد العقيقي", "اقتباسات"];
    const thead = "<thead><tr>" + headers.map(h => `<th>${{h}}</th>`).join("") + "</tr></thead>";
    const rows = BATCHES.map(b => `<tr>
      <td>${{esc(b.label)}}</td>
      <td>${{b.total}}</td><td>${{b.both}}</td><td>${{b.badawi_only}}</td>
      <td><strong>${{b.discrepancies}}</strong></td>
      <td>${{b.by_type.date}}</td><td>${{b.by_type.fact}}</td><td>${{b.by_type.orthography}}</td>
      <td>${{b.by_type.title}}</td><td>${{b.by_type.role}}</td><td>${{b.by_type.framing}}</td>
      <td>${{b.badawi_unique}}</td><td>${{b.aqiqi_unique}}</td>
      <td>${{b.quotes_passed}}/${{b.quotes_total}}</td>
    </tr>`).join("");
    const totalRow = `<tr class="total-row">
      <td>الإجمالي الكلي (11 ملفًا)</td>
      <td>${{SUMMARY.total_entries}}</td><td>${{SUMMARY.both}}</td><td>${{SUMMARY.badawi_only}}</td>
      <td>${{fmtNum(SUMMARY.discrepancies)}}</td>
      <td>${{SUMMARY.by_type.date}}</td><td>${{SUMMARY.by_type.fact}}</td><td>${{SUMMARY.by_type.orthography}}</td>
      <td>${{SUMMARY.by_type.title}}</td><td>${{SUMMARY.by_type.role}}</td><td>${{SUMMARY.by_type.framing}}</td>
      <td>${{fmtNum(SUMMARY.badawi_unique)}}</td><td>${{fmtNum(SUMMARY.aqiqi_unique)}}</td>
      <td>${{fmtNum(SUMMARY.quotes_passed)}}/${{fmtNum(SUMMARY.quotes_total)}}</td>
    </tr>`;
    document.getElementById("batch-stats-table").innerHTML = thead + "<tbody>" + rows + totalRow + "</tbody>";
  }}

  function populateBatchSelect() {{
    const sel = document.getElementById("filter-batch");
    sel.innerHTML = `<option value="all">كل الدفعات والملاحق (${{BATCHES.length}})</option>` +
      BATCHES.map(b => `<option value="${{esc(b.batch)}}">${{esc(b.label)}}</option>`).join("");
  }}

  function getFilteredEntries() {{
    const q = normAr(state.search);
    const arr = ENTRIES.filter(e => {{
      if (state.match !== "all" && e.match_status !== state.match) return false;
      if (state.batch !== "all" && e.source_batch !== state.batch) return false;
      if (state.discType !== "all" && !e._discTypes.has(state.discType)) return false;
      if (state.author === "badawi_unique" && e.badawi_unique.length === 0) return false;
      if (state.author === "aqiqi_unique" && e.aqiqi_unique.length === 0) return false;
      if (state.author === "has_discs" && e.discrepancies.length === 0) return false;
      if (state.author === "has_notes" && e.specialist_notes.length === 0) return false;
      if (state.author === "addendum_only" && !e.source_batch.includes("addendum")) return false;
      if (q && !e._search.includes(q)) return false;
      return true;
    }});
    switch (state.sort) {{
      case "discs_desc": arr.sort((a, b) => b.discrepancies.length - a.discrepancies.length || a._order - b._order); break;
      case "ar_asc": arr.sort((a, b) => a.arabic_name.localeCompare(b.arabic_name, "ar")); break;
      case "lat_asc": arr.sort((a, b) => a.latin_name.localeCompare(b.latin_name, "en")); break;
      case "bwc_desc": arr.sort((a, b) => b.sources.badawi.word_count - a.sources.badawi.word_count); break;
      case "awc_desc": arr.sort((a, b) => b.sources.aqiqi.word_count - a.sources.aqiqi.word_count); break;
      default: arr.sort((a, b) => a._order - b._order);
    }}
    return arr;
  }}

  function getFilteredDiscs() {{
    const q = normAr(state.search);
    return FLAT_DISCS.filter(item => {{
      const e = item.entry;
      const d = item.disc;
      if (state.match !== "all" && e.match_status !== state.match) return false;
      if (state.batch !== "all" && e.source_batch !== state.batch) return false;
      if (state.discType !== "all" && d.type !== state.discType) return false;
      if (state.author === "badawi_unique" && e.badawi_unique.length === 0) return false;
      if (state.author === "aqiqi_unique" && e.aqiqi_unique.length === 0) return false;
      if (state.author === "has_notes" && e.specialist_notes.length === 0) return false;
      if (state.author === "addendum_only" && !e.source_batch.includes("addendum")) return false;
      if (q && !item._search.includes(q)) return false;
      return true;
    }});
  }}

  function noteClass(note) {{
    if (note.includes("ترجمة متسللة")) return "bleed";
    if (note.includes("مادة موضوعية")) return "thematic";
    if (note.includes("badawi_222") || note.includes("OCR") || note.includes("تلف سطري") || note.includes("إبدال صفحات") || note.includes("مبتور")) return "defect";
    return "";
  }}

  function renderDiscCard(d, parentEntry) {{
    const parentHtml = parentEntry
      ? `<span class="disc-parent"><span class="badge badge-id">${{esc(parentEntry.entity_id)}}</span> ${{esc(parentEntry.arabic_name)}} · ${{esc(fmtAqiqiRef(parentEntry.sources.aqiqi))}}</span>`
      : "";
    return `<div class="disc-card">
      <div class="disc-head">
        <span class="badge badge-${{d.type}}">${{DISC_AR[d.type]}}</span>
        <span class="disc-field">${{esc(d.field)}}</span>
        <span class="pdf-tag">(PDF غير محقق)</span>
        ${{parentHtml}}
      </div>
      <div class="quotes-grid">
        <div class="quote-col badawi">
          <span class="quote-label">اقتباس بدوي الحرفي</span>
          ${{esc(d.badawi_quote)}}
        </div>
        <div class="quote-col aqiqi">
          <span class="quote-label">اقتباس العقيقي الحرفي</span>
          ${{esc(d.aqiqi_quote)}}
        </div>
      </div>
      <div class="assessment"><strong>التقييم العلمي:</strong> ${{esc(d.assessment)}}</div>
    </div>`;
  }}

  function renderEntryDetail(e) {{
    const b = e.sources.badawi;
    const a = e.sources.aqiqi;
    const discs = state.discType === "all"
      ? e.discrepancies
      : e.discrepancies.filter(d => d.type === state.discType);
    const discsHtml = e.discrepancies.length
      ? (discs.length
          ? `<div class="disc-list">${{discs.map(d => renderDiscCard(d, null)).join("")}}</div>`
          : `<p class="empty-note">لا توجد تناقضات من النوع المحدد (${{DISC_AR[state.discType]}}) في هذه الترجمة.</p>`)
      : `<p class="empty-note">لا توجد تناقضات (الترجمة منفردة عند بدوي أو لم يُرصد فيها تباين).</p>`;

    const buHtml = e.badawi_unique.length
      ? `<ul>${{e.badawi_unique.map(x => `<li>${{esc(x)}}</li>`).join("")}}</ul>`
      : `<p class="empty-note">لا توجد تفاصيل منفردة مسجلة.</p>`;
    const auHtml = e.aqiqi_unique.length
      ? `<ul>${{e.aqiqi_unique.map(x => `<li>${{esc(x)}}</li>`).join("")}}</ul>`
      : `<p class="empty-note">${{e.match_status === "badawi_only" ? "غير وارد عند العقيقي." : "لا توجد تفاصيل منفردة مسجلة."}}</p>`;

    const notesHtml = e.specialist_notes.length
      ? `<ul class="notes-list">${{e.specialist_notes.map(n => `<li class="note-item ${{noteClass(n)}}">${{esc(n)}}</li>`).join("")}}</ul>`
      : `<p class="empty-note">لا توجد ملاحظات تحقيق إضافية.</p>`;

    return `<div class="entry-body">
      <div class="source-strip">
        <div class="source-box"><strong>موسوعة المستشرقين — عبد الرحمن بدوي</strong>المعرّف: <code>${{esc(b.id)}}</code> · الفقرات: <code>${{esc(b.sections)}}</code> · عدد الكلمات: <strong>${{fmtNum(b.word_count)}}</strong></div>
        <div class="source-box"><strong>المستشرقون — نجيب العقيقي</strong><span>الموضع: <strong>${{esc(fmtAqiqiRef(a))}}</strong></span> <span style="white-space:nowrap">· عدد الكلمات: <strong>${{fmtNum(a.word_count)}}</strong></span></div>
      </div>
      <div class="stance-box"><strong>مقارنة النبرة والتقويم:</strong> ${{esc(e.stance_comparison)}}</div>
      <h3 class="section-h3">التناقضات الموثقة اقتباسًا حرفيًّا (${{discs.length}} من ${{e.discrepancies.length}})</h3>
      ${{discsHtml}}
      <h3 class="section-h3">التفاصيل المنفردة بعد قراءة الترجمتين كاملتين</h3>
      <div class="unique-grid">
        <div class="unique-col badawi"><h4>انفرادات بدوي (${{e.badawi_unique.length}})</h4>${{buHtml}}</div>
        <div class="unique-col aqiqi"><h4>انفرادات العقيقي (${{e.aqiqi_unique.length}})</h4>${{auHtml}}</div>
      </div>
      <h3 class="section-h3">ملاحظات المختصين ومواضع التحقيق (${{e.specialist_notes.length}})</h3>
      ${{notesHtml}}
    </div>`;
  }}

  function renderPagination(elId, page, totalItems, pageSize, onPage) {{
    const el = document.getElementById(elId);
    const totalPages = Math.max(1, Math.ceil(totalItems / pageSize));
    if (totalPages <= 1) {{ el.innerHTML = ""; return; }}
    el.innerHTML = `
      <button type="button" class="btn" id="${{elId}}-first" ${{page <= 1 ? "disabled" : ""}}>الأولى</button>
      <button type="button" class="btn" id="${{elId}}-prev" ${{page <= 1 ? "disabled" : ""}}>السابقة</button>
      <span class="page-info">صفحة <strong>${{page}}</strong> من <strong>${{totalPages}}</strong> (إجمالي ${{fmtNum(totalItems)}})</span>
      <button type="button" class="btn" id="${{elId}}-next" ${{page >= totalPages ? "disabled" : ""}}>التالية</button>
      <button type="button" class="btn" id="${{elId}}-last" ${{page >= totalPages ? "disabled" : ""}}>الأخيرة</button>
    `;
    const bind = (suffix, p) => {{
      const b = document.getElementById(elId + suffix);
      if (b && !b.disabled) b.addEventListener("click", () => {{ onPage(p); window.scrollTo({{ top: 260, behavior: "smooth" }}); }});
    }};
    bind("-first", 1);
    bind("-prev", page - 1);
    bind("-next", page + 1);
    bind("-last", totalPages);
  }}

  function renderEntries(filtered) {{
    const container = document.getElementById("entries-container");
    const totalPages = Math.max(1, Math.ceil(filtered.length / state.pageSizeEntries));
    if (state.entryPage > totalPages) state.entryPage = totalPages;
    const start = (state.entryPage - 1) * state.pageSizeEntries;
    const slice = filtered.slice(start, start + state.pageSizeEntries);

    if (!slice.length) {{
      container.innerHTML = `<div class="empty-state">لا توجد تراجم تطابق معايير البحث الحالية. جرّب إعادة ضبط المرشّحات.</div>`;
      document.getElementById("entries-pagination").innerHTML = "";
      return;
    }}

    container.innerHTML = slice.map(e => {{
      const isOpen = state.openIds.has(e.entity_id);
      const typeCounts = {{}};
      e.discrepancies.forEach(d => {{ typeCounts[d.type] = (typeCounts[d.type] || 0) + 1; }});
      const typeBadges = Object.keys(typeCounts).map(t => `<span class="badge badge-${{t}}">${{DISC_AR[t]}} ${{typeCounts[t]}}</span>`).join("");
      return `<article class="entry-card${{isOpen ? " open" : ""}}" data-eid="${{esc(e.entity_id)}}">
        <button type="button" class="entry-summary" aria-expanded="${{isOpen}}">
          <div>
            <div class="entry-title-row">
              <span class="badge badge-id">${{esc(e.entity_id)}}</span>
              <span class="entry-ar">${{esc(e.arabic_name)}}</span>
              <span class="entry-lat">${{esc(e.latin_name)}}</span>
              <span class="entry-dates">${{esc(e.dates)}}</span>
            </div>
            <div class="entry-meta-row">
              <span class="badge badge-${{e.match_status}}">${{MATCH_AR[e.match_status]}}</span>
              <span class="badge badge-batch">${{esc(BATCH_MAP[e.source_batch] || e.source_batch)}}</span>
              ${{typeBadges}}
            </div>
          </div>
          <div class="entry-stats">
            <span class="entry-stat-pill">تناقضات: <strong>${{e.discrepancies.length}}</strong></span>
            <span class="entry-stat-pill">بدوي: <strong>${{e.badawi_unique.length}}</strong></span>
            <span class="entry-stat-pill">العقيقي: <strong>${{e.aqiqi_unique.length}}</strong></span>
            <span class="chevron" aria-hidden="true">▾</span>
          </div>
        </button>
        ${{isOpen ? renderEntryDetail(e) : ""}}
      </article>`;
    }}).join("");

    container.querySelectorAll(".entry-card").forEach(card => {{
      const btn = card.querySelector(".entry-summary");
      const eid = card.getAttribute("data-eid");
      btn.addEventListener("click", () => {{
        if (state.openIds.has(eid)) {{
          state.openIds.delete(eid);
          card.classList.remove("open");
          btn.setAttribute("aria-expanded", "false");
          const body = card.querySelector(".entry-body");
          if (body) body.remove();
        }} else {{
          state.openIds.add(eid);
          card.classList.add("open");
          btn.setAttribute("aria-expanded", "true");
          const entry = ENTRIES.find(x => x.entity_id === eid);
          card.insertAdjacentHTML("beforeend", renderEntryDetail(entry));
        }}
      }});
    }});

    renderPagination("entries-pagination", state.entryPage, filtered.length, state.pageSizeEntries, p => {{
      state.entryPage = p;
      renderAll();
    }});
  }}

  function renderDiscs(filtered) {{
    const container = document.getElementById("discs-container");
    const totalPages = Math.max(1, Math.ceil(filtered.length / state.pageSizeDiscs));
    if (state.discPage > totalPages) state.discPage = totalPages;
    const start = (state.discPage - 1) * state.pageSizeDiscs;
    const slice = filtered.slice(start, start + state.pageSizeDiscs);

    if (!slice.length) {{
      container.innerHTML = `<div class="empty-state">لا توجد تناقضات تطابق معايير البحث الحالية.</div>`;
      document.getElementById("discs-pagination").innerHTML = "";
      return;
    }}

    container.innerHTML = slice.map(item => renderDiscCard(item.disc, item.entry)).join("");
    renderPagination("discs-pagination", state.discPage, filtered.length, state.pageSizeDiscs, p => {{
      state.discPage = p;
      renderAll();
    }});
  }}

  function renderThematic() {{
    const container = document.getElementById("thematic-container");
    container.innerHTML = THEMATIC.map(t => {{
      const topics = t.key_topics.map(k => `<span class="topic-chip">${{esc(k)}}</span>`).join("");
      let subsHtml = "";
      if (t.sub_articles && t.sub_articles.length) {{
        subsHtml = `<h3 class="section-h3">الأقسام / المواد الفرعية (${{t.sub_articles.length}})</h3>` +
          t.sub_articles.map(sa => {{
            const textBlock = sa.verbatim_text
              ? `<details class="verbatim-box"><summary>عرض النص الحرفي: ${{esc(sa.title_ar)}} (${{fmtNum(sa.word_count)}} كلمة)</summary><div class="verbatim-text">${{esc(sa.verbatim_text)}}</div></details>`
              : `<div class="note-item" style="margin-bottom:6px"><strong>${{esc(sa.title_ar)}}</strong> — سطور <code>${{esc(sa.line_range)}}</code> · ${{fmtNum(sa.word_count)}} كلمة</div>`;
            return textBlock;
          }}).join("");
      }}
      return `<article class="thematic-card">
        <div style="display:flex;flex-wrap:wrap;justify-content:space-between;gap:8px;align-items:center">
          <span class="badge badge-id">${{esc(t.thematic_id)}}</span>
          <span class="badge badge-batch">المدخل الحاضن: ${{esc(t.host_badawi_id)}} (${{esc(t.host_entity_id)}}) · ${{esc(BATCH_MAP[t.source_batch] || t.source_batch)}}</span>
        </div>
        <h3>${{esc(t.title_ar)}}</h3>
        <div class="thematic-lat">${{esc(t.title_latin)}}</div>
        <div class="thematic-meta">
          <span class="entry-stat-pill">عدد الكلمات: <strong>${{fmtNum(t.word_count)}}</strong></span>
          <span class="entry-stat-pill">فقرات بدوي: <code>${{esc(t.sections)}}</code></span>
          <span class="entry-stat-pill">السطور: <code>${{esc(t.line_range)}}</code></span>
        </div>
        <p>${{esc(t.summary)}}</p>
        <div class="topics-wrap">${{topics}}</div>
        <div class="stance-box"><strong>الصلة بكتاب العقيقي:</strong> ${{esc(t.aqiqi_cross_reference)}}</div>
        ${{subsHtml}}
        <details class="verbatim-box">
          <summary>عرض النص المصدر الحرفي الكامل من «موسوعة المستشرقين» (${{fmtNum(t.word_count)}} كلمة)</summary>
          <div class="verbatim-text">${{esc(t.verbatim_text)}}</div>
        </details>
      </article>`;
    }}).join("");
  }}

  function switchTab(tab) {{
    state.tab = tab;
    ["entries", "discs", "thematic"].forEach(k => {{
      document.getElementById("tab-" + k).classList.toggle("active", k === tab);
      document.getElementById("view-" + k).classList.toggle("hidden", k !== tab);
    }});
    document.getElementById("filter-bar").classList.toggle("hidden", tab === "thematic");
    document.getElementById("sort-field-wrap").classList.toggle("hidden", tab !== "entries");
    document.getElementById("btn-expand-page").classList.toggle("hidden", tab !== "entries");
    renderAll();
  }}

  function renderAll() {{
    const fEntries = getFilteredEntries();
    const fDiscs = getFilteredDiscs();
    document.getElementById("tab-entries-count").textContent = "(" + fmtNum(fEntries.length) + ")";
    document.getElementById("tab-discs-count").textContent = "(" + fmtNum(fDiscs.length) + ")";
    document.getElementById("tab-thematic-count").textContent = "(" + THEMATIC.length + ")";

    // Update active state of distribution rows
    document.querySelectorAll("#dist-grid .dist-row").forEach(el => {{
      el.classList.toggle("active", el.getAttribute("data-disc-type") === state.discType);
    }});

    if (state.tab === "entries") {{
      document.getElementById("results-info").innerHTML = `المعروض: <strong>${{fmtNum(fEntries.length)}}</strong> ترجمة من أصل <strong>${{fmtNum(ENTRIES.length)}}</strong> (وتضم ${{fmtNum(fDiscs.length)}} تناقضًا مطابقًا)`;
      renderEntries(fEntries);
    }} else if (state.tab === "discs") {{
      document.getElementById("results-info").innerHTML = `المعروض: <strong>${{fmtNum(fDiscs.length)}}</strong> تناقض موثق من أصل <strong>${{fmtNum(FLAT_DISCS.length)}}</strong>`;
      renderDiscs(fDiscs);
    }}
  }}

  function exportCsv() {{
    const csvEsc = v => '"' + String(v ?? "").replace(/"/g, '""') + '"';
    let lines = [];
    let filename = "comparison_export.csv";
    if (state.tab === "discs") {{
      const rows = getFilteredDiscs();
      filename = "discrepancies_filtered.csv";
      lines.push(["entity_id","source_batch","arabic_name","latin_name","type","field","badawi_quote","aqiqi_quote","assessment","pdf_verified"].map(csvEsc).join(","));
      rows.forEach(({{entry: e, disc: d}}) => {{
        lines.push([e.entity_id, e.source_batch, e.arabic_name, e.latin_name, d.type, d.field, d.badawi_quote, d.aqiqi_quote, d.assessment, d.pdf_verified].map(csvEsc).join(","));
      }});
    }} else {{
      const rows = getFilteredEntries();
      filename = "orientalists_filtered.csv";
      lines.push(["entity_id","source_batch","arabic_name","latin_name","dates","match_status","badawi_id","badawi_wc","aqiqi_ref","aqiqi_wc","discrepancies","badawi_unique","aqiqi_unique","stance_comparison"].map(csvEsc).join(","));
      rows.forEach(e => {{
        lines.push([e.entity_id, e.source_batch, e.arabic_name, e.latin_name, e.dates, e.match_status, e.sources.badawi.id, e.sources.badawi.word_count, fmtAqiqiRef(e.sources.aqiqi), e.sources.aqiqi.word_count, e.discrepancies.length, e.badawi_unique.length, e.aqiqi_unique.length, e.stance_comparison].map(csvEsc).join(","));
      }});
    }}
    const blob = new Blob(["\\uFEFF" + lines.join("\\n")], {{ type: "text/csv;charset=utf-8;" }});
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  }}

  // Events
  let searchTimer = null;
  document.getElementById("search-input").addEventListener("input", ev => {{
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => {{
      state.search = ev.target.value;
      state.entryPage = 1;
      state.discPage = 1;
      renderAll();
    }}, 120);
  }});
  [["filter-match", "match"], ["filter-disc-type", "discType"], ["filter-author", "author"], ["filter-batch", "batch"], ["filter-sort", "sort"]].forEach(([id, key]) => {{
    document.getElementById(id).addEventListener("change", ev => {{
      state[key] = ev.target.value;
      state.entryPage = 1;
      state.discPage = 1;
      renderAll();
    }});
  }});
  document.getElementById("btn-reset").addEventListener("click", () => {{
    state.search = "";
    state.match = "all";
    state.discType = "all";
    state.author = "all";
    state.batch = "all";
    state.sort = "default";
    state.entryPage = 1;
    state.discPage = 1;
    document.getElementById("search-input").value = "";
    document.getElementById("filter-match").value = "all";
    document.getElementById("filter-disc-type").value = "all";
    document.getElementById("filter-author").value = "all";
    document.getElementById("filter-batch").value = "all";
    document.getElementById("filter-sort").value = "default";
    renderAll();
  }});
  document.getElementById("btn-expand-page").addEventListener("click", () => {{
    const fEntries = getFilteredEntries();
    const start = (state.entryPage - 1) * state.pageSizeEntries;
    const slice = fEntries.slice(start, start + state.pageSizeEntries);
    const allOpen = slice.length > 0 && slice.every(e => state.openIds.has(e.entity_id));
    slice.forEach(e => {{
      if (allOpen) state.openIds.delete(e.entity_id);
      else state.openIds.add(e.entity_id);
    }});
    document.getElementById("btn-expand-page").textContent = allOpen ? "فتح الكل بالصفحة" : "طي الكل بالصفحة";
    renderEntries(fEntries);
  }});
  document.getElementById("btn-export-csv").addEventListener("click", exportCsv);

  ["entries", "discs", "thematic"].forEach(t => {{
    document.getElementById("tab-" + t).addEventListener("click", () => switchTab(t));
  }});

  // Initial render
  renderOverview();
  renderBatchTable();
  populateBatchSelect();
  renderThematic();
  renderAll();
}})();
</script>
</body>
</html>
"""
    SITE_OUT.write_text(html_doc, encoding="utf-8", newline="\n")
    print(f"Wrote {SITE_OUT} ({SITE_OUT.stat().st_size:,} bytes)")


def main() -> int:
    master, batch_stats, summary = validate_and_merge()
    thematic = build_thematic_entries()
    build_excel(master, batch_stats, summary, thematic)
    build_html_site(master, batch_stats, summary, thematic)

    print("\n=== GRAND SUMMARY ===")
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main())
