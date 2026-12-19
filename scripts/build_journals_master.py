#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
الخطوة 2: بناء البطاقات الموحدة للدوريات data/journals_master.json
يجمع كل ما ورد عن كل مجلة موحدة في بطاقة جامعة تحوي:
- الاسم العربي الموحّد، والاسم الأعجمي، والصيغ البديلة والتصحيفات المرصودة.
- بلد الصدور واللغة والجهة المصدرة (إن وردت).
- عدد الإحالات الإجمالي، وعدد المستشرقين المرتبطين بها وأسماؤهم.
- توزيع أسباب الإيراد (تأسيس/تحرير، نشر بحث، تحقيق مخطوط، إحالة عابرة).
- التصنيف الموضوعي الغالب، والباب الموضوعي والمنهجي، وما صرّح به العقيقي حول توجهها.
- جميع مواضع الورود مرتّبةً بالجزء والصفحة، وحقل researcher_notes فارغًا لتعقيب الشيخ.
"""

import json
import re
from collections import Counter, defaultdict
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
RAW_PATH = ROOT / "data" / "raw_mentions.jsonl"
CANON_PATH = ROOT / "data" / "canonical_map.json"
OUT_PATH = ROOT / "data" / "journals_master.json"

UNKNOWN_VALS = {"", "غير مذكور", "غير محدد", "لا يوجد", "—", "-"}

# قائمة موثّقة من الدوريات ذات الصبغة التنصيرية أو التبشيرية أو الكنسية/اليسوعية/اللاهوتية
MISSIONARY_EXACT = {
    "العالم الإسلامي (المسلم ورلد)",
    "مجلة المشرق",
    "منوعات جامعة القديس يوسف (الكلية الشرقية سابقًا)",
    "مجلة الشرق المسيحي",
    "مجلة الكتاب المقدس",
    "مجلة مدينة الله",
    "مجلة الدراسات اللاهوتية",
    "صحيفة هارفارد اللاهوتية",
    "مجلة مباحث العلوم الدينية",
    "مجلة دراسات للآباء اليسوعيين بفرنسا",
    "مجلة دراسات (باريس)",
    "جريدة البشير",
    "الإرساليات البلجيكية للآباء اليسوعيين",
    "إرساليات الآباء الأوغسطينيين",
    "مجلة الحضارة الكاثوليكية",
    "مجلة العالم الكاثوليكي",
    "مجلة وحدة الكنيسة",
    "مجلة تاريخ الإرساليات",
    "مجلة الأرض المقدسة",
    "مجلة الشرقيات المسيحية (Orientalia Christiana)",
    "مجلة الآثار المسيحية",
    "المجلة الكتابية",
    "مجلة في أرض الإسلام",
    "صحيفة الأدب اللاهوتي",
    "مجلة معهد الآداب العربية بتونس",
    "مجلة أصداء الشرق",
    "أصداء الشرق",
    "مجلة غريغوريانوم",
    "أرض الكتاب المقدس",
}

MISSIONARY_KEYWORDS = (
    "تبشير", "تنصير", "يسوعي", "الآباء اليسوعيين", "إرساليات", "الإرساليات",
    "الكتاب المقدس", "اللاهوت", "الكاثوليك", "البروتستانت", "الكنيسة",
    "الشرق المسيحي", "الآثار المسيحية", "الشرقيات المسيحية", "الأوغسطين",
    "الآباء البيض", "أرض الإسلام", "مدينة الله", "وحدة الكنيسة",
)

COUNTRY_PATTERNS = [
    ("ألمانيا", ["ألمانيا", "برلين", "لايبزيغ", "لايبزغ", "غوتنغن", "ميونخ", "هامبورغ", "هامبورج", "بون", "شتوتغارت", "الألمانية"]),
    ("فرنسا", ["فرنسا", "باريس", "بوردو", "ليون", "ستراسبورغ"]),
    ("إنجلترا / بريطانيا", ["إنجلترا", "انجلترا", "بريطانيا", "لندن", "أكسفورد", "كامبردج", "مانشستر", "اسكتلندا", "جلاسجو"]),
    ("الولايات المتحدة", ["الولايات المتحدة", "أمريكا", "نيويورك", "شيكاغو", "هارفارد", "ميشيغان", "هارتفورد", "واشنطن", "بوسطن"]),
    ("إيطاليا", ["إيطاليا", "روما", "رومة", "نابولي", "ميلانو", "فلورنسا", "تورينو", "البندقية"]),
    ("روسيا / الاتحاد السوفييتي", ["روسيا", "الاتحاد السوفييتي", "بطرسبرغ", "ليننغراد", "موسكو", "الروسية", "قازان"]),
    ("إسبانيا", ["إسبانيا", "اسبانيا", "مدريد", "غرناطة", "برشلونة", "الإسكوريال"]),
    ("الجزائر", ["الجزائر"]),
    ("المغرب", ["المغرب", "الرباط", "تطوان", "طنجة", "فاس"]),
    ("تونس", ["تونس"]),
    ("مصر", ["مصر", "القاهرة", "الإسكندرية"]),
    ("لبنان", ["لبنان", "بيروت"]),
    ("سوريا", ["سوريا", "دمشق", "حلب"]),
    ("فلسطين", ["فلسطين", "القدس"]),
    ("الهند", ["الهند", "كلكتا", "بومباي", "حيدر آباد", "كيرالا", "البنغال", "الهند / باكستان"]),
    ("النمسا", ["النمسا", "فيينا"]),
    ("هولندا", ["هولندا", "ليدن", "أمستردام"]),
    ("بلجيكا", ["بلجيكا", "بروكسل", "لوفان"]),
    ("تشيكوسلوفاكيا", ["تشيكوسلوفاكيا", "براغ"]),
    ("بولندا", ["بولونيا", "بولندا", "وارسو", "كراكوف"]),
    ("المجر", ["المجر", "بودابست"]),
    ("السويد", ["السويد", "أوبسالا", "ستوكهولم"]),
    ("الدانمرك", ["الدانمرك", "الدنمارك", "كوبنهاغن"]),
    ("سويسرا", ["سويسرا", "جنيف", "بازل", "زيورخ"]),
    ("العراق", ["العراق", "بغداد"]),
    ("تركيا", ["تركيا", "إسطنبول", "الأستانة", "أنقرة"]),
    ("إيران", ["إيران", "طهران"]),
    ("السودان", ["السودان", "الخرطوم"]),
    ("باكستان", ["باكستان", "لاهور", "كراتشي"]),
    ("أوكرانيا", ["أوكرانيا", "كييف", "خاركوف"]),
    ("اليونان", ["اليونان", "أثينا"]),
    ("البرتغال", ["البرتغال", "لشبونة"]),
    ("أوروبا (متعددة)", ["أوربا", "أوروبا"]),
]

LANG_PATTERNS = [
    ("الألمانية", ["الألمانية", "ألمانيا", "النمسا"]),
    ("الفرنسية", ["الفرنسية", "فرنسا", "بلجيكا"]),
    ("الإنجليزية", ["الإنجليزية", "إنجلترا", "بريطانيا", "الولايات المتحدة", "أمريكا", "السودان"]),
    ("الإيطالية", ["الإيطالية", "إيطاليا"]),
    ("الإسبانية", ["الإسبانية", "إسبانيا"]),
    ("الروسية", ["الروسية", "روسيا", "الاتحاد السوفييتي"]),
    ("العربية", ["العربية"]),
    ("البولونية", ["البولونية", "بولونيا", "بولندا"]),
    ("الهولندية", ["الهولندية", "هولندا"]),
    ("المجرية", ["المجرية", "المجر"]),
    ("اللاتينية", ["اللاتينية"]),
    ("متعددة اللغات", ["متعددة اللغات", "لغات متعددة"]),
]


def classify_reason(reason_str: str) -> str:
    prefix = str(reason_str or "").split(":")[0].strip()
    if any(k in prefix for k in ("تأسيس", "تحرير", "تعريف بالمجلة")):
        return "تأسيس/تحرير"
    if "تحقيق مخطوط" in prefix:
        return "تحقيق مخطوط"
    if "نشر بحث" in prefix or "مقال" in prefix:
        return "نشر بحث"
    return "إحالة عابرة"


def parse_orientalists(raw_str: str) -> list[str]:
    s = str(raw_str or "").strip()
    if not s or s in UNKNOWN_VALS or s.startswith("غير مذكور"):
        return []
    # لا نقسم داخل الأقواس
    parts = []
    buf = []
    depth = 0
    for ch in s:
        if ch in "([":
            depth += 1
            buf.append(ch)
        elif ch in ")]":
            depth = max(0, depth - 1)
            buf.append(ch)
        elif ch in "،؛;" and depth == 0:
            item = "".join(buf).strip()
            if item:
                parts.append(item)
            buf = []
        else:
            buf.append(ch)
    last = "".join(buf).strip()
    if last:
        parts.append(last)
    cleaned = []
    for p in parts:
        p = p.strip(" .،؛-")
        if p and p not in UNKNOWN_VALS and not p.startswith("غير مذكور"):
            cleaned.append(p)
    return cleaned


def infer_country(cl_counter: Counter) -> str:
    scores = Counter()
    for val, cnt in cl_counter.items():
        if val in UNKNOWN_VALS:
            continue
        for country, pats in COUNTRY_PATTERNS:
            if any(p in val for p in pats):
                scores[country] += cnt
                break
    return scores.most_common(1)[0][0] if scores else "غير مذكور"


def infer_language(cl_counter: Counter) -> str:
    # أولًا: البحث عن تصريح صريح باللغة
    explicit_langs = [
        "متعددة اللغات", "لغات متعددة", "الألمانية", "الفرنسية", "الإنجليزية",
        "الإيطالية", "الإسبانية", "الروسية", "العربية", "البولونية", "الهولندية",
        "المجرية", "اللاتينية", "التركية", "الفارسية", "الأوكرانية", "السويدية",
    ]
    scores = Counter()
    for val, cnt in cl_counter.items():
        if val in UNKNOWN_VALS:
            continue
        matched = False
        for lang in explicit_langs:
            if lang in val:
                norm_l = "متعددة اللغات" if lang == "لغات متعددة" else lang
                scores[norm_l] += cnt
                matched = True
        if not matched:
            for lang, pats in LANG_PATTERNS:
                if any(p in val for p in pats):
                    scores[lang] += cnt
                    break
    return scores.most_common(1)[0][0] if scores else "غير مذكور"


def is_missionary_journal(canon_ar: str, canon_foreign: str, publishers: list[str], recs: list[dict]) -> bool:
    if canon_ar in MISSIONARY_EXACT:
        return True
    blob = " ".join([canon_ar, canon_foreign] + publishers)
    if any(k in blob for k in MISSIONARY_KEYWORDS):
        return True
    return False


def main():
    raw_rows = []
    with RAW_PATH.open("r", encoding="utf-8") as f:
        for idx, line in enumerate(f, start=1):
            line = line.strip()
            if not line:
                continue
            rec = json.loads(line)
            rec["_line"] = idx
            raw_rows.append(rec)

    canon_data = json.loads(CANON_PATH.read_text(encoding="utf-8"))
    canon_journals = canon_data["canonical_journals"]
    assignments = canon_data["mention_assignments"]

    assert len(raw_rows) == len(assignments), "Mismatch between raw_mentions and canonical_map!"

    grouped = defaultdict(list)
    for rec in raw_rows:
        cid = assignments[str(rec["_line"])]["canonical_id"]
        grouped[cid].append(rec)

    cards = []
    total_mentions_check = 0

    for cid, meta in canon_journals.items():
        recs = grouped[cid]
        total_mentions_check += len(recs)
        assert len(recs) == meta["mention_count"], f"Count mismatch for {cid}"

        canon_ar = meta["canonical_ar"]
        canon_foreign = meta["canonical_foreign"]
        abbrevs = meta["abbreviations"]

        # الصيغ البديلة والتصحيفات المرصودة (كل ما يختلف عن الاسم العربي الموحد)
        all_variants = []
        seen_v = set()
        for v in meta["as_written_variants"] + meta["ar_variants"]:
            if v and v != canon_ar and v not in seen_v:
                seen_v.add(v)
                all_variants.append(v)

        # بلد الصدور واللغة والجهة المصدرة
        cl_counter = Counter(str(r.get("country_or_language", "")).strip() for r in recs)
        country = infer_country(cl_counter)
        language = infer_language(cl_counter)
        raw_cl_values = [k for k, _ in cl_counter.most_common() if k not in UNKNOWN_VALS]

        pub_counter = Counter(
            str(r.get("publisher_or_entity", "")).strip()
            for r in recs
            if str(r.get("publisher_or_entity", "")).strip() not in UNKNOWN_VALS
        )
        publishers = [k for k, _ in pub_counter.most_common()]

        # المستشرقون المرتبطون
        ori_counter = Counter()
        for r in recs:
            for name in parse_orientalists(r.get("related_orientalists", "")):
                ori_counter[name] += 1
        orientalists = [name for name, _ in ori_counter.most_common()]

        # توزيع أسباب الإيراد (4 فئات موحدة)
        reason_dist = {
            "تأسيس/تحرير": 0,
            "نشر بحث": 0,
            "تحقيق مخطوط": 0,
            "إحالة عابرة": 0,
        }
        for r in recs:
            bucket = classify_reason(r.get("reason_for_mention", ""))
            reason_dist[bucket] += 1

        # التصنيف الموضوعي الغالب
        thm_counter = Counter(str(r.get("thematic_category", "")).strip() for r in recs if r.get("thematic_category"))
        dominant_thematic = thm_counter.most_common(1)[0][0] if thm_counter else "استشراق عام"

        # الباب الموضوعي والمنهجي (بدءًا بالدوريات التنصيرية والتبشيرية والكنسية)
        missionary_flag = is_missionary_journal(canon_ar, canon_foreign, publishers, recs)
        thematic_section = "الدوريات التنصيرية والتبشيرية والكنسية" if missionary_flag else dominant_thematic

        # ما صرّح به العقيقي حول توجهها الديني أو النقدي
        stances = []
        seen_st = set()
        for r in recs:
            st = str(r.get("explicit_stance_in_book", "")).strip()
            if st and st != "لم يصرّح العقيقي" and st not in seen_st:
                seen_st.add(st)
                stances.append(st)

        # جميع مواضع الورود مرتّبة بالجزء والصفحة
        sorted_recs = sorted(recs, key=lambda x: (int(x.get("volume", 0)), int(x.get("page", 0)), int(x.get("_line", 0))))
        occurrences = []
        vol_counts = Counter()
        for r in sorted_recs:
            vol = int(r.get("volume", 0))
            pg = int(r.get("page", 0))
            vol_counts[vol] += 1
            occurrences.append({
                "raw_line": r["_line"],
                "seq_index": r.get("seq_index"),
                "volume": vol,
                "page": pg,
                "as_written": r.get("journal_name_as_written", ""),
                "orientalists": r.get("related_orientalists", ""),
                "reason_category": classify_reason(r.get("reason_for_mention", "")),
                "reason_detail": r.get("reason_for_mention", ""),
                "thematic_category": r.get("thematic_category", ""),
                "explicit_stance": r.get("explicit_stance_in_book", "لم يصرّح العقيقي"),
            })

        card = {
            "canonical_id": cid,
            "canonical_ar": canon_ar,
            "canonical_foreign": canon_foreign,
            "abbreviations": abbrevs,
            "variants_and_typos": all_variants,
            "country": country,
            "language": language,
            "country_or_language_raw": raw_cl_values,
            "publishers": publishers,
            "mention_count": len(recs),
            "volume_distribution": {str(k): vol_counts.get(k, 0) for k in (1, 2, 3)},
            "orientalists_count": len(orientalists),
            "orientalists": orientalists,
            "reason_distribution": reason_dist,
            "dominant_thematic_category": dominant_thematic,
            "thematic_distribution": dict(thm_counter),
            "thematic_section": thematic_section,
            "is_missionary_or_church": missionary_flag,
            "explicit_stances": stances,
            "occurrences": occurrences,
            "researcher_notes": "",
        }
        cards.append(card)

    assert total_mentions_check == len(raw_rows), f"Master sum mismatch: {total_mentions_check} != {len(raw_rows)}"

    # إحصاءات عامة للملف
    sec_counts = Counter(c["thematic_section"] for c in cards)
    sec_mentions = Counter()
    for c in cards:
        sec_mentions[c["thematic_section"]] += c["mention_count"]

    country_mentions = Counter()
    for c in cards:
        country_mentions[c["country"]] += c["mention_count"]

    master_payload = {
        "metadata": {
            "generated_at": datetime.now(timezone.utc).isoformat(),
            "book_title": "المستشرقون — نجيب العقيقي (الطبعة الثالثة، دار المعارف، 1964م)",
            "total_mentions": total_mentions_check,
            "total_canonical_journals": len(cards),
            "integrity_ratio": "100.0%",
            "thematic_sections_journals": dict(sec_counts),
            "thematic_sections_mentions": dict(sec_mentions),
        },
        "journals": cards,
    }

    OUT_PATH.write_text(json.dumps(master_payload, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"Saved: {OUT_PATH}")
    print(f"Total canonical journals: {len(cards)}")
    print(f"Total mentions verified:  {total_mentions_check} / {len(raw_rows)} (100.0%)")
    print("\nThematic sections (journals / mentions):")
    for sec, jcnt in sec_counts.most_common():
        print(f"  - {sec}: {jcnt} دورية ({sec_mentions[sec]} إحالة)")
    print("\nTop 12 countries by mentions:")
    for cntry, mcnt in country_mentions.most_common(12):
        print(f"  - {cntry}: {mcnt} إحالة")


if __name__ == "__main__":
    main()
