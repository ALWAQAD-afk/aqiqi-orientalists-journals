#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
الخطوة 1: توحيد الكيانات وبناء خريطة التوحيد data/canonical_map.json
- يضمّ الصيغ المتفرقة والمختصرات الأعجمية (مثل J.A., ZDMG, JRAS, BSOAS, RSO, WZKM)
  وتصحيفات الشاملة (مثل «المحيلة الآسيوية»، «المحاة الشرقية الألمانية»، «الدراسات الشرفية»)
  تحت اسم عربي موحّد واسم أعجمي موحّد (إن ورد)، مع إبقاء الصيغة الحرفية الأصلية داخل كل إحالة.
- يتحقّق برمجيًا أن عدد الإحالات بعد التوحيد يطابق عددها في data/raw_mentions.jsonl بنسبة 100% بلا نقصان.
"""

import json
import re
from collections import Counter, defaultdict
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
RAW_PATH = ROOT / "data" / "raw_mentions.jsonl"
OUT_PATH = ROOT / "data" / "canonical_map.json"

AR_DIACRITICS_RE = re.compile(r"[\u0610-\u061A\u064B-\u065F\u0670\u06D6-\u06ED\u0640]")


def norm_ar(s: str) -> str:
    s = AR_DIACRITICS_RE.sub("", s or "")
    s = s.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    s = s.replace("ى", "ي").replace("ة", "ه")
    s = re.sub(r"[^\w\s\u0600-\u06FF]", " ", s)
    s = re.sub(r"\s+", " ", s).strip().casefold()
    return s


def extract_latin(s: str) -> str:
    parts = re.findall(r"[A-Za-zÀ-ÖØ-öø-ÿ][A-Za-zÀ-ÖØ-öø-ÿ0-9\s.,'’&:/()-]{2,}", s or "")
    cleaned = []
    for p in parts:
        c = re.sub(r"\s+", " ", p).strip(" .,;:-()[]")
        if len(c) >= 3 and not c.isdigit():
            cleaned.append(c)
    return cleaned[0] if cleaned else ""


# ============================================================================
# جدول التوحيد العلمي للدوريات الرئيسية والكيانات المتشعبة
# canonical_ar -> (canonical_foreign, abbreviations_list)
# ============================================================================
KNOWN_CANONICALS: dict[str, tuple[str, list[str]]] = {
    "مجلة الجمعية الشرقية الألمانية": ("Zeitschrift der Deutschen Morgenländischen Gesellschaft", ["ZDMG"]),
    "المجلة الآسيوية": ("Journal Asiatique", ["J.A.", "JA"]),
    "مجلة الإسلام": ("Der Islam", ["Der Islam"]),
    "مجلة الجمعية الآسيوية الملكية": ("Journal of the Royal Asiatic Society", ["JRAS"]),
    "مجلة هسبيريس": ("Hespéris", ["Hespéris"]),
    "المجلة الأفريقية": ("Revue Africaine", ["RA"]),
    "مجلة الأندلس": ("Al-Andalus", ["Al-Andalus"]),
    "مجلة إسلاميكا": ("Islamica", ["Islamica"]),
    "العالم الإسلامي (المسلم ورلد)": ("The Moslem World / The Muslim World", ["MW"]),
    "مجلة الدراسات الشرقية الإيطالية": ("Rivista degli Studi Orientali", ["RSO"]),
    "مجلة الثقافة الإسلامية": ("Islamic Culture", ["IC"]),
    "مجلة الدراسات الإسلامية (باريس)": ("Revue des Études Islamiques", ["REI"]),
    "مجلة الدراسات الإسلامية (ستوديا إسلاميكا)": ("Studia Islamica", ["SI"]),
    "مجلة الشرق الحديث الإيطالية": ("Oriente Moderno", ["OM"]),
    "مجلة الجمعية الشرقية الأمريكية": ("Journal of the American Oriental Society", ["JAOS"]),
    "نشرة مدرسة الدراسات الشرقية والأفريقية": ("Bulletin of the School of Oriental and African Studies", ["BSOAS", "BSOS"]),
    "المحفوظات الشرقية": ("Archiv Orientální", ["ArOr"]),
    "مجلة فيينا لدراسة الشرق": ("Wiener Zeitschrift für die Kunde des Morgenlandes", ["WZKM"]),
    "منوعات جامعة القديس يوسف (الكلية الشرقية سابقًا)": ("Mélanges de l'Université Saint-Joseph / Mélanges de la Faculté Orientale", ["MUSJ", "MFO"]),
    "مجلة الفنون الإسلامية": ("Ars Islamica", ["Ars Islamica"]),
    "حوليات معهد الدراسات الشرقية": ("Annales de l'Institut d'Études Orientales", ["AIEO"]),
    "عالم الإسلام (برلين)": ("Die Welt des Islams", ["WI"]),
    "مجلة العالم الإسلامي (باريس)": ("Revue du Monde Musulman", ["RMM"]),
    "عالم الإسلام (روسيا)": ("Mir Islama", ["Mir Islama"]),
    "صحيفة الجغرافيا (لندن)": ("The Geographical Journal", ["GJ"]),
    "مجلة الجغرافيا (باريس)": ("La Géographie", []),
    "مجلة إيزيس": ("Isis", ["Isis"]),
    "مجلة الآداب الشرقية": ("Orientalistische Literaturzeitung", ["OLZ"]),
    "نشرة لجنة أفريقيا الفرنسية": ("Bulletin du Comité de l'Afrique Française", ["BCAF"]),
    "مجلة العالم الشرقي": ("Le Monde Oriental", ["MO"]),
    "تقارير وحوليات مجمع لنشاي": ("Atti / Rendiconti della Reale Accademia dei Lincei", ["RAL"]),
    "مجلة تاريخ الأديان": ("Revue de l'Histoire des Religions", ["RHR"]),
    "مجلة المشرق": ("Al-Machriq", ["Al-Machriq"]),
    "نشرة المعهد الفرنسي بالقاهرة": ("Bulletin de l'Institut Français d'Archéologie Orientale", ["BIFAO"]),
    "المجلة الآشورية (باريس)": ("Revue d'Assyriologie et d'Archéologie Orientale", ["RA"]),
    "مجلة سيريا": ("Syria", ["Syria"]),
    "نشرة الدراسات الشرقية": ("Bulletin d'Études Orientales", ["BEO"]),
    "نشرة الدراسات الشرقية (اتحاد المستشرقين البريطانيين)": ("Bulletin of Oriental Studies", []),
    "منوعات المعهد الفرنسي بدمشق": ("Mélanges de l'Institut Français de Damas", []),
    "مجلة الدراسات السامية الألمانية": ("Zeitschrift für Semitistik und verwandte Gebiete", ["ZS"]),
    "مجلة الدراسات السامية (مانشستر)": ("Journal of Semitic Studies", ["JSS"]),
    "مجلة الدراسات السامية (باريس)": ("Revue des Études Sémitiques", ["RES"]),
    "العربية (أرابيكا)": ("Arabica", ["Arabica"]),
    "الحوليات الشرقية (روسيا)": ("Zapiski Vostochnogo Otdeleniya", ["ZVO"]),
    "حوليات المعهد الشرقي (روسيا)": ("Zapiski Kollegii Vostokovedov / Instituta Vostokovedeniya", ["ZKV", "ZIV"]),
    "تقارير مجمع الكتابات والآداب": ("Comptes Rendus de l'Académie des Inscriptions et Belles-Lettres", ["CRAIBL"]),
    "نشرة معهد اللغات الشرقية ببرلين": ("Mitteilungen des Seminars für Orientalische Sprachen", ["MSOS"]),
    "مجلة الشرق المسيحي (باريس)": ("Revue de l'Orient Chrétien", ["ROC"]),
    "مجلة الشرق المسيحي الألمانية (Oriens Christianus)": ("Oriens Christianus", ["OC"]),
    "نشرة مجمع العلوم الروسي": ("Bulletin de l'Académie des Sciences de Russie", []),
    "مجلة الدراسات الآشورية الألمانية": ("Zeitschrift für Assyriologie und verwandte Gebiete", ["ZA"]),
    "الأعمال الشرقية": ("Acta Orientalia", ["AO"]),
    "مجلة الشرقيات": ("Orientalia", ["Orientalia"]),
    "الأبحاث الشرقية السوفييتية": ("Sovetskoye Vostokovedeniye", ["SV"]),
    "مجلة أركيون": ("Archeion", ["Archeion"]),
    "الحولية الاستشراقية البولونية": ("Rocznik Orientalistyczny", ["RO"]),
    "حوليات الجغرافيا": ("Annales de Géographie", []),
    "المجلة الجزائرية": ("Revue Algérienne", []),
    "مجلة بيزانسيون": ("Byzantion", ["Byzantion"]),
    "حوليات المعهد الشرقي في نابولي": ("Annali dell'Istituto Universitario Orientale di Napoli", ["AIUON"]),
    "تقارير مجمع العلوم الروسي": ("Doklady Akademii Nauk SSSR", []),
    "المحفوظات المغربية": ("Archives Marocaines", ["AM"]),
    "المجلة التاريخية": ("Revue Historique", ["RH"]),
    "مجلة موزيون": ("Le Muséon", ["Muséon"]),
    "صحيفة برلنجتون": ("The Burlington Magazine", []),
    "المجلة التونسية": ("Revue Tunisienne", ["RT"]),
    "مجلة الشرق الجديد": ("Novy Vostok", []),
    "الشرق الجديد (برلين)": ("Der Neue Orient", []),
    "نشرة الدراسات العربية": ("Bulletin des Études Arabes", ["BEA"]),
    "نشرة الجمعية الجغرافية المصرية": ("Bulletin de la Société de Géographie d'Égypte", []),
    "نشرة المعهد المصري": ("Bulletin de l'Institut d'Égypte", ["BIE"]),
    "المجلة الأمريكية للغات والآداب السامية": ("American Journal of Semitic Languages and Literatures", ["AJSL"]),
    "مجلة الشرق الأوسط": ("The Middle East Journal", ["MEJ"]),
    "كراسات تونس": ("Les Cahiers de Tunisie", ["CT"]),
    "مجلة المجمع العلمي العربي بدمشق": ("Revue de l'Académie Arabe de Damas", ["RAAD"]),
    "نشرة مجمع التاريخ بمدريد": ("Boletín de la Real Academia de la Historia", ["BRAH"]),
    "مجلة معهد الآداب العربية بتونس": ("IBLA (Institut des Belles Lettres Arabes)", ["IBLA"]),
    "مجلة المرآة (سبيكولوم)": ("Speculum", ["Speculum"]),
    "مجلة سكولوم": ("Saeculum", ["Saeculum"]),
    "مجلة الآثار": ("Revue Archéologique", ["RArch"]),
    "نشرة الآثار": ("Bulletin Archéologique", []),
    "مجلة الفصول اليهودية": ("The Jewish Quarterly Review", ["JQR"]),
    "مجلة الجمعية الألمانية للدراسات الفلسطينية": ("Zeitschrift des Deutschen Palästina-Vereins", ["ZDPV"]),
    "نشرة الجمعية اللغوية بباريس": ("Bulletin de la Société de Linguistique de Paris", ["BSLP"]),
    "مجلة أوزيريس": ("Osiris", ["Osiris"]),
    "صحيفة المعهد المصري للدراسات الإسلامية بمدريد": ("Revista del Instituto Egipcio de Estudios Islámicos en Madrid", ["RIEEI"]),
    "مجلة الأدب الأجنبي": ("Inostrannaya Literatura", []),
    "المكتبة الشرقية (روسيا)": ("Bibliotheca Orientalis (Russia)", []),
    "المكتبة الشرقية (هولندا)": ("Bibliotheca Orientalis", ["BiOr"]),
    "محفوظات التاريخ العقائدي والأدبي في العصر الوسيط": ("Archives d'Histoire Doctrinale et Littéraire du Moyen Âge", ["AHDLMA"]),
    "صحيفة الفنون الجميلة": ("Gazette des Beaux-Arts", []),
    "مجلة المقتطف": ("Al-Muqtataf", []),
    "مجلة الفنون الشرقية": ("Ars Orientalis", ["AO"]),
    "صحيفة دراسات الشرق الأدنى": ("Journal of Near Eastern Studies", ["JNES"]),
    "مجلة الفصلية الإسلامية": ("The Islamic Quarterly", ["IQ"]),
    "مجلة أنتروبوس": ("Anthropos", ["Anthropos"]),
    "مجلة الكتاب المقدس": ("Biblica", ["Biblica"]),
    "مجلة الجمعية الشرقية الفلسطينية": ("Journal of the Palestine Oriental Society", ["JPOS"]),
    "صحيفة العلماء": ("Journal des Savants", ["JS"]),
    "مجلة مان": ("Man", ["Man"]),
    "مجلة مباحث العلوم الدينية": ("Recherches de Science Religieuse", ["RSR"]),
    "مجلة الشرق والغرب": ("East and West", ["EW"]),
    "مجلة الشرق (فوستوك)": ("Vostok", ["Vostok"]),
    "صحيفة جمعية جلاسجو الشرقية": ("Transactions of the Glasgow University Oriental Society", ["TGUOS"]),
    "المجلة الشرقية المجرية": ("Keleti Szemle", ["KS"]),
    "الأعمال الشرقية المجرية": ("Acta Orientalia Academiae Scientiarum Hungaricae", ["AOH"]),
    "مجلة الشرق الإيطالية": ("Rivista d'Oriente", []),
    "مجلة دراسات (باريس)": ("Études", []),
    "مجلة العلوم (سينتيا)": ("Scientia", []),
    "مجلة إيفوم": ("Aevum", []),
    "المجلة الجغرافية الإسكتلندية": ("Scottish Geographical Magazine", []),
    "مجلة تمودا": ("Tamuda", ["Tamuda"]),
    "مجلة مدينة الله": ("La Ciudad de Dios", []),
    "المجلة الاستشراقية البولونية": ("Przegląd Orientalistyczny", ["PO"]),
    "المجلة البيزنطية الألمانية": ("Byzantinische Zeitschrift", ["BZ"]),
    "مجلة الدراسات البيزنطية (باريس)": ("Revue des Études Byzantines", ["REB"]),
    "الحولية البيزنطية الروسية": ("Vizantinsky Vremennik", ["VV"]),
    "مجلة مصر المعاصرة": ("L'Égypte Contemporaine", []),
    "مراسلات الشرق": ("Correspondance d'Orient", []),
    "نشرة مكتبة جون ريلاندز": ("Bulletin of the John Rylands Library", ["BJRL"]),
    "مجلة الجمعية الآسيوية للبنغال": ("Journal of the Asiatic Society of Bengal", ["JASB"]),
    "مجلة الفن الشرقي (لندن)": ("Oriental Art", []),
    "مجلة الفن الشرقي (فيلادلفيا)": ("Eastern Art", []),
    "الببليوغرافيا الشرقية": ("Orientalische Bibliographie", ["OB"]),
    "مجلة طرابلس": ("Rivista della Tripolitania", []),
    "مجلة الكتابات الشرقية": ("Epigrafika Vostoka", []),
    "محفوظات البربر": ("Archives Berbères", []),
    "مجلة مصر (Aegyptus)": ("Aegyptus", []),
    "أخبار مجمع العلوم السوفييتي (Izvestiya)": ("Izvestiya Akademii Nauk SSSR", []),
    "مجلة الأرض المقدسة": ("Terra Santa", []),
    "نشرة الدراسات الشرقية (القاهرة)": ("Studia Orientalia (Cairo)", []),
    "مجلة الشرقيات المسيحية (Orientalia Christiana)": ("Orientalia Christiana", ["OC"]),
    "مجلة الآداب العالمية": ("Vsyomirnaya Literatura", []),
    "الأوراق الشرقية (Folia Orientalia)": ("Folia Orientalia", ["FO"]),
    "المجلة البندكتية": ("Revue Bénédictine", []),
    "المجلة السامية": ("Semitica", []),
    "نشرة المراسلات الأفريقية": ("Bulletin de Correspondance Africaine", ["BCA"]),
    "النشرة الإسبانية": ("Bulletin Hispanique", ["BH"]),
    "حوليات التاريخ الاقتصادي والاجتماعي": ("Annales d'Histoire Économique et Sociale", []),
    "مجلة السكولاستيكية الحديثة": ("Revue Néo-Scolastique", []),
    "مجلة الطريف في القديم": ("Nova et Vetera", []),
    "أخبار جمعية العلوم في غوتنغن": ("Nachrichten von der Gesellschaft der Wissenschaften zu Göttingen", []),
    "محاضر الأكاديمية البافارية للعلوم": ("Sitzungsberichte der Bayerischen Akademie der Wissenschaften", []),
    "محاضر الأكاديمية البروسية للعلوم": ("Sitzungsberichte der Preussischen Akademie der Wissenschaften", []),
}

# تحويلات مباشرة من journal_name_ar -> canonical_ar
EXACT_AR_MAP: dict[str, str] = {
    "مجلة الدراسات الشرقية الإيطالية (RSO)": "مجلة الدراسات الشرقية الإيطالية",
    "مجلة الدراسات الإسلامية": "مجلة الدراسات الإسلامية (باريس)",
    "مجلة الدراسات الإسلامية (Studia Islamica)": "مجلة الدراسات الإسلامية (ستوديا إسلاميكا)",
    "الدراسات الإسلامية (ستوديا إسلاميكا)": "مجلة الدراسات الإسلامية (ستوديا إسلاميكا)",
    "الصحيفة الشرقية لفيينا": "مجلة فيينا لدراسة الشرق",
    "المجلة المشرقية النمسوية": "مجلة فيينا لدراسة الشرق",
    "منوعات جامعة القديس يوسف": "منوعات جامعة القديس يوسف (الكلية الشرقية سابقًا)",
    "منوعات الكلية الشرقية": "منوعات جامعة القديس يوسف (الكلية الشرقية سابقًا)",
    "مجلة الفن الإسلامي": "مجلة الفنون الإسلامية",
    "مجلة عالم الإسلام (Die Welt des Islams)": "عالم الإسلام (برلين)",
    "عالم الإسلام (الروسية)": "عالم الإسلام (روسيا)",
    "حوليات مجمع لنشاي": "تقارير وحوليات مجمع لنشاي",
    "تقارير مجمع لنشاي": "تقارير وحوليات مجمع لنشاي",
    "المجلة الآشورية والآثار الشرقية": "المجلة الآشورية (باريس)",
    "نشرة معهد اللغات الشرقية ببرلين (الدراسات الآسيوية الغربية)": "نشرة معهد اللغات الشرقية ببرلين",
    "نشرة معهد اللغات الشرقية ببرلين (الدراسات الأفريقية)": "نشرة معهد اللغات الشرقية ببرلين",
    "الأعمال الشرقية الهولندية": "الأعمال الشرقية",
    "مجلة الشرقيات (Orientalia)": "مجلة الشرقيات",
    "مجلة الأبحاث الشرقية السوفييتية": "الأبحاث الشرقية السوفييتية",
    "الشرق الجديد": "مجلة الشرق الجديد",
    "الشرق الجديد (الروسية)": "مجلة الشرق الجديد",
    "صحيفة الشرق الأوسط": "مجلة الشرق الأوسط",
    "مجلة معهد الآداب العربية": "مجلة معهد الآداب العربية بتونس",
    "مجلة المرآة (سبكولوم)": "مجلة المرآة (سبيكولوم)",
    "مجلة المرآة": "مجلة المرآة (سبيكولوم)",
    "مجلة سبيكولوم": "مجلة المرآة (سبيكولوم)",
    "مجلة الآثار (باريس)": "مجلة الآثار",
    "المجلة الأثرية": "مجلة الآثار",
    "مجلة الجمعية الألمانية لفلسطين": "مجلة الجمعية الألمانية للدراسات الفلسطينية",
    "المكتبة الشرقية (Bibliotheca Orientalis)": "المكتبة الشرقية (هولندا)",
    "مجلة الفصول الإسلامية": "مجلة الفصلية الإسلامية",
    "الفصلية الإسلامية": "مجلة الفصلية الإسلامية",
    "مجلة الكتاب المقدس (Biblica)": "مجلة الكتاب المقدس",
    "مجلة بيبليكا": "مجلة الكتاب المقدس",
    "صحيفة الجمعية الشرقية الفلسطينية": "مجلة الجمعية الشرقية الفلسطينية",
    "مجلة العلماء": "صحيفة العلماء",
    "مجلة مان (الإنسان)": "مجلة مان",
    "مباحث العلوم الدينية": "مجلة مباحث العلوم الدينية",
    "مجلة الشرق والغرب (East and West)": "مجلة الشرق والغرب",
    "مجلة الشرق (Vostok)": "مجلة الشرق (فوستوك)",
    "صحيفة جلاسجو الشرقية": "صحيفة جمعية جلاسجو الشرقية",
    "المجلة الشرقية المجرية (Keleti Szemle)": "المجلة الشرقية المجرية",
    "الأعمال الشرقية المجرية (Acta Orientalia)": "الأعمال الشرقية المجرية",
    "مجلة الشرق الإيطالية (Rivista d'Oriente)": "مجلة الشرق الإيطالية",
    "مجلة دراسات (Études)": "مجلة دراسات (باريس)",
    "مجلة دراسات": "مجلة دراسات (باريس)",
    "مجلة العلوم (Scientia)": "مجلة العلوم (سينتيا)",
    "مجلة العلوم": "مجلة العلوم (سينتيا)",
    "مجلة إيفوم (Aevum)": "مجلة إيفوم",
    "مجلة أيفوم": "مجلة إيفوم",
    "المجلة الجغرافية الأسكتلندية": "المجلة الجغرافية الإسكتلندية",
    "الفن الشرقي": "مجلة الفن الشرقي (لندن)",
    "الفن الشرقي (إنجلترا)": "مجلة الفن الشرقي (لندن)",
    "حولية التاريخ الاقتصادي والاجتماعي": "حوليات التاريخ الاقتصادي والاجتماعي",
    "مجلة السكولاستيكية الجديدة": "مجلة السكولاستيكية الحديثة",
    "مجلة الطريف في القديم (Nova et Vetera)": "مجلة الطريف في القديم",
    "أخبار جمعية العلوم في غوتنغن (القسم الفلسفي التاريخي)": "أخبار جمعية العلوم في غوتنغن",
    "محاضر الأكاديمية البافارية للعلوم (عام)": "محاضر الأكاديمية البافارية للعلوم",
    "محاضر الأكاديمية البروسية للعلوم (القسم الفلسفي)": "محاضر الأكاديمية البروسية للعلوم",
    "محاضر الأكاديمية البروسية للعلوم (القسم الفيزيائي)": "محاضر الأكاديمية البروسية للعلوم",
    "مجلة فلسطين (Palestina)": "مجلة فلسطين",
    "المجلة الجغرافية (هامبورج)": "المجلة الجغرافية (هامبورغ)",
    "مجلة العالم الشرقي (أوكرانيا)": "العالم الشرقي (الأوكرانية)",
    # توحيد الأزواج المكررة المؤكدة (24 زوجًا) + توحيدات التدقيق
    "سيريا": "مجلة سيريا",
    "المجلة الجزائرية والتونسية والمغربية للتشريع والقضاء": "المجلة الجزائرية",
    "مجلة بيزنطيون": "مجلة بيزانسيون",
    "مجلة أورينتاليا": "مجلة الشرقيات",
    "جريدة الفنون الجميلة": "صحيفة الفنون الجميلة",
    "مجلة دراسات الشرق الأدنى": "صحيفة دراسات الشرق الأدنى",
    "مجلة أنثروبوس": "مجلة أنتروبوس",
    "مجلة الجمعية الآسيوية بالبنغال": "مجلة الجمعية الآسيوية للبنغال",
    "مجلة سيكولوم": "مجلة سكولوم",
    "مجلة طرابلس الغرب": "مجلة طرابلس",
    "النقوش الشرقية": "مجلة الكتابات الشرقية",
    "المحفوظات البربرية": "محفوظات البربر",
    "مجلة إيجيبتوس": "مجلة مصر (Aegyptus)",
    "مجلة إزفيستيا": "أخبار مجمع العلوم السوفييتي (Izvestiya)",
    "المكتبة الشرقية": "المكتبة الشرقية (هولندا)",
    "مجلة الأراضي المقدسة": "مجلة الأرض المقدسة",
    "الدراسات الشرقية (القاهرة)": "نشرة الدراسات الشرقية (القاهرة)",
    "أورينتاليا كريستيانا": "مجلة الشرقيات المسيحية (Orientalia Christiana)",
    "الأدب العالمي": "مجلة الآداب العالمية",
    "الأوراق الشرقية": "الأوراق الشرقية (Folia Orientalia)",
    "المجلة الشرقية البولونية": "الأوراق الشرقية (Folia Orientalia)",
    "مجلة البندكتيين": "المجلة البندكتية",
    "مجلة سيميتيكا": "المجلة السامية",
    "المكتبة الشرقية (أوجيست موللر)": "الببليوغرافيا الشرقية",
    "صحيفة الجغرافيا": "صحيفة الجغرافيا (لندن)",
    "المجلة الجغرافية (لندن)": "صحيفة الجغرافيا (لندن)",
    "الشرق المسيحي (الألمانية)": "مجلة الشرق المسيحي الألمانية (Oriens Christianus)",
    "مجلة الرسائل (ZVO)": "الحوليات الشرقية (روسيا)",
}


def resolve_record(rec: dict) -> str:
    """تحديد الاسم العربي الموحد لسجل واحد، مع فك الالتباس بالسياق عند الحاجة."""
    ar = str(rec.get("journal_name_ar", "")).strip()
    aw = str(rec.get("journal_name_as_written", "")).strip()
    cl = str(rec.get("country_or_language", "")).strip()

    # 1. فك التباس الدوريات المتجانسة الاسم ("عالم الإسلام" / "مجلة العالم الإسلامي")
    if ar == "عالم الإسلام":
        if "الولايات المتحدة" in cl or "أمريكا" in cl or "الإنجليز" in cl or "Moslem" in aw:
            return "العالم الإسلامي (المسلم ورلد)"
        if "روسيا" in cl and "ألمانيا" not in cl:
            return "عالم الإسلام (روسيا)"
        if "فرنسا" in cl or "باريس" in cl:
            return "مجلة العالم الإسلامي (باريس)"
        return "عالم الإسلام (برلين)"

    if ar == "مجلة العالم الإسلامي":
        if "الولايات المتحدة" in cl or "أمريكا" in cl or "الإنجليز" in cl:
            return "العالم الإسلامي (المسلم ورلد)"
        if "ألمانيا" in cl or "برلين" in cl:
            return "عالم الإسلام (برلين)"
        return "مجلة العالم الإسلامي (باريس)"

    # 2. فك التباس "مجلة شرق وغرب"
    if ar == "مجلة شرق وغرب":
        if "إيطاليا" in cl:
            return "مجلة الشرق والغرب"
        return ar

    # 3. التحويلات المباشرة
    if ar in EXACT_AR_MAP:
        return EXACT_AR_MAP[ar]

    return ar


def main():
    rows = []
    with RAW_PATH.open("r", encoding="utf-8") as f:
        for idx, line in enumerate(f, start=1):
            line = line.strip()
            if not line:
                continue
            rec = json.loads(line)
            rec["_line"] = idx
            rows.append(rec)

    # المرحلة الأولى: تطبيق resolve_record
    prelim = [resolve_record(r) for r in rows]

    # المرحلة الثانية: توحيد أي متبقيات لا تختلف إلا بالهمزات والتاء المربوطة والياء/الألف المقصورة
    norm_groups = defaultdict(Counter)
    for name in prelim:
        norm_groups[norm_ar(name)][name] += 1

    norm_to_rep = {}
    for nk, cnt in norm_groups.items():
        # اختر الصيغة الموجودة في KNOWN_CANONICALS إن وجدت، وإلا الأكثر تكرارًا
        known = [k for k in cnt if k in KNOWN_CANONICALS]
        if known:
            rep = sorted(known, key=lambda x: -cnt[x])[0]
        else:
            rep = cnt.most_common(1)[0][0]
        norm_to_rep[nk] = rep

    # تجميع الكيانات النهائية
    by_canon = defaultdict(list)
    line_to_canon_ar = {}
    for rec, p_name in zip(rows, prelim):
        canon_ar = norm_to_rep[norm_ar(p_name)]
        by_canon[canon_ar].append(rec)
        line_to_canon_ar[rec["_line"]] = canon_ar

    # ترتيب الكيانات تنازليًا بعدد الإحالات ثم ألفبائيًا
    sorted_canons = sorted(by_canon.items(), key=lambda x: (-len(x[1]), x[0]))

    canonical_journals = {}
    ar_to_id = {}
    for idx, (canon_ar, recs) in enumerate(sorted_canons, start=1):
        cid = f"J{idx:04d}"
        ar_to_id[canon_ar] = cid

        if canon_ar in KNOWN_CANONICALS:
            canon_foreign, abbrevs = KNOWN_CANONICALS[canon_ar]
        else:
            # استخراج أفضل اسم أعجمي إن ورد في الصيغ الحرفية أو الاسم العربي
            lat_counts = Counter()
            for r in recs:
                lat = extract_latin(r.get("journal_name_as_written", "")) or extract_latin(r.get("journal_name_ar", ""))
                if lat:
                    lat_counts[lat] += 1
            canon_foreign = lat_counts.most_common(1)[0][0] if lat_counts else ""
            abbrevs = []

        ar_variants = sorted({str(r.get("journal_name_ar", "")).strip() for r in recs if r.get("journal_name_ar")})
        aw_variants = sorted({str(r.get("journal_name_as_written", "")).strip() for r in recs if r.get("journal_name_as_written")})

        canonical_journals[cid] = {
            "canonical_id": cid,
            "canonical_ar": canon_ar,
            "canonical_foreign": canon_foreign,
            "abbreviations": abbrevs,
            "mention_count": len(recs),
            "ar_variants": ar_variants,
            "as_written_variants": aw_variants,
        }

    # خريطة التعيين لكل إحالة (1..3891) مع الحفاظ التام على الصيغة الحرفية الأصلية
    mention_assignments = {}
    for rec in rows:
        ln = rec["_line"]
        cid = ar_to_id[line_to_canon_ar[ln]]
        mention_assignments[str(ln)] = {
            "canonical_id": cid,
            "canonical_ar": line_to_canon_ar[ln],
            "original_journal_name_ar": rec.get("journal_name_ar", ""),
            "original_as_written": rec.get("journal_name_as_written", ""),
        }

    # التحقق البرمجي الحتمي: مطابقة 100%
    total_raw = len(rows)
    total_mapped = sum(j["mention_count"] for j in canonical_journals.values())
    total_assigned = len(mention_assignments)
    assert total_raw == total_mapped == total_assigned, (
        f"MISMATCH: raw={total_raw}, mapped={total_mapped}, assigned={total_assigned}"
    )

    payload = {
        "metadata": {
            "generated_at": datetime.now(timezone.utc).isoformat(),
            "source_file": "data/raw_mentions.jsonl",
            "total_raw_mentions": total_raw,
            "total_mapped_mentions": total_mapped,
            "integrity_ratio": "100.0%",
            "unique_raw_journal_name_ar": len({r.get("journal_name_ar", "").strip() for r in rows}),
            "unique_raw_as_written": len({r.get("journal_name_as_written", "").strip() for r in rows}),
            "total_canonical_journals": len(canonical_journals),
        },
        "canonical_journals": canonical_journals,
        "mention_assignments": mention_assignments,
    }

    OUT_PATH.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"Saved: {OUT_PATH}")
    print(f"Total raw mentions:          {total_raw}")
    print(f"Total mapped mentions:       {total_mapped} (100.0% match)")
    print(f"Unique raw journal_name_ar:  {payload['metadata']['unique_raw_journal_name_ar']}")
    print(f"Total canonical journals:    {len(canonical_journals)}")
    print("\nTop 30 canonical journals:")
    for cid in list(canonical_journals.keys())[:30]:
        j = canonical_journals[cid]
        f_str = f" [{j['canonical_foreign']}]" if j["canonical_foreign"] else ""
        print(f"  {cid} ({j['mention_count']:3d}): {j['canonical_ar']}{f_str}")


if __name__ == "__main__":
    main()
