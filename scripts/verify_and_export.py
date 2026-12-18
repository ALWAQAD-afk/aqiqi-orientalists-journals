#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
التحقق الآلي من مواضع المجلات والدوريات في كتاب «المستشرقون» لنجيب العقيقي،
وتوليد ملفات الإخراج بصيغتَي XLSX و DOCX (دون مكتبات خارجية، باتجاه RTL، أسود على أبيض).
"""

import argparse
import json
import re
import sys
import zipfile
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
PAGES_PATH = ROOT / "data" / "pages.jsonl"
MENTIONS_PATH = ROOT / "data" / "raw_mentions.jsonl"
STATE_PATH = ROOT / "data" / "state.json"
OUTPUT_DIR = ROOT / "output"

COLUMNS = [
    ("journal_name_ar", "الاسم العربي الموحّد", 24),
    ("journal_name_as_written", "الاسم كما ورد في النص", 22),
    ("volume", "الجزء", 8),
    ("page", "الصفحة", 9),
    ("country_or_language", "بلد الصدور أو اللغة", 22),
    ("publisher_or_entity", "الجهة المصدرة", 20),
    ("related_orientalists", "المستشرقون المرتبطون", 24),
    ("reason_for_mention", "سبب الإيراد والسياق", 38),
    ("thematic_category", "التصنيف الموضوعي", 20),
    ("explicit_stance_in_book", "موقف العقيقي المصرح به", 20),
    ("researcher_notes", "تعقيب المحقق", 20),
]

AR_DIACRITICS_RE = re.compile(r"[\u0610-\u061A\u064B-\u065F\u0670\u06D6-\u06ED\u0640]")


def normalize_text(s: str) -> str:
    if not s:
        return ""
    s = AR_DIACRITICS_RE.sub("", s)
    s = s.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    s = s.replace("ى", "ي").replace("ة", "ه")
    s = re.sub(r"\s+", " ", s).strip().casefold()
    return s


def load_pages() -> dict:
    pages = {}
    with PAGES_PATH.open("r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            rec = json.loads(line)
            pages[(rec["volume"], rec["page"])] = rec
    return pages


def load_mentions() -> list:
    mentions = []
    if not MENTIONS_PATH.exists():
        return mentions
    with MENTIONS_PATH.open("r", encoding="utf-8") as f:
        for idx, line in enumerate(f, start=1):
            line = line.strip()
            if not line:
                continue
            rec = json.loads(line)
            rec["_line"] = idx
            mentions.append(rec)
    return mentions


def verify_mentions(pages: dict, mentions: list) -> tuple[bool, list]:
    """يتحقق أن كل موضع موجود فعليًا في نص الصفحة المحال إليها."""
    failures = []
    for rec in mentions:
        key = (rec.get("volume"), rec.get("page"))
        if key not in pages:
            failures.append((rec["_line"], key, rec.get("journal_name_as_written"), "الصفحة غير موجودة في pages.jsonl"))
            continue

        page_text_norm = normalize_text(pages[key]["text"])
        as_written = str(rec.get("journal_name_as_written", "")).strip()
        ar_name = str(rec.get("journal_name_ar", "")).strip()

        as_written_norm = normalize_text(as_written)
        matched = False
        if as_written_norm and as_written_norm in page_text_norm:
            matched = True
        else:
            # محاولة التحقق بأطراف الاسم (كلمتين متتابعتين أو كلمة مميزة >= 4 أحرف)
            tokens = [t for t in re.split(r"[\s،,.;:()\[\]«»\"'/-]+", as_written_norm) if len(t) >= 3]
            if tokens and all(t in page_text_norm for t in tokens):
                matched = True
            elif ar_name:
                ar_norm = normalize_text(ar_name)
                if ar_norm and ar_norm in page_text_norm:
                    matched = True

        if not matched:
            failures.append((rec["_line"], key, as_written, "لم يُعثر على اسم المجلة أو طرفٍ منه في نص الصفحة"))

    return (len(failures) == 0), failures


# ============================================================================
# مولّد XLSX خفيف (OOXML قياسي، اتجاه RTL، دون مكتبات خارجية)
# ============================================================================

def col_letter(idx: int) -> str:
    res = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res = chr(65 + rem) + res
    return res


def build_xlsx(sheets: list[dict], out_path: Path):
    """
    sheets: list of {"name": str, "headers": [str], "widths": [float], "rows": [[val, ...]]}
    """
    out_path.parent.mkdir(parents=True, exist_ok=True)

    # بناء جدول النصوص المشتركة (Shared Strings)
    sst = []
    sst_map = {}

    def add_str(val) -> int:
        s = "" if val is None else str(val)
        if s not in sst_map:
            sst_map[s] = len(sst)
            sst.append(s)
        return sst_map[s]

    sheet_xmls = []
    for sh in sheets:
        cols_xml = ['<cols>']
        for i, w in enumerate(sh["widths"], start=1):
            cols_xml.append(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>')
        cols_xml.append('</cols>')

        rows_xml = ['<sheetData>']
        # صف العناوين (Row 1)
        r_cells = []
        for c_idx, h in enumerate(sh["headers"], start=1):
            ref = f"{col_letter(c_idx)}1"
            si = add_str(h)
            r_cells.append(f'<c r="{ref}" t="s" s="1"><v>{si}</v></c>')
        rows_xml.append(f'<row r="1" ht="26" customHeight="1">{"".join(r_cells)}</row>')

        # صفوف البيانات
        for r_idx, row in enumerate(sh["rows"], start=2):
            r_cells = []
            for c_idx, val in enumerate(row, start=1):
                ref = f"{col_letter(c_idx)}{r_idx}"
                if isinstance(val, int) and not isinstance(val, bool):
                    r_cells.append(f'<c r="{ref}" s="3"><v>{val}</v></c>')
                else:
                    si = add_str(val)
                    r_cells.append(f'<c r="{ref}" t="s" s="2"><v>{si}</v></c>')
            rows_xml.append(f'<row r="{r_idx}">{"".join(r_cells)}</row>')

        rows_xml.append('</sheetData>')

        sheet_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetViews><sheetView rightToLeft="1" workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            '</sheetView></sheetViews>'
            '<sheetFormatPr defaultRowHeight="20"/>'
            + "".join(cols_xml)
            + "".join(rows_xml)
            + '</worksheet>'
        )
        sheet_xmls.append(sheet_xml)

    sst_items = "".join(f'<si><t xml:space="preserve">{escape(s)}</t></si>' for s in sst)
    shared_strings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(sst)}" uniqueCount="{len(sst)}">'
        f'{sst_items}</sst>'
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="11"/><color rgb="FF000000"/><name val="Arial"/></font>'
        '<font><b/><sz val="11"/><color rgb="FF000000"/><name val="Arial"/></font>'
        '</fonts>'
        '<fills count="2">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '</fills>'
        '<borders count="2">'
        '<border><left/><right/><top/><bottom/><diagonal/></border>'
        '<border>'
        '<left style="thin"><color rgb="FF000000"/></left>'
        '<right style="thin"><color rgb="FF000000"/></right>'
        '<top style="thin"><color rgb="FF000000"/></top>'
        '<bottom style="thin"><color rgb="FF000000"/></bottom>'
        '<diagonal/>'
        '</border>'
        '</borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="4">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        # s=1: Header (bold, centered, wrapped, thin border)
        '<xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/>'
        '</xf>'
        # s=2: Text cell (right-aligned, wrapped, thin border)
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="right" vertical="top" wrapText="1" readingOrder="2"/>'
        '</xf>'
        # s=3: Numeric cell (center-aligned, thin border)
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="center" vertical="top" readingOrder="2"/>'
        '</xf>'
        '</cellXfs>'
        '</styleSheet>'
    )

    wb_sheets = "".join(
        f'<sheet name="{escape(sh["name"][:31])}" sheetId="{i}" r:id="rId{i}"/>'
        for i, sh in enumerate(sheets, start=1)
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'<sheets>{wb_sheets}</sheets>'
        '</workbook>'
    )

    wb_rels = [
        f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i}.xml"/>'
        for i in range(1, len(sheets) + 1)
    ]
    n = len(sheets)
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
    ]
    for i in range(1, len(sheets) + 1):
        ct_overrides.append(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        )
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
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/sharedStrings.xml", shared_strings_xml)
        for i, sxml in enumerate(sheet_xmls, start=1):
            zf.writestr(f"xl/worksheets/sheet{i}.xml", sxml)


# ============================================================================
# مولّد DOCX خفيف (RTL، أسود على أبيض، عناوين في الوسط، متن وجداول يمين)
# ============================================================================

def docx_p(text: str, align: str = "right", bold: bool = False, size_half_pt: int = 24, space_after: int = 120) -> str:
    b_tag = "<w:b/><w:bCs/>" if bold else ""
    rpr = (
        f'<w:rPr>'
        f'<w:rFonts w:ascii="Simplified Arabic" w:hAnsi="Simplified Arabic" w:cs="Simplified Arabic"/>'
        f'{b_tag}<w:color w:val="000000"/>'
        f'<w:sz w:val="{size_half_pt}"/><w:szCs w:val="{size_half_pt}"/>'
        f'<w:rtl/>'
        f'</w:rPr>'
    )
    return (
        f'<w:p>'
        f'<w:pPr><w:bidi/><w:jc w:val="{align}"/><w:spacing w:after="{space_after}"/></w:pPr>'
        f'<w:r>{rpr}<w:t xml:space="preserve">{escape(str(text))}</w:t></w:r>'
        f'</w:p>'
    )


def docx_table(headers: list[str], rows: list[list], col_widths_dxa: list[int]) -> str:
    tbl_pr = (
        '<w:tblPr>'
        '<w:bidiVisual/>'
        '<w:tblW w:w="0" w:type="auto"/>'
        '<w:jc w:val="right"/>'
        '<w:tblBorders>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '</w:tblBorders>'
        '<w:tblCellMar>'
        '<w:top w:w="60" w:type="dxa"/><w:left w:w="80" w:type="dxa"/>'
        '<w:bottom w:w="60" w:type="dxa"/><w:right w:w="80" w:type="dxa"/>'
        '</w:tblCellMar>'
        '</w:tblPr>'
    )
    grid = "<w:tblGrid>" + "".join(f'<w:gridCol w:w="{w}"/>' for w in col_widths_dxa) + "</w:tblGrid>"

    # صف العناوين (أسود على أبيض، خط عريض، محاذاة لليمين)
    hdr_cells = []
    for h, w in zip(headers, col_widths_dxa):
        hdr_cells.append(
            f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/></w:tcPr>'
            f'{docx_p(h, align="right", bold=True, size_half_pt=20, space_after=40)}'
            f'</w:tc>'
        )
    hdr_row = '<w:tr><w:trPr><w:tblHeader/></w:trPr>' + "".join(hdr_cells) + '</w:tr>'

    body_rows = []
    for row in rows:
        cells = []
        for val, w in zip(row, col_widths_dxa):
            cells.append(
                f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/></w:tcPr>'
                f'{docx_p("" if val is None else str(val), align="right", bold=False, size_half_pt=19, space_after=40)}'
                f'</w:tc>'
            )
        body_rows.append('<w:tr>' + "".join(cells) + '</w:tr>')

    return '<w:tbl>' + tbl_pr + grid + hdr_row + "".join(body_rows) + '</w:tbl>'


def build_docx(title: str, subtitle: str, intro_paragraphs: list[str], sections: list[dict], out_path: Path):
    """
    sections: list of {"heading": str, "headers": [str], "rows": [[...]], "col_widths": [int]}
    """
    out_path.parent.mkdir(parents=True, exist_ok=True)
    body_parts = []
    body_parts.append(docx_p(title, align="center", bold=True, size_half_pt=34, space_after=140))
    body_parts.append(docx_p(subtitle, align="center", bold=False, size_half_pt=24, space_after=200))

    for p in intro_paragraphs:
        body_parts.append(docx_p(p, align="right", bold=False, size_half_pt=22, space_after=100))

    for sec in sections:
        body_parts.append(docx_p(sec["heading"], align="center", bold=True, size_half_pt=28, space_after=140))
        if sec.get("note"):
            body_parts.append(docx_p(sec["note"], align="right", bold=False, size_half_pt=21, space_after=100))
        body_parts.append(docx_table(sec["headers"], sec["rows"], sec["col_widths"]))
        body_parts.append(docx_p("", align="right", bold=False, size_half_pt=16, space_after=120))

    # صفحة A4 بالعرض (Landscape) لتناسب جداول الفهرسة ذات 11 عمودًا
    sect_pr = (
        '<w:sectPr>'
        '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
        '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="450" w:footer="450" w:gutter="0"/>'
        '<w:bidi/>'
        '</w:sectPr>'
    )

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:body>' + "".join(body_parts) + sect_pr + '</w:body>'
        '</w:document>'
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:docDefaults><w:rPrDefault><w:rPr>'
        '<w:rFonts w:ascii="Simplified Arabic" w:hAnsi="Simplified Arabic" w:cs="Simplified Arabic"/>'
        '<w:color w:val="000000"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:rtl/>'
        '</w:rPr></w:rPrDefault></w:docDefaults>'
        '</w:styles>'
    )

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        '</Types>'
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '</Relationships>'
    )

    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '</Relationships>'
    )

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("word/document.xml", document_xml)
        zf.writestr("word/styles.xml", styles_xml)
        zf.writestr("word/_rels/document.xml.rels", doc_rels_xml)


def build_grouped_index(mentions: list, key_fn, header_label: str) -> tuple[list[str], list[list]]:
    groups = defaultdict(list)
    for m in mentions:
        k = key_fn(m) or "غير مذكور"
        groups[k].append(m)

    headers = [header_label, "المجلات والدوريات", "عدد المواضع", "الإحالات (جزء/صفحة)"]
    rows = []
    for k in sorted(groups.keys()):
        items = groups[k]
        journals = sorted({it["journal_name_ar"] for it in items})
        refs = [f"ج{it['volume']} ص{it['page']}" for it in items]
        rows.append([k, "؛ ".join(journals), len(items), "، ".join(refs)])
    return headers, rows


def main():
    parser = argparse.ArgumentParser(description="التحقق الآلي وتوليد فهارس المجلات والدوريات")
    parser.add_argument("--mode", choices=["sample", "full"], default="sample")
    args = parser.parse_args()

    pages = load_pages()
    mentions = load_mentions()

    ok, failures = verify_mentions(pages, mentions)
    print(f"Verified {len(mentions)} mentions against {len(pages)} pages.")
    if not ok:
        print("VERIFICATION FAILED:")
        for line_no, key, name, reason in failures:
            print(f"  - Line {line_no} (ج{key[0]} ص{key[1]}) [{name}]: {reason}")
        sys.exit(1)
    print("Verification PASSED: 100% of citations match the source page text.")

    state = {}
    if STATE_PATH.exists():
        state = json.loads(STATE_PATH.read_text(encoding="utf-8"))

    headers = [c[1] for c in COLUMNS]
    widths = [c[2] for c in COLUMNS]
    main_rows = [[m.get(c[0], "") for c in COLUMNS] for m in mentions]

    # عرض الأعمدة في Word بالـ DXA (مجموعها ~ 15398 داخل صفحة A4 بالعرض مع هوامش 720)
    col_widths_dxa = [1450, 1300, 550, 650, 1350, 1200, 1450, 2900, 1350, 1550, 1648]

    if args.mode == "sample":
        xlsx_path = OUTPUT_DIR / "sample_50_pages.xlsx"
        docx_path = OUTPUT_DIR / "sample_50_pages.docx"

        summary_rows = [
            ["الكتاب", "المستشرقون — نجيب العقيقي (الطبعة الثالثة، دار المعارف، 1964م)"],
            ["إجمالي صفحات الكتاب في الملف", len(pages)],
            ["نطاق العيّنة التجريبية", f"أول {state.get('last_processed_seq_index', 50)} صفحةً من الملف (ج1 ص1 – ج1 ص{state.get('last_processed_page', 55)})"],
            ["عدد مواضع الدوريات المستخرجة", len(mentions)],
            ["نتيجة التحقق الآلي", f"نجح التحقق بنسبة 100% ({len(mentions)}/{len(mentions)})"],
            ["ملاحظة منهجية", "الصفحات (1–55) تمثل التوطئة والمدخل التاريخي (مهد الحضارة، العرب قبل الإسلام، فتوح الإسلام) قبل بدء تراجم المستشرقين، ولذلك اقتصرت الدوريات فيها على الإحالات المرجعية في الهوامش."],
        ]

        sheets = [
            {"name": "فهرس العينة (أول 50 صفحة)", "headers": headers, "widths": widths, "rows": main_rows},
            {"name": "ملخص التحقق", "headers": ["البيان", "القيمة"], "widths": [30, 75], "rows": summary_rows},
        ]
        build_xlsx(sheets, xlsx_path)

        intro = [
            f"الكتاب: المستشرقون — تأليف نجيب العقيقي (الطبعة الثالثة، دار المعارف، القاهرة، 1964م، عن نسخة المكتبة الشاملة الموافقة للمطبوع).",
            f"نطاق العيّنة: أول {state.get('last_processed_seq_index', 50)} صفحةً من الملف (من الجزء الأول ص 1 إلى الجزء الأول ص {state.get('last_processed_page', 55)})، وتمثل التوطئة والفصول التمهيدية الثلاثة قبل بدء تراجم المستشرقين.",
            f"عدد المواضع المستخرجة والمتحقق منها آليًا في نص الصفحات: {len(mentions)} موضعًا (بنسبة مطابقة 100%).",
        ]
        sections = [
            {
                "heading": "جدول مواضع المجلات والدوريات في أول 50 صفحة",
                "headers": headers,
                "rows": main_rows,
                "col_widths": col_widths_dxa,
            }
        ]
        build_docx(
            title="فهرس المجلات والدوريات في كتاب «المستشرقون» لنجيب العقيقي",
            subtitle="العيّنة التجريبية — أول 50 صفحةً (ج1 ص1 – ج1 ص55)",
            intro_paragraphs=intro,
            sections=sections,
            out_path=docx_path,
        )
        print(f"Generated: {xlsx_path}")
        print(f"Generated: {docx_path}")

    else:
        xlsx_path = OUTPUT_DIR / "journals_index_full.xlsx"
        docx_path = OUTPUT_DIR / "journals_index_full.docx"

        h_alpha, r_alpha = build_grouped_index(mentions, lambda m: m.get("journal_name_ar", ""), "الاسم العربي الموحّد للمجلة")
        h_geo, r_geo = build_grouped_index(mentions, lambda m: m.get("country_or_language", ""), "البلد أو اللغة")
        h_ori, r_ori = build_grouped_index(mentions, lambda m: m.get("related_orientalists", ""), "المستشرق")
        h_thm, r_thm = build_grouped_index(mentions, lambda m: m.get("thematic_category", ""), "التصنيف الموضوعي")
        h_rsn, r_rsn = build_grouped_index(
            mentions,
            lambda m: str(m.get("reason_for_mention", "")).split(":")[0].strip(),
            "سبب الإيراد",
        )

        sheets = [
            {"name": "جميع المواضع", "headers": headers, "widths": widths, "rows": main_rows},
            {"name": "الفهرس الألفبائي الجامع", "headers": h_alpha, "widths": [28, 36, 12, 36], "rows": r_alpha},
            {"name": "الفهرس الجغرافي واللغوي", "headers": h_geo, "widths": [26, 38, 12, 36], "rows": r_geo},
            {"name": "فهرس المستشرقين", "headers": h_ori, "widths": [28, 38, 12, 36], "rows": r_ori},
            {"name": "الفهرس الموضوعي", "headers": h_thm, "widths": [26, 38, 12, 36], "rows": r_thm},
            {"name": "فهرس سبب الإيراد", "headers": h_rsn, "widths": [26, 38, 12, 36], "rows": r_rsn},
        ]
        build_xlsx(sheets, xlsx_path)

        grp_widths = [3200, 6200, 1400, 4598]
        sections = [
            {"heading": "أولًا: جدول جميع المواضع المستخرجة", "headers": headers, "rows": main_rows, "col_widths": col_widths_dxa},
            {"heading": "ثانيًا: الفهرس الألفبائي الجامع", "headers": h_alpha, "rows": r_alpha, "col_widths": grp_widths},
            {"heading": "ثالثًا: الفهرس الجغرافي واللغوي", "headers": h_geo, "rows": r_geo, "col_widths": grp_widths},
            {"heading": "رابعًا: فهرس المستشرقين", "headers": h_ori, "rows": r_ori, "col_widths": grp_widths},
            {"heading": "خامسًا: الفهرس الموضوعي", "headers": h_thm, "rows": r_thm, "col_widths": grp_widths},
            {"heading": "سادسًا: فهرس سبب الإيراد", "headers": h_rsn, "rows": r_rsn, "col_widths": grp_widths},
        ]
        build_docx(
            title="الفهرس الشامل للمجلات والدوريات في كتاب «المستشرقون» لنجيب العقيقي",
            subtitle="الطبعة الثالثة — دار المعارف (1964م) — الأجزاء الثلاثة",
            intro_paragraphs=[f"إجمالي المواضع المستخرجة والمتحقق منها آليًا: {len(mentions)} موضعًا."],
            sections=sections,
            out_path=docx_path,
        )
        print(f"Generated: {xlsx_path}")
        print(f"Generated: {docx_path}")


if __name__ == "__main__":
    main()
