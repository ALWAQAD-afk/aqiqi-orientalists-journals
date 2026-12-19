#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
الخطوة 3: توليد قوالب التسليم الثلاثة النهائية (دون مكتبات خارجية):
1. output/journals_index_full.xlsx (7 أوراق، RTL، تجميد الصف العلوي، تصفية تلقائية)
2. output/journals_index_full.docx (RTL، أسود على أبيض، عناوين وسط، متن وجداول يمين، أرقام 1,2,3)
3. output/journals_explorer.html   (صفحة مستقلة بلا إنترنت، RTL، بحث فوري وتصفية شاملة)
"""

import json
import re
import zipfile
from collections import Counter, defaultdict
from pathlib import Path
from xml.sax.saxutils import escape

ROOT = Path(__file__).resolve().parent.parent
RAW_PATH = ROOT / "data" / "raw_mentions.jsonl"
CANON_PATH = ROOT / "data" / "canonical_map.json"
MASTER_PATH = ROOT / "data" / "journals_master.json"
OUTPUT_DIR = ROOT / "output"

THEMATIC_ORDER = [
    "الدوريات التنصيرية والتبشيرية والكنسية",
    "إسلاميات وقرآن وحديث",
    "تراث ومخطوطات",
    "تاريخ وآثار",
    "لغات وآداب",
    "استشراق عام",
]

REASON_BUCKETS = ["تأسيس/تحرير", "نشر بحث", "تحقيق مخطوط", "إحالة عابرة"]

CTRL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
AR_SORT_RE = re.compile(r"^(ال)")


def clean_xml_str(val) -> str:
    if val is None:
        return ""
    return CTRL_RE.sub("", str(val))


def ar_sort_key(s: str) -> str:
    s = (s or "").strip()
    s = s.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا")
    return s


def col_letter(idx: int) -> str:
    res = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res = chr(65 + rem) + res
    return res


def format_occurrences_compact(occs: list[dict], max_items: int | None = None) -> str:
    refs = [f"ج{o['volume']} ص{o['page']}" for o in occs]
    if max_items and len(refs) > max_items:
        shown = "، ".join(refs[:max_items])
        return f"{shown} ... (+{len(refs) - max_items} موضعًا)"
    return "، ".join(refs)


# ============================================================================
# 1. مولّد XLSX (OOXML قياسي، RTL، تجميد الصف العلوي، تصفية تلقائية)
# ============================================================================
def build_xlsx(sheets: list[dict], out_path: Path):
    out_path.parent.mkdir(parents=True, exist_ok=True)
    sst = []
    sst_map = {}

    def add_str(val) -> int:
        s = clean_xml_str(val)
        if s not in sst_map:
            sst_map[s] = len(sst)
            sst.append(s)
        return sst_map[s]

    sheet_xmls = []
    for sh in sheets:
        headers = sh["headers"]
        widths = sh["widths"]
        rows = sh["rows"]
        num_cols = len(headers)
        last_col = col_letter(num_cols)
        last_row = len(rows) + 1

        cols_xml = ["<cols>"]
        for i, w in enumerate(widths, start=1):
            cols_xml.append(f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>')
        cols_xml.append("</cols>")

        rows_xml = ["<sheetData>"]
        # صف العناوين (Row 1)
        r_cells = []
        for c_idx, h in enumerate(headers, start=1):
            ref = f"{col_letter(c_idx)}1"
            si = add_str(h)
            r_cells.append(f'<c r="{ref}" t="s" s="1"><v>{si}</v></c>')
        rows_xml.append(f'<row r="1" ht="28" customHeight="1">{"".join(r_cells)}</row>')

        # صفوف البيانات
        for r_idx, row in enumerate(rows, start=2):
            r_cells = []
            for c_idx, val in enumerate(row, start=1):
                ref = f"{col_letter(c_idx)}{r_idx}"
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    r_cells.append(f'<c r="{ref}" s="3"><v>{val}</v></c>')
                else:
                    si = add_str(val)
                    r_cells.append(f'<c r="{ref}" t="s" s="2"><v>{si}</v></c>')
            rows_xml.append(f'<row r="{r_idx}">{"".join(r_cells)}</row>')
        rows_xml.append("</sheetData>")

        auto_filter = f'<autoFilter ref="A1:{last_col}{last_row}"/>' if sh.get("autofilter", True) else ""

        sheet_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetViews><sheetView rightToLeft="1" workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            "</sheetView></sheetViews>"
            '<sheetFormatPr defaultRowHeight="20"/>'
            + "".join(cols_xml)
            + "".join(rows_xml)
            + auto_filter
            + "</worksheet>"
        )
        sheet_xmls.append(sheet_xml)

    sst_items = "".join(f'<si><t xml:space="preserve">{escape(s)}</t></si>' for s in sst)
    shared_strings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(sst)}" uniqueCount="{len(sst)}">'
        f"{sst_items}</sst>"
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="11"/><color rgb="FF000000"/><name val="Arial"/></font>'
        '<font><b/><sz val="11"/><color rgb="FF000000"/><name val="Arial"/></font>'
        "</fonts>"
        '<fills count="3">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill>'
        "</fills>"
        '<borders count="2">'
        "<border><left/><right/><top/><bottom/><diagonal/></border>"
        "<border>"
        '<left style="thin"><color rgb="FF000000"/></left>'
        '<right style="thin"><color rgb="FF000000"/></right>'
        '<top style="thin"><color rgb="FF000000"/></top>'
        '<bottom style="thin"><color rgb="FF000000"/></bottom>'
        "<diagonal/>"
        "</border>"
        "</borders>"
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="4">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="center" vertical="center" wrapText="1" readingOrder="2"/>'
        "</xf>"
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="right" vertical="top" wrapText="1" readingOrder="2"/>'
        "</xf>"
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="center" vertical="top" readingOrder="2"/>'
        "</xf>"
        "</cellXfs>"
        "</styleSheet>"
    )

    wb_sheets = "".join(
        f'<sheet name="{escape(sh["name"][:31])}" sheetId="{i}" r:id="rId{i}"/>'
        for i, sh in enumerate(sheets, start=1)
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<sheets>{wb_sheets}</sheets>"
        "</workbook>"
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
        + "</Relationships>"
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        "</Relationships>"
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
        + "</Types>"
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
# 2. مولّد DOCX (RTL، أسود على أبيض بلا بهرجة، عناوين وسط، متن وجداول يمين، أرقام 1,2,3)
# ============================================================================
def docx_p(text: str, align: str = "right", bold: bool = False, size_half_pt: int = 22, space_after: int = 100, page_break: bool = False) -> str:
    b_tag = "<w:b/><w:bCs/>" if bold else ""
    pb_tag = "<w:pageBreakBefore/>" if page_break else ""
    rpr = (
        "<w:rPr>"
        '<w:rFonts w:ascii="Simplified Arabic" w:hAnsi="Simplified Arabic" w:cs="Simplified Arabic"/>'
        f"{b_tag}<w:color w:val=\"000000\"/>"
        f'<w:sz w:val="{size_half_pt}"/><w:szCs w:val="{size_half_pt}"/>'
        "<w:rtl/>"
        "</w:rPr>"
    )
    return (
        "<w:p>"
        f'<w:pPr>{pb_tag}<w:bidi/><w:jc w:val="{align}"/><w:spacing w:after="{space_after}"/></w:pPr>'
        f'<w:r>{rpr}<w:t xml:space="preserve">{escape(clean_xml_str(text))}</w:t></w:r>'
        "</w:p>"
    )


def docx_table(headers: list[str], rows: list[list], col_widths_dxa: list[int]) -> str:
    tbl_pr = (
        "<w:tblPr>"
        "<w:bidiVisual/>"
        '<w:tblW w:w="0" w:type="auto"/>'
        '<w:jc w:val="right"/>'
        "<w:tblBorders>"
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
        "</w:tblBorders>"
        "<w:tblCellMar>"
        '<w:top w:w="50" w:type="dxa"/><w:left w:w="70" w:type="dxa"/>'
        '<w:bottom w:w="50" w:type="dxa"/><w:right w:w="70" w:type="dxa"/>'
        "</w:tblCellMar>"
        "</w:tblPr>"
    )
    grid = "<w:tblGrid>" + "".join(f'<w:gridCol w:w="{w}"/>' for w in col_widths_dxa) + "</w:tblGrid>"

    hdr_cells = []
    for h, w in zip(headers, col_widths_dxa):
        hdr_cells.append(
            f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/></w:tcPr>'
            f'{docx_p(h, align="right", bold=True, size_half_pt=20, space_after=30)}'
            "</w:tc>"
        )
    hdr_row = "<w:tr><w:trPr><w:tblHeader/></w:trPr>" + "".join(hdr_cells) + "</w:tr>"

    body_rows = []
    for row in rows:
        cells = []
        for val, w in zip(row, col_widths_dxa):
            cells.append(
                f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/></w:tcPr>'
                f'{docx_p("" if val is None else str(val), align="right", bold=False, size_half_pt=18, space_after=30)}'
                "</w:tc>"
            )
        body_rows.append("<w:tr>" + "".join(cells) + "</w:tr>")

    return "<w:tbl>" + tbl_pr + grid + hdr_row + "".join(body_rows) + "</w:tbl>"


def build_docx(title: str, subtitle: str, intro_paragraphs: list[str], sections: list[dict], out_path: Path):
    out_path.parent.mkdir(parents=True, exist_ok=True)
    body_parts = [
        docx_p(title, align="center", bold=True, size_half_pt=34, space_after=140),
        docx_p(subtitle, align="center", bold=False, size_half_pt=24, space_after=200),
    ]
    for p in intro_paragraphs:
        body_parts.append(docx_p(p, align="right", bold=False, size_half_pt=22, space_after=90))

    for sec in sections:
        body_parts.append(
            docx_p(
                sec["heading"],
                align="center",
                bold=True,
                size_half_pt=28,
                space_after=120,
                page_break=sec.get("page_break", False),
            )
        )
        if sec.get("note"):
            body_parts.append(docx_p(sec["note"], align="right", bold=False, size_half_pt=20, space_after=90))
        body_parts.append(docx_table(sec["headers"], sec["rows"], sec["col_widths"]))
        body_parts.append(docx_p("", align="right", bold=False, size_half_pt=14, space_after=100))

    # A4 بالعرض (Landscape)
    sect_pr = (
        "<w:sectPr>"
        '<w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
        '<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="450" w:footer="450" w:gutter="0"/>'
        "<w:bidi/>"
        "</w:sectPr>"
    )

    document_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:body>" + "".join(body_parts) + sect_pr + "</w:body>"
        "</w:document>"
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        "<w:docDefaults><w:rPrDefault><w:rPr>"
        '<w:rFonts w:ascii="Simplified Arabic" w:hAnsi="Simplified Arabic" w:cs="Simplified Arabic"/>'
        '<w:color w:val="000000"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:rtl/>'
        "</w:rPr></w:rPrDefault></w:docDefaults>"
        "</w:styles>"
    )

    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
        "</Types>"
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        "</Relationships>"
    )

    doc_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    )

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("word/document.xml", document_xml)
        zf.writestr("word/styles.xml", styles_xml)
        zf.writestr("word/_rels/document.xml.rels", doc_rels_xml)


# ============================================================================
# 3. مولّد HTML التفاعلي المستقل (بلا إنترنت، RTL، بحث فوري وتصفية شاملة)
# ============================================================================
def format_size(num_bytes: int) -> str:
    if num_bytes >= 1024 * 1024:
        return f"{num_bytes / (1024 * 1024):.1f} MB"
    return f"{round(num_bytes / 1024)} KB"


def build_html(master: dict, out_path: Path, docx_size: str = "372 KB", xlsx_size: str = "679 KB"):
    out_path.parent.mkdir(parents=True, exist_ok=True)
    journals = master["journals"]

    # ضغط البيانات المدمجة في الصفحة (بحقول مختصرة واضحة للسرعة والعمل بلا إنترنت)
    compact_journals = []
    for j in journals:
        compact_journals.append({
            "id": j["canonical_id"],
            "ar": j["canonical_ar"],
            "en": j["canonical_foreign"],
            "ab": j["abbreviations"],
            "vr": j["variants_and_typos"],
            "co": j["country"],
            "la": j["language"],
            "pu": j["publishers"],
            "mc": j["mention_count"],
            "vd": j["volume_distribution"],
            "oc": j["orientalists_count"],
            "or": j["orientalists"],
            "rd": j["reason_distribution"],
            "dt": j["dominant_thematic_category"],
            "ts": j["thematic_section"],
            "ms": j["is_missionary_or_church"],
            "st": j["explicit_stances"],
            "occ": [
                {
                    "v": o["volume"],
                    "p": o["page"],
                    "aw": o["as_written"],
                    "or": o["orientalists"],
                    "rc": o["reason_category"],
                    "rd": o["reason_detail"],
                    "tc": o["thematic_category"],
                    "st": o["explicit_stance"],
                }
                for o in j["occurrences"]
            ],
        })

    data_json = json.dumps(compact_journals, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    thematic_order_json = json.dumps(THEMATIC_ORDER, ensure_ascii=False)

    html = f"""<!DOCTYPE html>
<html lang="ar" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>كشاف المجلات والدوريات في كتاب «المستشرقون» لنجيب العقيقي</title>
<style>
  :root {{
    --bg: #f6f4ef;
    --card: #ffffff;
    --ink: #1b242c;
    --muted: #5a6570;
    --border: #dcd6ca;
    --accent: #23495d;
    --accent-soft: #e9f0f4;
    --miss-bg: #f9ecea;
    --miss-ink: #7d261d;
    --miss-border: #e5bfb9;
  }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    background: var(--bg);
    color: var(--ink);
    font-family: "Amiri", "Traditional Arabic", "Noto Naskh Arabic", "Segoe UI", Tahoma, sans-serif;
    line-height: 1.65;
  }}
  header {{
    background: var(--card);
    border-bottom: 1px solid var(--border);
    padding: 20px 24px 16px;
  }}
  .wrap {{
    max-width: 1280px;
    margin: 0 auto;
    padding: 0 16px;
  }}
  h1 {{
    margin: 0 0 6px;
    font-size: 1.65rem;
    color: var(--ink);
    text-align: center;
  }}
  .subtitle {{
    margin: 0;
    text-align: center;
    color: var(--muted);
    font-size: 0.98rem;
  }}
  .stats-bar {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(170px, 1fr));
    gap: 10px;
    margin: 16px 0;
  }}
  .stat-box {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 10px 14px;
    text-align: center;
  }}
  .stat-num {{
    font-size: 1.45rem;
    font-weight: 700;
    color: var(--accent);
    direction: ltr;
    unicode-bidi: isolate;
  }}
  .stat-lbl {{
    font-size: 0.88rem;
    color: var(--muted);
  }}
  .filters {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 14px;
    margin-bottom: 16px;
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(195px, 1fr));
    gap: 10px;
    align-items: end;
  }}
  .field label {{
    display: block;
    font-size: 0.85rem;
    color: var(--muted);
    margin-bottom: 4px;
    font-weight: 600;
  }}
  .field input, .field select {{
    width: 100%;
    padding: 8px 10px;
    border: 1px solid var(--border);
    border-radius: 4px;
    font-family: inherit;
    font-size: 0.95rem;
    background: #fff;
    color: var(--ink);
  }}
  .field input:focus, .field select:focus {{
    outline: 2px solid var(--accent);
    border-color: var(--accent);
  }}
  .btn {{
    padding: 8px 14px;
    border: 1px solid var(--border);
    background: var(--accent);
    color: #fff;
    border-radius: 4px;
    cursor: pointer;
    font-family: inherit;
    font-size: 0.92rem;
  }}
  .btn.secondary {{
    background: #fff;
    color: var(--ink);
  }}
  .btn:hover {{ opacity: 0.92; }}
  .toolbar {{
    display: flex;
    flex-wrap: wrap;
    justify-content: space-between;
    align-items: center;
    gap: 10px;
    margin-bottom: 12px;
    font-size: 0.92rem;
    color: var(--muted);
  }}
  .grid {{
    display: grid;
    grid-template-columns: repeat(auto-fill, minmax(360px, 1fr));
    gap: 12px;
  }}
  .card {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 14px 16px;
    cursor: pointer;
    transition: border-color 0.15s, box-shadow 0.15s;
    display: flex;
    flex-direction: column;
    gap: 6px;
  }}
  .card:hover {{
    border-color: var(--accent);
    box-shadow: 0 2px 8px rgba(0,0,0,0.06);
  }}
  .card-head {{
    display: flex;
    justify-content: space-between;
    align-items: flex-start;
    gap: 8px;
  }}
  .card-title {{
    font-size: 1.12rem;
    font-weight: 700;
    color: var(--ink);
    margin: 0;
  }}
  .card-en {{
    font-size: 0.88rem;
    color: var(--muted);
    direction: ltr;
    text-align: right;
    word-break: break-word;
  }}
  .badge-count {{
    background: var(--accent-soft);
    color: var(--accent);
    border: 1px solid #c5d7e2;
    border-radius: 12px;
    padding: 2px 10px;
    font-size: 0.85rem;
    font-weight: 700;
    white-space: nowrap;
  }}
  .tags {{
    display: flex;
    flex-wrap: wrap;
    gap: 6px;
    margin-top: 2px;
  }}
  .tag {{
    font-size: 0.8rem;
    padding: 2px 8px;
    border-radius: 4px;
    background: #f1eee8;
    border: 1px solid var(--border);
    color: var(--ink);
  }}
  .tag.miss {{
    background: var(--miss-bg);
    border-color: var(--miss-border);
    color: var(--miss-ink);
    font-weight: 600;
  }}
  .meta-line {{
    font-size: 0.86rem;
    color: var(--muted);
  }}
  .pager {{
    display: flex;
    justify-content: center;
    align-items: center;
    gap: 10px;
    margin: 20px 0 36px;
  }}
  /* نافذة تفاصيل البطاقة */
  .modal-backdrop {{
    position: fixed;
    inset: 0;
    background: rgba(20, 26, 32, 0.55);
    display: none;
    justify-content: center;
    align-items: flex-start;
    padding: 24px 12px;
    overflow-y: auto;
    z-index: 1000;
  }}
  .modal-backdrop.open {{ display: flex; }}
  .modal {{
    background: var(--card);
    border: 1px solid var(--border);
    border-radius: 8px;
    width: 100%;
    max-width: 960px;
    padding: 22px 24px;
    box-shadow: 0 8px 30px rgba(0,0,0,0.2);
  }}
  .modal-top {{
    display: flex;
    justify-content: space-between;
    align-items: flex-start;
    gap: 12px;
    border-bottom: 1px solid var(--border);
    padding-bottom: 12px;
    margin-bottom: 14px;
  }}
  .close-btn {{
    background: #f1eee8;
    border: 1px solid var(--border);
    border-radius: 4px;
    padding: 4px 12px;
    cursor: pointer;
    font-size: 1rem;
    font-family: inherit;
  }}
  .kv-grid {{
    display: grid;
    grid-template-columns: repeat(auto-fit, minmax(220px, 1fr));
    gap: 10px;
    margin-bottom: 16px;
    background: #faf9f5;
    border: 1px solid var(--border);
    border-radius: 6px;
    padding: 12px;
    font-size: 0.92rem;
  }}
  .kv strong {{ color: var(--accent); }}
  table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 0.9rem;
    margin-top: 8px;
  }}
  th, td {{
    border: 1px solid var(--border);
    padding: 7px 9px;
    text-align: right;
    vertical-align: top;
  }}
  th {{
    background: #f1eee8;
    font-weight: 700;
  }}
  .stance-box {{
    background: #fdf9ed;
    border: 1px solid #e3d3a3;
    border-radius: 5px;
    padding: 10px 12px;
    margin-bottom: 12px;
    font-size: 0.93rem;
  }}
  @media (max-width: 600px) {{
    .grid {{ grid-template-columns: 1fr; }}
  }}
  .download-bar {{
    background: var(--card);
    border: 1px solid var(--border);
    border-right: 4px solid var(--accent);
    border-radius: 6px;
    padding: 12px 16px;
    margin: 16px 0 4px;
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    justify-content: space-between;
    gap: 12px;
  }}
  .download-title {{
    font-weight: 700;
    color: var(--ink);
    font-size: 1rem;
  }}
  .download-actions {{
    display: flex;
    flex-wrap: wrap;
    gap: 10px;
  }}
  .dl-btn {{
    display: inline-flex;
    align-items: center;
    gap: 8px;
    padding: 8px 14px;
    border-radius: 5px;
    text-decoration: none;
    font-size: 0.92rem;
    font-weight: 600;
    border: 1px solid var(--accent);
    transition: background 0.15s, color 0.15s;
  }}
  .dl-btn.primary {{
    background: var(--accent);
    color: #fff;
  }}
  .dl-btn.primary:hover {{ background: #1a3747; }}
  .dl-btn.outline {{
    background: var(--accent-soft);
    color: var(--accent);
  }}
  .dl-btn.outline:hover {{ background: #dce7ee; }}
  .dl-size {{
    font-size: 0.8rem;
    opacity: 0.85;
    direction: ltr;
    unicode-bidi: isolate;
  }}
</style>
</head>
<body>
<header>
  <div class="wrap">
    <h1>كشاف المجلات والدوريات في كتاب «المستشرقون» لنجيب العقيقي</h1>
    <p class="subtitle">فهرس علمي موحّد يعمل بلا إنترنت — الطبعة الثالثة (دار المعارف، 1964م، الأجزاء الثلاثة)</p>
  </div>
</header>

<main class="wrap">
  <section class="download-bar" aria-label="تحميل الفهارس الكاملة">
    <div class="download-title">تحميل الفهارس الكاملة</div>
    <div class="download-actions">
      <a class="dl-btn primary" href="./downloads/journals_index_full.docx" download>
        <span>تحميل نسخة الطباعة والمطالعة (Word — DOCX)</span>
        <span class="dl-size">({docx_size})</span>
      </a>
      <a class="dl-btn outline" href="./downloads/journals_index_full.xlsx" download>
        <span>تحميل جداول التصفية والتعقيب (Excel — XLSX)</span>
        <span class="dl-size">({xlsx_size})</span>
      </a>
    </div>
  </section>
  <section class="stats-bar">
    <div class="stat-box"><div class="stat-num" id="st-journals">0</div><div class="stat-lbl">دورية موحدة مطابقة</div></div>
    <div class="stat-box"><div class="stat-num" id="st-mentions">0</div><div class="stat-lbl">إجمالي الإحالات</div></div>
    <div class="stat-box"><div class="stat-num" id="st-miss">0</div><div class="stat-lbl">دورية تنصيرية / كنسية</div></div>
    <div class="stat-box"><div class="stat-num" id="st-countries">0</div><div class="stat-lbl">بلد صدور</div></div>
  </section>

  <section class="filters">
    <div class="field" style="grid-column: span 2;">
      <label for="f-search">بحث فوري (الاسم العربي، الأعجمي، المختصر، الصيغ البديلة، أو المستشرق)</label>
      <input type="text" id="f-search" placeholder="مثال: ZDMG، الآسيوية، هسبيريس، المسلم ورلد، بروكلمان...">
    </div>
    <div class="field">
      <label for="f-section">الباب الموضوعي والمنهجي</label>
      <select id="f-section"><option value="">الكل</option></select>
    </div>
    <div class="field">
      <label for="f-country">بلد الصدور</label>
      <select id="f-country"><option value="">الكل</option></select>
    </div>
    <div class="field">
      <label for="f-reason">سبب الإيراد</label>
      <select id="f-reason">
        <option value="">الكل</option>
        <option value="تأسيس/تحرير">تأسيس / تحرير</option>
        <option value="نشر بحث">نشر بحث</option>
        <option value="تحقيق مخطوط">تحقيق مخطوط</option>
        <option value="إحالة عابرة">إحالة عابرة</option>
      </select>
    </div>
    <div class="field">
      <label for="f-vol">الجزء</label>
      <select id="f-vol">
        <option value="">جميع الأجزاء</option>
        <option value="1">الجزء 1</option>
        <option value="2">الجزء 2</option>
        <option value="3">الجزء 3</option>
      </select>
    </div>
    <div class="field">
      <label for="f-ori">المستشرق</label>
      <input type="text" id="f-ori" list="ori-list" placeholder="اختر أو اكتب اسم مستشرق...">
      <datalist id="ori-list"></datalist>
    </div>
    <div class="field">
      <label for="f-sort">الترتيب</label>
      <select id="f-sort">
        <option value="mentions">الأكثر إحالة (الثقل)</option>
        <option value="ar">ألفبائيًا (عربي)</option>
        <option value="en">ألفبائيًا (أعجمي)</option>
        <option value="orientalists">الأكثر ارتباطًا بالمستشرقين</option>
      </select>
    </div>
    <div class="field">
      <button class="btn secondary" id="btn-reset" type="button" style="width:100%;">إعادة ضبط التصفية</button>
    </div>
  </section>

  <div class="toolbar">
    <div id="result-info">جارٍ التحميل...</div>
    <div>انقر على أي بطاقة لعرض مواضعها الكاملة في الكتاب</div>
  </div>

  <section class="grid" id="cards-grid"></section>

  <div class="pager">
    <button class="btn secondary" id="btn-prev" type="button">السابق</button>
    <span id="page-info">صفحة 1</span>
    <button class="btn secondary" id="btn-next" type="button">التالي</button>
  </div>
</main>

<div class="modal-backdrop" id="modal-bg">
  <div class="modal" role="dialog" aria-modal="true">
    <div class="modal-top">
      <div>
        <h2 id="m-title" style="margin:0 0 4px;"></h2>
        <div id="m-en" class="card-en"></div>
      </div>
      <button class="close-btn" id="m-close" type="button">إغلاق ×</button>
    </div>
    <div id="m-stance"></div>
    <div class="kv-grid" id="m-kv"></div>
    <div id="m-variants" style="margin-bottom:12px;font-size:0.9rem;"></div>
    <div id="m-orientalists" style="margin-bottom:14px;font-size:0.9rem;"></div>
    <h3 style="margin:10px 0 6px;">مواضع الورود في الكتاب (مرتّبة بالجزء والصفحة)</h3>
    <div style="overflow-x:auto;">
      <table>
        <thead>
          <tr>
            <th>#</th>
            <th>الموضع</th>
            <th>الاسم كما ورد حرفيًا</th>
            <th>المستشرق</th>
            <th>سبب الإيراد والسياق</th>
            <th>التصنيف</th>
          </tr>
        </thead>
        <tbody id="m-occ-body"></tbody>
      </table>
    </div>
  </div>
</div>

<script>
const JOURNALS = {data_json};
const THEMATIC_ORDER = {thematic_order_json};
const PAGE_SIZE = 48;

let filtered = [];
let currentPage = 1;

function esc(s) {{
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}}

function norm(s) {{
  return String(s || "")
    .replace(/[\u064B-\u065F\u0670\u0640]/g, "")
    .replace(/[أإآ]/g, "ا")
    .replace(/ى/g, "ي")
    .replace(/ة/g, "ه")
    .toLowerCase();
}}

// تجهيز حقل بحث مسبق لسرعة التصفية الفورية
for (const j of JOURNALS) {{
  j._search = norm([
    j.id, j.ar, j.en,
    ...(j.ab || []),
    ...(j.vr || []),
    ...(j.pu || []),
    ...(j.or || []),
    j.co, j.la, j.ts
  ].join(" "));
  j._oriNorm = (j.or || []).map(norm);
}}

function initFilters() {{
  const secSel = document.getElementById("f-section");
  const secCounts = {{}};
  const countryCounts = {{}};
  const oriCounts = {{}};

  for (const j of JOURNALS) {{
    secCounts[j.ts] = (secCounts[j.ts] || 0) + 1;
    countryCounts[j.co] = (countryCounts[j.co] || 0) + 1;
    for (const o of (j.or || [])) oriCounts[o] = (oriCounts[o] || 0) + 1;
  }}

  for (const s of THEMATIC_ORDER) {{
    if (secCounts[s]) {{
      const opt = document.createElement("option");
      opt.value = s;
      opt.textContent = `${{s}} (${{secCounts[s]}})`;
      secSel.appendChild(opt);
    }}
  }}

  const coSel = document.getElementById("f-country");
  Object.entries(countryCounts)
    .sort((a, b) => b[1] - a[1])
    .forEach(([c, n]) => {{
      const opt = document.createElement("option");
      opt.value = c;
      opt.textContent = `${{c}} (${{n}})`;
      coSel.appendChild(opt);
    }});

  const dl = document.getElementById("ori-list");
  Object.entries(oriCounts)
    .sort((a, b) => b[1] - a[1])
    .slice(0, 300)
    .forEach(([o]) => {{
      const opt = document.createElement("option");
      opt.value = o;
      dl.appendChild(opt);
    }});
}}

function applyFilters() {{
  const q = norm(document.getElementById("f-search").value.trim());
  const sec = document.getElementById("f-section").value;
  const co = document.getElementById("f-country").value;
  const rsn = document.getElementById("f-reason").value;
  const vol = document.getElementById("f-vol").value;
  const oriQ = norm(document.getElementById("f-ori").value.trim());
  const sortBy = document.getElementById("f-sort").value;

  filtered = JOURNALS.filter(j => {{
    if (sec && j.ts !== sec) return false;
    if (co && j.co !== co) return false;
    if (rsn && (!j.rd || !j.rd[rsn])) return false;
    if (vol && (!j.vd || !j.vd[vol])) return false;
    if (oriQ && !j._oriNorm.some(o => o.includes(oriQ))) return false;
    if (q && !j._search.includes(q)) return false;
    return true;
  }});

  if (sortBy === "mentions") {{
    filtered.sort((a, b) => b.mc - a.mc || a.ar.localeCompare(b.ar, "ar"));
  }} else if (sortBy === "ar") {{
    filtered.sort((a, b) => a.ar.localeCompare(b.ar, "ar"));
  }} else if (sortBy === "en") {{
    filtered.sort((a, b) => (a.en || "zzz").localeCompare(b.en || "zzz", "en"));
  }} else if (sortBy === "orientalists") {{
    filtered.sort((a, b) => b.oc - a.oc || b.mc - a.mc);
  }}

  currentPage = 1;
  render();
}}

function render() {{
  const totalMentions = filtered.reduce((s, j) => s + j.mc, 0);
  const missCount = filtered.filter(j => j.ms).length;
  const countrySet = new Set(filtered.map(j => j.co).filter(c => c && c !== "غير مذكور"));

  document.getElementById("st-journals").textContent = filtered.length;
  document.getElementById("st-mentions").textContent = totalMentions;
  document.getElementById("st-miss").textContent = missCount;
  document.getElementById("st-countries").textContent = countrySet.size;

  const totalPages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  if (currentPage > totalPages) currentPage = totalPages;
  const start = (currentPage - 1) * PAGE_SIZE;
  const slice = filtered.slice(start, start + PAGE_SIZE);

  document.getElementById("result-info").textContent =
    `عرض ${{slice.length}} من أصل ${{filtered.length}} دورية (إجمالي الإحالات: ${{totalMentions}})`;
  document.getElementById("page-info").textContent = `صفحة ${{currentPage}} من ${{totalPages}}`;
  document.getElementById("btn-prev").disabled = currentPage <= 1;
  document.getElementById("btn-next").disabled = currentPage >= totalPages;

  const grid = document.getElementById("cards-grid");
  if (!slice.length) {{
    grid.innerHTML = '<div style="grid-column:1/-1;text-align:center;padding:30px;color:#666;">لا توجد دوريات مطابقة لمعايير البحث الحالية.</div>';
    return;
  }}

  grid.innerHTML = slice.map(j => `
    <article class="card" data-id="${{esc(j.id)}}">
      <div class="card-head">
        <h3 class="card-title">${{esc(j.ar)}}</h3>
        <span class="badge-count">${{j.mc}} إحالة</span>
      </div>
      ${{j.en ? `<div class="card-en">${{esc(j.en)}}${{j.ab && j.ab.length ? " (" + esc(j.ab.join(", ")) + ")" : ""}}</div>` : ""}}
      <div class="tags">
        <span class="tag ${{j.ms ? "miss" : ""}}">${{esc(j.ts)}}</span>
        <span class="tag">${{esc(j.co)}}</span>
        ${{j.la && j.la !== "غير مذكور" ? `<span class="tag">${{esc(j.la)}}</span>` : ""}}
      </div>
      <div class="meta-line">
        المستشرقون المرتبطون: <strong>${{j.oc}}</strong>
        | الأجزاء: ج1 (${{j.vd["1"] || 0}}) · ج2 (${{j.vd["2"] || 0}}) · ج3 (${{j.vd["3"] || 0}})
      </div>
    </article>
  `).join("");

  grid.querySelectorAll(".card").forEach(el => {{
    el.addEventListener("click", () => openModal(el.dataset.id));
  }});
}}

function openModal(cid) {{
  const j = JOURNALS.find(x => x.id === cid);
  if (!j) return;

  document.getElementById("m-title").textContent = `${{j.ar}} (${{j.id}})`;
  document.getElementById("m-en").textContent =
    (j.en || "") + (j.ab && j.ab.length ? `  [${{j.ab.join(" / ")}}]` : "");

  const stanceEl = document.getElementById("m-stance");
  if (j.st && j.st.length) {{
    stanceEl.innerHTML = `<div class="stance-box"><strong>ما صرّح به العقيقي:</strong> ${{esc(j.st.join(" — "))}}</div>`;
  }} else {{
    stanceEl.innerHTML = "";
  }}

  document.getElementById("m-kv").innerHTML = `
    <div class="kv"><strong>بلد الصدور:</strong> ${{esc(j.co)}}</div>
    <div class="kv"><strong>اللغة:</strong> ${{esc(j.la)}}</div>
    <div class="kv"><strong>الباب الموضوعي:</strong> ${{esc(j.ts)}}</div>
    <div class="kv"><strong>إجمالي الإحالات:</strong> ${{j.mc}} (ج1: ${{j.vd["1"]||0}}، ج2: ${{j.vd["2"]||0}}، ج3: ${{j.vd["3"]||0}})</div>
    <div class="kv"><strong>الجهة المصدرة:</strong> ${{esc((j.pu && j.pu.length) ? j.pu.join("؛ ") : "غير مذكور")}}</div>
    <div class="kv"><strong>أسباب الإيراد:</strong> تأسيس/تحرير (${{j.rd["تأسيس/تحرير"]||0}}) · نشر بحث (${{j.rd["نشر بحث"]||0}}) · تحقيق مخطوط (${{j.rd["تحقيق مخطوط"]||0}}) · إحالة عابرة (${{j.rd["إحالة عابرة"]||0}})</div>
  `;

  document.getElementById("m-variants").innerHTML = (j.vr && j.vr.length)
    ? `<strong>الصيغ البديلة والتصحيفات المرصودة:</strong> ${{esc(j.vr.join(" | "))}}`
    : "";

  document.getElementById("m-orientalists").innerHTML = (j.or && j.or.length)
    ? `<strong>المستشرقون المرتبطون (${{j.oc}}):</strong> ${{esc(j.or.join("، "))}}`
    : `<strong>المستشرقون المرتبطون:</strong> غير مذكور`;

  const tbody = document.getElementById("m-occ-body");
  tbody.innerHTML = j.occ.map((o, idx) => `
    <tr>
      <td>${{idx + 1}}</td>
      <td style="white-space:nowrap;">ج${{o.v}} ص${{o.p}}</td>
      <td>${{esc(o.aw)}}</td>
      <td>${{esc(o.or)}}</td>
      <td>${{esc(o.rd)}}</td>
      <td>${{esc(o.tc)}}</td>
    </tr>
  `).join("");

  document.getElementById("modal-bg").classList.add("open");
}}

function closeModal() {{
  document.getElementById("modal-bg").classList.remove("open");
}}

document.getElementById("m-close").addEventListener("click", closeModal);
document.getElementById("modal-bg").addEventListener("click", e => {{
  if (e.target.id === "modal-bg") closeModal();
}});
document.addEventListener("keydown", e => {{
  if (e.key === "Escape") closeModal();
}});

["f-search", "f-ori"].forEach(id => document.getElementById(id).addEventListener("input", applyFilters));
["f-section", "f-country", "f-reason", "f-vol", "f-sort"].forEach(id =>
  document.getElementById(id).addEventListener("change", applyFilters)
);
document.getElementById("btn-reset").addEventListener("click", () => {{
  document.getElementById("f-search").value = "";
  document.getElementById("f-section").value = "";
  document.getElementById("f-country").value = "";
  document.getElementById("f-reason").value = "";
  document.getElementById("f-vol").value = "";
  document.getElementById("f-ori").value = "";
  document.getElementById("f-sort").value = "mentions";
  applyFilters();
}});
document.getElementById("btn-prev").addEventListener("click", () => {{
  if (currentPage > 1) {{ currentPage--; render(); window.scrollTo(0, 0); }}
}});
document.getElementById("btn-next").addEventListener("click", () => {{
  currentPage++; render(); window.scrollTo(0, 0);
}});

initFilters();
applyFilters();
</script>
</body>
</html>
"""
    out_path.write_text(html, encoding="utf-8")


# ============================================================================
# التنسيق الرئيسي وتجميع جداول الأوراق السبع والوثيقة
# ============================================================================
def main():
    master = json.loads(MASTER_PATH.read_text(encoding="utf-8"))
    canon_map = json.loads(CANON_PATH.read_text(encoding="utf-8"))
    raw_rows = [json.loads(l) for l in RAW_PATH.open("r", encoding="utf-8") if l.strip()]

    journals = master["journals"]
    total_mentions = master["metadata"]["total_mentions"]
    total_journals = master["metadata"]["total_canonical_journals"]
    assert total_mentions == len(raw_rows), "Raw mentions count mismatch!"

    # إحصاءات مساعدة
    vol_counts = Counter(int(r.get("volume", 0)) for r in raw_rows)
    sec_j = Counter(j["thematic_section"] for j in journals)
    sec_m = Counter()
    co_j = Counter(j["country"] for j in journals)
    co_m = Counter()
    rsn_m = Counter()
    for j in journals:
        sec_m[j["thematic_section"]] += j["mention_count"]
        co_m[j["country"]] += j["mention_count"]
        for k, v in j["reason_distribution"].items():
            rsn_m[k] += v

    # فهرس المستشرقين ومنابرهم (تجميع من البطاقات والمواضع)
    ori_journals = defaultdict(Counter)
    ori_refs = defaultdict(list)
    for j in journals:
        for o in j["occurrences"]:
            raw_o = str(o.get("orientalists", "")).strip()
            if not raw_o or raw_o in ("غير مذكور", "-", "—"):
                continue
            # تقسيم مطابق لما في build_journals_master
            parts = []
            buf = []
            depth = 0
            for ch in raw_o:
                if ch in "([":
                    depth += 1
                    buf.append(ch)
                elif ch in ")]":
                    depth = max(0, depth - 1)
                    buf.append(ch)
                elif ch in "،؛;" and depth == 0:
                    it = "".join(buf).strip(" .،؛-")
                    if it and not it.startswith("غير مذكور"):
                        parts.append(it)
                    buf = []
                else:
                    buf.append(ch)
            last = "".join(buf).strip(" .،؛-")
            if last and not last.startswith("غير مذكور"):
                parts.append(last)

            for name in parts:
                ori_journals[name][j["canonical_ar"]] += 1
                ori_refs[name].append((o["volume"], o["page"]))

    ori_rows = []
    for name, jcnt in sorted(ori_journals.items(), key=lambda x: (-sum(x[1].values()), -len(x[1]), ar_sort_key(x[0]))):
        tot_m = sum(jcnt.values())
        j_list = "؛ ".join(f"{jn} ({c})" for jn, c in jcnt.most_common())
        refs_sorted = sorted(set(ori_refs[name]))
        refs_str = "، ".join(f"ج{v} ص{p}" for v, p in refs_sorted[:40])
        if len(refs_sorted) > 40:
            refs_str += f" ... (+{len(refs_sorted) - 40})"
        ori_rows.append([name, tot_m, len(jcnt), j_list, refs_str, ""])

    # ---------------- ورقة 1: ملخص إحصائي ----------------
    s1_rows = [
        ["المؤشرات العامة", "الكتاب", master["metadata"]["book_title"], ""],
        ["المؤشرات العامة", "إجمالي الإحالات الموثّقة في الكتاب", total_mentions, "100.0% مطابقة مع السجل الخام"],
        ["المؤشرات العامة", "عدد الدوريات والمجلات الموحدة", total_journals, f"موحدة من {canon_map['metadata']['unique_raw_journal_name_ar']} صيغة عربية و{canon_map['metadata']['unique_raw_as_written']} صيغة حرفية"],
        ["المؤشرات العامة", "عدد المستشرقين المرتبطين بالدوريات", len(ori_rows), "مفهرسون مع منابرهم في ورقة 6"],
        ["التوزيع حسب الجزء", "الجزء 1", vol_counts[1], f"{vol_counts[1]*100/total_mentions:.1f}%"],
        ["التوزيع حسب الجزء", "الجزء 2", vol_counts[2], f"{vol_counts[2]*100/total_mentions:.1f}%"],
        ["التوزيع حسب الجزء", "الجزء 3", vol_counts[3], f"{vol_counts[3]*100/total_mentions:.1f}%"],
    ]
    for sec in THEMATIC_ORDER:
        s1_rows.append(["التوزيع الموضوعي والمنهجي", sec, sec_m[sec], f"{sec_j[sec]} دورية ({sec_m[sec]*100/total_mentions:.1f}%)"])
    for rsn in REASON_BUCKETS:
        s1_rows.append(["توزيع أسباب الإيراد", rsn, rsn_m[rsn], f"{rsn_m[rsn]*100/total_mentions:.1f}%"])
    for cntry, mcnt in co_m.most_common(15):
        s1_rows.append(["التوزيع الجغرافي (أهم 15 بلدًا)", cntry, mcnt, f"{co_j[cntry]} دورية ({mcnt*100/total_mentions:.1f}%)"])
    for idx, j in enumerate(journals[:30], start=1):
        en_lbl = f" — {j['canonical_foreign']}" if j["canonical_foreign"] else ""
        s1_rows.append([f"أهم 30 دورية (رقم {idx})", f"{j['canonical_ar']}{en_lbl}", j["mention_count"], f"{j['country']} | {j['thematic_section']} | {j['orientalists_count']} مستشرقًا"])

    # ---------------- ورقة 2: فهرس الثقل والأهمية ----------------
    s2_headers = [
        "المعرف", "الاسم العربي الموحّد", "الاسم الأعجمي الموحّد", "المختصرات",
        "الصيغ البديلة والتصحيفات", "بلد الصدور", "اللغة", "الجهة المصدرة",
        "عدد الإحالات", "عدد المستشرقين", "تأسيس/تحرير", "نشر بحث",
        "تحقيق مخطوط", "إحالة عابرة", "الباب الموضوعي والمنهجي",
        "موقف العقيقي المصرح به", "مواضع الورود (جزء/صفحة)", "تعقيب المحقق"
    ]
    s2_widths = [9, 26, 28, 12, 26, 15, 13, 22, 11, 11, 11, 10, 11, 11, 22, 22, 34, 22]

    def journal_to_full_row(j: dict) -> list:
        return [
            j["canonical_id"],
            j["canonical_ar"],
            j["canonical_foreign"],
            " / ".join(j["abbreviations"]),
            " | ".join(j["variants_and_typos"][:12]),
            j["country"],
            j["language"],
            "؛ ".join(j["publishers"][:5]) if j["publishers"] else "غير مذكور",
            j["mention_count"],
            j["orientalists_count"],
            j["reason_distribution"]["تأسيس/تحرير"],
            j["reason_distribution"]["نشر بحث"],
            j["reason_distribution"]["تحقيق مخطوط"],
            j["reason_distribution"]["إحالة عابرة"],
            j["thematic_section"],
            " — ".join(j["explicit_stances"]) if j["explicit_stances"] else "لم يصرّح العقيقي",
            format_occurrences_compact(j["occurrences"], max_items=40),
            "",
        ]

    s2_rows = [journal_to_full_row(j) for j in journals]

    # ---------------- ورقة 3: الفهرس الألفبائي الجامع ----------------
    alpha_journals = sorted(journals, key=lambda j: (ar_sort_key(j["canonical_ar"]), j["canonical_foreign"].lower()))
    s3_headers = [
        "الاسم العربي الموحّد", "الاسم الأعجمي الموحّد", "المختصرات",
        "الصيغ البديلة والتصحيفات", "بلد الصدور", "اللغة", "الباب الموضوعي",
        "عدد الإحالات", "مواضع الورود (جزء/صفحة)", "تعقيب المحقق"
    ]
    s3_widths = [26, 28, 12, 26, 15, 13, 22, 11, 36, 22]
    s3_rows = [
        [
            j["canonical_ar"], j["canonical_foreign"], " / ".join(j["abbreviations"]),
            " | ".join(j["variants_and_typos"][:10]), j["country"], j["language"],
            j["thematic_section"], j["mention_count"],
            format_occurrences_compact(j["occurrences"], max_items=35), ""
        ]
        for j in alpha_journals
    ]

    # ---------------- ورقة 4: الفهرس الموضوعي والمنهجي ----------------
    sec_rank = {s: i for i, s in enumerate(THEMATIC_ORDER)}
    thematic_journals = sorted(
        journals,
        key=lambda j: (sec_rank.get(j["thematic_section"], 99), -j["mention_count"], ar_sort_key(j["canonical_ar"]))
    )
    s4_headers = [
        "الباب الموضوعي والمنهجي", "التصنيف الخام الغالب", "الاسم العربي الموحّد",
        "الاسم الأعجمي الموحّد", "بلد الصدور", "الجهة المصدرة", "عدد الإحالات",
        "موقف العقيقي المصرح به", "مواضع الورود (جزء/صفحة)", "تعقيب المحقق"
    ]
    s4_widths = [26, 18, 26, 26, 15, 22, 11, 22, 34, 22]
    s4_rows = [
        [
            j["thematic_section"], j["dominant_thematic_category"], j["canonical_ar"],
            j["canonical_foreign"], j["country"],
            "؛ ".join(j["publishers"][:4]) if j["publishers"] else "غير مذكور",
            j["mention_count"],
            " — ".join(j["explicit_stances"]) if j["explicit_stances"] else "لم يصرّح العقيقي",
            format_occurrences_compact(j["occurrences"], max_items=30), ""
        ]
        for j in thematic_journals
    ]

    # ---------------- ورقة 5: الفهرس الجغرافي واللغوي ----------------
    geo_journals = sorted(
        journals,
        key=lambda j: (j["country"] == "غير مذكور", -co_m[j["country"]], j["country"], j["language"], -j["mention_count"], ar_sort_key(j["canonical_ar"]))
    )
    s5_headers = [
        "بلد الصدور", "اللغة", "الاسم العربي الموحّد", "الاسم الأعجمي الموحّد",
        "الجهة المصدرة", "الباب الموضوعي", "عدد الإحالات", "مواضع الورود (جزء/صفحة)", "تعقيب المحقق"
    ]
    s5_widths = [18, 14, 26, 26, 22, 22, 11, 34, 22]
    s5_rows = [
        [
            j["country"], j["language"], j["canonical_ar"], j["canonical_foreign"],
            "؛ ".join(j["publishers"][:4]) if j["publishers"] else "غير مذكور",
            j["thematic_section"], j["mention_count"],
            format_occurrences_compact(j["occurrences"], max_items=30), ""
        ]
        for j in geo_journals
    ]

    # ---------------- ورقة 6: فهرس المستشرقين ومنابرهم ----------------
    s6_headers = [
        "المستشرق", "إجمالي الإحالات", "عدد الدوريات", "المنابر والدوريات المرتبطة (وعدد الإحالات)",
        "مواضع الورود (جزء/صفحة)", "تعقيب المحقق"
    ]
    s6_widths = [28, 12, 12, 48, 36, 22]

    # ---------------- ورقة 7: السجل الخام الموثّق ----------------
    cid_to_j = {j["canonical_id"]: j for j in journals}
    assignments = canon_map["mention_assignments"]
    s7_headers = [
        "الرقم", "المعرف الموحد", "الاسم العربي الموحّد", "الاسم الأعجمي",
        "الاسم كما ورد حرفيًا في النص", "الجزء", "الصفحة", "بلد الصدور أو اللغة",
        "الجهة المصدرة", "المستشرقون المرتبطون", "سبب الإيراد والسياق",
        "التصنيف الموضوعي", "موقف العقيقي المصرح به", "تعقيب المحقق"
    ]
    s7_widths = [8, 10, 24, 24, 24, 8, 9, 20, 20, 24, 38, 18, 20, 22]
    s7_rows = []
    for idx, rec in enumerate(raw_rows, start=1):
        asg = assignments[str(idx)]
        j = cid_to_j[asg["canonical_id"]]
        s7_rows.append([
            idx,
            asg["canonical_id"],
            j["canonical_ar"],
            j["canonical_foreign"],
            rec.get("journal_name_as_written", ""),
            int(rec.get("volume", 0)),
            int(rec.get("page", 0)),
            rec.get("country_or_language", ""),
            rec.get("publisher_or_entity", ""),
            rec.get("related_orientalists", ""),
            rec.get("reason_for_mention", ""),
            rec.get("thematic_category", ""),
            rec.get("explicit_stance_in_book", "لم يصرّح العقيقي"),
            "",
        ])

    xlsx_sheets = [
        {"name": "ملخص إحصائي", "headers": ["القسم", "البيان", "العدد / القيمة", "تفصيل / نسبة"], "widths": [26, 38, 26, 44], "rows": s1_rows},
        {"name": "فهرس الثقل والأهمية", "headers": s2_headers, "widths": s2_widths, "rows": s2_rows},
        {"name": "الفهرس الألفبائي الجامع", "headers": s3_headers, "widths": s3_widths, "rows": s3_rows},
        {"name": "الفهرس الموضوعي والمنهجي", "headers": s4_headers, "widths": s4_widths, "rows": s4_rows},
        {"name": "الفهرس الجغرافي واللغوي", "headers": s5_headers, "widths": s5_widths, "rows": s5_rows},
        {"name": "فهرس المستشرقين ومنابرهم", "headers": s6_headers, "widths": s6_widths, "rows": ori_rows},
        {"name": "السجل الخام الموثّق", "headers": s7_headers, "widths": s7_widths, "rows": s7_rows},
    ]

    xlsx_path = OUTPUT_DIR / "journals_index_full.xlsx"
    build_xlsx(xlsx_sheets, xlsx_path)
    print(f"Generated XLSX: {xlsx_path} ({xlsx_path.stat().st_size:,} bytes)")

    # ---------------- بناء DOCX ----------------
    # عرض الأعمدة الإجمالي داخل صفحة A4 Landscape بهوامش 720 DXA = 15398 DXA
    top30_rows = []
    for idx, j in enumerate(journals[:30], start=1):
        top30_rows.append([
            idx,
            j["canonical_ar"],
            j["canonical_foreign"] + (f" ({', '.join(j['abbreviations'])})" if j["abbreviations"] else ""),
            j["country"],
            j["thematic_section"],
            j["mention_count"],
            j["orientalists_count"],
            format_occurrences_compact(j["occurrences"], max_items=12),
            "",
        ])

    docx_weight_rows = [
        [
            idx,
            j["canonical_ar"],
            j["canonical_foreign"],
            j["country"],
            j["thematic_section"],
            j["mention_count"],
            j["orientalists_count"],
            format_occurrences_compact(j["occurrences"], max_items=12),
            "",
        ]
        for idx, j in enumerate(journals, start=1)
    ]

    docx_alpha_rows = [
        [
            j["canonical_ar"],
            j["canonical_foreign"],
            " | ".join(j["variants_and_typos"][:5]),
            j["country"],
            j["mention_count"],
            format_occurrences_compact(j["occurrences"], max_items=12),
            "",
        ]
        for j in alpha_journals
    ]

    docx_thematic_rows = [
        [
            j["thematic_section"],
            j["canonical_ar"],
            j["canonical_foreign"],
            j["country"],
            j["mention_count"],
            format_occurrences_compact(j["occurrences"], max_items=10),
            "",
        ]
        for j in thematic_journals
    ]

    docx_geo_rows = [
        [
            j["country"],
            j["language"],
            j["canonical_ar"],
            j["canonical_foreign"],
            j["mention_count"],
            format_occurrences_compact(j["occurrences"], max_items=10),
            "",
        ]
        for j in geo_journals
    ]

    docx_ori_rows = [
        [
            r[0], r[1], r[2],
            r[3][:240] + ("..." if len(r[3]) > 240 else ""),
            r[4][:160] + ("..." if len(r[4]) > 160 else ""),
            "",
        ]
        for r in ori_rows
    ]

    docx_sections = [
        {
            "heading": "أولًا: الملخص الإحصائي العام",
            "note": "يعرض هذا الجدول المؤشرات الإجمالية وتوزيع الإحالات حسب الأجزاء والأبواب الموضوعية وأسباب الإيراد وأهم البلدان.",
            "headers": ["القسم", "البيان", "العدد / القيمة", "التفصيل والنسبة"],
            "rows": [r for r in s1_rows if not str(r[0]).startswith("أهم 30")],
            "col_widths": [3000, 4800, 2600, 4998],
            "page_break": False,
        },
        {
            "heading": "ثانيًا: جدول أهم 30 دوريةً محوريةً في كتاب «المستشرقون»",
            "note": "مرتّبة تنازليًا بحسب إجمالي عدد الإحالات بعد توحيد الكيانات والمختصرات وتصحيفات الشاملة.",
            "headers": ["م", "الاسم العربي الموحّد", "الاسم الأعجمي والمختصر", "البلد", "الباب الموضوعي", "الإحالات", "المستشرقون", "نماذج من المواضع", "تعقيب المحقق"],
            "rows": top30_rows,
            "col_widths": [500, 2300, 2600, 1300, 1900, 850, 950, 3198, 1800],
            "page_break": True,
        },
        {
            "heading": "ثالثًا: فهرس الثقل والأهمية (جميع الدوريات الموحدة)",
            "note": f"يضم جميع الدوريات الموحدة ({total_journals} دوريةً) مرتّبةً تنازليًا بعدد الإحالات.",
            "headers": ["م", "الاسم العربي الموحّد", "الاسم الأعجمي", "البلد", "الباب الموضوعي", "الإحالات", "المستشرقون", "مواضع الورود", "تعقيب المحقق"],
            "rows": docx_weight_rows,
            "col_widths": [550, 2350, 2450, 1300, 1950, 850, 950, 3198, 1800],
            "page_break": True,
        },
        {
            "heading": "رابعًا: الفهرس الألفبائي الجامع (عربي وأعجمي)",
            "note": "مرتّب ألفبائيًا بالاسم العربي الموحّد مع بيان الاسم الأعجمي وأبرز الصيغ البديلة والتصحيفات.",
            "headers": ["الاسم العربي الموحّد", "الاسم الأعجمي", "الصيغ البديلة والتصحيفات", "البلد", "الإحالات", "مواضع الورود", "تعقيب المحقق"],
            "rows": docx_alpha_rows,
            "col_widths": [2500, 2500, 2500, 1300, 850, 3848, 1900],
            "page_break": True,
        },
        {
            "heading": "خامسًا: الفهرس الموضوعي والمنهجي",
            "note": "مرتّب بالباب بدءًا بالدوريات التنصيرية والتبشيرية والكنسية، ثم الإسلاميات والقرآن والحديث، ثم التراث والمخطوطات، ثم التاريخ والآثار، ثم اللغات والآداب، ثم الاستشراق العام.",
            "headers": ["الباب الموضوعي والمنهجي", "الاسم العربي الموحّد", "الاسم الأعجمي", "البلد", "الإحالات", "مواضع الورود", "تعقيب المحقق"],
            "rows": docx_thematic_rows,
            "col_widths": [2500, 2500, 2400, 1300, 850, 3948, 1900],
            "page_break": True,
        },
        {
            "heading": "سادسًا: الفهرس الجغرافي واللغوي",
            "note": "مرتّب حسب بلد الصدور (الأكثر إحالةً فأقل) واللغة.",
            "headers": ["بلد الصدور", "اللغة", "الاسم العربي الموحّد", "الاسم الأعجمي", "الإحالات", "مواضع الورود", "تعقيب المحقق"],
            "rows": docx_geo_rows,
            "col_widths": [1700, 1300, 2700, 2600, 850, 4348, 1900],
            "page_break": True,
        },
        {
            "heading": "سابعًا: فهرس المستشرقين ومنابرهم",
            "note": f"يرصد جميع المستشرقين المرتبطين بالدوريات في الكتاب ({len(ori_rows)} مستشرقًا) مرتّبين بعدد إحالاتهم ومنابرهم.",
            "headers": ["المستشرق", "الإحالات", "الدوريات", "المنابر والدوريات المرتبطة", "مواضع الورود", "تعقيب المحقق"],
            "rows": docx_ori_rows,
            "col_widths": [2600, 850, 850, 5600, 3598, 1900],
            "page_break": True,
        },
    ]

    docx_path = OUTPUT_DIR / "journals_index_full.docx"
    build_docx(
        title="الفهارس العلمية الموحّدة للمجلات والدوريات في كتاب «المستشرقون» لنجيب العقيقي",
        subtitle="الطبعة الثالثة — دار المعارف (1964م) — الأجزاء الثلاثة الكاملة",
        intro_paragraphs=[
            f"إجمالي الإحالات المستخرجة والموثّقة من كامل الكتاب: {total_mentions} إحالةً (الجزء 1: {vol_counts[1]}، الجزء 2: {vol_counts[2]}، الجزء 3: {vol_counts[3]}).",
            f"عدد الدوريات والمجلات الموحّدة بعد ضمّ الصيغ المتفرقة والمختصرات الأعجمية وتصحيفات الشاملة: {total_journals} دوريةً (بنسبة مطابقة 100% مع السجل الخام دون نقصان).",
            "خُصّص في كل جدول عمود «تعقيب المحقق» فارغًا لتدوين ملاحظات الشيخ وتعقيباته العلمية والمنهجية.",
        ],
        sections=docx_sections,
        out_path=docx_path,
    )
    print(f"Generated DOCX: {docx_path} ({docx_path.stat().st_size:,} bytes)")

    # ---------------- بناء HTML ----------------
    html_path = OUTPUT_DIR / "journals_explorer.html"
    build_html(
        master,
        html_path,
        docx_size=format_size(docx_path.stat().st_size),
        xlsx_size=format_size(xlsx_path.stat().st_size),
    )
    print(f"Generated HTML: {html_path} ({html_path.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
