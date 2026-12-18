#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
استخراج نص كتاب «المستشرقون» لنجيب العقيقي من ملف 150937.epub
إلى data/pages.jsonl مع حفظ رقم الجزء والصفحة الموافقين للمطبوع.
"""

import json
import os
import re
import zipfile
from pathlib import Path
from bs4 import BeautifulSoup

ROOT = Path(__file__).resolve().parent.parent
EPUB_PATH = ROOT / "150937.epub"
OUT_PATH = ROOT / "data" / "pages.jsonl"

FOOTER_RE = re.compile(r"الجزء:\s*(\d+)\s*-\s*الصفحة:\s*(\d+)")
FILENAME_RE = re.compile(r"page_(\d+)_(\d+)\.xhtml$")


def extract_page(xhtml_bytes: bytes, filename: str, seq_index: int) -> dict:
    soup = BeautifulSoup(xhtml_bytes, "lxml-xml")
    body = soup.find("body")
    if body is None:
        soup = BeautifulSoup(xhtml_bytes, "html.parser")
        body = soup.find("body")

    volume = None
    page = None
    has_printed_marker = False

    # البحث عن سطر ترقيم الجزء والصفحة في آخر الصفحة
    if body is not None:
        center_ps = body.find_all("p", class_="text-center")
        for p in reversed(center_ps):
            txt = p.get_text(" ", strip=True)
            m = FOOTER_RE.search(txt)
            if m:
                volume = int(m.group(1))
                page = int(m.group(2))
                has_printed_marker = True
                p.decompose()
                break

    if volume is None or page is None:
        fm = FILENAME_RE.search(filename)
        if fm:
            volume = volume or int(fm.group(1))
            page = page or int(fm.group(2))

    # استخراج الفقرات مع الحفاظ على بنية الأسطر والعناوين
    lines = []
    if body is not None:
        for elem in body.children:
            if getattr(elem, "name", None):
                text = elem.get_text(" ", strip=True)
                text = re.sub(r"[ \t]+", " ", text).strip()
                if text:
                    lines.append(text)
            else:
                text = str(elem).strip()
                if text:
                    lines.append(text)

    full_text = "\n".join(lines)

    return {
        "seq_index": seq_index,
        "source_file": filename,
        "volume": volume,
        "page": page,
        "has_printed_marker": has_printed_marker,
        "text": full_text,
    }


def main():
    if not EPUB_PATH.exists():
        raise FileNotFoundError(f"لم يُعثر على الملف: {EPUB_PATH}")

    OUT_PATH.parent.mkdir(parents=True, exist_ok=True)

    with zipfile.ZipFile(EPUB_PATH, "r") as zf:
        # ترتيب الصفحات بحسب content.opf إن وُجد، وإلا بحسب الاسم
        page_files = []
        if "OEBPS/content.opf" in zf.namelist():
            opf = BeautifulSoup(zf.read("OEBPS/content.opf"), "lxml-xml")
            manifest = {
                item["id"]: item["href"]
                for item in opf.find_all("item")
                if item.has_attr("id") and item.has_attr("href")
            }
            for itemref in opf.find_all("itemref"):
                href = manifest.get(itemref.get("idref"), "")
                if href.startswith("text/page_") and href.endswith(".xhtml"):
                    page_files.append("OEBPS/" + href)

        if not page_files:
            page_files = sorted(
                n for n in zf.namelist()
                if n.startswith("OEBPS/text/page_") and n.endswith(".xhtml")
            )

        total = len(page_files)
        with_marker = 0
        vol_stats = {}

        with OUT_PATH.open("w", encoding="utf-8") as out:
            for idx, fname in enumerate(page_files, start=1):
                rec = extract_page(zf.read(fname), fname, idx)
                if rec["has_printed_marker"]:
                    with_marker += 1
                v = rec["volume"]
                if v not in vol_stats:
                    vol_stats[v] = {"count": 0, "min_page": rec["page"], "max_page": rec["page"]}
                vol_stats[v]["count"] += 1
                if rec["page"] is not None:
                    vol_stats[v]["min_page"] = min(vol_stats[v]["min_page"], rec["page"])
                    vol_stats[v]["max_page"] = max(vol_stats[v]["max_page"], rec["page"])
                out.write(json.dumps(rec, ensure_ascii=False) + "\n")

    print(f"Total pages extracted: {total}")
    print(f"Pages with printed volume/page marker: {with_marker}/{total}")
    for v in sorted(vol_stats):
        st = vol_stats[v]
        print(f"Volume {v}: {st['count']} pages (printed pages {st['min_page']} - {st['max_page']})")
    print(f"Saved to: {OUT_PATH}")


if __name__ == "__main__":
    main()
