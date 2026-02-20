#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
generate_report.py

Create a Word report from filtered Nikkei company article JSON files.

Input:
  out_nikkei/20260216_20260220_filtered

Output:
  report_<dir>.docx (default) or a path you specify

Requirements:
  pip install python-docx

Usage:
  python generate_report.py out_nikkei/20260216_20260220_filtered
  python generate_report.py out_nikkei/20260216_20260220_filtered --out report.docx
"""

from __future__ import annotations

import argparse
import json
import re
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt


# ----------------------------
# Utilities
# ----------------------------
_FULLWIDTH_MAP = str.maketrans(
    {
        "0": "０",
        "1": "１",
        "2": "２",
        "3": "３",
        "4": "４",
        "5": "５",
        "6": "６",
        "7": "７",
        "8": "８",
        "9": "９",
    }
)


def to_fullwidth_digits(s: str) -> str:
    return s.translate(_FULLWIDTH_MAP)


def parse_dir_dates(dir_name: str) -> Tuple[datetime, datetime]:
    """
    Expect dir name like YYYYMMDD_YYYYMMDD (or endswith that).
    Returns (from_dt, to_dt).
    """
    m = re.search(r"(\d{8})_(\d{8})", dir_name)
    if not m:
        raise ValueError(f"Directory name must contain YYYYMMDD_YYYYMMDD: {dir_name}")
    d1, d2 = m.group(1), m.group(2)
    from_dt = datetime.strptime(d1, "%Y%m%d")
    to_dt = datetime.strptime(d2, "%Y%m%d")
    return from_dt, to_dt


def jp_month_day(dt: datetime) -> str:
    # "2月16日" (digits fullwidth later)
    return f"{dt.month}月{dt.day}日"


def safe_company_display_name(file_path: Path) -> str:
    # company file name stem is already company name in your pipeline
    return file_path.stem


def parse_dt(value: Any) -> Optional[datetime]:
    """
    Accept ISO strings or 'YYYY-mm-dd HH:MM:SS+09:00' etc.
    """
    if value is None:
        return None
    if isinstance(value, datetime):
        return value
    if not isinstance(value, str):
        return None

    try:
        return datetime.fromisoformat(value)
    except ValueError:
        pass

    for fmt in ("%Y-%m-%d %H:%M:%S%z", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            continue
    return None


def format_pubdate(dt: Optional[datetime]) -> str:
    """
    Japanese readable datetime:
      2026/02/17 18:18
    """
    if not dt:
        return ""
    # If tz-aware, keep local clock; formatting is same
    return dt.strftime("%Y/%m/%d %H:%M")


# ----------------------------
# DOCX helpers
# ----------------------------
def set_doc_default_font(document: Document, font_name: str = "Meiryo UI", font_size_pt: float = 10.5) -> None:
    """
    Set Normal + Heading styles to Meiryo UI to avoid mixed fonts.
    """
    styles = document.styles

    # Normal
    normal = styles["Normal"]
    normal.font.name = font_name
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)
    normal.font.size = Pt(font_size_pt)

    # Title
    if "Title" in styles:
        title = styles["Title"]
        title.font.name = font_name
        title._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)

    # Headings (Heading 1/2/3)
    for style_name in ("Heading 1", "Heading 2", "Heading 3"):
        if style_name in styles:
            st = styles[style_name]
            st.font.name = font_name
            st._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)


def set_run_font(run, font_name: str = "Meiryo UI") -> None:
    run.font.name = font_name
    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)


def add_hyperlink(paragraph, url: str, text: str, font_name: str = "Meiryo UI"):
    """
    Add a hyperlink to a paragraph (python-docx doesn't have a high-level API).
    """
    part = paragraph.part
    r_id = part.relate_to(url, reltype="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")

    # style: hyperlink blue/underline (Word default)
    rStyle = OxmlElement("w:rStyle")
    rStyle.set(qn("w:val"), "Hyperlink")
    rPr.append(rStyle)

    # font for East Asia
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)
    rPr.append(rFonts)

    new_run.append(rPr)
    t = OxmlElement("w:t")
    t.text = text
    new_run.append(t)
    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)


def add_table_of_contents(document: Document) -> None:
    """
    Insert a TOC field for Heading 1 only.
    Word needs "Update field" to populate.
    """
    p = document.add_paragraph()
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), 'TOC \\o "1-1" \\h \\z \\u')
    p._p.append(fld)


# ----------------------------
# Data loading
# ----------------------------
@dataclass
class Article:
    title: str
    subtitle: str
    pubdate: Optional[datetime]
    url: str
    excerpt: str
    section: str


def load_articles_from_json(path: Path) -> List[Article]:
    raw = json.loads(path.read_text(encoding="utf-8"))
    out: List[Article] = []
    if not isinstance(raw, list):
        return out

    for obj in raw:
        if not isinstance(obj, dict):
            continue
        pub = parse_dt(obj.get("pubdate"))
        out.append(
            Article(
                title=str(obj.get("title", "")).strip(),
                subtitle=str(obj.get("subtitle", "")).strip(),
                pubdate=pub,
                url=str(obj.get("url", "")).strip(),
                excerpt=str(obj.get("excerpt", "")).strip(),
                section=str(obj.get("section", "")).strip(),
            )
        )
    # Sort newest first (if pubdate missing, push to end)
    out.sort(key=lambda a: a.pubdate or datetime.min, reverse=True)
    return out


# ----------------------------
# Report generation
# ----------------------------
def generate_report(input_dir: Path, out_path: Path) -> None:
    from_dt, to_dt = parse_dir_dates(input_dir.name)

    # Title text: CP提携企業ニュースまとめ（２月１６日～２月２０日）
    date_range = f"{jp_month_day(from_dt)}～{jp_month_day(to_dt)}"
    date_range_fw = to_fullwidth_digits(date_range)
    title_text = f"CP提携企業ニュースまとめ（{date_range_fw}）"

    doc = Document()
    set_doc_default_font(doc, font_name="Meiryo UI", font_size_pt=10.5)

    # Title
    title_p = doc.add_paragraph(title_text)
    title_p.style = doc.styles["Title"] if "Title" in doc.styles else doc.styles["Normal"]
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    # ensure run fonts
    for run in title_p.runs:
        set_run_font(run)

    doc.add_paragraph("")  # spacing

    # 目次 label (not Heading1 to keep TOC clean)
    toc_label = doc.add_paragraph("目次")
    toc_label.runs[0].bold = True
    toc_label.runs[0].font.size = Pt(12)
    set_run_font(toc_label.runs[0])

    add_table_of_contents(doc)
    doc.add_page_break()

    # Load company json files
    json_files = sorted([p for p in input_dir.glob("*.json") if p.is_file() and p.name != "summary.json"])

    for fp in json_files:
        company = safe_company_display_name(fp)
        articles = load_articles_from_json(fp)
        if not articles:
            continue

        # Company heading (見出し１)
        h = doc.add_paragraph(company)
        h.style = doc.styles["Heading 1"]
        for run in h.runs:
            set_run_font(run)

        # Optional: small count line
        cnt_p = doc.add_paragraph(f"（{len(articles)}件）")
        cnt_p.runs[0].font.size = Pt(9.5)
        set_run_font(cnt_p.runs[0])

        for a in articles:
            # Article header line: datetime + title (hyperlink)
            header = doc.add_paragraph()
            header.paragraph_format.space_before = Pt(4)
            header.paragraph_format.space_after = Pt(1)

            dt_str = format_pubdate(a.pubdate)
            if dt_str:
                r_dt = header.add_run(dt_str + "  ")
                r_dt.bold = True
                set_run_font(r_dt)

            # Title hyperlink
            link_text = a.title if a.title else a.url
            if a.url:
                add_hyperlink(header, a.url, link_text, font_name="Meiryo UI")
            else:
                r_t = header.add_run(link_text)
                r_t.bold = True
                set_run_font(r_t)

            # Subtitle (if any)
            if a.subtitle:
                sub_p = doc.add_paragraph(a.subtitle)
                sub_p.paragraph_format.left_indent = Pt(12)
                sub_run = sub_p.runs[0]
                sub_run.italic = True
                sub_run.font.size = Pt(9.5)
                set_run_font(sub_run)

            # Body: prefer section; fallback to excerpt
            body_text = a.section.strip() or a.excerpt.strip()
            if body_text:
                body_p = doc.add_paragraph(body_text)
                body_p.paragraph_format.left_indent = Pt(12)
                # keep it readable
                for run in body_p.runs:
                    set_run_font(run)

            # Divider line (light)
            div = doc.add_paragraph("—" * 22)
            div.paragraph_format.left_indent = Pt(12)
            div.runs[0].font.size = Pt(8.5)
            set_run_font(div.runs[0])

        doc.add_paragraph("")  # space between companies

    doc.save(out_path)


# ----------------------------
# CLI
# ----------------------------
def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("input_dir", help="e.g. out_nikkei/20260216_20260220_filtered")
    ap.add_argument("--out", default=None, help="output docx path (default: report_<dir>.docx)")
    args = ap.parse_args()

    input_dir = Path(args.input_dir)
    if not input_dir.exists() or not input_dir.is_dir():
        raise SystemExit(f"Input directory not found: {input_dir}")

    if args.out:
        out_path = Path(args.out)
    else:
        out_path = input_dir.parent / f"report_{input_dir.name}.docx"

    generate_report(input_dir=input_dir, out_path=out_path)
    print(f"[OK] Saved: {out_path}")
    print("Note: Open the document in Word and update the Table of Contents (目次) to populate page numbers.")


if __name__ == "__main__":
    main()