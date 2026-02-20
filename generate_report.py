"""
generate_report.py

Create a Word report (docx) from per-company Nikkei filtered JSON files.

Improvements:
- News titles are Heading 2
- Article links are clickable hyperlinks
- No blank lines inserted between news items or between companies
  (we rely on paragraph spacing instead of empty paragraphs)
"""

from __future__ import annotations

import json
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, List

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt
from pydantic import BaseModel, ValidationError


# ---------------------------
# Models
# ---------------------------
class ArticleModel(BaseModel):
    title: str
    subtitle: str = ""
    pubdate: datetime
    url: str
    excerpt: str = ""
    section: str = ""


# ---------------------------
# Utilities
# ---------------------------
_FULLWIDTH_MAP = str.maketrans(
    {str(i): chr(ord("０") + i) for i in range(10)}
)


def to_fullwidth_digits(s: str) -> str:
    return s.translate(_FULLWIDTH_MAP)


def parse_dt(value: Any) -> datetime:
    if isinstance(value, datetime):
        return value
    if not isinstance(value, str):
        raise ValueError(f"Unsupported datetime: {type(value)}")
    try:
        return datetime.fromisoformat(value)
    except ValueError:
        pass
    for fmt in ("%Y-%m-%d %H:%M:%S%z", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            continue
    raise ValueError(f"Could not parse datetime: {value}")


def clean_text(s: str) -> str:
    s = (s or "").replace("\u3000", " ").replace("\r", "\n")
    s = re.sub(r"[ \t]+", " ", s)
    s = re.sub(r"\n{3,}", "\n\n", s)
    return s.strip()


def date_range_from_dirname(dirname: str) -> tuple[datetime, datetime]:
    """
    dirname like "20260216_20260220_filtered" or "20260216_20260220"
    """
    m = re.search(r"(\d{8})_(\d{8})", dirname)
    if not m:
        raise ValueError(f"Directory name must include YYYYMMDD_YYYYMMDD: {dirname}")
    d1 = datetime.strptime(m.group(1), "%Y%m%d")
    d2 = datetime.strptime(m.group(2), "%Y%m%d")
    return d1, d2


def jp_title_range(d1: datetime, d2: datetime) -> str:
    """
    "（２月１６日～２月２０日）" (full-width digits)
    """
    s1 = f"{d1.month}月{d1.day}日"
    s2 = f"{d2.month}月{d2.day}日"
    return f"（{to_fullwidth_digits(s1)}～{to_fullwidth_digits(s2)}）"


def jp_pubdate_line(dt: datetime) -> str:
    """
    "2026 年 2 月 17 日"
    """
    return f"{dt.year} 年 {dt.month} 月 {dt.day} 日"


def set_style_font_all(doc: Document, font_name: str = "Meiryo UI", size_pt: int = 11) -> None:
    """
    Apply East Asia font to Normal + headings + Title.
    Also set reasonable paragraph spacing to avoid blank lines.
    """
    normal = doc.styles["Normal"]
    normal.font.name = font_name
    normal.font.size = Pt(size_pt)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)

    for style_name in ["Title", "Heading 1", "Heading 2", "Heading 3"]:
        if style_name in doc.styles:
            st = doc.styles[style_name]
            st.font.name = font_name
            st.font.size = Pt(size_pt + (2 if style_name in ("Title", "Heading 1") else 0))
            st._element.rPr.rFonts.set(qn("w:eastAsia"), font_name)

    # Paragraph spacing (no blank lines needed)
    # Normal: small spacing after
    p = normal.paragraph_format
    p.space_before = Pt(0)
    p.space_after = Pt(6)

    # Heading 1: more space before, some after
    h1 = doc.styles["Heading 1"].paragraph_format
    h1.space_before = Pt(12)
    h1.space_after = Pt(6)

    # Heading 2: tight
    h2 = doc.styles["Heading 2"].paragraph_format
    h2.space_before = Pt(6)
    h2.space_after = Pt(3)

    # Title: a bit larger spacing
    t = doc.styles["Title"].paragraph_format
    t.space_before = Pt(0)
    t.space_after = Pt(12)


def add_toc_field(paragraph) -> None:
    """
    Insert a TOC field. Word will render it after "Update field" (F9).
    """
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")

    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = r'TOC \o "1-3" \h \z \u'

    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")

    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")

    r = run._r
    r.append(fld_begin)
    r.append(instr)
    r.append(fld_sep)
    t = OxmlElement("w:t")
    t.text = "（目次を更新してください：Wordで右クリック→フィールド更新 / F9）"
    r.append(t)
    r.append(fld_end)


def add_hyperlink(paragraph, url: str, text: str, color: str = "0000FF", underline: bool = True):
    """
    Add a clickable hyperlink to a paragraph (python-docx workaround).
    """
    part = paragraph.part
    r_id = part.relate_to(url, reltype="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink", is_external=True)

    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)

    new_run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")

    # Color
    c = OxmlElement("w:color")
    c.set(qn("w:val"), color)
    rPr.append(c)

    # Underline
    if underline:
        u = OxmlElement("w:u")
        u.set(qn("w:val"), "single")
        rPr.append(u)

    # Font (East Asia)
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), "Meiryo UI")
    rFonts.set(qn("w:hAnsi"), "Meiryo UI")
    rFonts.set(qn("w:eastAsia"), "Meiryo UI")
    rPr.append(rFonts)

    new_run.append(rPr)

    text_elm = OxmlElement("w:t")
    text_elm.text = text
    new_run.append(text_elm)

    hyperlink.append(new_run)
    paragraph._p.append(hyperlink)
    return hyperlink


def load_company_articles(json_path: Path) -> List[ArticleModel]:
    raw = json.loads(json_path.read_text(encoding="utf-8"))
    out: List[ArticleModel] = []
    if not isinstance(raw, list):
        return out
    for obj in raw:
        if not isinstance(obj, dict):
            continue
        try:
            o = dict(obj)
            o["pubdate"] = parse_dt(o.get("pubdate"))
            out.append(ArticleModel.model_validate(o))
        except (ValidationError, ValueError):
            continue
    # sort newest first (optional)
    out.sort(key=lambda a: a.pubdate, reverse=True)
    return out


# ---------------------------
# Report generation
# ---------------------------
def build_report(input_dir: Path) -> Path:
    if not input_dir.exists() or not input_dir.is_dir():
        raise SystemExit(f"Input directory not found: {input_dir}")

    d1, d2 = date_range_from_dirname(input_dir.name)
    title = f"CP提携企業ニュースまとめ{jp_title_range(d1, d2)}"

    m = re.search(r"(\d{8}_\d{8})", input_dir.name)
    ymd_range = m.group(1) if m else f"{d1:%Y%m%d}_{d2:%Y%m%d}"
    out_name = f"CP提携企業ニュース{ymd_range}.docx"
    out_path = Path(out_name)

    company_files = sorted([p for p in input_dir.glob("*.json") if p.name != "summary.json"])

    doc = Document()
    set_style_font_all(doc, "Meiryo UI", size_pt=11)

    # Title
    p_title = doc.add_paragraph(title)
    p_title.style = doc.styles["Title"]

    # TOC (no blank lines, spacing handled by styles)
    p_toc_head = doc.add_paragraph("目次")
    p_toc_head.runs[0].bold = True
    p_toc = doc.add_paragraph()
    add_toc_field(p_toc)
    doc.add_page_break()

    # Company sections
    for fp in company_files:
        company = fp.stem
        articles = load_company_articles(fp)

        h = doc.add_paragraph(company)
        h.style = doc.styles["Heading 1"]

        if not articles:
            doc.add_paragraph("今週はなし。")
            continue

        for a in articles:

            # title line as Heading 2
            p_title2 = doc.add_paragraph(a.title)
            p_title2.style = doc.styles["Heading 2"]
            
            # date line
            doc.add_paragraph(jp_pubdate_line(a.pubdate))

            # body: prefer section, fallback excerpt
            body = clean_text(a.section) or clean_text(a.excerpt)
            if body:
                doc.add_paragraph(body)

            # link paragraph (clickable)
            p_link = doc.add_paragraph("記事: ")
            add_hyperlink(p_link, a.url, a.url)

    doc.save(out_path)
    return out_path


def main() -> None:
    if len(sys.argv) < 2:
        print("Usage: python generate_report.py out_nikkei/20260216_20260220_filtered")
        raise SystemExit(2)
    input_dir = Path(sys.argv[1])
    out_path = build_report(input_dir)
    print(f"[OK] Saved: {out_path.resolve()}")
    print("Note: Open in Word and update the TOC (right click -> Update Field, or press F9).")


if __name__ == "__main__":
    main()