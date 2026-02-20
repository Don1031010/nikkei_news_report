"""
nikkei_watchlist_scrape_with_section.py

Adds lede/section scraping from each article page (even when not logged in):
- ArticleModel gains `section: str`
- After parsing search results, fetch each article URL
- Extract text inside `main article section p` (usually 1-2 paragraphs)
- Store in ArticleModel.section
- Save JSON per company as before (+ optional HTML)

Usage:
  python nikkei_watchlist_scrape_with_section.py watchlist.txt --from 2026-01-20 --to 2026-02-19
  python nikkei_watchlist_scrape_with_section.py watchlist.txt --days 30 --save-html
  python nikkei_watchlist_scrape_with_section.py watchlist.txt --cookie-file nikkei_cookie.txt

watchlist.txt format:
  三菱電機
  ソフトバンクグループ
  # comment
  日立製作所
"""

from __future__ import annotations

import argparse
import asyncio
import json
import random
import re
from dataclasses import dataclass
from datetime import datetime, timedelta
from pathlib import Path
from typing import List, Optional
from urllib.parse import quote

import httpx
from bs4 import BeautifulSoup
from pydantic import BaseModel, ValidationError


# ---------------------------
# Models
# ---------------------------
class ArticleModel(BaseModel):
    title: str
    subtitle: str
    pubdate: datetime
    url: str
    excerpt: str
    section: str  # NEW: lede/first-paragraph(s) from article page


@dataclass
class ScrapeConfig:
    base_url: str = "https://www.nikkei.com"
    volume: int = 100
    timeout_s: float = 20.0

    # polite delay between companies
    min_delay_s: float = 1.2
    max_delay_s: float = 2.8

    # retry settings
    max_retries: int = 3

    # limit concurrent article-page fetches per company
    article_fetch_concurrency: int = 4

    # max paragraphs to take from article section
    max_section_paragraphs: int = 2


# ---------------------------
# Helpers
# ---------------------------
_WHITESPACE_RE = re.compile(r"\s+")


def clean_text(s: str) -> str:
    s = s.replace("\u3000", " ")  # full-width space
    s = _WHITESPACE_RE.sub(" ", s)
    return s.strip()


def abs_url(base_url: str, href: str) -> str:
    if not href:
        return ""
    if href.startswith("http://") or href.startswith("https://"):
        return href
    if href.startswith("/"):
        return base_url.rstrip("/") + href
    return base_url.rstrip("/") + "/" + href


def safe_filename(name: str) -> str:
    # keep Japanese, replace path-unsafe characters
    return re.sub(r'[\\/:*?"<>|]+', "_", name).strip()


def parse_date_ymd(s: str) -> datetime:
    return datetime.strptime(s, "%Y-%m-%d")


def build_search_url(company: str, date_from: datetime, date_to: datetime, volume: int) -> str:
    keyword = f"from:{date_from:%Y/%m/%d}  to:{date_to:%Y/%m/%d}  {company}"
    encoded = quote(keyword, safe="")
    return f"https://www.nikkei.com/search?keyword={encoded}&volume={volume}"


def default_headers() -> dict[str, str]:
    return {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/122.0.0.0 Safari/537.36"
        ),
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "ja,en-US;q=0.9,en;q=0.8",
        "Connection": "keep-alive",
    }


def load_cookie_from_file(path: Path) -> str:
    return path.read_text(encoding="utf-8").strip()


def read_watchlist(path: Path) -> List[str]:
    companies: List[str] = []
    for line in path.read_text(encoding="utf-8").splitlines():
        s = line.strip()
        if not s or s.startswith("#"):
            continue
        companies.append(s)
    # de-dup while keeping order
    seen = set()
    out = []
    for c in companies:
        if c in seen:
            continue
        seen.add(c)
        out.append(c)
    return out


# ---------------------------
# HTML parsing (search results)
# ---------------------------
class SearchCard(BaseModel):
    # intermediate model so we can enrich later
    title: str
    subtitle: str
    pubdate: datetime
    url: str
    excerpt: str


def parse_search_results_html(html: str, base_url: str) -> List[SearchCard]:
    soup = BeautifulSoup(html, "html.parser")

    items = soup.select("div.search__result-articles div.search__result-item")
    out: List[SearchCard] = []

    for item in items:
        a = item.select_one("h3.nui-card__title a")
        if not a:
            continue

        href = a.get("href") or ""
        url = abs_url(base_url, href)

        title_attr = a.get("title") or ""
        title = clean_text(title_attr) if title_attr else clean_text(a.get_text(" ", strip=True))

        subtitle_span = item.select_one("span.nui-card__subtitle")
        subtitle = clean_text(subtitle_span.get_text(" ", strip=True)) if subtitle_span else ""

        time_tag = item.select_one("a.nui-card__meta-pubdate time[datetime]")
        dt_str = time_tag.get("datetime") if time_tag else None
        if not dt_str:
            continue
        try:
            pubdate = datetime.fromisoformat(dt_str)
        except ValueError:
            continue

        excerpt_a = item.select_one("a.nui-card__excerpt")
        excerpt = clean_text(excerpt_a.get_text(" ", strip=True)) if excerpt_a else ""

        try:
            out.append(
                SearchCard(
                    title=title,
                    subtitle=subtitle,
                    pubdate=pubdate,
                    url=url,
                    excerpt=excerpt,
                )
            )
        except ValidationError:
            continue

    return out


# ---------------------------
# Article-page section extraction
# ---------------------------
def extract_article_section_text(html: str, max_paragraphs: int = 2) -> str:
    """
    Extract text from main article section p tags.

    Target selector:
      main article section p

    Returns joined paragraphs separated by newline.
    """
    soup = BeautifulSoup(html, "html.parser")
    ps = soup.select("main article section p")
    if not ps:
        # Fallback: some pages may use different structure. Keep minimal, safe fallback.
        ps = soup.select("article p")

    texts: List[str] = []
    for p in ps[:max_paragraphs]:
        t = clean_text(p.get_text(" ", strip=True))
        if t:
            texts.append(t)

    return "\n".join(texts)


# ---------------------------
# Scraping with retry/backoff
# ---------------------------
async def fetch_html(client: httpx.AsyncClient, url: str, cookie: Optional[str]) -> str:
    headers = default_headers()
    if cookie:
        headers["Cookie"] = cookie
    r: httpx.Response = await client.get(url, headers=headers)
    print(f"[HTTP] {r.status_code} {r.url}")
    r.raise_for_status()
    return r.text


async def fetch_with_retries(
    client: httpx.AsyncClient,
    url: str,
    cookie: Optional[str],
    max_retries: int,
    label: str = "FETCH",
) -> str:
    """
    Retry with exponential backoff + jitter for transient errors.
    Retries on 429/5xx and network errors.
    """
    base_sleep = 1.0
    last_exc: Exception | None = None

    for attempt in range(1, max_retries + 1):
        try:
            return await fetch_html(client, url, cookie=cookie)
        except (httpx.RequestError, httpx.TimeoutException) as e:
            last_exc = e
        except httpx.HTTPStatusError as e:
            last_exc = e
            status = e.response.status_code
            if status not in (429, 500, 502, 503, 504):
                raise

        if attempt < max_retries:
            sleep_s = base_sleep * (2 ** (attempt - 1)) + random.uniform(0.0, 0.8)
            print(f"[{label}][RETRY] attempt {attempt}/{max_retries} failed; sleeping {sleep_s:.2f}s")
            await asyncio.sleep(sleep_s)

    assert last_exc is not None
    raise last_exc


async def polite_delay(cfg: ScrapeConfig) -> None:
    await asyncio.sleep(random.uniform(cfg.min_delay_s, cfg.max_delay_s))


# ---------------------------
# Enrichment step (fetch section for each article)
# ---------------------------
async def enrich_articles_with_section(
    client: httpx.AsyncClient,
    cfg: ScrapeConfig,
    cards: List[SearchCard],
    cookie: Optional[str],
) -> tuple[List[ArticleModel], int]:
    """
    Fetch each article page (concurrency-limited) and fill `section`.
    Returns (articles, num_section_ok).
    """
    sem = asyncio.Semaphore(cfg.article_fetch_concurrency)

    async def fetch_one(card: SearchCard) -> ArticleModel:
        async with sem:
            # Note: we keep retries; if it fails, section becomes "" (still save article)
            try:
                html = await fetch_with_retries(
                    client, card.url, cookie=cookie, max_retries=cfg.max_retries, label="ARTICLE"
                )
                section = extract_article_section_text(html, max_paragraphs=cfg.max_section_paragraphs)
            except Exception as e:
                print(f"[ARTICLE][WARN] Failed to fetch/parse section for {card.url}: {e}")
                section = ""

            return ArticleModel(
                title=card.title,
                subtitle=card.subtitle,
                pubdate=card.pubdate,
                url=card.url,
                excerpt=card.excerpt,
                section=section,
            )

    articles = await asyncio.gather(*(fetch_one(c) for c in cards))
    ok = sum(1 for a in articles if a.section.strip())
    return articles, ok


# ---------------------------
# Pipeline per company
# ---------------------------
async def scrape_one_company(
    client: httpx.AsyncClient,
    cfg: ScrapeConfig,
    company: str,
    date_from: datetime,
    date_to: datetime,
    outdir: Path,
    cookie: Optional[str],
    save_html: bool,
) -> dict:
    url = build_search_url(company, date_from, date_to, volume=cfg.volume)
    print(f"\n[COMPANY] {company}")
    print(f"[URL] {url}")

    search_html = await fetch_with_retries(
        client, url, cookie=cookie, max_retries=cfg.max_retries, label="SEARCH"
    )

    safe = safe_filename(company)
    if save_html:
        html_path = outdir / f"{safe}.search.html"
        html_path.write_text(search_html, encoding="utf-8")
        print(f"[SAVE] SEARCH HTML -> {html_path}")

    cards = parse_search_results_html(search_html, base_url=cfg.base_url)
    print(f"[PARSE] {company}: {len(cards)} search items")

    # Enrich with article-page first paragraph(s)
    articles, section_ok = await enrich_articles_with_section(client, cfg, cards, cookie=cookie)
    print(f"[ENRICH] {company}: section fetched for {section_ok}/{len(articles)} articles")

    # Save parsed/enriched JSON
    json_path = outdir / f"{safe}.json"
    json_path.write_text(
        json.dumps([a.model_dump() for a in articles], ensure_ascii=False, default=str, indent=2),
        encoding="utf-8",
    )
    print(f"[SAVE] JSON -> {json_path}")

    # Optionally save each article HTML (can be large, so off by default)
    # If you really want it, tell me and I’ll add a flag like --save-article-html.

    return {
        "company": company,
        "items": len(articles),
        "section_ok": section_ok,
        "out_json": str(json_path),
    }


# ---------------------------
# Main
# ---------------------------
async def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("watchlist", help="Path to watchlist file (one company per line)")
    ap.add_argument("--days", type=int, default=30, help="Lookback days (default: 30)")
    ap.add_argument("--from", dest="date_from", help="Start date YYYY-MM-DD (overrides --days)")
    ap.add_argument("--to", dest="date_to", help="End date YYYY-MM-DD (default: today)")
    ap.add_argument("--volume", type=int, default=100, help="Nikkei search volume (default: 100)")
    ap.add_argument("--out-root", default="out_nikkei", help="Root output directory")
    ap.add_argument("--save-html", action="store_true", help="Save search HTML per company")
    ap.add_argument("--cookie-file", help="Cookie file (single line Cookie header)")
    ap.add_argument("--min-delay", type=float, default=1.2, help="Min delay between companies")
    ap.add_argument("--max-delay", type=float, default=2.8, help="Max delay between companies")
    ap.add_argument("--article-concurrency", type=int, default=4, help="Concurrent article fetches per company")
    ap.add_argument("--max-section-paragraphs", type=int, default=2, help="How many <p> to capture from section")
    args = ap.parse_args()

    cfg = ScrapeConfig(
        volume=args.volume,
        min_delay_s=args.min_delay,
        max_delay_s=args.max_delay,
        article_fetch_concurrency=args.article_concurrency,
        max_section_paragraphs=args.max_section_paragraphs,
    )

    watchlist_path = Path(args.watchlist)
    companies = read_watchlist(watchlist_path)
    if not companies:
        raise SystemExit("Watchlist is empty.")

    # Determine date range
    if args.date_from:
        date_from = parse_date_ymd(args.date_from)
    else:
        date_from = datetime.now() - timedelta(days=args.days)

    if args.date_to:
        date_to = parse_date_ymd(args.date_to)
    else:
        date_to = datetime.now()

    # output dir: <out-root>/<YYYYMMDD>_<YYYYMMDD>/
    date_dir = f"{date_from:%Y%m%d}_{date_to:%Y%m%d}"
    outdir = Path(args.out_root) / date_dir
    outdir.mkdir(parents=True, exist_ok=True)
    print(f"[OUTDIR] {outdir}")

    cookie = None
    if args.cookie_file:
        cookie = load_cookie_from_file(Path(args.cookie_file))

    async with httpx.AsyncClient(
        follow_redirects=True,
        timeout=httpx.Timeout(cfg.timeout_s),
    ) as client:
        results = []
        total_items = 0
        total_section_ok = 0
        failed: list[str] = []

        for i, company in enumerate(companies, start=1):
            if i > 1:
                await polite_delay(cfg)

            try:
                r = await scrape_one_company(
                    client=client,
                    cfg=cfg,
                    company=company,
                    date_from=date_from,
                    date_to=date_to,
                    outdir=outdir,
                    cookie=cookie,
                    save_html=args.save_html,
                )
                results.append(r)
                total_items += r["items"]
                total_section_ok += r["section_ok"]
            except Exception as e:
                failed.append(company)
                print(f"[ERROR] {company}: {e}")

        summary = {
            "date_from": date_from.strftime("%Y-%m-%d"),
            "date_to": date_to.strftime("%Y-%m-%d"),
            "companies_total": len(companies),
            "companies_failed": failed,
            "total_items": total_items,
            "total_section_ok": total_section_ok,
            "volume": cfg.volume,
            "delay_s": {"min": cfg.min_delay_s, "max": cfg.max_delay_s},
            "article_fetch_concurrency": cfg.article_fetch_concurrency,
            "max_section_paragraphs": cfg.max_section_paragraphs,
            "per_company": results,
        }

        summary_path = outdir / "summary.json"
        summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"\n[SAVE] Summary -> {summary_path}")
        print(json.dumps(summary, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    asyncio.run(main())