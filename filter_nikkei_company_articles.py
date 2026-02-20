"""
filter_nikkei_company_articles.py

Pydantic AI pipeline (per company, batch call):
1) Read all company JSON files from an input directory (produced by the scraper)
2) For each company:
   - LLM decides if each article is truly about the company
   - ALSO: drop baseball/sports/team/game articles unless they materially impact the business
3) Save filtered JSON into:
   out_nikkei/<from>_<to>_filtered/<company_name>.json
4) Print stats (counts in/out) per company and overall

Input JSON format expected (from your scraper):
[
  {
    "title": "...",
    "subtitle": "...",
    "pubdate": "2026-02-19 02:00:00+09:00" or ISO string,
    "url": "...",
    "excerpt": "...",
    "section": "..."   # lede text from main article section p
  },
  ...
]

Install (uv):
  uv pip install pydantic-ai pydantic logfire

Run:
  export PYDANTIC_AI_MODEL="openai:gpt-5-mini"
  python filter_nikkei_company_articles.py out_nikkei/20260120_20260219

Optional:
  python filter_nikkei_company_articles.py out_nikkei/20260120_20260219 --max-items 60
"""

from __future__ import annotations

import argparse
import asyncio
import json
import os
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import List, Optional

import logfire
from pydantic import BaseModel, Field, ValidationError
from pydantic_ai import Agent

# ---------------------------
# Logging (optional)
# ---------------------------
logfire.configure(send_to_logfire="if-token-present")
logfire.instrument_pydantic_ai()

# ---------------------------
# Data models (input/output)
# ---------------------------
class ArticleModel(BaseModel):
    title: str
    subtitle: str = ""
    pubdate: datetime
    url: str
    excerpt: str = ""
    section: str = ""


class BatchDecision(BaseModel):
    """
    LLM returns decisions aligned to indices in the provided list.
    """
    keep_indices: List[int] = Field(default_factory=list)
    reasons: List[str] = Field(default_factory=list)  # aligned with keep_indices (optional)


class CompanyStats(BaseModel):
    company: str
    input_items: int
    candidate_items: int
    kept_items: int
    filtered_out: int


class OverallStats(BaseModel):
    input_companies: int
    processed_companies: int
    failed_companies: List[str] = Field(default_factory=list)
    total_input_items: int
    total_candidate_items: int
    total_kept_items: int
    total_filtered_out: int


# ---------------------------
# Dependencies
# ---------------------------
@dataclass
class Deps:
    pass


# ---------------------------
# Agent
# ---------------------------
MODEL = os.getenv("PYDANTIC_AI_MODEL", "openai:gpt-5-mini")

filter_agent = Agent(
    MODEL,
    output_type=BatchDecision,
    instructions=(
        "You are a careful Japanese business-news relevance judge.\n"
        "Given a company name and a list of articles (title/subtitle/excerpt/section/url/pubdate), "
        "decide which articles are truly about the company (company is a main subject), not mere passing mentions.\n\n"
        "GENERAL RULES:\n"
        "- Keep if the company is a central actor (strategy, earnings, investment, products, M&A, litigation, major projects).\n"
        "- Drop if the company is only listed among many companies or mentioned incidentally.\n"
        "- If unsure, keep.\n\n"
        "BASEBALL/SPORTS RULE (IMPORTANT):\n"
        "- Some companies own baseball teams.\n"
        "- Drop baseball/team/game/player/manager/standings articles IF they have no material impact on the company business.\n"
        "- Keep sports/baseball items ONLY if they are materially business-relevant, e.g.:\n"
        "  ownership change, major sponsorship/advertising contract, broadcasting rights, stadium development/capex,\n"
        "  governance issues, major scandal affecting brand/stock, material disclosures, meaningful financial impact.\n"
        "- Pure sports results / player news / game coverage / fan events => DROP.\n\n"
        "Output must match the JSON schema exactly."
    ),
    retries=2,
)

# ---------------------------
# Helpers
# ---------------------------
def parse_dt(value) -> datetime:
    """
    Accept ISO strings or 'YYYY-mm-dd HH:MM:SS+09:00' etc.
    """
    if isinstance(value, datetime):
        return value
    if not isinstance(value, str):
        raise ValueError(f"Unsupported datetime type: {type(value)}")

    # try ISO 8601 first
    try:
        return datetime.fromisoformat(value)
    except ValueError:
        pass

    # try common 'YYYY-mm-dd HH:MM:SS+09:00' or without tz
    for fmt in ("%Y-%m-%d %H:%M:%S%z", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(value, fmt)
        except ValueError:
            continue

    raise ValueError(f"Could not parse datetime: {value}")


def load_company_articles(path: Path) -> List[ArticleModel]:
    raw = json.loads(path.read_text(encoding="utf-8"))
    out: List[ArticleModel] = []
    for obj in raw:
        try:
            obj = dict(obj)
            obj["pubdate"] = parse_dt(obj.get("pubdate"))
            out.append(ArticleModel.model_validate(obj))
        except (ValidationError, ValueError):
            continue
    return out


def safe_filename(name: str) -> str:
    import re
    return re.sub(r'[\\/:*?"<>|]+', "_", name).strip()


def infer_company_name_from_file(file_path: Path) -> str:
    return file_path.stem


def build_batch_prompt(company: str, articles: List[ArticleModel]) -> str:
    items = []
    for i, a in enumerate(articles):
        items.append(
            {
                "i": i,
                "title": a.title,
                "subtitle": a.subtitle,
                "pubdate": a.pubdate.isoformat(),
                "url": a.url,
                "excerpt": a.excerpt,
                "section": a.section,
            }
        )

    return (
        f"Company: {company}\n"
        "Task: From the list below, keep items that are mainly about the company.\n"
        "Apply the baseball/sports rule strictly.\n\n"
        "Items (JSON array):\n"
        + json.dumps(items, ensure_ascii=False, indent=2)
        + "\n\n"
        "Return:\n"
        "- keep_indices: list of i\n"
        "- reasons: optional short reasons aligned with keep_indices"
    )


async def llm_filter(company: str, articles: List[ArticleModel]) -> List[ArticleModel]:
    if not articles:
        return []
    prompt = build_batch_prompt(company, articles)
    result = await filter_agent.run(prompt)
    decision = result.output

    keep = list(dict.fromkeys(decision.keep_indices))  # stable de-dup
    keep = [i for i in keep if 0 <= i < len(articles)]
    return [articles[i] for i in keep]


def python_prefilter(company: str, articles: List[ArticleModel]) -> List[ArticleModel]:
    """
    Cheap token-saver:
    keep items where company appears in title/excerpt/section.
    If it filters everything out, fall back to original list.
    """
    company = company.strip()
    if not company:
        return articles
    kept: List[ArticleModel] = []
    for a in articles:
        hay = f"{a.title}\n{a.excerpt}\n{a.section}"
        if company in hay:
            kept.append(a)
    return kept if kept else articles


# ---------------------------
# Main pipeline
# ---------------------------
async def run_dir_pipeline(
    input_dir: Path,
    out_root: Path = Path("out_nikkei"),
    max_items: Optional[int] = None,
    use_python_prefilter: bool = True,
) -> tuple[List[CompanyStats], OverallStats, Path]:
    if not input_dir.exists() or not input_dir.is_dir():
        raise SystemExit(f"Input directory not found: {input_dir}")

    # Input dir name is typically "YYYYMMDD_YYYYMMDD"
    out_dir = out_root / f"{input_dir.name}_filtered"
    out_dir.mkdir(parents=True, exist_ok=True)

    company_files = sorted([p for p in input_dir.glob("*.json") if p.is_file()])
    failed: List[str] = []

    company_stats: List[CompanyStats] = []
    total_in = 0
    total_candidates = 0
    total_kept = 0

    for fp in company_files:
        company = infer_company_name_from_file(fp)

        try:
            articles = load_company_articles(fp)
            input_count = len(articles)
            total_in += input_count

            # Optional cap for testing/token control
            if max_items is not None and input_count > max_items:
                articles = articles[:max_items]
                input_count = len(articles)

            candidates = python_prefilter(company, articles) if use_python_prefilter else articles
            candidate_count = len(candidates)
            total_candidates += candidate_count

            kept = await llm_filter(company, candidates)
            kept_count = len(kept)
            total_kept += kept_count

            # "filtered_out" should reflect original input_count (after optional max_items)
            filtered_out = input_count - kept_count

            company_stats.append(
                CompanyStats(
                    company=company,
                    input_items=input_count,
                    candidate_items=candidate_count,
                    kept_items=kept_count,
                    filtered_out=filtered_out,
                )
            )

            out_path = out_dir / f"{safe_filename(company)}.json"
            out_path.write_text(
                json.dumps([a.model_dump() for a in kept], ensure_ascii=False, default=str, indent=2),
                encoding="utf-8",
            )
            print(
                f"[OK] {company}: input={input_count}, candidates={candidate_count} -> kept={kept_count} "
                f"(saved {out_path.name})"
            )

        except Exception as e:
            failed.append(company)
            print(f"[ERROR] {company} ({fp.name}): {e}")

    overall = OverallStats(
        input_companies=len(company_files),
        processed_companies=len(company_files) - len(failed),
        failed_companies=failed,
        total_input_items=total_in,
        total_candidate_items=total_candidates,
        total_kept_items=total_kept,
        total_filtered_out=(total_in - total_kept),
    )

    summary_path = out_dir / "summary.json"
    summary_path.write_text(
        json.dumps(
            {
                "overall": overall.model_dump(),
                "per_company": [cs.model_dump() for cs in company_stats],
                "model": MODEL,
                "input_dir": str(input_dir),
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )
    print(f"[SAVE] Summary -> {summary_path}")

    return company_stats, overall, out_dir


# ---------------------------
# CLI
# ---------------------------
def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("input_dir", help="Directory containing per-company JSON files, e.g. out_nikkei/20260120_20260219")
    ap.add_argument("--out-root", default="out_nikkei", help="Root output directory (default: out_nikkei)")
    ap.add_argument("--max-items", type=int, default=None, help="Cap items per company (for testing/token control)")
    ap.add_argument("--no-python-prefilter", action="store_true", help="Disable cheap python prefilter")
    args = ap.parse_args()

    input_dir = Path(args.input_dir)
    out_root = Path(args.out_root)

    company_stats, overall, out_dir = asyncio.run(
        run_dir_pipeline(
            input_dir=input_dir,
            out_root=out_root,
            max_items=args.max_items,
            use_python_prefilter=not args.no_python_prefilter,
        )
    )

    print("\n📊 Overall Stats")
    print(json.dumps(overall.model_dump(), ensure_ascii=False, indent=2))

    print("\n📈 Per-Company Stats (top 20)")
    top = company_stats[:20]
    print(json.dumps([c.model_dump() for c in top], ensure_ascii=False, indent=2))
    print(f"\nOutput directory: {out_dir}")


if __name__ == "__main__":
    main()