"""Highlights: well received papers of the last months or years.

Two sources, both limited to papers that are on arXiv:

- Semantic Scholar: the most cited papers matching the keywords of each category.
  Good for one or two years; new papers have few citations yet.
- Hugging Face papers: the most upvoted papers of each month. Good for recent
  months, mainly machine learning.
"""

from __future__ import annotations

import datetime
import json
import math
import os
import time
import urllib.parse
from collections.abc import Callable

import arxiv
import ranking

S2_URL = "https://api.semanticscholar.org/graph/v1/paper/search/bulk"
S2_FIELDS = "title,abstract,authors,citationCount,publicationDate,venue,externalIds"
HF_URL = "https://huggingface.co/api/daily_papers"
HF_PER_MONTH = 100  # a month is listed with the most upvoted papers first
MIN_AGE_MONTHS = 3.0  # keeps a few early citations from looking like a high rate


def _paper(paper_id: str, title: str, abstract: str, authors: list) -> arxiv.Paper:
    return arxiv.Paper(
        title=arxiv.clean_text(title),
        authors=", ".join(a.get("name") or "" for a in authors or []),
        link=f"{arxiv.ARXIV_ROOT}/abs/{paper_id}",
        pdf=f"{arxiv.ARXIV_ROOT}/pdf/{paper_id}",
        id=paper_id,
        abstract=arxiv.clean_text(abstract),
    )


def start_date(today: datetime.date, months: int) -> datetime.date:
    """First day of the month ``months - 1`` months before the current one."""
    year, month = divmod(today.year * 12 + today.month - 1 - (months - 1), 12)
    return datetime.date(year, month + 1, 1)


def month_names(today: datetime.date, months: int) -> list[str]:
    """``YYYY-MM`` of the last ``months`` months, newest first."""
    return [f"{start_date(today, n):%Y-%m}" for n in range(1, months + 1)]


def s2_query(keywords: list[ranking.Keyword]) -> str:
    """OR of all wanted keywords and aliases; single words match as prefixes."""
    parts = []
    for keyword in keywords:
        if keyword.weight <= 0:
            continue
        for spelling in (keyword.term, *keyword.aliases):
            words = ranking.tokenize(spelling)
            if len(words) > 1:
                parts.append('"' + " ".join(words) + '"')
            elif words:
                parts.append(words[0] if keyword.exact else words[0] + "*")
    return " | ".join(dict.fromkeys(parts))


def parse_s2(data: dict, today: datetime.date) -> list[tuple[arxiv.Paper, float]]:
    """``(paper, citations per month)`` for every result that is on arXiv."""
    found = []
    for item in data.get("data") or []:
        paper_id = (item.get("externalIds") or {}).get("ArXiv")
        if not paper_id or not item.get("title"):
            continue
        paper = _paper(
            paper_id,
            item["title"],
            item.get("abstract") or "",
            item.get("authors"),
        )
        citations = item.get("citationCount") or 0
        published = item.get("publicationDate")
        age = MIN_AGE_MONTHS
        if published:
            days = (today - datetime.date.fromisoformat(published)).days
            age = max(days / 30.4, MIN_AGE_MONTHS)
        details = [f"{citations} citations", published, item.get("venue")]
        paper.signal = " · ".join(d for d in details if d)
        found.append((paper, citations / age))
    return found


def parse_hf(data: list) -> list[tuple[arxiv.Paper, float]]:
    """``(paper, upvotes)`` for every entry."""
    found = []
    for item in data:
        entry = item.get("paper") or {}
        title = entry.get("title") or item.get("title")
        if not entry.get("id") or not title:
            continue
        paper = _paper(
            entry["id"],
            title,
            entry.get("summary") or item.get("summary") or "",
            entry.get("authors"),
        )
        upvotes = entry.get("upvotes") or 0
        published = (entry.get("publishedAt") or "")[:10]
        paper.signal = " · ".join(d for d in (f"{upvotes} upvotes", published) if d)
        found.append((paper, float(upvotes)))
    return found


def fetch_s2(
    keywords: dict[str, list[ranking.Keyword]],
    today: datetime.date,
    months: int,
    timeout: float,
    warn: Callable[[str], None],
) -> list[tuple[arxiv.Paper, float]]:
    """The 1000 most cited matches per category. ``S2_API_KEY`` is used if set."""
    key = os.environ.get("S2_API_KEY")
    found, failed, queried = [], [], 0
    for code, group in keywords.items():
        query = s2_query(group)
        if not query:
            continue
        options = {
            "query": query,
            "fields": S2_FIELDS,
            "sort": "citationCount:desc",
            "publicationDateOrYear": f"{start_date(today, months)}:",
        }
        if code.startswith("cs."):  # keeps other sciences out of generic keywords
            options["fieldsOfStudy"] = "Computer Science"
        parameters = urllib.parse.urlencode(options)
        if queried:
            time.sleep(1.5)  # a key allows one request per second
        queried += 1
        print(f"Asking Semantic Scholar about {code}")
        try:
            body = arxiv.fetch(
                f"{S2_URL}?{parameters}",
                timeout,
                retries=5,
                headers={"x-api-key": key} if key else None,
            )
            found += parse_s2(json.loads(body), today)
        except (RuntimeError, ValueError) as error:
            failed.append(code)
            warn(f"Semantic Scholar failed for {code}: {error}")
    if failed and len(failed) == queried:
        warn("no citation data; without an API key Semantic Scholar is often busy")
    return found


def fetch_hf(
    today: datetime.date,
    months: int,
    timeout: float,
    warn: Callable[[str], None],
) -> list[tuple[arxiv.Paper, float]]:
    """The most upvoted papers of each month."""
    print(f"Asking Hugging Face about the last {months} months")
    found = []
    for number, month in enumerate(month_names(today, months)):
        if number:
            time.sleep(0.5)
        query = urllib.parse.urlencode({"month": month, "limit": HF_PER_MONTH})
        try:
            data = json.loads(arxiv.fetch(f"{HF_URL}?{query}", timeout))
            found += parse_hf(data)
        except (RuntimeError, ValueError) as error:
            warn(f"Hugging Face stopped at {month}: {error}")
            break  # the other months would most likely fail the same way
    return found


def merge(
    sources: list[list[tuple[arxiv.Paper, float]]],
) -> tuple[list[arxiv.Paper], dict[str, float]]:
    """Join the sources into ``(papers, impact by id)``, with impact from 0 to 1.

    Citations and upvotes are not comparable, so each source is scaled by its own
    best value (logarithmically). A paper in both keeps the higher impact.
    """
    papers: dict[str, arxiv.Paper] = {}
    impact: dict[str, float] = {}
    for source in sources:
        best = max((math.log1p(value) for _, value in source), default=0.0) or 1.0
        in_source: set[str] = set()
        for paper, value in source:
            if paper.id in in_source:  # found for two categories
                continue
            in_source.add(paper.id)
            known = papers.setdefault(paper.id, paper)
            if known is not paper:
                known.signal = f"{known.signal} · {paper.signal}"
                known.abstract = known.abstract or paper.abstract
            impact[paper.id] = max(impact.get(paper.id, 0.0), math.log1p(value) / best)
    return list(papers.values()), impact


def select(
    papers: list[arxiv.Paper],
    impact: dict[str, float],
    keywords: dict[str, list[ranking.Keyword]],
    references: list[str],
    limit: int,
) -> list[arxiv.Paper]:
    """Keep the papers matching your interests, ordered by relevance and impact.

    ``score`` becomes the mean of both (each 0 to 1), times 10. Each paper is
    assigned to the categories whose keywords it contains.
    """
    for paper in papers:
        paper.categories = list(keywords)
    relevant = ranking.rank(papers, keywords, references, len(papers))
    best = max((p.score for p in relevant), default=1.0)
    for paper in relevant:
        paper.score = 5 * (paper.score / best + impact.get(paper.id, 0.0))
    chosen = sorted(relevant, key=lambda p: (-p.score, p.title.casefold()))[:limit]
    for paper in chosen:
        hits = {h.casefold() for h in paper.hits}
        matching = [
            code
            for code, group in keywords.items()
            if any(k.term.casefold() in hits for k in group)
        ]
        paper.categories = matching or list(keywords)[:1]
    return chosen
