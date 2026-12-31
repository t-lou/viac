"""viac - catch up on new arXiv papers.

1. Read the "recent" listing of each configured category (arxiv.py).
2. Keep the papers not listed on an earlier day and fetch their abstracts.
3. Rank them by keywords and similarity to your interests (ranking.py).
4. Write .xlsx, .html, .md and .prompt.md (reports.py).
5. Optional: a local model rates the best ones, then compares the top of them
   (local_analysis.py, llm.py).

    python viac.py                             # ranking only
    python viac.py --local-analysis --top-k 5  # plus a local model

``--highlights`` replaces steps 1 and 2 by well received papers of the last
months or years (highlights.py).

See README.md for the configuration and all options.
"""

from __future__ import annotations

import argparse
import datetime
import json
import os
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

import arxiv
import highlights
import llm
import local_analysis
import ranking
import reports

ROOT_DIR = Path(__file__).resolve().parent
CATEGORY_ID = re.compile(r"[a-z][a-z-]*(?:\.[A-Za-z-]+)?")
PAPER_ID = re.compile(
    r"(\d{4}\.\d{4,5}|[a-z][a-z-]*(?:\.[A-Z]{2})?/\d{7})(?:v\d+)?(?:\.pdf)?$"
)


def warn(message: str) -> None:
    """Print a non-fatal problem to stderr; the run continues."""
    print(f"Warning: {message}", file=sys.stderr)


def _now() -> datetime.datetime:
    return datetime.datetime.now(datetime.UTC).astimezone()


def load_config(path: Path) -> list[tuple[str, str, list[ranking.Keyword]]]:
    """Read ``config.json`` as ``(name, category id, keywords)``.

    Raises:
        ValueError: Naming the first problem found (also for invalid JSON).
    """
    entries = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(entries, list) or not entries:
        raise ValueError(f"{path.name} must contain a non-empty JSON list")
    configs, sheets, codes = [], set(), set()
    for entry in entries:
        if not isinstance(entry, dict):
            raise ValueError("Each config entry must be a JSON object")
        name, code, keywords = (entry.get(k) for k in ("name", "id", "keywords"))
        if not name or not isinstance(code, str) or not CATEGORY_ID.fullmatch(code):
            raise ValueError(
                f"Each config entry requires a name and an arXiv category id: {entry!r}"
            )
        if not isinstance(keywords, list):
            raise ValueError(f"keywords for {name!r} must be a list")
        sheet = reports.sheet_name_for(name).casefold()  # Excel sheet names ignore case
        if sheet in sheets or code in codes:
            raise ValueError(f"Duplicate category name or id: {name!r} ({code})")
        sheets.add(sheet)
        codes.add(code)
        configs.append((str(name), code, [ranking.Keyword.parse(k) for k in keywords]))
    return configs


def collect(
    configs: list[tuple[str, str, list[ranking.Keyword]]],
    show: int,
    timeout: float,
    cache_dir: Path | None,
) -> list[reports.Category]:
    """Load every category. A cross-listed paper is one object, shared by its categories."""
    found: dict[str, arxiv.Paper] = {}
    categories = []
    for name, code, _ in configs:
        category = reports.Category(name, code)
        for index, listed in enumerate(arxiv.load_list(code, show, timeout, cache_dir)):
            paper = found.setdefault(listed.id or f"{code}#{index}", listed)
            if code not in paper.categories:
                paper.categories.append(code)
                category.papers.append(paper)
        categories.append(category)
    if not found:
        raise RuntimeError(
            "The listings contained no papers; the arXiv page layout may have changed."
        )
    return categories


def unique_papers(categories: list[reports.Category]) -> list[arxiv.Paper]:
    return list({id(p): p for c in categories for p in c.papers}.values())


def add_abstracts(papers: list[arxiv.Paper], timeout: float) -> bool:
    """Fill in abstracts; on failure warn, so that ranking falls back to titles."""
    ids = [p.id for p in papers if p.id]
    print(f"Fetching {len(ids)} abstracts")
    try:
        details = arxiv.fetch_details(ids, timeout)
    except (RuntimeError, ET.ParseError) as error:
        warn(f"abstracts unavailable, ranking by title only: {error}")
        return False
    for paper in papers:
        paper.abstract = details.get(paper.id, ("", ""))[1]
    return True


def liked_ids(path: Path) -> list[str]:
    """One arXiv id or URL per line; ``#`` starts a comment."""
    if not path.is_file():
        return []
    ids = []
    for line in path.read_text(encoding="utf-8").splitlines():
        entry = line.split("#", 1)[0].strip()
        match = PAPER_ID.search(entry)
        if match:
            ids.append(match.group(1))
        elif entry:
            warn(f"{path.name}: not an arXiv id: {entry!r}")
    return ids


def load_liked(path: Path, timeout: float) -> list[str]:
    """Titles and abstracts of the liked papers."""
    ids = liked_ids(path)
    if not ids:
        return []
    try:
        details = arxiv.fetch_details(ids, timeout)
    except (RuntimeError, ET.ParseError) as error:
        warn(f"liked papers skipped: {error}")
        return []
    return [f"{title}. {abstract}" for title, abstract in details.values()]


def load_seen(path: Path) -> dict[str, str]:
    """``id -> date first processed``; empty if the file does not exist."""
    if not path.is_file():
        return {}
    seen = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(seen, dict):
        raise ValueError(f"{path} is not a VIAC state file")
    return seen


def save_seen(path: Path, seen: dict[str, str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.name + ".tmp")
    temporary.write_text(json.dumps(seen, indent=0, sort_keys=True), encoding="utf-8")
    os.replace(temporary, path)


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Ranked reading list of new arXiv papers."
    )
    parser.add_argument("--config", type=Path, default=ROOT_DIR / "config.json")
    parser.add_argument(
        "--output", type=Path, help="Output .xlsx path; siblings share its stem"
    )
    parser.add_argument(
        "--profile",
        type=Path,
        default=ROOT_DIR / "about_me.txt",
        help="your interests, free text",
    )
    parser.add_argument(
        "--liked",
        type=Path,
        default=ROOT_DIR / "liked.txt",
        help="arXiv ids of papers you liked",
    )
    parser.add_argument(
        "--state",
        type=Path,
        default=ROOT_DIR / "state" / "seen.json",
        help="ids already processed",
    )
    parser.add_argument(
        "--all",
        action="store_true",
        help="also include papers processed on earlier days",
    )
    parser.add_argument(
        "--max-papers",
        type=int,
        default=40,
        help="size of the reading list (default: 40)",
    )
    parser.add_argument(
        "--top-k", type=int, default=10, help="papers to read first (default: 10)"
    )
    parser.add_argument(
        "--show", type=int, choices=arxiv.VALID_SHOW_VALUES, default=2000
    )
    parser.add_argument(
        "--timeout", type=float, default=30, help="network timeout in seconds"
    )
    parser.add_argument(
        "--cache-dir", type=Path, help="cache listing pages per category and day"
    )
    parser.add_argument(
        "--abstracts",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="download abstracts (default: yes)",
    )
    group = parser.add_argument_group("highlights instead of this week's papers")
    group.add_argument(
        "--highlights",
        type=int,
        nargs="?",
        const=3,
        metavar="MONTHS",
        help="well received papers of the last MONTHS months (default: 3)",
    )
    group.add_argument(
        "--source",
        choices=("all", "citations", "upvotes"),
        default="all",
        help="Semantic Scholar citations, Hugging Face upvotes or both (default)",
    )
    group = parser.add_argument_group("local model (optional)")
    group.add_argument(
        "--local-analysis",
        action="store_true",
        help="let a local model rate the reading list",
    )
    group.add_argument(
        "--local-model", type=Path, help="GGUF file (default: pick or download one)"
    )
    group.add_argument("--local-model-dir", type=Path, default=llm.DEFAULT_MODEL_DIR)
    group.add_argument(
        "--local-context",
        type=int,
        default=4096,
        help="context size in tokens (default: 4096)",
    )
    group.add_argument(
        "--llm-url",
        help="OpenAI-compatible server instead of a GGUF, e.g. http://localhost:11434/v1",
    )
    group.add_argument("--llm-model", default="", help="model name on that server")
    group.add_argument(
        "--review",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="compare the best rated (default: yes)",
    )
    args = parser.parse_args(argv)
    if args.max_papers < 1 or args.top_k < 1:
        parser.error("--max-papers and --top-k must be at least 1")
    if args.highlights is not None and not 1 <= args.highlights <= 60:
        parser.error("--highlights takes 1 to 60 months")
    args.local_analysis = args.local_analysis or bool(args.llm_url)
    return args


def weekly_papers(
    args: argparse.Namespace,
    configs: list[tuple[str, str, list[ranking.Keyword]]],
    seen: dict[str, str],
    today: str,
) -> tuple[list[reports.Category], list[arxiv.Paper]]:
    """This week's listings without the papers processed on earlier days."""
    categories = collect(configs, args.show, args.timeout, args.cache_dir)
    listed = len(unique_papers(categories))
    # Only papers from earlier days are hidden, so a second run on the same day
    # (for example to add --local-analysis) sees the same papers again.
    if not args.all:
        for category in categories:
            category.papers = [
                p for p in category.papers if seen.get(p.id, today) >= today
            ]
    papers = unique_papers(categories)
    print(
        f"{listed} papers listed, {listed - len(papers)} seen on earlier days, {len(papers)} to rank"
    )
    return categories, papers


def highlight_papers(
    args: argparse.Namespace,
    configs: list[tuple[str, str, list[ranking.Keyword]]],
    references: list[str],
) -> tuple[list[reports.Category], list[arxiv.Paper]]:
    """``(categories, reading list)`` from citations and upvotes; liked papers left out."""
    keywords = {code: group for _, code, group in configs}
    today = _now().date()
    sources = []
    if args.source in ("all", "citations"):
        sources.append(
            highlights.fetch_s2(keywords, today, args.highlights, args.timeout, warn)
        )
    if args.source in ("all", "upvotes"):
        sources.append(highlights.fetch_hf(today, args.highlights, args.timeout, warn))
    papers, impact = highlights.merge(sources)
    if not papers:
        raise RuntimeError("No source returned any paper; see the warnings above.")
    liked = set(liked_ids(args.liked))
    papers = [p for p in papers if p.id not in liked]
    selected = highlights.select(papers, impact, keywords, references, args.max_papers)
    missing = [p for p in selected if not p.abstract]
    if missing and args.abstracts:
        add_abstracts(missing, args.timeout)
    categories = [
        reports.Category(name, code, [p for p in selected if code in p.categories])
        for name, code, _ in configs
    ]
    print(f"{len(papers)} papers found, {len(selected)} match your interests best")
    return categories, selected


def run(args: argparse.Namespace) -> None:
    configs = load_config(args.config)
    about_me = (
        args.profile.read_text(encoding="utf-8").strip()
        if args.profile.is_file()
        else ""
    )
    seen = load_seen(args.state)
    today = _now().date().isoformat()
    references = ([about_me] if about_me else []) + load_liked(args.liked, args.timeout)
    complete = False  # highlights never mark papers as processed

    if args.highlights:
        categories, selected = highlight_papers(args, configs, references)
        default_name = f"viac_highlights_{args.highlights}m_{_now():%Y_%m_%d_%H}"
    else:
        categories, papers = weekly_papers(args, configs, seen, today)
        if not papers:
            print(
                "No new papers, so no report was written. Use --all to rank the listed papers again."
            )
            return
        complete = add_abstracts(papers, args.timeout) if args.abstracts else True
        keywords = {code: group for _, code, group in configs}
        selected = ranking.rank(papers, keywords, references, args.max_papers)
        default_name = f"viac_output_{_now():%Y_%m_%d_%H}"

    output = (args.output or ROOT_DIR / "reports" / f"{default_name}.xlsx").resolve()
    output.parent.mkdir(parents=True, exist_ok=True)

    def write(assessments: list, model: str = "", overview: str = "") -> None:
        output.with_suffix(".md").write_text(
            reports.build_markdown(selected, assessments, model, args.top_k, overview),
            encoding="utf-8",
        )
        output.with_suffix(".html").write_text(
            reports.build_html_report(categories, selected, assessments, overview),
            encoding="utf-8",
        )

    # Everything that needs no model is written first, so a model failure loses nothing.
    write([])
    output.with_suffix(".prompt.md").write_text(
        reports.build_prompt(selected, about_me, args.top_k), encoding="utf-8"
    )
    reports.write_workbook(output, categories, selected)
    print(
        f"Wrote {output} and .html, .md, .prompt.md ({len(selected)} papers in the reading list)"
    )

    if args.local_analysis and selected:
        assessments, model, overview = local_analysis.analyze_papers(
            selected,
            args.local_model,
            about_me,
            args.local_context,
            args.local_model_dir,
            args.llm_url,
            args.llm_model,
            args.top_k,
            args.review,
        )
        if not any(a.score_valid for a in assessments):
            warn(
                "the model returned no usable score; the reading list keeps the ranking order"
            )
        else:
            write(assessments, model, overview)
            print("Added the model's ratings to .md and .html")

    # Remember papers only after a successful run that had their abstracts.
    if complete:
        for paper in papers:
            if paper.id:
                seen.setdefault(paper.id, today)
        save_seen(args.state, seen)


def main(argv: list[str] | None = None) -> None:
    try:
        run(parse_args(argv))
    except (
        OSError,
        ValueError,
        RuntimeError,
        ImportError,
    ) as error:  # ValueError covers bad JSON
        raise SystemExit(f"Error: {error}") from error


if __name__ == "__main__":
    main()
