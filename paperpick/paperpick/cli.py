"""Command line: fetch new papers, rank them, optionally let a local LLM pick the top k."""

from __future__ import annotations

import argparse
import datetime
import json
import os
import re
import sys
import xml.etree.ElementTree as ET
from pathlib import Path

from paperpick import arxiv, assess, llm, ranking, report

CATEGORY_ID = re.compile(r"[a-z][a-z-]*(?:\.[A-Za-z-]+)?")
PAPER_ID = re.compile(r"(\d{4}\.\d{4,5}|[a-z][a-z-]*(?:\.[A-Z]{2})?/\d{7})(?:v\d+)?(?:\.pdf)?$")


def warn(message: str) -> None:
    print(f"Warning: {message}", file=sys.stderr)


def load_config(path: Path) -> dict[str, list[ranking.Keyword]]:
    """Read ``[{"id": "cs.CV", "keywords": [...]}, ...]`` as ``id -> keywords``.

    VIAC's ``config.json`` works unchanged (its ``name`` field is not needed).
    """
    entries = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(entries, list) or not entries:
        raise ValueError(f"{path.name} must contain a non-empty JSON list")
    config: dict[str, list[ranking.Keyword]] = {}
    for entry in entries:
        code = entry.get("id") if isinstance(entry, dict) else None
        if not isinstance(code, str) or not CATEGORY_ID.fullmatch(code):
            raise ValueError(f"Each config entry needs an arXiv category 'id', got {entry!r}")
        keywords = entry.get("keywords")
        if not isinstance(keywords, list):
            raise ValueError(f"keywords of {code} must be a list")
        config.setdefault(code, []).extend(ranking.Keyword.parse(k) for k in keywords)
    return config


def load_liked(path: Path, timeout: float) -> list[str]:
    """Texts of liked papers. The file has one arXiv id or URL per line; ``#`` starts a comment."""
    if not path.is_file():
        return []
    ids = []
    for line in path.read_text(encoding="utf-8").splitlines():
        entry = line.split("#", 1)[0].strip()
        if not entry:
            continue
        match = PAPER_ID.search(entry)
        if match:
            ids.append(match.group(1))
        else:
            warn(f"{path.name}: not an arXiv id: {entry!r}")
    if not ids:
        return []
    try:
        details = arxiv.fetch_details(ids, timeout)
    except (RuntimeError, ET.ParseError) as error:
        warn(f"liked papers skipped: {error}")
        return []
    return [f"{title}. {abstract}" for title, abstract in details.values()]


def load_seen(path: Path) -> dict[str, str]:
    """``id -> date first listed``; empty if the file does not exist."""
    if not path.is_file():
        return {}
    seen = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(seen, dict):
        raise ValueError(f"{path} is not a paperpick state file")
    return seen


def save_seen(path: Path, seen: dict[str, str]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(path.name + ".tmp")
    temporary.write_text(json.dumps(seen, indent=0, sort_keys=True), encoding="utf-8")
    os.replace(temporary, path)


def collect(codes: list[str], show: int, timeout: float, cache_dir: Path | None) -> list[arxiv.Paper]:
    """All listed papers once, each with the configured categories that list it."""
    found: dict[str, arxiv.Paper] = {}
    for code in codes:
        for index, paper in enumerate(arxiv.load_list(code, show, timeout, cache_dir)):
            stored = found.setdefault(paper.id or f"{code}#{index}", paper)
            if code not in stored.categories:
                stored.categories.append(code)
    return list(found.values())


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


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(prog="paperpick", description="Ranked reading list of new arXiv papers.")
    parser.add_argument("--config", type=Path, default=Path("config.json"))
    parser.add_argument("--profile", type=Path, default=Path("about_me.txt"), help="your interests, free text")
    parser.add_argument("--liked", type=Path, default=Path("liked.txt"), help="arXiv ids of papers you liked")
    parser.add_argument("--out", type=Path, default=Path("reports"), help="output directory")
    parser.add_argument("--state", type=Path, default=Path("state/seen.json"), help="ids already listed")
    parser.add_argument("--all", action="store_true", help="also include papers listed in earlier runs")
    parser.add_argument("--list-size", type=int, default=40, help="papers in the reading list (default: 40)")
    parser.add_argument("--show", type=int, choices=arxiv.VALID_SHOW_VALUES, default=2000)
    parser.add_argument("--timeout", type=float, default=30)
    parser.add_argument("--cache-dir", type=Path, help="cache listing pages for one day")
    group = parser.add_argument_group("local LLM (optional)")
    group.add_argument("--llm", action="store_true", help="let a local model rate the list and pick the top k")
    group.add_argument("--top-k", type=int, default=10)
    group.add_argument("--model", type=Path, help="GGUF file (default: pick or download one)")
    group.add_argument("--model-dir", type=Path, default=llm.DEFAULT_MODEL_DIR)
    group.add_argument("--llm-url", help="OpenAI-compatible server, e.g. http://localhost:11434/v1")
    group.add_argument("--llm-model", default="", help="model name on that server")
    group.add_argument("--context", type=int, default=4096)
    args = parser.parse_args(argv)
    if args.list_size < 1 or args.top_k < 1:
        parser.error("--list-size and --top-k must be at least 1")
    if args.llm_url:
        args.llm = True
    return args


def run(args: argparse.Namespace) -> None:
    config = load_config(args.config)
    profile = args.profile.read_text(encoding="utf-8").strip() if args.profile.is_file() else ""
    seen = load_seen(args.state)

    papers = collect(list(config), args.show, args.timeout, args.cache_dir)
    if not papers:
        raise RuntimeError("The listings contained no papers; the arXiv page layout may have changed.")
    today = datetime.datetime.now(datetime.UTC).astimezone().date().isoformat()
    listed = len(papers)
    # Only papers from earlier days are hidden, so a second run on the same day
    # (for example to add --llm) sees the same papers again.
    if not args.all:
        papers = [p for p in papers if seen.get(p.id, today) >= today]
    print(f"{listed} papers listed, {listed - len(papers)} seen on earlier days, {len(papers)} to rank")
    if not papers:
        print("No new papers, so no report was written. Use --all to rank the listed papers again.")
        return
    complete = add_abstracts(papers, args.timeout)
    references = ([profile] if profile else []) + load_liked(args.liked, args.timeout)
    selected = ranking.rank(papers, config, references, args.list_size)

    args.out.mkdir(parents=True, exist_ok=True)
    stem = args.out / f"papers_{datetime.datetime.now(datetime.UTC).astimezone():%Y_%m_%d_%H%M}"

    def write(picks: list[assess.Assessment], model_name: str = "") -> None:
        stem.with_suffix(".md").write_text(report.build_markdown(selected, picks, model_name), encoding="utf-8")
        stem.with_suffix(".html").write_text(report.build_html(selected, picks), encoding="utf-8")

    # The keyword list is written first, so a model failure never loses it.
    write([])
    stem.with_suffix(".prompt.md").write_text(report.build_prompt(selected, profile, args.top_k), encoding="utf-8")
    print(f"Wrote {stem}.md, .html and .prompt.md ({len(selected)} papers)")

    if args.llm and selected:
        model, model_name = llm.open_model(args.model, args.model_dir, args.context, args.llm_url, args.llm_model)
        picks = assess.assess(model, selected, profile, args.context, args.top_k)
        if all(p.fit is None for p in picks):
            warn("the model returned no usable score; the reading list keeps the keyword order")
        else:
            write(picks, model_name)
            print(f"Added the top {len(picks)} to {stem}.md and .html")

    # Remember papers only after a successful run that had their abstracts.
    if complete:
        for paper in papers:
            if paper.id:
                seen.setdefault(paper.id, today)
        save_seen(args.state, seen)


def main(argv: list[str] | None = None) -> None:
    try:
        run(parse_args(argv))
    except (OSError, ValueError, RuntimeError) as error:
        raise SystemExit(f"Error: {error}") from error
