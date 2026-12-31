"""Ranking without an LLM.

Keyword score (BM25F-like), summed over the keywords of the categories of a paper::

    weight * idf * tf * (K1 + 1) / (tf + K1),   tf = TITLE_WEIGHT * title_count + abstract_count

``idf`` is computed over the papers of the current run, so a keyword that most
papers contain counts little and a rare one counts much. Repeating a word soon
stops helping (``K1``). A negative weight pushes a paper down.

Optionally a TF-IDF cosine similarity to reference texts (profile, liked papers)
is added, which finds related papers that use none of the keywords.
"""

from __future__ import annotations

import math
import re
from collections import Counter
from dataclasses import dataclass

from arxiv import Paper

K1 = 1.2
TITLE_WEIGHT = 3.0
SIMILARITY_WEIGHT = 10.0  # cosine values are small (typically below 0.4)
SIMILAR_EXTRA = 10  # papers without a keyword hit that similarity alone may add
STOPWORDS = frozenset(
    [
        "a",
        "about",
        "an",
        "and",
        "are",
        "as",
        "at",
        "based",
        "be",
        "been",
        "between",
        "both",
        "but",
        "by",
        "can",
        "do",
        "for",
        "from",
        "has",
        "have",
        "how",
        "however",
        "i",
        "in",
        "into",
        "is",
        "it",
        "its",
        "method",
        "methods",
        "model",
        "models",
        "more",
        "my",
        "new",
        "not",
        "of",
        "on",
        "or",
        "our",
        "paper",
        "propose",
        "proposed",
        "results",
        "show",
        "such",
        "than",
        "that",
        "the",
        "their",
        "these",
        "this",
        "those",
        "through",
        "to",
        "using",
        "via",
        "we",
        "which",
        "while",
        "with",
        "work",
    ]
)


def tokenize(text: str) -> list[str]:
    """Lowercase word tokens (Unicode aware, punctuation and hyphens dropped)."""
    return re.findall(r"\w+", text.casefold())


@dataclass(frozen=True)
class Keyword:
    """A word-prefix pattern with optional alternative spellings.

    Config forms: ``"lidar"`` or
    ``{"term": "point cloud", "weight": 2, "aliases": ["pointcloud"], "exact": false}``.
    """

    term: str
    weight: float = 1.0
    aliases: tuple[str, ...] = ()
    exact: bool = False  # whole words only, so "gan" does not match "gaze"

    @classmethod
    def parse(cls, entry: str | dict) -> Keyword:
        if isinstance(entry, str):
            entry = {"term": entry}
        if not isinstance(entry, dict) or not isinstance(entry.get("term"), str):
            raise ValueError(
                f"Keyword must be a string or an object with a 'term': {entry!r}"
            )
        unknown = set(entry) - {"term", "weight", "aliases", "exact"}
        aliases = entry.get("aliases", [])
        weight = entry.get("weight", 1.0)
        if unknown:
            raise ValueError(
                f"Unknown keyword fields in {entry['term']!r}: {sorted(unknown)}"
            )
        if not isinstance(aliases, list) or not all(
            isinstance(a, str) for a in aliases
        ):
            raise ValueError(f"aliases of {entry['term']!r} must be a list of strings")
        if (
            isinstance(weight, bool)
            or not isinstance(weight, (int, float))
            or not math.isfinite(weight)
        ):
            raise ValueError(f"weight of {entry['term']!r} must be a number")
        return cls(
            entry["term"],
            float(weight),
            tuple(aliases),
            bool(entry.get("exact", False)),
        )

    def count(self, words: list[str]) -> int:
        """Number of positions where the term or one of its aliases starts."""
        positions: set[int] = set()
        for spelling in (self.term, *self.aliases):
            tokens = tokenize(spelling)
            if not tokens:
                continue
            for start in range(len(words) - len(tokens) + 1):
                window = words[start : start + len(tokens)]
                if all(
                    w == t if self.exact else w.startswith(t)
                    for w, t in zip(window, tokens)
                ):
                    positions.add(start)
        return len(positions)


def keyword_scores(papers: list[Paper], keywords: dict[str, list[Keyword]]) -> None:
    """Set ``hits`` and ``keyword_score``; ``keywords`` maps category id to its keywords."""
    words = [(tokenize(p.title), tokenize(p.abstract)) for p in papers]
    unique = {k for group in keywords.values() for k in group}
    counts = {
        k: [(k.count(title), k.count(body)) for title, body in words] for k in unique
    }
    total = len(papers)
    idf = {}
    for keyword, per_paper in counts.items():
        found = sum(1 for title, body in per_paper if title or body)
        value = math.log(1 + (total - found + 0.5) / (found + 0.5))
        # A penalty must stay effective even if the unwanted term is common.
        idf[keyword] = max(value, 1.0) if keyword.weight < 0 else value

    for index, paper in enumerate(papers):
        # A cross-listed paper uses the keywords of all its categories, each term once.
        active: dict[str, Keyword] = {}
        for category in paper.categories:
            for keyword in keywords.get(category, []):
                previous = active.get(keyword.term.casefold())
                if previous is None or abs(keyword.weight) > abs(previous.weight):
                    active[keyword.term.casefold()] = keyword
        paper.hits, paper.keyword_score = [], 0.0
        for keyword in active.values():
            title, body = counts[keyword][index]
            frequency = TITLE_WEIGHT * title + body
            if frequency:
                paper.keyword_score += (
                    keyword.weight
                    * idf[keyword]
                    * frequency
                    * (K1 + 1)
                    / (frequency + K1)
                )
                if keyword.weight > 0:
                    paper.hits.append(keyword.term)


def _terms(text: str) -> list[str]:
    """Words and word pairs without stopwords, with plurals folded."""
    words = [
        w[:-1] if len(w) > 3 and w.endswith("s") and not w.endswith("ss") else w
        for w in tokenize(text)
    ]
    words = [w for w in words if w not in STOPWORDS and len(w) > 1 and not w.isdigit()]
    return words + [f"{a} {b}" for a, b in zip(words, words[1:])]


def similarity_scores(papers: list[Paper], references: list[str]) -> None:
    """Set ``similarity``: the best TF-IDF cosine between a paper and any reference text."""
    documents = [Counter(_terms(f"{p.title}. {p.title}. {p.abstract}")) for p in papers]
    queries = [Counter(_terms(text)) for text in references if text.strip()]
    for paper in papers:
        paper.similarity = 0.0
    if not queries:
        return
    frequency = Counter(term for document in documents for term in document)

    def vector(counts: Counter) -> dict[str, float]:
        weights = {
            t: (1 + math.log(n))
            * (math.log((1 + len(documents)) / (1 + frequency[t])) + 1)
            for t, n in counts.items()
        }
        norm = math.sqrt(sum(w * w for w in weights.values())) or 1.0
        return {t: w / norm for t, w in weights.items()}

    query_vectors = [vector(q) for q in queries]
    for paper, document in zip(papers, documents):
        own = vector(document)
        paper.similarity = max(
            sum(w * own.get(t, 0.0) for t, w in query.items())
            for query in query_vectors
        )


def rank(
    papers: list[Paper],
    keywords: dict[str, list[Keyword]],
    references: list[str],
    limit: int,
) -> list[Paper]:
    """Score all papers and return at most ``limit`` interesting ones, best first.

    Interesting means a positive total score and either a keyword hit or being
    among the ``SIMILAR_EXTRA`` most similar papers without one.
    """
    keyword_scores(papers, keywords)
    similarity_scores(papers, references)
    for paper in papers:
        paper.score = paper.keyword_score + SIMILARITY_WEIGHT * paper.similarity
    without_hit = sorted(
        (p for p in papers if not p.hits and p.similarity > 0),
        key=lambda p: -p.similarity,
    )
    similar = {id(p) for p in without_hit[:SIMILAR_EXTRA]}
    selected = [p for p in papers if p.score > 0 and (p.hits or id(p) in similar)]
    return sorted(selected, key=lambda p: (-p.score, p.title.casefold()))[:limit]
