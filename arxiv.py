"""arXiv access: "recent" listings and titles/abstracts from the API."""

from __future__ import annotations

import datetime
import html
import re
import time
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from html.parser import HTMLParser
from pathlib import Path

ARXIV_ROOT = "https://arxiv.org"
ARXIV_API = "https://export.arxiv.org/api/query"
ATOM = "{http://www.w3.org/2005/Atom}"
VALID_SHOW_VALUES = (25, 50, 100, 250, 500, 1000, 2000)  # page sizes arXiv accepts
RETRY_STATUS = {429, 500, 502, 503, 504}
USER_AGENT = "viac/4.0"


@dataclass
class Paper:
    """One paper, with the scores given to it by the ranking."""

    title: str
    authors: str = ""
    subjects: str = ""
    link: str = ""  # absolute abstract URL
    pdf: str = ""  # absolute PDF URL
    id: str = ""  # arXiv id without version
    abstract: str = ""
    categories: list[str] = field(
        default_factory=list
    )  # configured categories listing it
    hits: list[str] = field(default_factory=list)  # keywords found in title or abstract
    keyword_score: float = 0.0
    similarity: float = 0.0  # cosine similarity to the profile and liked papers
    score: float = 0.0
    signal: str = ""  # citations or upvotes, for highlights


def clean_text(text: str) -> str:
    """Normalize whitespace and HTML entities."""
    return re.sub(r"\s+", " ", html.unescape(text)).strip()


def arxiv_id(url: str) -> str:
    """'https://arxiv.org/abs/2411.12345v2' -> '2411.12345' (old-style ids too)."""
    match = re.search(r"/abs/(.+?)(?:v\d+)?$", url)
    return match.group(1) if match else ""


def fetch(
    url: str,
    timeout: float = 30,
    retries: int = 3,
    headers: dict[str, str] | None = None,
) -> str:
    """GET ``url`` and return the body, retrying transient failures.

    429, 5xx, connection errors and timeouts are retried with exponential
    backoff (1 s, 2 s, ...); other HTTP errors fail at once. Proxies come from
    the HTTP(S)_PROXY environment variables.

    Raises:
        RuntimeError: On a non-retryable error or after the last attempt.
    """
    request = urllib.request.Request(
        url, headers={"User-Agent": USER_AGENT, **(headers or {})}
    )
    last_error: Exception | None = None
    for attempt in range(retries):
        try:
            with urllib.request.urlopen(request, timeout=timeout) as response:
                return response.read().decode("utf-8")
        except urllib.error.HTTPError as error:  # before OSError: it is a subclass
            if error.code not in RETRY_STATUS:
                raise RuntimeError(
                    f"{url}: HTTP {error.code} {error.reason}"
                ) from error
            last_error = error
        except OSError as error:  # URLError, timeouts, connection resets
            last_error = error
        if attempt < retries - 1:
            time.sleep(2**attempt)
    raise RuntimeError(f"Could not load {url}: {last_error}") from last_error


class ArxivListParser(HTMLParser):
    """Extract papers from an arXiv listing page.

    The page is a ``<dl>`` of ``<dt>``/``<dd>`` pairs: ``<dt>`` holds the abstract
    and PDF links, ``<dd>`` holds ``div`` blocks with title, authors and subjects.
    After ``feed()``, ``papers`` holds the entries (URLs as found in the page).
    """

    FIELDS = ("title", "authors", "subjects")

    def __init__(self) -> None:
        super().__init__(convert_charrefs=True)
        self.papers: list[Paper] = []
        self._links: dict[str, str] = {}
        self._chunks: dict[str, list[str]] = {}
        self._field: str | None = None
        self._in_dd = False

    def handle_starttag(self, tag: str, attrs) -> None:
        attrs = dict(attrs)
        if tag == "dt":
            self._links = {}
        elif tag == "dd":
            self._in_dd = True
            self._chunks = {}
        elif tag == "a" and not self._in_dd and attrs.get("href"):
            key = {"Abstract": "link", "Download PDF": "pdf"}.get(attrs.get("title"))
            if key:
                self._links[key] = attrs["href"]
        elif tag == "div" and self._in_dd:
            classes = (attrs.get("class") or "").split()
            for name in self.FIELDS:
                if f"list-{name}" in classes:
                    self._field = name
                    self._chunks[name] = []

    def handle_endtag(self, tag: str) -> None:
        if tag == "div":
            self._field = None
        elif tag == "dd":
            self._in_dd = False
            self._finish_entry()

    def handle_data(self, data: str) -> None:
        if self._field:
            self._chunks[self._field].append(data)

    def _finish_entry(self) -> None:
        """Emit one paper; entries without links in the preceding ``dt`` are dropped."""
        if not self._links:
            return
        values = {
            name: re.sub(
                rf"^{name}:\s*", "", clean_text("".join(chunks)), flags=re.IGNORECASE
            )
            for name, chunks in self._chunks.items()
        }
        self.papers.append(
            Paper(
                title=values.get("title", ""),
                authors=values.get("authors", ""),
                subjects=values.get("subjects", ""),
                link=self._links.get("link", ""),
                pdf=self._links.get("pdf", ""),
            )
        )
        self._links = {}


def load_list(
    code: str, show: int, timeout: float, cache_dir: Path | None = None
) -> list[Paper]:
    """Load the "recent" listing of one category.

    Args:
        code: arXiv category code, e.g. ``cs.CV``.
        show: Entries to request; must be one of ``VALID_SHOW_VALUES``.
        timeout: Network timeout in seconds.
        cache_dir: If given, the page is cached per category, size and day.

    Raises:
        ValueError: If ``show`` is not an accepted page size.
        RuntimeError: If the page cannot be downloaded.
    """
    if show not in VALID_SHOW_VALUES:
        raise ValueError(f"show must be one of {VALID_SHOW_VALUES}")
    url = f"{ARXIV_ROOT}/list/{code}/recent?skip=0&show={show}"

    cache_file = None
    if cache_dir:
        safe_code = re.sub(r"[^\w.-]", "_", code)
        cache_file = (
            cache_dir
            / f"{safe_code}_{show}_{datetime.datetime.now(datetime.UTC).astimezone().date()}.html"
        )
    if cache_file and cache_file.exists():
        print(f"Using cached {cache_file.name}")
        text = cache_file.read_text(encoding="utf-8")
    else:
        print(f"Opening {url}")
        text = fetch(url, timeout)
        if cache_file:
            cache_file.parent.mkdir(parents=True, exist_ok=True)
            cache_file.write_text(text, encoding="utf-8")

    parser = ArxivListParser()
    parser.feed(text)
    for paper in parser.papers:
        paper.link = urllib.parse.urljoin(ARXIV_ROOT, paper.link) if paper.link else ""
        paper.pdf = urllib.parse.urljoin(ARXIV_ROOT, paper.pdf) if paper.pdf else ""
        paper.id = arxiv_id(paper.link)
    print(f"Added {len(parser.papers)} items")
    return parser.papers


def fetch_details(
    ids: list[str], timeout: float, batch_size: int = 200, pause: float = 3.0
) -> dict[str, tuple[str, str]]:
    """Fetch ``id -> (title, abstract)`` through the arXiv API.

    arXiv asks for at most one request every 3 seconds, hence ``pause``. Ids the
    API does not return are absent.

    Raises:
        RuntimeError: If a request fails.
        ET.ParseError: If a response is not valid XML.
    """
    details: dict[str, tuple[str, str]] = {}
    for start in range(0, len(ids), batch_size):
        if start:
            time.sleep(pause)
        chunk = ids[start : start + batch_size]
        query = urllib.parse.urlencode(
            {"id_list": ",".join(chunk), "max_results": len(chunk)}
        )
        root = ET.fromstring(fetch(f"{ARXIV_API}?{query}", timeout))
        for entry in root.findall(f"{ATOM}entry"):
            paper_id = arxiv_id(entry.findtext(f"{ATOM}id", ""))
            abstract = clean_text(entry.findtext(f"{ATOM}summary", ""))
            if paper_id and abstract:
                details[paper_id] = (
                    clean_text(entry.findtext(f"{ATOM}title", "")),
                    abstract,
                )
    return details
