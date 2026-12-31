import datetime
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

import arxiv
import highlights
import ranking
import viac

TODAY = datetime.date(2026, 12, 31)


def s2_item(paper_id, title, citations, date="2026-01-01"):
    return {
        "externalIds": {"ArXiv": paper_id} if paper_id else {"DOI": "x"},
        "title": title,
        "abstract": None,
        "authors": [{"name": "A. Author"}],
        "citationCount": citations,
        "publicationDate": date,
        "venue": "CVPR",
    }


def hf_item(paper_id, title, upvotes):
    paper = {
        "id": paper_id,
        "title": title,
        "summary": "We study lidar.",
        "upvotes": upvotes,
        "publishedAt": "2026-11-02T00:00:00.000Z",
    }
    return {"paper": paper}


def test_months_cross_the_year():
    assert highlights.month_names(datetime.date(2027, 1, 5), 3) == [
        "2027-01",
        "2026-12",
        "2026-11",
    ]
    assert highlights.start_date(TODAY, 24) == datetime.date(2025, 1, 1)


def test_query_skips_penalties():
    keywords = [
        ranking.Keyword("point cloud", aliases=("pointcloud",)),
        ranking.Keyword("gan", exact=True),
        ranking.Keyword("survey", weight=-1),
    ]
    assert highlights.s2_query(keywords) == '"point cloud" | pointcloud* | gan'


def test_merge_scales_each_source():
    cited = highlights.parse_s2(
        {"data": [s2_item("1", "A", 120), s2_item(None, "no arXiv", 999)]}, TODAY
    )
    voted = highlights.parse_hf([hf_item("1", "A", 3), hf_item("2", "B", 300)])
    papers, impact = highlights.merge([cited, voted])
    assert [p.id for p in papers] == ["1", "2"]
    assert impact == {"1": 1.0, "2": 1.0}
    assert "citations" in papers[0].signal and "upvotes" in papers[0].signal


def test_highlight_run(tmp_path, monkeypatch):
    config = tmp_path / "config.json"
    config.write_text(
        json.dumps([{"name": "Vision", "id": "cs.CV", "keywords": ["lidar"]}])
    )
    (tmp_path / "liked.txt").write_text("2601.00003\n")

    def fake_fetch(url, timeout=30, retries=3, headers=None):
        if url.startswith(highlights.S2_URL):
            items = [
                s2_item("2601.00001", "Lidar detection", 90),
                s2_item("2601.00002", "Unrelated topic", 900),
                s2_item("2601.00003", "Lidar already liked", 900),
            ]
            return json.dumps({"data": items})
        raise RuntimeError("Hugging Face is down")

    monkeypatch.setattr(arxiv, "fetch", fake_fetch)
    monkeypatch.setattr(arxiv, "fetch_details", lambda ids, timeout: {})
    output = tmp_path / "out.xlsx"
    viac.main(
        [
            "--highlights",
            "--config",
            str(config),
            "--output",
            str(output),
            "--liked",
            str(tmp_path / "liked.txt"),
            "--profile",
            str(tmp_path / "none"),
            "--state",
            str(tmp_path / "seen.json"),
        ]
    )
    report = output.with_suffix(".md").read_text()
    assert "2601.00001" in report and "90 citations" in report
    assert "2601.00002" not in report and "2601.00003" not in report
    assert output.exists() and not (tmp_path / "seen.json").exists()


def test_no_source_available(tmp_path, monkeypatch):
    def down(*args, **kwargs):
        raise RuntimeError("offline")

    monkeypatch.setattr(arxiv, "fetch", down)
    config = tmp_path / "config.json"
    config.write_text(json.dumps([{"name": "V", "id": "cs.CV", "keywords": ["x"]}]))
    with pytest.raises(SystemExit, match="No source"):
        viac.main(["--highlights", "--config", str(config)])
