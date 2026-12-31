import json
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import arxiv
import llm
import ranking
import reports
import viac
from arxiv import Paper
from ranking import Keyword

LISTING = """<dl>
<dt><a href="/abs/2601.00001" title="Abstract">a</a> <a href="/pdf/2601.00001" title="Download PDF">p</a></dt>
<dd><div class="list-title">Title: LiDAR Detection</div><div class="list-authors">Authors: A</div></dd>
<dt><a href="/abs/2601.00002" title="Abstract">a</a></dt>
<dd><div class="list-title">Title: Poetry &lt;script&gt;</div><div class="list-authors">Authors: B</div></dd>
</dl>"""
DETAILS = {
    "2601.00001": ("LiDAR Detection", "We detect objects in point clouds."),
    "2601.00002": ("Poetry", "A study of rhyme."),
}


def paper(title, abstract="", category="cs.CV", **extra):
    return Paper(title=title, abstract=abstract, categories=[category], **extra)


class FakeModel:
    def __init__(self, *answers):
        self.answers = list(answers)

    def tokenize(self, content, add_bos=True):
        return content.split()

    def create_chat_completion(self, messages, **options):
        answer = self.answers.pop(0)
        return {"choices": [{"message": {"content": answer}, "finish_reason": "stop"}]}


class RankingTests(unittest.TestCase):
    def test_title_abstract_negative_and_exact(self):
        keywords = {
            "cs.CV": [
                Keyword("lidar"),
                Keyword("medical", -2),
                Keyword("gan", exact=True),
            ]
        }
        title = paper("LiDAR mapping", "Maps.")
        body = paper("Mapping", "We use lidar.")
        negative = paper("Medical LiDAR", "Medical scans.")
        other = paper("Gaze tracking", "Eyes.")
        selected = ranking.rank([body, negative, title, other], keywords, [], 10)
        self.assertEqual(selected, [title, body])
        self.assertLess(negative.score, 0)
        self.assertEqual(other.hits, [])

    def test_phrases_aliases_and_rare_keywords(self):
        cloud = Keyword("point cloud", aliases=("pointcloud",))
        self.assertEqual(
            cloud.count(ranking.tokenize("Point-Clouds and pointclouds; cloud point")),
            2,
        )
        papers = [
            paper("vision radar"),
            paper("vision"),
            paper("vision"),
            paper("vision"),
        ]
        ranking.keyword_scores(papers, {"cs.CV": [Keyword("vision"), Keyword("radar")]})
        single = [paper("vision")]
        self.assertGreater(papers[0].keyword_score, 2 * papers[1].keyword_score)
        ranking.keyword_scores(single, {"cs.CV": [Keyword("vision")]})
        self.assertGreater(single[0].keyword_score, 0)

    def test_similarity_finds_a_paper_without_keywords(self):
        related = paper("Sparse voxel backbones", "Voxel backbones for 3D scenes.")
        unrelated = paper("Tax law", "Courts and statutes.")
        selected = ranking.rank(
            [unrelated, related], {"cs.CV": [Keyword("lidar")]}, ["3D voxel scenes"], 5
        )
        self.assertEqual(selected, [related])

    def test_bad_keyword_is_rejected(self):
        for entry in (
            3,
            {"weight": 1},
            {"term": "a", "wieght": 2},
            {"term": "a", "weight": "2"},
        ):
            with self.assertRaises(ValueError):
                Keyword.parse(entry)


class ServerTests(unittest.TestCase):
    def test_server_model_requires_name_and_http(self):
        with self.assertRaises(ValueError):
            llm.open_model(None, Path("."), 4096, "http://localhost:1/v1")
        with self.assertRaises(ValueError):
            llm.ServerModel("file:///etc", "m", 4096)


class ProgramTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        entry = {"name": "Vision", "id": "cs.CV", "keywords": ["lidar"]}
        (self.root / "config.json").write_text(
            json.dumps([entry, {**entry, "name": "Robotics", "id": "cs.RO"}])
        )
        self.argv = [
            f"--config={self.root / 'config.json'}",
            f"--output={self.root / 'reports' / 'papers.xlsx'}",
            f"--state={self.root / 'state' / 'seen.json'}",
            f"--profile={self.root / 'none'}",
            f"--liked={self.root / 'none'}",
        ]

    def run_viac(self, *extra, details=None):
        with (
            patch.object(arxiv, "fetch", return_value=LISTING),
            patch.object(
                arxiv, "fetch_details", details or (lambda ids, timeout: DETAILS)
            ),
            patch.object(reports, "write_workbook") as workbook,
        ):
            viac.main(self.argv + list(extra))
        return workbook

    def output(self, suffix=".md"):
        return (self.root / "reports" / f"papers{suffix}").read_text()

    def test_cross_listed_papers_are_ranked_once(self):
        workbook = self.run_viac()
        self.assertEqual(self.output().count("LiDAR Detection"), 1)
        self.assertNotIn("Poetry", self.output())
        categories = workbook.call_args.args[1]
        self.assertIs(categories[0].papers[0], categories[1].papers[0])
        self.assertIn("LiDAR Detection", self.output(".prompt.md"))
        self.assertIn("Poetry", self.output(".html"))  # listed under "Other new papers"

    def test_papers_are_hidden_only_on_later_days(self):
        self.run_viac()
        self.run_viac()
        self.assertIn("LiDAR Detection", self.output())
        (self.root / "state" / "seen.json").write_text(
            json.dumps(dict.fromkeys(DETAILS, "2000-01-01"))
        )
        (self.root / "reports" / "papers.md").unlink()
        self.run_viac()
        self.assertFalse((self.root / "reports" / "papers.md").exists())
        self.run_viac("--all")
        self.assertIn("LiDAR Detection", self.output())

    def test_local_analysis_adds_ratings(self):
        with patch.object(
            llm, "open_model", return_value=(FakeModel("FIT: 9\nWHY: good"), "fake")
        ):
            self.run_viac("--local-analysis")
        self.assertIn("## Read first (top 10)", self.output())
        self.assertIn("Read, 9.0/10", self.output(".html"))

    def test_failures_do_not_mark_papers_as_seen(self):
        def broken(ids, timeout):
            raise RuntimeError("offline")

        self.run_viac(details=broken)
        self.assertIn("LiDAR Detection", self.output())
        with (
            patch.object(llm, "open_model", side_effect=RuntimeError("no model")),
            self.assertRaises(SystemExit),
        ):
            self.run_viac("--local-analysis")
        self.assertFalse((self.root / "state" / "seen.json").exists())

    def test_html_escapes_paper_text(self):
        paper = Paper(title="<script>x</script>", link="javascript:alert(1)")
        page = reports.build_html_report([], [paper], [])
        self.assertNotIn("<script>", page)
        self.assertNotIn("javascript:", page)


if __name__ == "__main__":
    unittest.main()
