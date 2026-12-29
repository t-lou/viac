import json
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from paperpick import arxiv, assess, cli, llm, ranking, report
from paperpick.arxiv import Paper
from paperpick.ranking import Keyword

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
        keywords = {"cs.CV": [Keyword("lidar"), Keyword("medical", -2), Keyword("gan", exact=True)]}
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
        self.assertEqual(cloud.count(ranking.tokenize("Point-Clouds and pointclouds; cloud point")), 2)
        papers = [paper("vision radar"), paper("vision"), paper("vision"), paper("vision")]
        ranking.keyword_scores(papers, {"cs.CV": [Keyword("vision"), Keyword("radar")]})
        single = [paper("vision")]
        self.assertGreater(papers[0].keyword_score, 2 * papers[1].keyword_score)
        ranking.keyword_scores(single, {"cs.CV": [Keyword("vision")]})
        self.assertGreater(single[0].keyword_score, 0)

    def test_similarity_finds_a_paper_without_keywords(self):
        related = paper("Sparse voxel backbones", "Voxel backbones for 3D scenes.")
        unrelated = paper("Tax law", "Courts and statutes.")
        selected = ranking.rank([unrelated, related], {"cs.CV": [Keyword("lidar")]}, ["3D voxel scenes"], 5)
        self.assertEqual(selected, [related])

    def test_bad_keyword_is_rejected(self):
        for entry in (3, {"weight": 1}, {"term": "a", "wieght": 2}, {"term": "a", "weight": "2"}):
            with self.assertRaises(ValueError):
                Keyword.parse(entry)


class AssessTests(unittest.TestCase):
    def test_score_parsing(self):
        for text, expected in (
            ("8.5", 8.5),
            ("7/10", 7.0),
            ("9 (strong)", 9.0),
            ("6-8", None),
            ("11", None),
            ("6 to 8", None),
            ("", None),
        ):
            self.assertEqual(assess.parse_assessment(f"FIT: {text}", paper("t")).fit, expected, text)

    def test_top_k_by_model_score_unscored_last(self):
        model = FakeModel("FIT: 3\nWHY: no", "nonsense", "**FIT:** 9\nWHY: yes")
        picks = assess.assess(model, [paper("a"), paper("b"), paper("c")], "", 4096, 2)
        self.assertEqual([p.paper.title for p in picks], ["c", "a"])
        self.assertEqual(picks[0].why, "yes")

    def test_long_abstract_is_shortened(self):
        prompt = assess.fit_prompt(FakeModel(), paper("t", "word " * 5000), "", 1024)
        self.assertLessEqual(len(prompt.split()), 1024)

    def test_server_model_requires_name_and_http(self):
        with self.assertRaises(ValueError):
            llm.open_model(None, Path("."), 4096, "http://localhost:1/v1")
        with self.assertRaises(ValueError):
            llm.ServerModel("file:///etc", "m", 4096)

    def test_auto_selection_finds_small_model_with_default_context(self):
        model = llm.DOWNLOADABLE_MODELS[-1]
        with tempfile.TemporaryDirectory() as directory:
            model_path = Path(directory) / model.filename
            with model_path.open("wb") as output:
                output.truncate(model.size)
            llama_cpp = SimpleNamespace(llama_supports_gpu_offload=lambda: False)
            with (
                patch.object(llm, "_available_memory", return_value=2_000_000_000),
                patch.object(llm.importlib, "import_module", return_value=llama_cpp),
            ):
                selected, device = llm._select_model(Path(directory), 4096)
        self.assertEqual(selected, model_path)
        self.assertEqual(device, "CPU")


class CliTests(unittest.TestCase):
    def setUp(self):
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        (self.root / "config.json").write_text(json.dumps([{"name": "V", "id": "cs.CV", "keywords": ["lidar"]}]))
        self.argv = [
            f"--{name}={self.root / value}"
            for name, value in (
                ("config", "config.json"),
                ("out", "reports"),
                ("state", "state/seen.json"),
                ("profile", "none"),
                ("liked", "none"),
            )
        ]

    def run_cli(self, *extra, details=None):
        with (
            patch.object(arxiv, "fetch", return_value=LISTING),
            patch.object(arxiv, "fetch_details", details or (lambda ids, timeout: DETAILS)),
        ):
            cli.main(self.argv + list(extra))

    def output(self, suffix=".md"):
        files = [p for p in (self.root / "reports").iterdir() if p.name.endswith(suffix) and ".prompt" not in p.name]
        return files[0].read_text()

    def test_lists_new_papers_once(self):
        self.run_cli()
        self.assertIn("LiDAR Detection", self.output())
        self.assertNotIn("Poetry", self.output())
        state = self.root / "state" / "seen.json"
        reports = self.root / "reports"
        for report_file in reports.iterdir():
            report_file.unlink()
        self.run_cli()  # same day: the papers are ranked again
        self.assertIn("LiDAR Detection", self.output())
        for report_file in reports.iterdir():
            report_file.unlink()
        state.write_text(json.dumps(dict.fromkeys(DETAILS, "2000-01-01")))
        self.run_cli()  # seen on an earlier day: nothing to do, no empty report
        self.assertEqual(list(reports.iterdir()), [])
        self.run_cli("--all")
        self.assertIn("LiDAR Detection", self.output())

    def test_llm_picks_are_added(self):
        with patch.object(llm, "open_model", return_value=(FakeModel("FIT: 8\nWHY: good"), "fake")):
            self.run_cli("--llm")
        self.assertIn("Top 1 (rated by fake)", self.output())
        self.assertIn("Top pick, 8.0/10", self.output(".html"))

    def test_failures_do_not_mark_papers_as_seen(self):
        def broken(ids, timeout):
            raise RuntimeError("offline")

        self.run_cli(details=broken)
        self.assertIn("LiDAR Detection", self.output())
        with patch.object(llm, "open_model", side_effect=RuntimeError("no model")), self.assertRaises(SystemExit):
            self.run_cli("--llm")
        self.assertFalse((self.root / "state" / "seen.json").exists())

    def test_html_escapes_paper_text(self):
        page = report.build_html([paper("<script>x</script>", link="javascript:alert(1)")], [])
        self.assertNotIn("<script>", page)
        self.assertNotIn("javascript:", page)


if __name__ == "__main__":
    unittest.main()
