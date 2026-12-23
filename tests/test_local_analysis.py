import argparse
import contextlib
import io
import sys
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import local_analysis
import viac
from viac import Paper, parse_args


class FakeModel:
    def __init__(self):
        self.prompts = []

    def tokenize(self, content, add_bos=True):
        return content.decode("utf-8").split()

    def create_chat_completion(self, messages, **kwargs):
        prompt = messages[-1]["content"]
        self.prompts.append(prompt)
        if prompt.startswith("Write at most five concise bullets"):
            content = "Read the papers on shared themes first."
        elif prompt.startswith("Compress"):
            content = "Compressed paper notes."
        else:
            content = (
                "Paper analysis with relevance scores and reading recommendations."
            )
        return {
            "choices": [
                {
                    "message": {"content": content},
                    "finish_reason": "stop",
                }
            ]
        }


def matches(count):
    return [
        (
            Paper(
                title=f"Paper {index}",
                authors="A. Author",
                subjects="Computer Vision",
                link=f"https://arxiv.org/abs/2601.0000{index}",
                pdf="",
                id=f"2601.0000{index}",
                hits=["vision"],
                abstract=f"Abstract for paper {index}.",
            ),
            ["cs.CV"],
        )
        for index in range(count)
    ]


class LocalAnalysisTests(unittest.TestCase):
    def test_local_analysis_is_disabled_by_default(self):
        with patch.object(sys, "argv", ["viac.py"]):
            self.assertFalse(parse_args().local_analysis)

    def test_standard_outputs_remain_and_analysis_is_opt_in(self):
        with tempfile.TemporaryDirectory() as directory:
            for enabled in (False, True):
                output = Path(directory) / f"papers-{enabled}.xlsx"
                args = argparse.Namespace(
                    config=Path("config.json"),
                    output=output,
                    show=25,
                    timeout=30,
                    cache_dir=None,
                    max_papers=5,
                    abstracts=False,
                    profile=Path(directory) / "missing-profile.txt",
                    local_analysis=enabled,
                    local_model=Path("model.gguf"),
                    local_context=4096,
                )
                with (
                    patch.object(viac, "parse_args", return_value=args),
                    patch.object(viac, "load_config", return_value=[]),
                    patch.object(viac, "collect_categories", return_value=[]),
                    patch.object(
                        viac,
                        "write_workbook",
                        side_effect=lambda path, _categories: path.touch(),
                    ),
                    patch.object(
                        local_analysis,
                        "analyze_papers",
                        return_value="# local report\n",
                    ) as analyze,
                    contextlib.redirect_stdout(io.StringIO()),
                ):
                    viac.main()

                self.assertTrue(output.exists())
                self.assertTrue(output.with_suffix(".html").exists())
                self.assertTrue(output.with_suffix(".prompt.md").exists())
                self.assertEqual(output.with_suffix(".analysis.md").exists(), enabled)
                self.assertEqual(analyze.called, enabled)

    def test_report_uses_batched_papers_and_adds_synthesis(self):
        model = FakeModel()
        with patch.object(local_analysis, "_load_model", return_value=(model, "Metal")):
            report = local_analysis.analyze_papers(
                matches(5), Path("qwen.gguf"), "I study computer vision."
            )

        self.assertIn("- Inference device: Metal", report)
        self.assertIn("- Papers analyzed: 5", report)
        self.assertIn("## Cross-paper synthesis", report)
        self.assertIn("Read the papers on shared themes first.", report)
        self.assertEqual(len(model.prompts), 3)
        self.assertIn('"2601.00000"', model.prompts[0])
        self.assertIn("I study computer vision.", model.prompts[0])
        self.assertIn("2601.00004", model.prompts[1])

    def test_empty_matches_do_not_load_the_optional_model(self):
        with patch.object(local_analysis, "_load_model") as load_model:
            report = local_analysis.analyze_papers([], Path("missing.gguf"))

        self.assertIn("No papers matched", report)
        load_model.assert_not_called()

    def test_unknown_paper_ids_are_corrected_before_report(self):
        with patch.object(
            local_analysis,
            "_generate",
            side_effect=[
                "Read 2601.99999 first.",
                "Read 2601.00000 first.",
            ],
        ) as generate:
            answer = local_analysis._validated_generate(
                FakeModel(), "Synthesize the papers.", 100, {"2601.00000"}
            )

        self.assertEqual(answer, "Read 2601.00000 first.")
        self.assertEqual(generate.call_count, 2)
        self.assertIn("Unknown ids to remove: 2601.99999", generate.call_args.args[1])

    def test_persistent_unknown_synthesis_citation_is_reported_not_silenced(self):
        with (
            patch.object(
                local_analysis, "_load_model", return_value=(FakeModel(), "CPU")
            ),
            patch.object(
                local_analysis,
                "_validated_generate",
                side_effect=[
                    "Paper 2601.00000: score 4/5; Read.",
                    local_analysis.UnsupportedCitationError({"2601.99999"}),
                ],
            ),
        ):
            report = local_analysis.analyze_papers(matches(2), Path("qwen.gguf"))

        self.assertIn("Synthesis omitted", report)
        self.assertIn("2601.99999", report)
        self.assertIn("Paper 2601.00000: score 4/5; Read.", report)

    def test_model_loader_uses_metal_offload_when_available(self):
        class FakeLlama:
            def __init__(self, **options):
                self.options = options

        llama_cpp = SimpleNamespace(
            llama_supports_gpu_offload=lambda: True,
            Llama=FakeLlama,
        )
        with tempfile.TemporaryDirectory() as directory:
            model_path = Path(directory) / "model.gguf"
            model_path.touch()
            with (
                patch.object(
                    local_analysis.importlib, "import_module", return_value=llama_cpp
                ),
                patch.object(local_analysis.platform, "machine", return_value="arm64"),
                patch.object(local_analysis.sys, "platform", "darwin"),
            ):
                model, device = local_analysis._load_model(model_path, 4096)

        self.assertEqual(device, "Metal")
        self.assertEqual(model.options["n_gpu_layers"], -1)


if __name__ == "__main__":
    unittest.main()
