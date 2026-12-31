import hashlib
import http.client
import io
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import llm
import local_analysis
import reports
from arxiv import Paper


class FakeModel:
    def __init__(self, responses=None):
        self.prompts = []
        self.responses = list(responses or [])

    def tokenize(self, content, add_bos=True):
        return content.decode("utf-8").split()

    def create_chat_completion(self, messages, **kwargs):
        prompt = messages[-1]["content"]
        self.prompts.append(prompt)
        content = (
            self.responses.pop(0)
            if self.responses
            else (
                "FIT: 8.4\n"
                "ACTION: READ\n"
                "WHY: It directly matches the research interests.\n"
                "SUMMARY: The paper proposes a method and reports benchmark results.\n"
                "APPROACH: It introduces a new perception method.\n"
                "EVIDENCE: It reports improved benchmark performance.\n"
                "LIMITATIONS: The abstract does not describe external validation."
            )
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
        Paper(
            title=f"Paper {index}",
            authors="A. Author",
            subjects="Computer Vision",
            link=f"https://arxiv.org/abs/2601.0000{index}",
            pdf=f"https://arxiv.org/pdf/2601.0000{index}",
            id=f"2601.0000{index}",
            hits=["vision", f"paper-{index}"],
            abstract=f"Abstract for paper {index}.",
            categories=["cs.CV"],
        )
        for index in range(count)
    ]


def report_of(papers, model_path, profile="", **options):
    assessments, description, overview = local_analysis.analyze_papers(
        papers, model_path, profile, **options
    )
    return reports.build_markdown(papers, assessments, description, overview=overview)


class LocalAnalysisTests(unittest.TestCase):
    def test_report_selects_and_summarizes_each_paper_individually(self):
        model = FakeModel()
        with patch.object(llm, "_load_model", return_value=(model, "Metal")):
            report = report_of(
                matches(5), Path("qwen.gguf"), "I study computer vision."
            )

        self.assertIn("`qwen.gguf` (Metal)", report)
        self.assertIn("- Papers reviewed: 5", report)
        self.assertIn("# arXiv reading list", report)
        self.assertIn("## Read first (top 10)", report)
        self.assertIn("## Skim (0)", report)
        self.assertIn("## Skip (0)", report)
        self.assertIn("## Paper-by-paper analysis", report)
        self.assertIn("**Fit:** 8.4/10 (Read;", report)
        self.assertIn(
            "**Summary:** The paper proposes a method and reports benchmark results.",
            report,
        )
        self.assertIn("**Approach:** It introduces a new perception method.", report)
        self.assertIn(
            "[2601.00000 — Paper 0](https://arxiv.org/abs/2601.00000)", report
        )
        self.assertIn("[Download paper](https://arxiv.org/pdf/2601.00000)", report)
        self.assertNotIn("### Batch", report)
        self.assertEqual(len(model.prompts), 6)  # 5 ratings, 1 review
        self.assertIn("Paper 0", model.prompts[0])
        self.assertIn("I study computer vision.", model.prompts[0])
        self.assertIn("Paper 4", model.prompts[4])

    def test_fully_analyzes_every_paper_and_shortlists_ten(self):
        model = FakeModel()
        with patch.object(llm, "_load_model", return_value=(model, "CPU")):
            report = report_of(matches(12), Path("model.gguf"))

        self.assertIn(
            "- Selection: 10 read first, 2 read later, 0 skim, 0 skip", report
        )
        self.assertEqual(report.count("**Summary:**"), 12)
        self.assertIn("## Read later (2)", report)
        self.assertEqual(len(model.prompts), 13)  # 12 ratings, 1 review

    def test_analyzes_highest_fit_skims_when_there_are_no_read_recommendations(self):
        model = FakeModel(
            responses=[
                "FIT: 6.4\nACTION: SKIM\nWHY: Partial fit.\nSUMMARY: Brief summary.",
                "FIT: 6.3\nACTION: SKIM\nWHY: Partial fit.\nSUMMARY: Brief summary.",
            ]
        )
        with patch.object(llm, "_load_model", return_value=(model, "CPU")):
            report = report_of(matches(2), Path("model.gguf"))

        self.assertIn("## Paper-by-paper analysis", report)
        self.assertEqual(report.count("**Summary:**"), 2)

    def test_report_groups_read_skim_skip_and_ranks_read_papers(self):
        model = FakeModel(
            responses=[
                "FIT: 6.4\nACTION: SKIM\nWHY: Some overlap with my interests.\nSUMMARY: It describes a segmentation method.",
                "FIT: 8.9\nACTION: READ\nWHY: Strong match for my research.\nSUMMARY: It introduces a perception model.",
                "FIT: 2.1\nACTION: SKIP\nWHY: Little connection to my work.\nSUMMARY: It studies an unrelated topic.",
            ]
        )
        with patch.object(llm, "_load_model", return_value=(model, "CPU")):
            report = report_of(matches(3), Path("model.gguf"))

        self.assertIn("- Selection: 1 read first, 0 read later, 1 skim, 1 skip", report)
        self.assertLess(
            report.index("**[2601.00001 — Paper 1]"),
            report.index("## Skim (1)"),
        )
        self.assertIn("## Skip (1)", report)
        self.assertIn("**Fit:** 6.4/10 (Skim;", report)
        self.assertIn("**Fit:** 8.9/10 (Read;", report)

    def test_empty_matches_do_not_load_the_optional_model(self):
        with patch.object(llm, "_load_model") as load_model:
            report = report_of([], Path("missing.gguf"))

        self.assertIn("None of the new papers matched", report)
        load_model.assert_not_called()

    def test_unclear_score_uses_the_cautious_skim_default(self):
        assessment = local_analysis._parse_assessment("", matches(1)[0])

        self.assertEqual(assessment.fit, 6.0)
        self.assertEqual(assessment.action, "SKIM")
        self.assertFalse(assessment.score_valid)

    def test_score_range_in_prompt_is_not_parsed_as_a_zero_score(self):
        paper = matches(1)[0]
        assessment = local_analysis._parse_assessment(
            "FIT: 0.0-10.0\nWHY: Relevant to my interests.", paper
        )

        self.assertEqual(assessment.fit, 6.0)
        self.assertEqual(assessment.action, "SKIM")
        self.assertFalse(assessment.score_valid)
        report = reports.build_markdown([assessment.paper], [assessment], "model.gguf")
        self.assertIn("No valid model fit score was returned", report)

    def test_valid_score_with_explanatory_text_is_parsed(self):
        assessment = local_analysis._parse_assessment(
            "FIT: 8.4/10 (strong direct match)\nWHY: Relevant.", matches(1)[0]
        )

        self.assertEqual(assessment.fit, 8.4)
        self.assertTrue(assessment.score_valid)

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
                patch.object(llm.importlib, "import_module", return_value=llama_cpp),
                patch.object(llm.platform, "machine", return_value="arm64"),
                patch.object(llm.sys, "platform", "darwin"),
            ):
                model, device = llm._load_model(model_path, 4096)

        self.assertEqual(device, "Metal")
        self.assertEqual(model.options["n_gpu_layers"], -1)

    def test_selects_largest_model_that_fits_accelerator(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            for name, size in [
                ("qwen-small.gguf", 1),
                ("llama-large.gguf", 3),
                ("qwen-too-large.gguf", 7),
                ("unrelated.gguf", 4),
                ("llama-00001-of-00002.gguf", 4),
            ]:
                with (root / name).open("wb") as file:
                    file.truncate(size * llm.GIB)
            with (
                patch.object(
                    llm,
                    "_available_memory",
                    return_value=16 * llm.GIB,
                ),
                patch.object(
                    llm,
                    "_cuda_free_memory",
                    return_value=6 * llm.GIB,
                ),
                patch.object(llm.sys, "platform", "linux"),
                patch.object(
                    llm.importlib,
                    "import_module",
                    return_value=SimpleNamespace(
                        llama_supports_gpu_offload=lambda: True
                    ),
                ),
            ):
                selected, device = llm._select_model(root, 4096)
            self.assertEqual(selected.name, "llama-large.gguf")
            self.assertEqual(device, "CUDA")

    def test_selects_metal_using_available_unified_memory(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            (root / "qwen.gguf").touch()
            with (
                patch.object(
                    llm,
                    "_available_memory",
                    return_value=4 * llm.GIB,
                ),
                patch.object(llm.sys, "platform", "darwin"),
                patch.object(llm.platform, "machine", return_value="arm64"),
                patch.object(
                    llm.importlib,
                    "import_module",
                    return_value=SimpleNamespace(
                        llama_supports_gpu_offload=lambda: True
                    ),
                ),
            ):
                self.assertEqual(llm._select_model(root, 4096)[1], "Metal")

    def test_auto_gpu_load_does_not_fallback_to_cpu_without_memory(self):
        def fail_load(**kwargs):
            raise RuntimeError("GPU failed")

        llama_cpp = SimpleNamespace(
            llama_supports_gpu_offload=lambda: True,
            Llama=fail_load,
        )
        with tempfile.TemporaryDirectory() as directory:
            model_path = Path(directory) / "qwen.gguf"
            model_path.touch()
            with (
                patch.object(llm.importlib, "import_module", return_value=llama_cpp),
                patch.object(llm, "_has_nvidia_gpu", return_value=True),
                patch.object(llm, "_available_memory", return_value=0),
                patch.object(llm.sys, "platform", "linux"),
                self.assertRaisesRegex(
                    RuntimeError, "not enough available system memory"
                ),
            ):
                llm._load_model(model_path, 4096, "CUDA")

    def test_selection_falls_back_to_cpu_and_rejects_insufficient_memory(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            with (root / "qwen.gguf").open("wb") as file:
                file.truncate(2 * llm.GIB)
            with (
                patch.object(
                    llm,
                    "_available_memory",
                    return_value=5 * llm.GIB,
                ) as memory,
                patch.object(
                    llm,
                    "_cuda_free_memory",
                    return_value=2 * llm.GIB,
                ),
                patch.object(llm.sys, "platform", "linux"),
                patch.object(
                    llm.importlib,
                    "import_module",
                    return_value=SimpleNamespace(
                        llama_supports_gpu_offload=lambda: True
                    ),
                ),
            ):
                self.assertEqual(llm._select_model(root, 4096)[1], "CPU")
                memory.return_value = llm.GIB
                with (
                    patch.object(llm, "_cuda_free_memory", return_value=llm.GIB),
                    self.assertRaisesRegex(
                        RuntimeError, "No local Qwen or Llama model fits"
                    ),
                ):
                    llm._select_model(root, 4096)

    def test_auto_selection_loads_selected_device(self):
        model = FakeModel()
        with (
            patch.object(
                llm,
                "_select_model",
                return_value=(Path("llama.gguf"), "CPU"),
            ) as select,
            patch.object(llm, "_load_model", return_value=(model, "CPU")) as load,
        ):
            report = report_of(matches(1), None, model_dir=Path("models"))
        select.assert_called_once_with(Path("models"), 4096)
        load.assert_called_once_with(Path("llama.gguf"), 4096, "CPU")
        self.assertIn("llama.gguf", report)

    def test_select_download_uses_largest_model_that_fits_gpu(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory) / "new-model-directory"
            with (
                patch.object(
                    llm,
                    "_available_memory",
                    return_value=16 * llm.GIB,
                ),
                patch.object(
                    llm,
                    "_cuda_free_memory",
                    return_value=4 * llm.GIB,
                ),
                patch.object(llm.sys, "platform", "linux"),
                patch.object(
                    llm.importlib,
                    "import_module",
                    return_value=SimpleNamespace(
                        llama_supports_gpu_offload=lambda: True
                    ),
                ),
                patch.object(
                    llm,
                    "_download_model",
                    return_value=root / "download.gguf",
                ) as download,
            ):
                path, device = llm._select_model(root, 4096)
            self.assertEqual(path, root / "download.gguf")
            self.assertEqual(device, "CUDA")
            self.assertEqual(
                download.call_args.args[0].filename, "qwen2.5-3b-instruct-q4_k_m.gguf"
            )
            self.assertEqual(download.call_args.args[1], root)

    def test_select_download_falls_back_to_cpu(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            with (
                patch.object(
                    llm,
                    "_available_memory",
                    return_value=6 * llm.GIB,
                ),
                patch.object(llm, "_cuda_free_memory", return_value=llm.GIB),
                patch.object(llm.sys, "platform", "linux"),
                patch.object(
                    llm.importlib,
                    "import_module",
                    return_value=SimpleNamespace(
                        llama_supports_gpu_offload=lambda: True
                    ),
                ),
                patch.object(
                    llm,
                    "_download_model",
                    return_value=root / "download.gguf",
                ) as download,
            ):
                _, device = llm._select_model(root, 4096)
            self.assertEqual(device, "CPU")
            self.assertEqual(
                download.call_args.args[0].filename, "qwen2.5-7b-instruct-q3_k_m.gguf"
            )

    def test_download_verifies_and_saves_then_reuses_model(self):
        content = b"GGUF fake model"
        downloadable = llm.DownloadableModel(
            "qwen-test.gguf",
            "https://example.test/model",
            len(content),
            hashlib.sha256(content).hexdigest(),
        )
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory) / "models"
            with patch.object(
                llm.urllib.request,
                "urlopen",
                return_value=io.BytesIO(content),
            ) as fetch:
                path = llm._download_model(downloadable, root)
            self.assertEqual(path.read_bytes(), content)
            self.assertEqual(list(root.iterdir()), [path])
            self.assertEqual(fetch.call_count, 1)
            with (
                patch.object(
                    llm,
                    "_available_memory",
                    return_value=4 * llm.GIB,
                ),
                patch.object(
                    llm.importlib,
                    "import_module",
                    return_value=SimpleNamespace(
                        llama_supports_gpu_offload=lambda: False
                    ),
                ),
                patch.object(llm, "_download_model") as download,
            ):
                self.assertEqual(llm._select_model(root, 4096), (path, "CPU"))
                download.assert_not_called()

    def test_download_failure_cleans_partial_file_and_preserves_existing_model(self):
        class InterruptedDownload(io.BytesIO):
            def read(self, size=-1):
                raise http.client.IncompleteRead(b"partial")

        content = b"GGUF fake model"
        downloadable = llm.DownloadableModel(
            "qwen-test.gguf",
            "https://example.test/model",
            len(content),
            hashlib.sha256(content).hexdigest(),
        )
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            for bad_content in (b"bad", b"x" * len(content)):
                with self.subTest(bad_content=bad_content):
                    with (
                        patch.object(
                            llm.urllib.request,
                            "urlopen",
                            return_value=io.BytesIO(bad_content),
                        ),
                        self.assertRaisesRegex(
                            RuntimeError, "failed size or SHA-256 verification"
                        ),
                    ):
                        llm._download_model(downloadable, root)
                    self.assertEqual(list(root.iterdir()), [])
            with (
                patch.object(
                    llm.urllib.request,
                    "urlopen",
                    side_effect=OSError("offline"),
                ),
                self.assertRaisesRegex(RuntimeError, "offline"),
            ):
                llm._download_model(downloadable, root)
            self.assertEqual(list(root.iterdir()), [])
            with (
                patch.object(
                    llm.urllib.request,
                    "urlopen",
                    return_value=InterruptedDownload(),
                ),
                self.assertRaisesRegex(RuntimeError, "Could not download"),
            ):
                llm._download_model(downloadable, root)
            self.assertEqual(list(root.iterdir()), [])
            existing = root / downloadable.filename
            existing.write_bytes(b"existing")
            with patch.object(llm.urllib.request, "urlopen") as fetch:
                with self.assertRaisesRegex(RuntimeError, "already exists"):
                    llm._download_model(downloadable, root)
                fetch.assert_not_called()
            self.assertEqual(existing.read_bytes(), b"existing")

    def test_truncated_assessment_retries_with_a_smaller_token_budget(self):
        class OutputLimitedModel(FakeModel):
            def __init__(self):
                super().__init__()
                self.token_limits = []

            def create_chat_completion(self, messages, **kwargs):
                self.token_limits.append(kwargs["max_tokens"])
                result = super().create_chat_completion(messages, **kwargs)
                if len(self.token_limits) == 1:
                    result["choices"][0]["finish_reason"] = "length"
                return result

        model = OutputLimitedModel()
        with patch.object(llm, "_load_model", return_value=(model, "CPU")):
            report = report_of(matches(1), Path("model.gguf"))

        self.assertEqual(model.token_limits, [341, 170])
        self.assertIn("### [2601.00000 — Paper 0]", report)
        self.assertIn("**Fit:** 8.4/10 (Read;", report)
        self.assertEqual(len(model.prompts), 2)

    def test_persistently_truncated_assessment_keeps_a_partial_report(self):
        class AlwaysLimitedModel(FakeModel):
            def __init__(self):
                super().__init__()
                self.token_limits = []

            def create_chat_completion(self, messages, **kwargs):
                self.token_limits.append(kwargs["max_tokens"])
                result = super().create_chat_completion(messages, **kwargs)
                result["choices"][0]["finish_reason"] = "length"
                return result

        model = AlwaysLimitedModel()
        with patch.object(llm, "_load_model", return_value=(model, "CPU")):
            report = report_of(matches(1), Path("model.gguf"))

        self.assertEqual(model.token_limits, [341, 170])
        self.assertIn("### [2601.00000 — Paper 0]", report)
        self.assertIn("**Note:** The model response was truncated", report)

    def test_long_single_abstract_is_shortened_to_fit_context(self):
        model = FakeModel()
        paper_matches = matches(1)
        paper_matches[0].abstract = "word " * 5000
        with patch.object(llm, "_load_model", return_value=(model, "CPU")):
            report = report_of(paper_matches, Path("model.gguf"), context_size=1024)

        self.assertIn("abstract shortened to fit model context", model.prompts[0])
        self.assertIn("- Papers reviewed: 1", report)

    def test_effective_model_context_is_used(self):
        model = FakeModel()
        model.n_ctx = lambda: 1024
        large_matches = matches(2)
        for paper in large_matches:
            paper.abstract = " ".join(["word"] * 400)
        with patch.object(llm, "_load_model", return_value=(model, "CPU")):
            report = report_of(large_matches, Path("model.gguf"), context_size=4096)
        self.assertEqual(report.count("### [2601.0000"), 2)


if __name__ == "__main__":
    unittest.main()


class MemoryEstimateTests(unittest.TestCase):
    def test_context_cache_grows_with_model_size_within_limits(self):
        def cache(model_size):
            return llm._estimated_memory(model_size, 4096) - model_size * 1.25 - llm.GIB

        self.assertEqual(cache(llm.GIB // 4), 4096 * 16 * 1024)
        self.assertEqual(cache(2 * llm.GIB), 4096 * 64 * 1024)
        self.assertEqual(cache(30 * llm.GIB), 4096 * 128 * 1024)


class ReviewTests(unittest.TestCase):
    def rate(self, *answers, **options):
        model = FakeModel(list(answers))
        with patch.object(llm, "_load_model", return_value=(model, "CPU")):
            result = local_analysis.analyze_papers(
                matches(3), Path("model.gguf"), **options
            )
        return model, result

    def test_review_reorders_within_the_decision_and_adds_themes(self):
        model, (assessments, _, overview) = self.rate(
            "FIT: 9",
            "FIT: 9",
            "FIT: 7",
            "ORDER: 3, 2, 2, 99, 1\nTHEMES: All on perception.",
        )
        # paper 2 is first in the model's order but stays a Skim, below both Read papers
        self.assertEqual(
            [a.paper.title for a in assessments], ["Paper 1", "Paper 0", "Paper 2"]
        )
        self.assertEqual([a.fit for a in assessments], [9.0, 9.0, 7.0])
        self.assertEqual(overview, "All on perception")
        self.assertEqual(len(model.prompts), 4)

    def test_unusable_review_keeps_the_rating_order(self):
        _, (assessments, _, overview) = self.rate(
            "FIT: 8", "FIT: 9", "FIT: 7", "I like all of them."
        )
        self.assertEqual(
            [a.paper.title for a in assessments], ["Paper 1", "Paper 0", "Paper 2"]
        )
        self.assertEqual(overview, "")

    def test_review_can_be_turned_off(self):
        model, _ = self.rate("FIT: 8", "FIT: 9", "FIT: 7", review=False)
        self.assertEqual(len(model.prompts), 3)
