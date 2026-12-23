import argparse
import contextlib
import hashlib
import http.client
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
    def __init__(self, responses=None):
        self.prompts = []
        self.responses = list(responses or [])

    def tokenize(self, content, add_bos=True):
        return content.decode("utf-8").split()

    def create_chat_completion(self, messages, **kwargs):
        prompt = messages[-1]["content"]
        self.prompts.append(prompt)
        content = self.responses.pop(0) if self.responses else (
            "FIT: 4\n"
            "ACTION: READ\n"
            "WHY: It directly matches the research interests.\n"
            "SUMMARY: The paper proposes a method and reports benchmark results."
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
                    local_model_dir=Path(directory),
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

    def test_report_selects_and_summarizes_each_paper_individually(self):
        model = FakeModel()
        with patch.object(local_analysis, "_load_model", return_value=(model, "Metal")):
            report = local_analysis.analyze_papers(
                matches(5), Path("qwen.gguf"), "I study computer vision."
            )

        self.assertIn("`qwen.gguf` (Metal)", report)
        self.assertIn("- Papers reviewed: 5", report)
        self.assertIn("# arXiv reading selection", report)
        self.assertIn("## Read first (top 10)", report)
        self.assertIn("## Skim (0)", report)
        self.assertIn("## Skip (0)", report)
        self.assertIn("## Short analysis of selected papers", report)
        self.assertIn("**Fit:** 4/5", report)
        self.assertIn("**Summary:** The paper proposes a method and reports benchmark results.", report)
        self.assertNotIn("### Batch", report)
        self.assertEqual(len(model.prompts), 5)
        self.assertIn("Paper 0", model.prompts[0])
        self.assertIn("I study computer vision.", model.prompts[0])
        self.assertIn("Paper 4", model.prompts[4])

    def test_only_shortlists_ten_papers_for_full_analysis(self):
        model = FakeModel()
        with patch.object(local_analysis, "_load_model", return_value=(model, "CPU")):
            report = local_analysis.analyze_papers(matches(12), Path("model.gguf"))

        self.assertIn("- Selection: 10 read first, 2 read later, 0 skim, 0 skip", report)
        self.assertEqual(report.count("**Summary:**"), 10)
        self.assertIn("## Read later (2)", report)
        self.assertEqual(len(model.prompts), 12)

    def test_analyzes_highest_fit_skims_when_there_are_no_read_recommendations(self):
        model = FakeModel(
            responses=[
                "FIT: 3\nACTION: SKIM\nWHY: Partial fit.\nSUMMARY: Brief summary.",
                "FIT: 3\nACTION: SKIM\nWHY: Partial fit.\nSUMMARY: Brief summary.",
            ]
        )
        with patch.object(local_analysis, "_load_model", return_value=(model, "CPU")):
            report = local_analysis.analyze_papers(matches(2), Path("model.gguf"))

        self.assertIn("## Short analysis of highest-fit Skim papers", report)
        self.assertEqual(report.count("**Summary:**"), 2)

    def test_report_groups_read_skim_skip_and_ranks_read_papers(self):
        model = FakeModel(
            responses=[
                "FIT: 3\nACTION: READ\nWHY: Some overlap with my interests.\nSUMMARY: It describes a segmentation method.",
                "FIT: 5\nACTION: READ\nWHY: Strong match for my research.\nSUMMARY: It introduces a perception model.",
                "FIT: 1\nACTION: SKIP\nWHY: Little connection to my work.\nSUMMARY: It studies an unrelated topic.",
            ]
        )
        with patch.object(local_analysis, "_load_model", return_value=(model, "CPU")):
            report = local_analysis.analyze_papers(matches(3), Path("model.gguf"))

        self.assertIn("- Selection: 1 read first, 0 read later, 1 skim, 1 skip", report)
        self.assertLess(
            report.index("**2601.00001 — Paper 1**"),
            report.index("## Skim (1)"),
        )
        self.assertIn("## Skip (1)", report)
        self.assertNotIn(
            "**Fit:** 3/5",
            report.split("## Short analysis", 1)[1].split("## ", 1)[0],
        )

    def test_empty_matches_do_not_load_the_optional_model(self):
        with patch.object(local_analysis, "_load_model") as load_model:
            report = local_analysis.analyze_papers([], Path("missing.gguf"))

        self.assertIn("No papers matched", report)
        load_model.assert_not_called()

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
                    file.truncate(size * local_analysis.GIB)
            with (
                patch.object(
                    local_analysis,
                    "_available_memory",
                    return_value=16 * local_analysis.GIB,
                ),
                patch.object(
                    local_analysis,
                    "_cuda_free_memory",
                    return_value=6 * local_analysis.GIB,
                ),
                patch.object(local_analysis.sys, "platform", "linux"),
                patch.object(
                    local_analysis.importlib,
                    "import_module",
                    return_value=SimpleNamespace(
                        llama_supports_gpu_offload=lambda: True
                    ),
                ),
            ):
                selected, device = local_analysis._select_model(root, 4096)
            self.assertEqual(selected.name, "llama-large.gguf")
            self.assertEqual(device, "CUDA")

    def test_selects_metal_using_available_unified_memory(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            (root / "qwen.gguf").touch()
            with (
                patch.object(
                    local_analysis,
                    "_available_memory",
                    return_value=4 * local_analysis.GIB,
                ),
                patch.object(local_analysis.sys, "platform", "darwin"),
                patch.object(local_analysis.platform, "machine", return_value="arm64"),
                patch.object(
                    local_analysis.importlib,
                    "import_module",
                    return_value=SimpleNamespace(
                        llama_supports_gpu_offload=lambda: True
                    ),
                ),
            ):
                self.assertEqual(local_analysis._select_model(root, 4096)[1], "Metal")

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
                patch.object(
                    local_analysis.importlib, "import_module", return_value=llama_cpp
                ),
                patch.object(local_analysis, "_has_nvidia_gpu", return_value=True),
                patch.object(local_analysis, "_available_memory", return_value=0),
                patch.object(local_analysis.sys, "platform", "linux"),
                self.assertRaisesRegex(
                    RuntimeError, "not enough available system memory"
                ),
            ):
                local_analysis._load_model(model_path, 4096, "CUDA")

    def test_selection_falls_back_to_cpu_and_rejects_insufficient_memory(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            with (root / "qwen.gguf").open("wb") as file:
                file.truncate(2 * local_analysis.GIB)
            with (
                patch.object(
                    local_analysis,
                    "_available_memory",
                    return_value=5 * local_analysis.GIB,
                ) as memory,
                patch.object(
                    local_analysis,
                    "_cuda_free_memory",
                    return_value=2 * local_analysis.GIB,
                ),
                patch.object(local_analysis.sys, "platform", "linux"),
                patch.object(
                    local_analysis.importlib,
                    "import_module",
                    return_value=SimpleNamespace(
                        llama_supports_gpu_offload=lambda: True
                    ),
                ),
            ):
                self.assertEqual(local_analysis._select_model(root, 4096)[1], "CPU")
                memory.return_value = 2 * local_analysis.GIB
                with self.assertRaisesRegex(
                    RuntimeError, "No local Qwen or Llama model fits"
                ):
                    local_analysis._select_model(root, 4096)

    def test_auto_selection_loads_selected_device(self):
        model = FakeModel()
        with (
            patch.object(
                local_analysis,
                "_select_model",
                return_value=(Path("llama.gguf"), "CPU"),
            ) as select,
            patch.object(
                local_analysis, "_load_model", return_value=(model, "CPU")
            ) as load,
        ):
            report = local_analysis.analyze_papers(
                matches(1), None, model_dir=Path("models")
            )
        select.assert_called_once_with(Path("models"), 4096)
        load.assert_called_once_with(Path("llama.gguf"), 4096, "CPU")
        self.assertIn("llama.gguf", report)

    def test_select_download_uses_largest_model_that_fits_gpu(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory) / "new-model-directory"
            with (
                patch.object(
                    local_analysis,
                    "_available_memory",
                    return_value=16 * local_analysis.GIB,
                ),
                patch.object(
                    local_analysis,
                    "_cuda_free_memory",
                    return_value=4 * local_analysis.GIB,
                ),
                patch.object(local_analysis.sys, "platform", "linux"),
                patch.object(
                    local_analysis.importlib,
                    "import_module",
                    return_value=SimpleNamespace(
                        llama_supports_gpu_offload=lambda: True
                    ),
                ),
                patch.object(
                    local_analysis,
                    "_download_model",
                    return_value=root / "download.gguf",
                ) as download,
            ):
                path, device = local_analysis._select_model(root, 4096)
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
                    local_analysis,
                    "_available_memory",
                    return_value=6 * local_analysis.GIB,
                ),
                patch.object(
                    local_analysis, "_cuda_free_memory", return_value=local_analysis.GIB
                ),
                patch.object(local_analysis.sys, "platform", "linux"),
                patch.object(
                    local_analysis.importlib,
                    "import_module",
                    return_value=SimpleNamespace(
                        llama_supports_gpu_offload=lambda: True
                    ),
                ),
                patch.object(
                    local_analysis,
                    "_download_model",
                    return_value=root / "download.gguf",
                ) as download,
            ):
                _, device = local_analysis._select_model(root, 4096)
            self.assertEqual(device, "CPU")
            self.assertEqual(
                download.call_args.args[0].filename, "qwen2.5-7b-instruct-q3_k_m.gguf"
            )

    def test_download_verifies_and_saves_then_reuses_model(self):
        content = b"GGUF fake model"
        downloadable = local_analysis.DownloadableModel(
            "qwen-test.gguf",
            "https://example.test/model",
            len(content),
            hashlib.sha256(content).hexdigest(),
        )
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory) / "models"
            with patch.object(
                local_analysis.urllib.request,
                "urlopen",
                return_value=io.BytesIO(content),
            ) as fetch:
                path = local_analysis._download_model(downloadable, root)
            self.assertEqual(path.read_bytes(), content)
            self.assertEqual(list(root.iterdir()), [path])
            self.assertEqual(fetch.call_count, 1)
            with (
                patch.object(
                    local_analysis,
                    "_available_memory",
                    return_value=4 * local_analysis.GIB,
                ),
                patch.object(
                    local_analysis.importlib,
                    "import_module",
                    return_value=SimpleNamespace(
                        llama_supports_gpu_offload=lambda: False
                    ),
                ),
                patch.object(local_analysis, "_download_model") as download,
            ):
                self.assertEqual(
                    local_analysis._select_model(root, 4096), (path, "CPU")
                )
                download.assert_not_called()

    def test_download_failure_cleans_partial_file_and_preserves_existing_model(self):
        class InterruptedDownload(io.BytesIO):
            def read(self, size=-1):
                raise http.client.IncompleteRead(b"partial")

        content = b"GGUF fake model"
        downloadable = local_analysis.DownloadableModel(
            "qwen-test.gguf",
            "https://example.test/model",
            len(content),
            hashlib.sha256(content).hexdigest(),
        )
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            for bad_content in (b"bad", b"x" * len(content)):
                with self.subTest(bad_content=bad_content):
                    with patch.object(
                        local_analysis.urllib.request,
                        "urlopen",
                        return_value=io.BytesIO(bad_content),
                    ), self.assertRaisesRegex(
                        RuntimeError, "failed size or SHA-256 verification"
                    ):
                        local_analysis._download_model(downloadable, root)
                    self.assertEqual(list(root.iterdir()), [])
            with patch.object(
                local_analysis.urllib.request, "urlopen", side_effect=OSError("offline")
            ), self.assertRaisesRegex(RuntimeError, "offline"):
                local_analysis._download_model(downloadable, root)
            self.assertEqual(list(root.iterdir()), [])
            with patch.object(
                local_analysis.urllib.request,
                "urlopen",
                return_value=InterruptedDownload(),
            ), self.assertRaisesRegex(RuntimeError, "Could not download"):
                local_analysis._download_model(downloadable, root)
            self.assertEqual(list(root.iterdir()), [])
            existing = root / downloadable.filename
            existing.write_bytes(b"existing")
            with patch.object(local_analysis.urllib.request, "urlopen") as fetch:
                with self.assertRaisesRegex(RuntimeError, "already exists"):
                    local_analysis._download_model(downloadable, root)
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
        with patch.object(local_analysis, "_load_model", return_value=(model, "CPU")):
            report = local_analysis.analyze_papers(matches(1), Path("model.gguf"))

        self.assertEqual(model.token_limits, [128, 64])
        self.assertIn("### 2601.00000 — Paper 0", report)
        self.assertIn("**Fit:** 4/5", report)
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
        with patch.object(local_analysis, "_load_model", return_value=(model, "CPU")):
            report = local_analysis.analyze_papers(matches(1), Path("model.gguf"))

        self.assertEqual(model.token_limits, [128, 64])
        self.assertIn("### 2601.00000 — Paper 0", report)
        self.assertIn("**Note:** The model response was truncated", report)

    def test_long_single_abstract_is_shortened_to_fit_context(self):
        model = FakeModel()
        paper_matches = matches(1)
        paper_matches[0][0].abstract = "word " * 5000
        with patch.object(local_analysis, "_load_model", return_value=(model, "CPU")):
            report = local_analysis.analyze_papers(
                paper_matches, Path("model.gguf"), context_size=1024
            )

        self.assertIn("abstract shortened to fit model context", model.prompts[0])
        self.assertIn("- Papers reviewed: 1", report)

    def test_effective_model_context_is_used(self):
        model = FakeModel()
        model.n_ctx = lambda: 1024
        large_matches = matches(2)
        for paper, _ in large_matches:
            paper.abstract = " ".join(["word"] * 400)
        with patch.object(local_analysis, "_load_model", return_value=(model, "CPU")):
            report = local_analysis.analyze_papers(
                large_matches, Path("model.gguf"), context_size=4096
            )
        self.assertEqual(report.count("### 2601.0000"), 2)


if __name__ == "__main__":
    unittest.main()
