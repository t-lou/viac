# paperpick

A ranked reading list of new arXiv papers. No packages are needed for the basic
run (Python 3.12+).

```sh
python -m paperpick                 # keyword ranking only
python -m paperpick --llm --top-k 5 # plus a local model picks the top 5
```

Run it from the folder that holds `config.json`. Each run writes to `reports/`:

- `papers_<time>.md` and `.html`: the reading list (with `--llm`, the top-k first)
- `papers_<time>.prompt.md`: paste into any chat LLM if you have no local model

Processed papers are remembered in `state/seen.json`. Runs on later days skip them;
runs on the same day see them again. Use `--all` to include everything, or delete the
file to start over.

## Tell it what you like

- `config.json` (required): categories and keywords.
- `about_me.txt` (optional): your interests in a few sentences.
- `liked.txt` (optional): arXiv ids of papers you liked.

See `about_me.example.txt` and `liked.example.txt`. A VIAC `config.json` works
unchanged. A keyword is a word prefix (`detect` matches "detection"); it can also
be an object:

| field     | meaning                                                              |
| --------- | -------------------------------------------------------------------- |
| `term`    | word or phrase; hyphens and punctuation are ignored                   |
| `weight`  | importance, default 1; negative pushes papers down                    |
| `aliases` | other spellings, e.g. `pointcloud`                                   |
| `exact`   | whole words only (use for short terms such as `gan` or `slam`)        |

## How ranking works

1. Titles **and abstracts** of all new papers are searched.
2. A keyword counts more in the title, counts more when few papers contain it,
   and repeating it soon stops helping (BM25-style).
3. With `about_me.txt` or `liked.txt`, TF-IDF similarity to these texts is added.
   It can also bring in up to 10 papers that contain no keyword.
4. With `--llm`, the model rates the `--list-size` best papers (default 40) one by
   one; the top `--top-k` are listed first. A paper ranked below the list size in
   step 1-3 is never seen by the model.

## Local model

Either a server with an OpenAI-compatible API (no extra packages):

```sh
python -m paperpick --llm-url http://localhost:11434/v1 --llm-model qwen2.5:7b
```

or llama.cpp inside the process (`pip install llama-cpp-python`, with
`CMAKE_ARGS="-DGGML_METAL=on"` or `-DGGML_CUDA=on` for GPU):

```sh
python -m paperpick --llm                        # picks or downloads a model that fits
python -m paperpick --llm --model path/to.gguf
```

Automatic selection looks for Qwen/Llama GGUF files in `--model-dir` (default
`~/workspace/mlfield/models`). If none fits, it downloads a Qwen2.5 Instruct model
(0.5-3.8 GB) and verifies its checksum.

`--llm-url` sends your profile and the abstracts to that address, so keep it local
if they should stay on your machine.

Proxies are read from `HTTP_PROXY` / `HTTPS_PROXY`.

## Tests

```sh
python -m pytest
```
