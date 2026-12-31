# VI(weekly)AC(academy)

VIAC lists the new arXiv papers of your categories, ranks them by your keywords and interests, and can let a
local model pick what to read first.

```sh
python viac.py                             # ranking only
python viac.py --local-analysis --top-k 5  # plus a local model
```

Requirements: Python 3.12+ and `xlsxwriter`. For a local GGUF model also `llama-cpp-python` (build it with
`CMAKE_ARGS="-DGGML_METAL=on"` or `-DGGML_CUDA=on` for GPU). A model server needs no extra package.

## Highlights: the last months or years

The weekly run shows what is new. This run shows what was well received, using the same keywords and interests:

```sh
python viac.py --highlights                 # last 3 months
python viac.py --highlights 24              # last 2 years
python viac.py --highlights --local-analysis
```

| source | signal | good for |
| --- | --- | --- |
| [Semantic Scholar](https://www.semanticscholar.org/?utm_source=api) | citations per month | one or two years |
| [Hugging Face papers](https://huggingface.co/papers) | community upvotes | recent months, mainly machine learning |

`--source citations` or `--source upvotes` uses only one. Only arXiv papers are kept. The score is half relevance to
you, half reception, and `--max-papers` sets the length of the list. Papers in `liked.txt` are left out; nothing is
added to `state/seen.json`. Reports are named `viac_highlights_*`.

Without a key, Semantic Scholar shares one request pool among all users and may refuse requests. A free key in the
`S2_API_KEY` environment variable helps.

Citations and upvotes measure attention, not quality, and both favour large labs and popular topics.

## Output

Each run writes to `reports/`:

- `.md`: the reading list; with a model, grouped into Read first, Read later, Skim and Skip
- `.html`: the reading list with abstracts, then the other new titles by category
- `.xlsx`: one sheet per category, sorted by score, reading-list papers highlighted
- `.prompt.md`: paste into any chat LLM if you have no local model

Processed papers are remembered in `state/seen.json`. Runs on later days skip them; runs on the same day see them
again. `--all` includes everything.

## Configuration

`config.json` next to `viac.py` (see `config.example.json`):

```json
[{"name": "Vision", "id": "cs.CV", "keywords": ["detect", {"term": "lidar", "weight": 2}]}]
```

A keyword is a case-insensitive word prefix (`detect` matches "detection"), or an object:

| field | meaning |
| --- | --- |
| `term` | word or phrase; hyphens and punctuation are ignored |
| `weight` | importance, default 1; negative pushes papers down |
| `aliases` | other spellings, e.g. `pointcloud` |
| `exact` | whole words only, for short terms such as `gan` or `slam` |

Optional, both ignored by Git:

- `about_me.txt`: your interests in a few sentences (see `about_me_example.txt`)
- `liked.txt`: arXiv ids of papers you liked (see `liked_example.txt`)

## Ranking

Titles and abstracts are searched. A keyword counts more in the title and when few papers contain it, and repeating
it soon stops helping (BM25-style). With `about_me.txt` or `liked.txt`, TF-IDF similarity to them is added and can
bring in up to 10 papers without a keyword. The best `--max-papers` (default 40) form the reading list. A model only
sees these.

## Local model

```sh
python viac.py --local-analysis                          # picks or downloads a GGUF that fits
python viac.py --local-analysis --local-model model.gguf
python viac.py --llm-url http://localhost:11434/v1 --llm-model qwen2.5:7b   # OpenAI-compatible server
```

Automatic selection uses the Qwen or Llama GGUF files in `--local-model-dir` (default
`~/workspace/mlfield/models`); if none fits, a Qwen2.5 Instruct model (0.5-3.8 GB) is downloaded and verified.
`--llm-url` sends your profile and the abstracts to that address.

Proxies come from `HTTP_PROXY` / `HTTPS_PROXY`. Run `python viac.py --help` for all options and
`python -m pytest tests` for the tests.

The model works in two fixed steps. It first rates each paper on its own, so every abstract fits a small context.
It then compares the best rated ones (twice `--top-k`, at most 24) side by side, reorders them and writes a short
overview of their themes. The second step cannot change scores or decisions, and if its answer is unusable the rating
order is kept. `--no-review` skips it.

## Modules

| file | job |
| --- | --- |
| `viac.py` | configuration, new-paper tracking, command line |
| `arxiv.py` | listings and abstracts |
| `highlights.py` | well received papers from citations and upvotes |
| `ranking.py` | keyword and similarity scores |
| `local_analysis.py` | the model's assessment of each paper |
| `llm.py` | model selection, download, loading; server client |
| `reports.py` | all output files |
