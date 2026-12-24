# VI(weekly)AC(academy)

VIAC collects recent arXiv papers for the categories in `config.json`, highlights
titles that match configured keywords, and writes:

- an Excel workbook
- an accessible HTML reading list
- a Markdown prompt containing the matched papers
- optional AI summaries and a Markdown digest

![VIAC example](misc/example.png)

## Requirements

- macOS or another system with Python 3.14
- `$HOME/.venv314`
- `xlsxwriter`
- `pyyaml` (only when using a `.proxy.yaml` file)

Create or update the virtual environment:

```sh
python3.14 -m venv "$HOME/.venv314"
"$HOME/.venv314/bin/python" -m pip install --upgrade pip xlsxwriter pyyaml
```

You can activate it instead of using the full executable path:

```sh
source "$HOME/.venv314/bin/activate"
python viac.py
```

## Configuration

Edit `config.json` in the repository root:

```json
[
  {
    "name": "Vision",
    "id": "cs.CV",
    "keywords": ["lidar", "detect", "autonomous"]
  },
  {
    "name": "Robotics",
    "id": "cs.RO",
    "keywords": ["lidar", "locali", "semantic"]
  }
]
```

- `name`: category label and worksheet name
- `id`: arXiv category code
- `keywords`: case-insensitive title prefixes to highlight

To find a category code, open the [arXiv subject list](https://arxiv.org/list),
select a category, and copy the code from the URL. For example,
`https://arxiv.org/list/cs.CV/recent` uses `cs.CV`.

Keyword matching uses word boundaries and prefixes. `detect` matches
`detector`, `detection`, and `detecting`, but not `undetectable`. Multi-word
keywords match consecutive title words while ignoring punctuation between
words; for example, `point cloud` matches "Point Clouds".

## Run

From the repository root, run the program with the virtual environment:

```sh
"$HOME/.venv314/bin/python" viac.py
```

By default, VIAC creates timestamped files in `reports/`:

```text
reports/
  viac_output_YYYY_MM_DD_HH.xlsx
  viac_output_YYYY_MM_DD_HH.html
  viac_output_YYYY_MM_DD_HH.prompt.md
  viac_output_YYYY_MM_DD_HH.analysis.md  # only with --local-analysis
```

The workbook and companion files share the same base name. `reports/` is ignored
by Git.

### Command-line options

Override the configuration, output path, listing size, or network timeout:

```sh
"$HOME/.venv314/bin/python" viac.py \
  --config config.json \
  --output papers.xlsx \
  --show 100 \
  --max-papers 100 \
  --timeout 30
```

Valid `--show` values are `25`, `50`, `100`, `250`, `500`, `1000`, and `2000`.
The default is `2000`. By default, the prompt and abstract retrieval include all
matched papers; `--max-papers` optionally caps prompt contents, abstract
retrieval, and local analysis.

Use `--cache-dir` to cache arXiv category listing pages, or run
`"$HOME/.venv314/bin/python" viac.py --help` for the complete option list.

## Outputs

### Excel workbook

The workbook contains one worksheet per category. Title keyword matches are
highlighted, and each paper includes an arXiv abstract link and PDF link.

### HTML reading list

The HTML report can be opened directly in a browser. It is grouped by category,
labels matches in text as well as color, and includes abstract and PDF links.

### Analysis prompt

The `.prompt.md` companion contains the matched papers grouped by category.
It can be pasted into an AI chat or agent and asks the model to use the linked
sources rather than infer conclusions from titles alone. It also asks the model
to assess each paper's relevance to your interests and recommend whether to read,
skim, or skip it.

To personalize these assessments, copy `about_me_example.txt` to
`about_me.txt` in the repository root and edit it to describe your background
and research interests. VIAC includes this file in the generated prompt when it
exists. Without it, the prompt asks for a cautious general assessment.
`about_me.txt` is ignored by Git so your personal information stays local.
The arXiv API retrieves abstracts in batches of up to 200 matched papers to
reduce the number of requests.

### Optional local AI analysis

By default, VIAC does not load a model; the workbook, HTML reading list, and
copy-ready prompt work as before. To generate a local Markdown analysis as well,
install `llama-cpp-python` with support for your hardware:

```sh
# Apple Silicon (Metal)
CMAKE_ARGS="-DGGML_METAL=on" "$HOME/.venv314/bin/python" -m pip install llama-cpp-python

# NVIDIA CUDA (use this instead of the Metal command on a CUDA system)
CMAKE_ARGS="-DGGML_CUDA=on" "$HOME/.venv314/bin/python" -m pip install llama-cpp-python

# CPU only
"$HOME/.venv314/bin/python" -m pip install llama-cpp-python
```

Run:

```sh
"$HOME/.venv314/bin/python" viac.py --local-analysis
```

Use `--local-model-dir /path/to/models` to choose another directory, or
`--local-model /path/to/model.gguf` to bypass automatic selection. VIAC picks
the largest candidate file that fits the available CUDA or Apple Silicon unified
memory, otherwise system memory, with headroom for inference. Accelerators are
preferred even if a larger model would fit system memory. File size and
context memory are estimates, not guarantees of model quality or successful
loading; use an explicit model if the estimate is unsuitable. Candidates must
contain `qwen` or `llama` in their filename; automatic selection does not
include split GGUF files. If no local model fits, VIAC downloads an official
Qwen2.5 Instruct GGUF from Hugging Face into the model directory, selecting a
0.5B, 1.5B, 3B, or 7B variant based on available memory. Downloads range from
about 0.5 to 3.8 GB. The download is verified before it is saved and reused on
later runs. An explicit `--local-model` is never downloaded or replaced. Internet
access is required for the initial download; standard HTTP(S) proxy environment
variables are supported.

Use `--local-context 8192` to adjust the context size if the model and available
memory allow it. VIAC offloads model layers to CUDA or Metal when supported and
falls back to CPU if GPU offload is unavailable or model loading fails. VIAC
asks the model to assess papers one at a time, then produces a consistent report
grouped into a top-ten Read-first shortlist, Read-later, Skim, and Skip sections.
Every analyzed paper gets a 0.0–10.0 fit score, recommendation, summary,
approach, abstract evidence, limitations or uncertainty, and clickable arXiv
abstract/PDF links. The model score is adjusted by up to 0.5 points according
to the relative specificity of matched keywords in the report, helping
distinguish papers when the local model gives similar ratings. Scores map to
decisions: 8.0–10.0 Read, 6.0–7.9 Skim, and below 6.0 Skip. Local analysis
remains optional, but analyzes all matched papers by default; use
`--max-papers` to cap its work. Truncated responses are retried with shorter
output; if a response is still incomplete, the report marks it and retains the
other assessments. Invalid or missing scores are marked and use a cautious
Skim fallback rather than being treated as zero. Paper analysis runs on the
local machine; no paper content or profile is sent to a hosted AI API.

## Proxy configuration

VIAC uses environment HTTP(S) proxy variables by default. To use a repository-
specific proxy for arXiv requests, copy the example:

```sh
cp .proxy.yaml.example .proxy.yaml
```

Then edit it:

```yaml
http: http://proxy.example:3128
https: http://proxy.example:3128
ftp: http://proxy.example:3128
```

`.proxy.yaml` is ignored by Git.
