# Summarize PubMed abstracts into an Excel table using a small local LLM

**Turn a PubMed search into an Excel table of what each paper studied and found, using a small AI model on your own computer.**

A broad search can return hundreds of abstracts, and only some will matter to you. This tool
makes a first-pass table while you do something else, on an ordinary computer with no graphics
card, so you can decide what to read.

```mermaid
flowchart LR
    A[Your PubMed search] --> B[Download abstracts]
    B --> C[Local AI model reads one at a time]
    C --> D[Flag numbers or gene names not found in the abstract]
    D --> E[Excel table]
```

## Example

One row, as written by Qwen 2.5 7B on a CPU-only home server:

| Column | Result |
|---|---|
| Paper | [Spatz et al., 2015, *J Biol Chem*](https://pubmed.ncbi.nlm.nih.gov/25953900/) |
| Species | not stated |
| Model | in vitro |
| Cell type | osteocytes |
| Pathway or treatment | mechanical unloading |
| Main finding | In vitro, mechanical unloading led to a cell-autonomous increase in the expression of SOST/sclerostin (4.7-fold) and the RANKL/OPG ratio (2.5-fold) in osteocytes, indicating that sclerostin up-regulation in response to mechanical unloading is a direct cellular response rather than a hormonal one. |
| Check | ok |

This row is useful but not perfect: the abstract also reports a separate 3.4-fold increase in
SOST, which the model left out. **Use the table to decide what to read, not as a source to cite.**

## Quick start

You need Python 3.9+ and [Ollama](https://ollama.com). There are no Python packages to install.

```bash
git clone https://github.com/sudiptabaroi/Summarize-PubMed-abstracts-into-an-Excel-table-using-a-small-local-LLM.git
cd Summarize-PubMed-abstracts-into-an-Excel-table-using-a-small-local-LLM
ollama pull qwen2.5:7b

# Try 5 papers, then check them by eye
python3 build_table.py --query-file queries/example.txt --limit 5

# Full run
python3 build_table.py --query-file queries/example.txt --limit 200
```

The result is `results/literature_table.xlsx`, with filters, PubMed links and flagged rows in
yellow.

**To use your own topic**, put a PubMed search in a text file and pass it with `--query-file`.
Add `--count-only` to see how many papers match before you start.

## Good to know

- **Speed:** about 1.5 minutes per paper on an older Core i5 with no GPU in use.
- **Interrupted runs:** use the same command to continue. Finished papers are not redone.
- **Separate searches:** give each one its own folder with `--out`.
- **Your notes:** save a copy of the Excel file first, because the tool rewrites it as it works.
- **Privacy:** only your search goes to PubMed. The reading happens on your own machine.

## Design choices

| Choice | Reason |
|---|---|
| Titles, authors, years and DOIs come from PubMed, not the model | A model can invent references |
| Each row is checked against its own abstract | Catches numbers and gene names the AI may have made up |
| The model is told to ignore background studies | In testing, it recorded a mouse model that was only mentioned as earlier work |
| One abstract at a time, in a fixed format | Fits a small model's limited context |
| Python standard library only | Runs on a basic server with nothing to install |

## Limits

- `ok` in the Check column means every number and gene name was found in the abstract. It does **not** mean
  the finding is right. A reversed direction or a missed result would not be caught.
- Accuracy has not been formally measured yet. Check a sample by hand for your own topic.
- Only abstracts are read, not full papers, and this is not a systematic review.

## What's in this repository

```
build_table.py          the tool: search, read, check, save
excel.py                writes the formatted Excel file
queries/example.txt     sample search: sclerostin and mechanical loading in bone
tests/                  automated tests: python3 tests/test_build_table.py
```

## Data and license

Records come from PubMed, courtesy of the U.S. National Library of Medicine. Abstracts may be
under copyright, so the tool does not save them. Set `NCBI_EMAIL` to identify yourself to NCBI
if you run it often. The code is under the MIT License.
