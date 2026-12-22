#!/usr/bin/env python3
"""Build a literature table from PubMed abstracts using a local LLM (Ollama).

PubMed supplies the records; a small local model fills in a few fields per
abstract; every row is checked against its own abstract and flagged if it
mentions something the abstract does not. Python standard library only.

    python3 build_table.py --query-file queries/example.txt --limit 5
"""
import argparse
import json
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET
from datetime import date
from pathlib import Path

import excel

EUTILS = "https://eutils.ncbi.nlm.nih.gov/entrez/eutils/"
TOOL = "pubmed-local-llm-table"
MAX_ABSTRACT_CHARS = 8000  # keeps prompt + answer inside the context window
CONTEXT_TOKENS = 4096

LLM_FIELDS = ["species", "model", "cell_type", "pathway_or_treatment", "main_finding"]
# field: (Excel heading, column width)
COLUMNS = {
    "pmid": ("PMID", 11), "year": ("Year", 7), "first_author": ("First author", 14),
    "title": ("Title", 42), "journal": ("Journal", 18), "species": ("Species", 14),
    "model": ("Model", 26), "cell_type": ("Cell type", 22),
    "pathway_or_treatment": ("Pathway or treatment", 28),
    "main_finding": ("Main finding", 75), "check": ("Check", 24),
    "pubmed_link": ("PubMed link", 30), "doi": ("DOI", 24), "llm": ("Read by", 13)}
SCHEMA = {"type": "object",
          "properties": {f: {"type": "string"} for f in LLM_FIELDS},
          "required": LLM_FIELDS}

SYSTEM_PROMPT = """You extract facts from one biomedical abstract into JSON.
Use only what the title and abstract state. Never add outside knowledge.
If a field is not stated, write "not stated".

Describe only what THIS study itself examined. Abstracts often mention earlier work as
background, such as "a role was indicated by a mouse model". Ignore that when filling in
species, model and cell_type.

Fields:
- species: organism this study examined, e.g. "mouse", "human", "mouse; human".
  Patients, volunteers, participants and human cohorts mean "human".
  For a cell line with no species given, write "not stated".
- model: experimental system this study used, e.g. "conditional knockout", "cell line",
  "patient cohort"
- cell_type: main cell types this study examined
- pathway_or_treatment: main pathway, gene, drug or intervention
- main_finding: the main result in 2 to 3 sentences, in your own words. Keep the direction
  of effects (increased, decreased, no change) exactly as stated, and say so plainly if
  nothing significant was found. Do not describe the methods."""


class PipelineError(Exception):
    """A problem the user needs to fix; shown without a traceback."""


# ---------- PubMed ----------

def eutils(endpoint, params, tries=5):
    """POST to NCBI E-utilities, retrying the occasional bad or busy reply."""
    params = {"db": "pubmed", "tool": TOOL, **params}
    if os.environ.get("NCBI_EMAIL"):
        params["email"] = os.environ["NCBI_EMAIL"]
    data = urllib.parse.urlencode(params).encode()
    for attempt in range(tries):
        time.sleep(0.4 if attempt == 0 else 2 ** attempt)  # NCBI allows 3 requests/s
        try:
            with urllib.request.urlopen(EUTILS + endpoint, data=data, timeout=60) as r:
                body = r.read()
            if params["retmode"] == "json":
                return json.loads(body, strict=False)
            return ET.fromstring(body)
        except (urllib.error.URLError, OSError, ValueError, ET.ParseError) as e:
            error = e
    raise PipelineError(f"PubMed did not give a usable reply after {tries} tries: {error}")


def search(query, limit, sort="relevance"):
    result = eutils("esearch.fcgi", {"term": query, "retmax": limit, "sort": sort,
                                     "retmode": "json"}).get("esearchresult", {})
    if "count" not in result:
        raise PipelineError(f"PubMed rejected the search: {result.get('ERROR', result)}")
    missing = (result.get("errorlist") or {}).get("phrasesnotfound") or []
    if missing:
        print(f"Warning: PubMed ignored these terms: {', '.join(missing)}")
    return int(result["count"]), result.get("idlist", [])


def text_of(node):
    return " ".join("".join(node.itertext()).split()) if node is not None else ""


def parse_articles(root):
    records = []
    for art in root.iter("PubmedArticle"):
        parts = []
        for section in art.findall("MedlineCitation/Article/Abstract/AbstractText"):
            label, body = section.get("Label"), text_of(section)
            if body:
                parts.append(f"{label}: {body}" if label else body)
        date = art.find("MedlineCitation/Article/Journal/JournalIssue/PubDate")
        year = re.search(r"\d{4}", text_of(date))
        author = art.find("MedlineCitation/Article/AuthorList/Author")
        name = "" if author is None else (author.findtext("LastName")
                                          or author.findtext("CollectiveName") or "")
        doi = next((text_of(i) for i in art.findall("PubmedData/ArticleIdList/ArticleId")
                    if i.get("IdType") == "doi"), "")
        pmid = art.findtext("MedlineCitation/PMID")
        records.append({
            "pmid": pmid, "year": year.group() if year else "", "first_author": name,
            "title": text_of(art.find("MedlineCitation/Article/ArticleTitle")),
            "journal": art.findtext("MedlineCitation/Article/Journal/ISOAbbreviation") or "",
            "doi": doi, "abstract": " ".join(parts),
            "pubmed_link": f"https://pubmed.ncbi.nlm.nih.gov/{pmid}/"})
    return records


def fetch(pmids, batch=100):
    found = {}
    for i in range(0, len(pmids), batch):
        root = eutils("efetch.fcgi", {"id": ",".join(pmids[i:i + batch]), "retmode": "xml"})
        found.update((r["pmid"], r) for r in parse_articles(root))
    return [found[p] for p in pmids if p in found]


# ---------- Local model ----------

def ollama(host, path, payload=None, timeout=1800):
    data = json.dumps(payload).encode() if payload is not None else None
    req = urllib.request.Request(host.rstrip("/") + path, data=data,
                                 headers={"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return json.load(r)


def check_model(host, model):
    try:
        names = [m["name"] for m in ollama(host, "/api/tags", timeout=15)["models"]]
    except (OSError, ValueError, KeyError) as e:
        raise PipelineError(f"Cannot reach Ollama at {host} ({e}). Is it running?")
    if model not in names and f"{model}:latest" not in names:
        raise PipelineError(f"Model '{model}' is not installed. Available: "
                            f"{', '.join(names) or 'none'}. Try: ollama pull {model}")


def extract(record, host, model):
    """Ask the model for the fields. Returns a dict, or raises ValueError."""
    prompt = f"Title: {record['title']}\n\nAbstract: {record['abstract'][:MAX_ABSTRACT_CHARS]}"
    reply = ollama(host, "/api/chat", {
        "model": model, "stream": False, "format": SCHEMA, "keep_alive": "15m",
        "options": {"temperature": 0, "num_ctx": CONTEXT_TOKENS, "num_predict": 500},
        "messages": [{"role": "system", "content": SYSTEM_PROMPT},
                     {"role": "user", "content": prompt}]})
    if reply.get("done_reason") == "length":
        raise ValueError("answer was cut off")
    fields = json.loads(reply["message"]["content"])
    if not isinstance(fields, dict) or not str(fields.get("main_finding", "")).strip():
        raise ValueError("no main finding returned")
    return {f: " ".join(str(fields.get(f) or "not stated").split()) for f in LLM_FIELDS}


# ---------- Checks ----------

def squash(text):
    return re.sub(r"[^a-z0-9.]", "", text.lower())


def check_row(fields, record):
    """Flag numbers and gene-like names in the output that the source never mentions.

    This catches invented specifics. It cannot catch a reversed or misread result.
    """
    source = f"{record['title']} {record['abstract']}"
    source_numbers = set(re.findall(r"\d+(?:\.\d+)?", source))
    flat = squash(source)
    output = " ".join(fields[f] for f in LLM_FIELDS)
    unseen = []
    for token in re.findall(r"[^\W_][\w\-/.]*", output):
        token = token.strip(".-/")
        # "3.4-fold" is supported by "3.4 ± 1.9-fold", so judge it by its number
        token = re.sub(r"^(\d+(?:\.\d+)?)-(?:fold|day|week|month|year|hour)s?(?:-old)?$",
                       r"\1", token)
        is_number = re.fullmatch(r"\d+(?:\.\d+)?", token)
        is_name = (re.search(r"[A-Za-z]", token)
                   and (re.search(r"\d", token) or re.search(r"[A-Z].*[A-Z]", token)))
        if (is_number and token not in source_numbers) or \
                (is_name and squash(token) not in flat):
            if token not in unseen:
                unseen.append(token)
    notes = [f"not in abstract: {', '.join(unseen)}"] if unseen else []
    if len(record["abstract"]) > MAX_ABSTRACT_CHARS:
        notes.append("long abstract, end not read")
    return "; ".join(notes) or "ok"


# ---------- Output ----------

def load_done(path):
    """Read finished rows; a half-written last line (power cut) is dropped."""
    rows = {}
    if path.exists():
        for line in path.read_text(encoding="utf-8").splitlines():
            try:
                row = json.loads(line)
                rows[row["pmid"]] = row
            except (ValueError, KeyError, TypeError):
                continue
        path.write_text("".join(json.dumps(r, ensure_ascii=False) + "\n"
                                for r in rows.values()), encoding="utf-8")
    return rows


def write_excel(rows, path, query, model):
    def value(row, field):
        text = row.get(field, "")
        return int(text) if field in ("pmid", "year") and str(text).isdigit() else text

    headings = [heading for heading, _ in COLUMNS.values()]
    papers = excel.sheet(headings, [[value(r, f) for f in COLUMNS] for r in rows],
                         [width for _, width in COLUMNS.values()],
                         flag_column="Check", link_column="PubMed link")
    about = excel.sheet(["Item", "Detail"], [
        ["PubMed search", query], ["Updated", date.today().isoformat()],
        ["Papers", len(rows)], ["Model", model],
        ["Check column", "'ok' means every number and gene name was found in the abstract. It does not "
                         "mean the finding is right. Yellow cells need a look."],
        ["Use", "For deciding what to read. Check the paper before citing it."]],
        [18, 100], table=False)
    excel.write_workbook(path, [("Papers", papers), ("About", about)])


def read_query(args):
    if args.query:
        return args.query
    path = Path(args.query_file)
    if not path.exists():
        raise PipelineError(f"Query file not found: {path}")
    lines = [l.strip() for l in path.read_text(encoding="utf-8").splitlines()]
    query = " ".join(l for l in lines if l and not l.startswith("#"))
    if not query:
        raise PipelineError(f"Query file is empty: {path}")
    return query


def run(args):
    query = read_query(args)
    count, pmids = search(query, args.limit, args.sort)
    print(f"PubMed matches: {count}. Using the first {len(pmids)} by {args.sort}.")
    if args.count_only or not pmids:
        return
    check_model(args.ollama_host, args.model)

    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    table = out / "literature_table.xlsx"
    done = load_done(out / "rows.jsonl")
    if done:
        print(f"Already in {out}/: {len(done)} papers. These will not be redone.")
    records = fetch([p for p in pmids if p not in done])
    todo = [r for r in records if r["abstract"]]
    if len(records) > len(todo):
        print(f"Skipping {len(records) - len(todo)} with no abstract.")

    start, failed = time.time(), []
    for n, record in enumerate(todo, 1):
        error = None
        for _ in range(2):
            try:
                fields = extract(record, args.ollama_host, args.model)
                break
            except (ValueError, KeyError) as e:
                error = e
            except OSError as e:
                raise PipelineError(f"Lost contact with Ollama ({e}). Finished papers are "
                                    "saved; run the same command to continue.")
        else:
            failed.append(record["pmid"])
            print(f"[{n}/{len(todo)}] {record['pmid']} FAILED: {error}", flush=True)
            continue
        row = {k: v for k, v in record.items() if k != "abstract"}
        row.update(fields, check=check_row(fields, record), llm=args.model)
        done[row["pmid"]] = row
        with open(out / "rows.jsonl", "a", encoding="utf-8") as f:
            f.write(json.dumps(row, ensure_ascii=False) + "\n")
        write_excel(list(done.values()), table, query, args.model)
        left = (time.time() - start) / n * (len(todo) - n) / 60
        print(f"[{n}/{len(todo)}] {row['pmid']} {row['check']} | about {left:.0f} min left",
              flush=True)

    if done:
        write_excel(list(done.values()), table, query, args.model)
    flagged = sum(r["check"] != "ok" for r in done.values())
    print(f"\nDone: {len(done)} papers in {table}, "
          f"{flagged} flagged for checking, {len(failed)} failed.")
    if failed:
        print("Run the same command again to retry the failed ones.")


def main():
    p = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    source = p.add_mutually_exclusive_group(required=True)
    source.add_argument("--query", help="PubMed search, in quotes")
    source.add_argument("--query-file", help="text file holding the search")
    p.add_argument("--limit", type=int, default=5, help="maximum papers (default 5)")
    p.add_argument("--sort", choices=["relevance", "pub_date"], default="relevance")
    p.add_argument("--model", default="qwen2.5:7b", help="Ollama model (default qwen2.5:7b)")
    p.add_argument("--out", default="results", help="output folder (default results)")
    p.add_argument("--ollama-host", default="http://127.0.0.1:11434")
    p.add_argument("--count-only", action="store_true", help="show match count and stop")
    args = p.parse_args()
    sys.stdout.reconfigure(line_buffering=True)  # so a log file updates straight away
    if not 1 <= args.limit <= 5000:
        p.error("--limit must be between 1 and 5000")
    try:
        run(args)
    except PipelineError as e:
        sys.exit(f"Error: {e}")
    except KeyboardInterrupt:
        sys.exit("\nStopped. Finished papers are saved; run the same command to continue.")


if __name__ == "__main__":
    main()
