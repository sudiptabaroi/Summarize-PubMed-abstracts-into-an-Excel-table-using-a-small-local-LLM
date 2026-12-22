import sys
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import build_table as bt

XML = """<PubmedArticleSet><PubmedArticle><MedlineCitation><PMID>1</PMID><Article>
<Journal><JournalIssue><PubDate><MedlineDate>2019 Jan-Feb</MedlineDate></PubDate></JournalIssue>
<ISOAbbreviation>J Test</ISOAbbreviation></Journal>
<ArticleTitle>Role of <i>Sost</i> in bone</ArticleTitle>
<Abstract><AbstractText Label="RESULTS">Loading reduced <i>Sost</i> by 40%.</AbstractText>
<AbstractText Label="CONCLUSIONS">Bone mass increased.</AbstractText></Abstract>
<AuthorList><Author><LastName>Doe</LastName></Author></AuthorList></Article></MedlineCitation>
<PubmedData><ArticleIdList><ArticleId IdType="doi">10.1/own</ArticleId></ArticleIdList>
<ReferenceList><Reference><ArticleIdList><ArticleId IdType="doi">10.1/cited</ArticleId>
</ArticleIdList></Reference></ReferenceList></PubmedData></PubmedArticle></PubmedArticleSet>"""


def fields(finding):
    return {f: "not stated" for f in bt.LLM_FIELDS} | {"main_finding": finding}


class Parsing(unittest.TestCase):
    def test_structured_abstract_and_own_doi(self):
        r = bt.parse_articles(ET.fromstring(XML))[0]
        self.assertEqual(r["title"], "Role of Sost in bone")
        self.assertEqual(r["abstract"], "RESULTS: Loading reduced Sost by 40%. "
                                        "CONCLUSIONS: Bone mass increased.")
        self.assertEqual((r["year"], r["doi"], r["first_author"]), ("2019", "10.1/own", "Doe"))


class Checks(unittest.TestCase):
    record = {"title": "PTH and Wnt-10b",
              "abstract": "PTH raised Wnt-10b by 2.5-fold in MLO-Y4 cells (n=12)."}

    def test_supported_row_is_ok(self):
        row = fields("PTH raised Wnt10b 2.5-fold in MLO-Y4 cells.")
        self.assertEqual(bt.check_row(row, self.record), "ok")

    def test_invented_gene_and_number_are_flagged(self):
        note = bt.check_row(fields("PTH raised Wnt7b by 60%."), self.record)
        self.assertIn("Wnt7b", note)
        self.assertIn("60", note)

    def test_number_inside_another_number_is_flagged(self):
        self.assertIn("5", bt.check_row(fields("A 5 fold change."), self.record))

    def test_fold_change_with_error_margin_is_ok(self):
        record = {"title": "", "abstract": "SOST rose (3.4 ± 1.9-fold, p < 0.001)."}
        self.assertEqual(bt.check_row(fields("SOST rose 3.4-fold."), record), "ok")
        self.assertIn("6.1", bt.check_row(fields("SOST rose 6.1-fold."), record))


class Resume(unittest.TestCase):
    def test_half_written_line_is_dropped(self):
        with tempfile.TemporaryDirectory() as d:
            p = Path(d) / "rows.jsonl"
            p.write_text('{"pmid": "1"}\n{"pmid": "2", "ti', encoding="utf-8")
            self.assertEqual(list(bt.load_done(p)), ["1"])
            self.assertEqual(p.read_text(encoding="utf-8"), '{"pmid": "1"}\n')


class Excel(unittest.TestCase):
    def test_awkward_text_gives_valid_xml(self):
        row = dict.fromkeys(bt.COLUMNS, "a < b & \"c\" \x0b β") | {
            "pmid": "1", "year": "2019", "pubmed_link": "https://example.org/?a=1&b=2"}
        with tempfile.TemporaryDirectory() as d:
            path = Path(d) / "t.xlsx"
            bt.write_excel([row], path, "q AND <x>", "m")
            with zipfile.ZipFile(path) as z:
                for name in z.namelist():
                    ET.fromstring(z.read(name))


if __name__ == "__main__":
    unittest.main()
