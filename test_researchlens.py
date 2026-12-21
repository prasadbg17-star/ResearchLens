import tempfile
import unittest
from pathlib import Path

from docx import Document
from openpyxl import load_workbook
from reportlab.pdfgen.canvas import Canvas
import researchlens as rl


class TestResearchLens(unittest.TestCase):
    def test_probability_checks(self):
        for s in ("p=1.2", "p < 0", "p > 1", "p=-0.1", "p = 0"):
            self.assertTrue(rl.classify(s)[1], s)
        for s in ("p = .25", "p = 3e-5", "p < 0.001", "p = 1"):
            self.assertFalse(rl.classify(s)[1], s)

    def test_demo(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            paths = rl.examples(folder)
            papers = rl.extract(paths + paths, folder)
            self.assertEqual(len(papers), 2)
            self.assertEqual(papers[1]["tables"][0]["rows"][1], ["520", "0.436"])
            flags = [r["page"] for p in papers for r in p["records"] if r["flags"]]
            self.assertEqual(flags, [2])
            for p in papers:
                for pg in p["pages"]:
                    self.assertTrue((folder/pg["image"]).exists())
            papers[0]["records"][0]["text"] = "=1+2"
            papers[0]["name"] = "</script><script>alert(1)</script>"
            rl.export(papers, folder)
            self.assertNotIn(papers[0]["name"], (folder/"index.html").read_text(encoding="utf8"))
            book = load_workbook(folder/"evidence.xlsx")
            self.assertEqual(book["Evidence"]["D2"].data_type, "s")
            self.assertEqual(book["Table cells"].max_row, 9)
            doc = Document(folder/"reading-notes.docx")
            self.assertTrue(any("0.436" in p.text and "p. 2" in p.text for p in doc.paragraphs))

    def test_blank_page(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            path = folder/"blank.pdf"
            c = Canvas(str(path))
            c.showPage()
            c.save()
            paper = rl.extract([path], folder)[0]
            self.assertEqual(paper["records"], [])
            self.assertEqual(paper["pages"][0]["text"], "")


if __name__ == "__main__":
    unittest.main()
