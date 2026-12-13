"""Author numbers as superscripts, affiliations split over two lines, and the download names."""
import io
import sys
import unittest
import zipfile
from pathlib import Path

from lxml import etree

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "formatter"))
sys.path.insert(0, str(ROOT / "webapp"))
import ijarcce_format as F      # noqa: E402

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
q = lambda t: "{%s}%s" % (W, t)  # noqa: E731
TMP = ROOT / "webapp" / "data"


def run_format(src):
    TMP.mkdir(parents=True, exist_ok=True)
    out = TMP / "_author_test.docx"
    F.PDF_PROVIDER = lambda p: None
    meta = F.make_meta("15", "8", "August", "2026", paper=17, start_page=1, journal="ijarcce")
    fm, _ = F.format_paper(str(src), str(out), meta, journal="ijarcce", report_path=str(out.with_suffix(".txt")))
    data = out.read_bytes()
    out.unlink()
    out.with_suffix(".txt").unlink()
    return fm, data


def marks(data, style):
    """[(text, is_superscript)] of every paragraph of the style."""
    root = etree.fromstring(zipfile.ZipFile(io.BytesIO(data)).read("word/document.xml"))
    found = []
    for p in root.iter(q("p")):
        st = p.find(q("pPr") + "/" + q("pStyle"))
        if st is not None and st.get(q("val")) == style:
            found.append([("".join(t.text or "" for t in r.iter(q("t"))),
                           r.find(q("rPr") + "/" + q("vertAlign")) is not None) for r in p.iter(q("r"))])
    return found


def with_plain_digits(src, dst):
    """The same paper, but the student typed the numbers as normal digits (no superscript)."""
    zin = zipfile.ZipFile(src)
    root = etree.fromstring(zin.read("word/document.xml"))
    for p in list(root.iter(q("p")))[:8]:
        for va in list(p.iter(q("vertAlign"))):
            va.getparent().remove(va)
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zin.infolist():
            d = zin.read(it.filename)
            if it.filename == "word/document.xml":
                d = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            zo.writestr(it.filename, d)


class AuthorNumbers(unittest.TestCase):
    def test_plain_digits_become_superscripts(self):
        TMP.mkdir(parents=True, exist_ok=True)
        plain = TMP / "_plain_digits.docx"
        with_plain_digits(ROOT / "student_originals" / "1.docx", plain)
        try:
            _, data = run_format(plain)
        finally:
            plain.unlink()
        names = marks(data, "IEEEAuthorName")[0]
        self.assertEqual([t for t, sup in names if sup], ["1", "2", "3"])
        for aff in marks(data, "IEEEAuthorAffiliation")[:3]:
            self.assertTrue(aff[-1][1], aff)                       # the number at the end is a superscript

    def test_unicode_superscripts_become_real_superscripts(self):
        _, data = run_format(ROOT / "student_originals" / "2.docx")
        names = marks(data, "IEEEAuthorName")[0]
        self.assertEqual([t for t, sup in names if sup and t.isdigit()], ["1", "2", "3", "4", "5"])
        self.assertNotIn("⁴", "".join(t for t, _ in names))


class CertificateAffiliations(unittest.TestCase):
    def test_affiliation_split_over_two_lines_reaches_every_author(self):
        """"UG Students, Department ..." on one line and the institute with "2-5" on the next: authors 2-5 get both."""
        fm, _ = run_format(ROOT / "inbox" / "2.docx")
        authors = F.certificate_data(fm)["authors"]
        self.assertEqual(authors[0]["designation"].split(",")[0], "Assistant Professor")
        for a in authors[1:]:
            self.assertTrue(a["designation"].startswith("UG Students, Department of Computer Science"), a)
            self.assertIn("R. C. Patel Institute of Technology", a["designation"])


class NumberedAuthorsPaper(unittest.TestCase):
    """A real submission: authors numbered by the student, affiliations split over two lines, "2. Review ..."."""

    @classmethod
    def setUpClass(cls):
        TMP.mkdir(parents=True, exist_ok=True)
        out = TMP / "_numbered.docx"
        F.PDF_PROVIDER = lambda p: None
        meta = F.make_meta("13", "11", "November", "2026", paper=56, start_page=414, journal="iarjset")
        cls.fm, _ = F.format_paper(str(ROOT / "tests" / "fixtures" / "raw_numbered_authors.docx"), str(out), meta,
                                   journal="iarjset", report_path=str(out.with_suffix(".txt")))
        cls.data = out.read_bytes()
        out.unlink()
        out.with_suffix(".txt").unlink()

    def text(self, style):
        return ["".join(t for t, _ in line) for line in marks(self.data, style)]

    def test_authors_on_one_line_and_one_line_per_affiliation(self):
        self.assertEqual(self.text("IEEEAuthorName"), ["Dr Mriganka Chakraborty1, Dr Mridul Barman2"])
        affs = self.text("IEEEAuthorAffiliation")
        self.assertEqual(len(affs), 2)
        self.assertTrue(affs[0].startswith("Associate Professor, Department of Commerce, Captain Williamson"), affs[0])

    def test_numbered_section_heading_is_recognised(self):
        heads = self.text("IEEEHeading1")
        self.assertIn("II. REVIEW OF RELATED LITERATURE", [h.upper() for h in heads])

    def test_certificate_text_is_complete(self):
        for a in F.certificate_data(self.fm)["authors"]:
            self.assertIn("Captain Williamson Sangma State University", a["designation"])
            self.assertRegex(a["designation"], r"^(Associate|Assistant) Professor, Department of ")

    def test_page_estimate_matches_word(self):
        """Word counted 13 pages for this paper (nine student tables whose borders come from the 'Table Grid' style)."""
        import pagecount
        self.assertEqual(pagecount.estimate(self.data)["pages"], 13)

    def test_iarjset_header_and_pdf_name(self):
        z = zipfile.ZipFile(io.BytesIO(self.data))
        header = z.read("word/ijarcce_header.xml").decode("utf8")
        self.assertIn("8.311", header)
        self.assertIn("Arman PDF name: IARJSET131156-Assessing", z.read("docProps/core.xml").decode("utf8"))


class DownloadNames(unittest.TestCase):
    def test_word_keeps_the_students_name_and_pdf_follows_the_rule(self):
        import app
        b = {"settings": {"journal": "ijarcce", "volume": "15", "issue": "8", "mode": "with", "first_paper": "17",
                          "first_page": "1", "year": "2026", "month": "August"},
             "papers": [{"id": "a", "status": "done", "title": "Hint-Ladder Security Feedback", "name": "gokul rajendran.docx"}]}
        p = b["papers"][0]
        self.assertEqual(app.nice_name(p, ".docx"), "gokul rajendran.docx")
        self.assertEqual(app.pdf_name(b, p), "IJARCCE15817-Hint-Ladder.pdf")


if __name__ == "__main__":
    unittest.main()
