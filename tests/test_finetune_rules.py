"""Rules learned from comparing the formatter's output with the father's hand-finished papers (the 'Fine tune' folder)."""
import io
import sys
import unittest
import zipfile
from pathlib import Path

from lxml import etree

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "formatter"))
import ijarcce_format as F      # noqa: E402

FT = ROOT / "Fine tune"
TMP = ROOT / "webapp" / "data"


def run_format(src, journal="ijarcce", paper=17):
    TMP.mkdir(parents=True, exist_ok=True)
    out = TMP / "_ft_test.docx"
    F.PDF_PROVIDER = lambda p: None
    meta = F.make_meta("15", "11", "November", "2026", paper=paper, start_page=1, journal=journal)
    fm, _ = F.format_paper(str(src), str(out), meta, journal=journal, report_path=str(out.with_suffix(".txt")))
    data = out.read_bytes()
    out.unlink()
    out.with_suffix(".txt").unlink()
    return fm, data


def styled(data):
    root = etree.fromstring(zipfile.ZipFile(io.BytesIO(data)).read("word/document.xml"))
    ns = {"w": F.W}
    rows = []
    for p in root.iter(F.w("p")):
        st = p.find("w:pPr/w:pStyle", ns)
        rows.append((st.get(F.w("val")) if st is not None else "", "".join(t.text or "" for t in p.iter(F.w("t"))).strip()))
    return rows


class AlgorithmListing(unittest.TestCase):
    def test_steps_are_left_aligned_lines_not_headings(self):
        src = ROOT / "student_originals" / "1.docx"
        z = zipfile.ZipFile(src)
        doc = etree.fromstring(z.read("word/document.xml"))
        body = doc.find(F.w("body"))

        def para(text, bold=False, lines=()):
            p = etree.Element(F.w("p"))
            r = etree.SubElement(p, F.w("r"))
            if bold:
                etree.SubElement(etree.SubElement(r, F.w("rPr")), F.w("b"))
            etree.SubElement(r, F.w("t")).text = text
            for t2 in lines:
                etree.SubElement(etree.SubElement(p, F.w("r")), F.w("br"))
                etree.SubElement(etree.SubElement(p, F.w("r")), F.w("t")).text = t2
            return p

        ps = [p for p in body.findall(F.w("p")) if "".join(t.text or "" for t in p.iter(F.w("t"))).strip()]
        anchor = ps[len(ps) // 2]
        new = [para("The following listing shows the procedure."), para("Algorithm 1. Evidence processing", bold=True),
               para("Input: evidence image e"), para("1 (rec, A) ← Evidence(e) // step"),
               para("2 if A = ACCEPT then", lines=["3 blk ← Append(rec)", "4 else", "5 queue rec"]),
               para("After the listing, normal text continues here and stays a body paragraph.")]
        for el in reversed(new):
            anchor.addnext(el)
        parts = {n: z.read(n) for n in z.namelist()}
        parts["word/document.xml"] = etree.tostring(doc, xml_declaration=True, encoding="UTF-8", standalone=True)
        tmp = TMP / "_algo_test.docx"
        TMP.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zo:
            for n, d in parts.items():
                zo.writestr(n, d)
        try:
            fm, data = run_format(tmp)
        finally:
            tmp.unlink()
        roles = [(b.role, F.ptext(b.el).strip()) for b in fm.blocks]
        self.assertIn(("plainhead", "Algorithm 1. Evidence processing"), roles)
        steps = [t for r, t in roles if r == "algo"]
        self.assertEqual(len(steps), 6, steps)                       # Input + five numbered steps, each its own line
        self.assertEqual(next(r for r, t in roles if t.startswith("After the listing")), "body")
        self.assertFalse(any(r in ("h1", "h2", "h3") and "←" in t for r, t in roles))


@unittest.skipUnless(FT.exists(), "the 'Fine tune' folder is not here")
class FatherFinals(unittest.TestCase):
    def test_title_on_two_lines_is_one_title_and_authors_are_numbered(self):
        src = FT / "Set 71 Miss Lucky" / "Set 71 Miss Lucky Original.docx"
        _, data = run_format(src, journal="iarjset", paper=71)
        rows = styled(data)
        titles = [t for s, t in rows if s == "IEEETitle"]
        self.assertEqual(len(titles), 1)
        self.assertIn("Lightweight Encryption", titles[0])
        authors = [t for s, t in rows if s == "IEEEAuthorName"]
        self.assertEqual(authors[0], "Ashwini Tekale1, Vaishnavi Kshirsagar2, Shweta Mane3")

    def test_bulleted_lines_in_a_heading_style_stay_a_list(self):
        src = FT / "73-DA O9-Dhanashree" / "IARJSET131173-DA O9-Dhanashree original.docx"
        _, data = run_format(src, journal="iarjset", paper=73)
        rows = styled(data)
        hit = [s for s, t in rows if t.startswith("Identify current anti-cheat methods")]
        self.assertEqual(hit, ["IEEEListItem"])

    def test_numbers_go_after_the_affiliation_line(self):
        src = FT / "191-O12-Nandini Kulkarni" / "IJARCCE1511191-DREG O12-Nandini Kulkarni Original.docx"
        _, data = run_format(src, paper=191)
        aff = [t for s, t in styled(data) if s == "IEEEAuthorAffiliation"]
        self.assertTrue(aff[0].endswith("India1"), aff[0])
        self.assertTrue(aff[1].endswith("India2-5"), aff[1])

    def test_sub_headings_keep_their_level(self):
        src = FT / "191-O12-Nandini Kulkarni" / "IJARCCE1511191-DREG O12-Nandini Kulkarni Original.docx"
        fm, _ = run_format(src, paper=191)
        def role_of(text):
            return next((b.role for b in fm.blocks if F.ptext(b.el).strip().endswith(text)), None)
        self.assertEqual(role_of("Project Purpose"), "h2")          # an italic 'Heading 1' line is a sub-heading
        self.assertEqual(role_of("Frontend Module"), "h3")          # Word's "1) 2) 3)" numbers: third level

    def test_header_row_of_a_table_is_bold(self):
        src = FT / "Set 71 Miss Lucky" / "Set 71 Miss Lucky Original.docx"
        _, data = run_format(src, journal="iarjset", paper=71)
        root = etree.fromstring(zipfile.ZipFile(io.BytesIO(data)).read("word/document.xml"))
        for tbl in root.iter(F.w("tbl")):
            txt = "".join(t.text or "" for t in tbl.iter(F.w("t")))
            if txt.startswith("Comparison dimension"):
                first = tbl.find(F.w("tr"))
                for r in first.iter(F.w("r")):
                    b = r.find(F.w("rPr") + "/" + F.w("b"))
                    self.assertTrue(b is not None and b.get(F.w("val")) not in ("0", "false"))
                return
        self.fail("the comparison table was not found")

    def test_decimal_numbering_is_kept_and_points_stay_points(self):
        """Set 139: sections 1. 2. ... with sub-sections 5.1 5.2 keep that numbering; "2. Sources of Data:" inside
        section 7 is a numbered point, not a section; a bold line above a table is a label."""
        src = FT / "139-O7-Shruti Daga" / "IARJSET1312139-O7-Shruti Daga-Original.docx"
        fm, data = run_format(src, journal="iarjset", paper=139)
        rows = styled(data)
        h1 = [t for s, t in rows if s == "IEEEHeading1"]
        h2 = [t for s, t in rows if s == "IEEEHeading2"]
        self.assertEqual(h1[0], "1. INTRODUCTION")
        self.assertIn("5.1 Income Level", h2)
        self.assertFalse(any("SOURCES OF DATA" in t for t in h1), h1)
        self.assertEqual(next(b.role for b in fm.blocks if F.ptext(b.el).strip().startswith("Sample table")), "plainhead")


if __name__ == "__main__":
    unittest.main()
