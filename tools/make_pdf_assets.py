"""Builds, once per journal, what the browser needs to draw the header and footer of a paper's PDF.

Needs Windows with Microsoft Word.  Run from the project root:   python tools/make_pdf_assets.py

For every journal it writes into vercel-app/pdf/:
    <JOURNAL>.pdf    one page with the journal's logos, bars and shapes as Word draws them, with all text taken out
    <JOURNAL>.json   every piece of header/footer text with its position, font and size; the parts that change
                     from paper to paper are written as {VOL} {ISSUE} {MONTH} {YEAR} {DOI} {PAGE}
The same idea as the certificates: Word draws the fixed artwork, the page stamps the changing text on top.
"""
import json
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

import pymupdf

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "formatter"))
import ijarcce_format as F  # noqa: E402

OUT = ROOT / "vercel-app" / "pdf"
PS = ROOT / "formatter" / "word_pages.ps1"
SAMPLE = ROOT / "student_originals" / "1.docx"
VOL, ISSUE, MONTH, YEAR, PAPER, PAGE = "13", "11", "November", "2026", 56, 7
PAGE2 = 77            # a second run with a wider page number shows how each piece is aligned (left, centred or right)


def word_pdf(docx):
    cmd = "& ([scriptblock]::Create((Get-Content -Raw -LiteralPath '%s'))) -Paths '%s' -Pdf" % (PS, str(docx).replace("'", "''"))
    subprocess.run(["powershell", "-NoProfile", "-Command", cmd], capture_output=True, text=True, timeout=240)
    pdf = Path(docx).with_suffix(".pdf")
    if not pdf.exists():
        raise SystemExit("Word could not make a PDF of %s" % docx)
    return pdf


def rewrite(src, dst, strip_text):
    """The formatted paper with an empty body; optionally with every piece of header/footer text removed."""
    zin = zipfile.ZipFile(src)
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zo:
        for it in zin.infolist():
            data = zin.read(it.filename)
            name = it.filename
            if name == "word/document.xml":
                x = data.decode("utf8")
                sect = re.findall(r"<w:sectPr.*?</w:sectPr>", x, re.S)[-1]
                head = x[:x.index("<w:body>") + len("<w:body>")]
                data = (head + "<w:p><w:pPr><w:pStyle w:val=\"IEEEParagraph\"/></w:pPr></w:p>" + sect + "</w:body></w:document>").encode("utf8")
            elif strip_text and re.match(r"word/(ijarcce_)?(header|footer)\d*\.xml$", name):
                x = data.decode("utf8")
                x = re.sub(r"<w:t(?: [^>]*)?>[^<]*</w:t>", "<w:t></w:t>", x)
                x = re.sub(r"<w:instrText[^>]*>[^<]*</w:instrText>", "<w:instrText></w:instrText>", x)
                data = x.encode("utf8")
            zo.writestr(name, data)


def template_text(text, journal_name):
    doi = "10.17148/%s.%s.%s" % (journal_name, YEAR, "%s%s%02d" % (VOL, ISSUE, PAPER))
    t = text.replace(doi, "{DOI}")
    t = re.sub(r"(Vol\.?|Volume)\s*%s\b" % VOL, r"\1 {VOL}", t)
    t = re.sub(r"Issue\s*%s\b" % ISSUE, "Issue {ISSUE}", t)
    t = t.replace("%s %s" % (MONTH, YEAR), "{MONTH} {YEAR}")
    t = re.sub(r"\b%d\b" % PAGE, "{PAGE}", t)
    return t


def fragments(page):
    """Every piece of text on the page: (x0, x1, baseline y, text, size, font, flags, colour).  A run of two or more
    spaces ends a piece, so a line like "Copyright   imrjr.com      Page | 1" becomes separate, individually placed texts."""
    out = []
    for blk in page.get_text("rawdict")["blocks"]:
        for ln in blk.get("lines", []):
            for sp in ln["spans"]:
                chars = sp["chars"]
                # only the footer line (the one with the page number) is cut into pieces; every other line stays whole
                split_here = re.search(r"(?<!\d)%d(?!\d)" % PAGE, "".join(c["c"] for c in chars)) is not None
                group, prev_space = [], False
                def flush():
                    nonlocal group
                    while group and group[-1]["c"].isspace():
                        group.pop()
                    if group and "".join(c["c"] for c in group).strip():
                        out.append((group[0]["bbox"][0], group[-1]["bbox"][2], sp["origin"][1], "".join(c["c"] for c in group), sp["size"], sp["font"], sp["flags"], sp["color"]))
                    group = []
                for ch in chars:
                    space = ch["c"].isspace()
                    if space and prev_space and split_here:
                        flush()
                    elif not (space and not group):
                        group.append(ch)
                    prev_space = space
                flush()
    return out


def main():
    OUT.mkdir(parents=True, exist_ok=True)
    F.PDF_PROVIDER = lambda p: None
    for key, name in F.JOURNAL_NAMES.items():
        with tempfile.TemporaryDirectory() as d:
            d = Path(d)
            meta = F.make_meta(VOL, ISSUE, MONTH, YEAR, paper=PAPER, start_page=PAGE, journal=key)
            F.format_paper(SAMPLE, d / "full.docx", meta, journal=key, report_path=d / "r.txt")
            rewrite(d / "full.docx", d / "A.docx", strip_text=False)
            rewrite(d / "full.docx", d / "B.docx", strip_text=True)
            meta2 = F.make_meta(VOL, ISSUE, MONTH, YEAR, paper=PAPER, start_page=PAGE2, journal=key)
            F.format_paper(SAMPLE, d / "full2.docx", meta2, journal=key, report_path=d / "r2.txt")
            rewrite(d / "full2.docx", d / "A2.docx", strip_text=False)
            pa, pb, pa2 = word_pdf(d / "A.docx"), word_pdf(d / "B.docx"), word_pdf(d / "A2.docx")
            a, b, a2 = pymupdf.open(pa), pymupdf.open(pb), pymupdf.open(pa2)
            if b[0].get_text().strip():
                print("  note: the background of %s still has text: %r" % (name, b[0].get_text().strip()[:60]))
            shutil.copyfile(pb, OUT / (name + ".pdf"))
            page = a[0]
            pw = page.rect.width
            spans = []
            f1, f2 = fragments(page), fragments(a2[0])
            same = len(f1) == len(f2)
            for k, (x0, x1, y, raw, size, font, flags, color) in enumerate(f1):
                text = template_text(raw, name)
                dyn = "{" in text
                align = "left"
                if dyn:
                    center = abs((x0 + x1) / 2 - pw / 2) < 3.0
                    right = abs(x1 - (pw - 57.6)) < 3.0
                    align = "center" if center else "right" if right else "left"
                    if same and "{PAGE}" in text:                    # compare with the run that has a wider page number
                        g0, g1 = f2[k][0], f2[k][1]
                        align = "right" if abs(g1 - x1) < 0.6 else "left" if abs(g0 - x0) < 0.6 else "center" if abs((g0 + g1) / 2 - (x0 + x1) / 2) < 0.6 else align
                spans.append({"x": round(x0, 2), "x1": round(x1, 2), "y": round(y, 2), "text": text, "size": round(size, 2),
                              "font": font, "flags": flags, "color": "%06x" % color, "align": align})
            (OUT / (name + ".json")).write_text(json.dumps({"w": pw, "h": page.rect.height, "spans": spans}, ensure_ascii=False, indent=1), encoding="utf-8")
            print("%-10s %2d text pieces, %d dynamic" % (name, len(spans), sum("{" in s["text"] for s in spans)))
            a.close()
            b.close()
            a2.close()


if __name__ == "__main__":
    main()
