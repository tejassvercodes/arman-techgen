"""Development tool: how closely do the drawing ops (formatter/pagecount.render) match Word's own PDF?
    python compare_pdf.py paper.docx paper_by_word.pdf
Prints, per kind of line, how far (in points) the text is from Word's."""
import re
import statistics
import sys
from pathlib import Path

import pymupdf

sys.path.insert(0, str(Path(__file__).resolve().parent.parent.parent / "formatter"))
import pagecount  # noqa: E402

norm = lambda t: re.sub(r"[^A-Za-z0-9]", "", t)  # noqa: E731


def word_lines(pdf):
    out = []
    for pno, page in enumerate(pdf, 1):
        d = page.get_text("dict")
        for b in d["blocks"]:
            for ln in b.get("lines", []):
                spans = [s for s in ln["spans"] if s["text"].strip()]
                if not spans:
                    continue
                out.append((pno, round(spans[0]["origin"][1], 1), spans[0]["origin"][0], "".join(s["text"] for s in spans), spans[0]["size"]))
    return out


def my_lines(ops):
    rows = {}
    for o in ops:
        if o[0] != "t" or not o[4].strip():
            continue
        rows.setdefault((o[1], round(o[3] * 2) / 2), []).append(o)
    out = []
    for (pno, y), items in rows.items():
        items.sort(key=lambda o: o[2])
        out.append((pno, y, items[0][2], "".join(i[4] for i in items), items[0][7]))
    return out


def main(docx, pdf):
    r = pagecount.render(Path(docx).read_bytes())
    mine = my_lines(r["ops"])
    theirs = word_lines(pymupdf.open(pdf))
    print("pages: mine %d, Word %d | lines: mine %d, Word %d" % (r["pages"], len(pymupdf.open(pdf)), len(mine), len(theirs)))
    by_page = {}
    for ln in mine:
        by_page.setdefault(ln[0], []).append(ln)
    dys, dxs, same_page = [], [], 0
    bad = []
    for pno, y, x, text, size in theirs:
        key = norm(text)[:14]
        if len(key) < 6:
            continue
        cand = [m for m in by_page.get(pno, []) if norm(m[3]).startswith(key[:10]) or key.startswith(norm(m[3])[:10])]
        if not cand:
            bad.append((pno, y, text[:40]))
            continue
        m = min(cand, key=lambda c: abs(c[1] - y))
        dys.append(m[1] - y)
        dxs.append(m[2] - x)
        same_page += 1
    print("matched %d of Word's lines; not found on the same page: %d" % (same_page, len(bad)))
    if dys:
        print("vertical difference (mine - Word): median %.2f, mean %.2f, within 1pt: %d%%, within 3pt: %d%%" % (
            statistics.median(dys), statistics.mean(dys), 100 * sum(abs(d) <= 1 for d in dys) // len(dys), 100 * sum(abs(d) <= 3 for d in dys) // len(dys)))
        print("horizontal difference: median %.2f, within 1pt: %d%%, within 3pt: %d%%" % (
            statistics.median(dxs), 100 * sum(abs(d) <= 1 for d in dxs) // len(dxs), 100 * sum(abs(d) <= 3 for d in dxs) // len(dxs)))
    for b in bad[:8]:
        print("  missing:", b)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
