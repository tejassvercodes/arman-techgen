// The paper as a PDF, drawn in the browser.  The layout comes from the formatter (pagecount.render: every line, table cell and
// picture with its position); the logos and bars of the header and footer are a one-page background made by Word once per
// journal (pdf/<JOURNAL>.pdf) and the text of the header and footer is stamped on top (pdf/<JOURNAL>.json), like the certificates.
(function () {
    'use strict';
    const ROOT = new URL('../', document.currentScript.src).href;

    const hex = (h) => {
        if (!h || h === 'auto') return [0, 0, 0];
        const n = parseInt(h, 16);
        return [((n >> 16) & 255) / 255, ((n >> 8) & 255) / 255, (n & 255) / 255];
    };

    // characters the standard fonts cannot show are replaced or dropped
    function clean(text) {
        let out = '';
        for (const ch of text) {
            const c = ch.codePointAt(0);
            if (c === 0xa0 || (c >= 0x2000 && c <= 0x200a) || c === 0x202f) out += ' ';
            else if (c === 0x200b || c === 0x200c || c === 0x200d || c === 0x2060 || c === 0xfeff || c === 0xad) continue;
            else if (c === 0x2212 || c === 0x2010 || c === 0x2011) out += '-';
            else if (c === 0xf0d3 || c === 0xf0e3 || c === 0xf0a9) out += '©';                    // the copyright sign of the Symbol / Wingdings fonts
            else if (c >= 0xe000 && c <= 0xf8ff) out += '•';           // symbol-font characters (Wingdings, Webdings ...)
            else out += ch;
        }
        return out;
    }

    async function build(opts) {
        const { PDFDocument, StandardFonts, rgb } = window.PDFLib;
        const r = opts.render, W = r.w, H = r.h;
        const doc = await PDFDocument.create();
        const F = {};
        const names = { t: 'Times', h: 'Helvetica' };
        const std = StandardFonts;
        F.tr = await doc.embedFont(std.TimesRoman); F.tb = await doc.embedFont(std.TimesRomanBold);
        F.ti = await doc.embedFont(std.TimesRomanItalic); F.tbi = await doc.embedFont(std.TimesRomanBoldItalic);
        F.hr = await doc.embedFont(std.Helvetica); F.hb = await doc.embedFont(std.HelveticaBold);
        F.hi = await doc.embedFont(std.HelveticaOblique); F.hbi = await doc.embedFont(std.HelveticaBoldOblique);
        F.sym = await doc.embedFont(std.Symbol);
        const sets = {};
        for (const k of Object.keys(F)) sets[k] = new Set(F[k].getCharacterSet());

        // text in one standard font, with Symbol for Greek and mathematical signs
        function drawText(page, text, x, ybase, size, key, color) {
            text = clean(text);
            let cx = x;
            let run = '', runFont = null;
            const flush = () => {
                if (!run) return;
                page.drawText(run, { x: cx, y: H - ybase, size, font: F[runFont], color: rgb(color[0], color[1], color[2]) });
                cx += F[runFont].widthOfTextAtSize(run, size);
                run = '';
            };
            for (const ch of text) {
                const c = ch.codePointAt(0);
                let f = sets[key].has(c) ? key : (sets.sym.has(c) ? 'sym' : null);
                let use = ch;
                if (!f) { f = key; use = sets[key].has(63) ? '?' : ' '; }
                if (f !== runFont) { flush(); runFont = f; }
                run += use;
            }
            flush();
            return cx - x;
        }
        const fam = (bold, ital, fam_) => fam_ + (bold && ital ? 'bi' : bold ? 'b' : ital ? 'i' : 'r');

        // header and footer: Word's artwork as the background of every page, the text stamped on top
        let bgPage = null, hf = null;
        const jn = r.journal;
        try {
            const [pdfRes, jsonRes] = await Promise.all([fetch(ROOT + 'pdf/' + jn + '.pdf', { cache: 'no-cache' }), fetch(ROOT + 'pdf/' + jn + '.json', { cache: 'no-cache' })]);
            if (pdfRes.ok && jsonRes.ok) {
                const bg = await PDFDocument.load(await pdfRes.arrayBuffer());
                [bgPage] = await doc.embedPdf(bg, [0]);
                hf = await jsonRes.json();
            }
        } catch (e) { /* the paper is still made, without the header and footer */ }

        const pages = [];
        for (let i = 0; i < r.pages; i++) {
            const pg = doc.addPage([W, H]);
            if (bgPage) pg.drawPage(bgPage, { x: 0, y: 0, width: W, height: H });
            pages.push(pg);
        }

        // pictures
        const images = {};
        async function image(rid) {
            if (rid in images) return images[rid];
            images[rid] = null;
            const target = r.media[rid];
            if (!target) return null;
            const file = opts.zip.file('word/' + target.replace(/^\/?(word\/)?/, ''));
            if (!file) return null;
            const bytes = file.asUint8Array();
            const ext = (target.match(/\.([A-Za-z0-9]+)$/) || [, ''])[1].toLowerCase();
            try {
                if (ext === 'png') images[rid] = await doc.embedPng(bytes);
                else if (ext === 'jpg' || ext === 'jpeg') images[rid] = await doc.embedJpg(bytes);
                else {                                           // GIF, WebP, BMP ...: let the browser convert it to PNG
                    const bmp = await createImageBitmap(new Blob([bytes]));
                    const cv = document.createElement('canvas');
                    cv.width = bmp.width; cv.height = bmp.height;
                    cv.getContext('2d').drawImage(bmp, 0, 0);
                    const blob = await new Promise(res => cv.toBlob(res, 'image/png'));
                    images[rid] = await doc.embedPng(new Uint8Array(await blob.arrayBuffer()));
                }
            } catch (e) { images[rid] = null; }
            return images[rid];
        }

        for (const o of r.ops) {
            const page = pages[o[1] - 1];
            if (!page) continue;
            if (o[0] === 'r') {
                page.drawRectangle({ x: o[2], y: H - o[3] - o[5], width: o[4], height: o[5], color: rgb(...hex(o[6])) });
            } else if (o[0] === 'l') {
                page.drawLine({ start: { x: o[2], y: H - o[3] }, end: { x: o[4], y: H - o[5] }, thickness: o[6], color: rgb(...hex(o[7])) });
            } else if (o[0] === 'i') {
                const im = await image(o[2]);
                if (im) page.drawImage(im, { x: o[3], y: H - o[4] - o[6], width: o[5], height: o[6] });
                else page.drawRectangle({ x: o[3], y: H - o[4] - o[6], width: o[5], height: o[6], borderColor: rgb(0.6, 0.6, 0.6), borderWidth: 0.5 });
            } else if (o[0] === 't') {
                const [, , x, base, text, bold, ital, size, color, ul] = o;
                const w = drawText(page, text, x, base, size, fam(bold, ital, 't'), hex(color));
                if (ul) page.drawLine({ start: { x, y: H - base - 1.2 }, end: { x: x + w, y: H - base - 1.2 }, thickness: 0.5, color: rgb(...hex(color)) });
            }
        }

        // header and footer text
        if (hf) {
            const v = opts.values;
            for (let i = 0; i < pages.length; i++) {
                for (const sp of hf.spans) {
                    let t = sp.text;
                    if (/Webdings|Wingdings/i.test(sp.font || '') && !/[A-Za-z0-9]/.test(t)) {      // the little separator between the header items
                        const k = sp.size / 9, cx = sp.x + 10 * k, cy = H - (sp.y - 2.6 * k), c = rgb(...hex(sp.color));
                        for (const [sx, sy] of [[-1, 1], [1, 1], [-1, -1], [1, -1]])
                            pages[i].drawLine({ start: { x: cx + sx * 3 * k, y: cy + sy * 2.5 * k }, end: { x: cx + sx * 0.8 * k, y: cy + sy * 0.9 * k }, thickness: 0.6, color: c });
                        continue;
                    }
                    if (t.indexOf('{') >= 0) {
                        if (!v.DOI) {                                  // "Without DOI": no DOI anywhere
                            t = t.replace(/\s*\|?\s*(DOI:?\s*)?\{DOI\}/g, '');
                            if (!t.replace(/DOI:?/g, '').trim()) continue;
                        }
                        t = t.replace('{DOI}', v.DOI).replace('{VOL}', v.VOL).replace('{ISSUE}', v.ISSUE).replace('{MONTH}', v.MONTH)
                             .replace('{YEAR}', v.YEAR).replace('{PAGE}', String(v.START + i));
                    }
                    const nm = sp.font || '';
                    const serif = /Times|Cambria|Georgia|Garamond|Palatino|Book/i.test(nm);
                    const bold = /Bold|Black|Heavy/i.test(nm) || (sp.flags & 16);
                    const ital = /Italic|Oblique/i.test(nm) || (sp.flags & 2);
                    const key = fam(bold, ital, serif ? 't' : 'h');
                    t = clean(t);
                    const width = F[key].widthOfTextAtSize(t.trimEnd(), sp.size);
                    let x = sp.x;
                    if (sp.align === 'center') x = (sp.x + sp.x1) / 2 - width / 2;
                    else if (sp.align === 'right') x = sp.x1 - width;
                    drawText(pages[i], t.trimEnd(), x, sp.y, sp.size, key, hex(sp.color));
                }
            }
        }
        doc.setTitle(opts.title || '');
        doc.setProducer('Arman Workspace');
        const bytes = await doc.save();
        return new Blob([bytes], { type: 'application/pdf' });
    }

    window.PaperPdf = { build };
})();
