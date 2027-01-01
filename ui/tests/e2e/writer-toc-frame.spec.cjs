/* W119 (27/12/2026): lề phản chiếu, mục lục dài nhiều trang – khung ranh giới mục lục (khi trỏ vào, khi Sửa mục lục) phải bao riêng
   phần mục lục của từng trang theo lề trang đó; trước đây một khung chung thẳng theo trang lẻ, cắt vào chữ ở trang chẵn. */
const { join } = require('node:path');
const { readFileSync, writeFileSync } = require('node:fs');
const { execFileSync } = require('node:child_process');
const JSZip = require('jszip');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f0 = join(out, 'toc-frame-0.docx'), f = join(out, 'toc-frame.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_big_doc.py'), f0, '10'], { timeout: 200000 });
  const z = await JSZip.loadAsync(readFileSync(f0)), st = await z.file('word/settings.xml').async('string');
  z.file('word/settings.xml', st.replace(/(<w:settings[^>]*>)/, '$1<w:mirrorMargins/>'));
  const x = await z.file('word/document.xml').async('string');
  z.file('word/document.xml', x.replace(/(<w:pgMar[^>]*w:right=")\d+/g, '$1851').replace(/(<w:pgMar[^>]*w:left=")\d+/g, '$11701'));
  writeFileSync(f, await z.generateAsync({ type: 'nodebuffer' }));
  await W.openDocx(page, baseURL, f, /./); await W.settle(page, 1200);
  /** mỗi khung nằm gọn một trang, chứa mọi chữ mục lục của trang đó, không cắt chữ */
  const check = () => page.evaluate(() => {
    const P = [...document.querySelectorAll('.body-sec > .sheet')].map((s) => s.getBoundingClientRect()), pg = (y) => P.findIndex((p) => y >= p.top && y <= p.bottom);
    const fr = [...document.querySelectorAll('.body-flow > .toc-fr > i')].map((i) => i.getBoundingClientRect()), toc = document.querySelector('.body-ed .toc'), bad = [], pages = new Set(), g = document.createRange();
    const by = new Map(fr.map((r) => [pg(r.top + 5), r]));
    fr.forEach((r) => { if (pg(r.top + 5) !== pg(r.bottom - 5)) bad.push('khung vắt trang'); });
    const w = document.createTreeWalker(toc, NodeFilter.SHOW_TEXT);
    for (let n; (n = w.nextNode());) { if (!n.data.trim() || n.parentElement.closest('.pg-gap')) continue; g.selectNodeContents(n); for (const r of g.getClientRects()) { if (r.width < 1) continue; const k = pg((r.top + r.bottom) / 2), q = by.get(k); pages.add(k); if (!q) bad.push(`trang ${k + 1} thiếu khung`); else if (r.left < q.left - 0.5 || r.right > q.right + 0.5 || r.top < q.top - 3 || r.bottom > q.bottom + 3) bad.push(`trang ${k + 1}: chữ "${n.data.slice(0, 12)}" ra ngoài khung`); } }
    return { bad: [...new Set(bad)].slice(0, 6), pages: pages.size, n: fr.length, xs: [...new Set(fr.map((r) => Math.round(r.left - P[pg(r.top + 5)].left)))], out: getComputedStyle(toc).outlineStyle };
  });
  const row = page.locator('.body-ed .toc .toc-row').first();
  await step('trỏ vào mục lục: mỗi trang một khung theo lề trang đó', async () => {
    await row.scrollIntoViewIfNeeded(); await row.hover();
    const r = await check(); expect.deepEqual(r.bad, []); expect.ok(r.pages >= 2 && r.n === r.pages, JSON.stringify(r)); expect.equal(r.xs.length, 2, 'lề trang lẻ, chẵn khác nhau: ' + r.xs); expect.equal(r.out, 'none');
  });
  await step('trỏ ra ngoài: khung mất; Sửa mục lục: khung còn giữ, Esc thì hết', async () => {
    await page.mouse.move(5, 5); expect.equal(await page.locator('.body-flow > .toc-fr').count(), 0);
    await row.click({ button: 'right' }); await page.locator('.pop-menu .pm-item:has-text("Sửa mục lục"), [role=menuitem]:has-text("Sửa mục lục")').first().click(); await W.settle(page, 700);
    await page.mouse.move(5, 5);
    const r = await check(); expect.deepEqual(r.bad, []); expect.equal(r.n, r.pages); expect.equal(await page.locator('.toc-fr.edit').count(), 1);
    await page.keyboard.press('Escape'); await W.settle(page, 500); expect.equal(await page.locator('.body-flow > .toc-fr').count(), 0);
  });
};
