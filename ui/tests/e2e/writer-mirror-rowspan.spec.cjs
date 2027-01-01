/* W118 (27/12/2026, tệp BCKTKT mở trên Mac): lề đối xứng, bảng dài có ô gộp dọc bắt đầu ở cuối trang này và kéo sang trang sau –
   đường kẻ của ô gộp ở trang sau đứng ở lề của trang trước, đè lên chữ. Kiểm: trên mọi trang, mọi đường kẻ dọc đều nằm đúng
   sáu mép cột của trang đó, mọi hàng đều đủ đường kẻ, chữ nằm trong ô. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'mirror-rowspan.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_mirror_rowspan.py'), f]);
  await W.openDocx(page, baseURL, f, /./); await W.settle(page, 900);
  const geo = () => page.evaluate(() => {
    const pages = [...document.querySelectorAll('.sheet')].map((o) => o.getBoundingClientRect()), pageOf = (y) => pages.findIndex((p) => y >= p.top && y <= p.bottom);
    const t = document.querySelector('.body-ed table'), flow = document.querySelector('.body-flow').getBoundingClientRect(), v = [];
    document.querySelectorAll('svg.pg-mbd path').forEach((p) => { for (const m of p.getAttribute('d').matchAll(/M([-\d.]+) ([-\d.]+)V([-\d.]+)/g)) v.push({ x: +m[1] + flow.left, a: +m[2] + flow.top, b: +m[3] + flow.top }); });
    const rows = [...t.rows].filter((r) => !r.classList.contains('pg-gap')), bad = [], rg = document.createRange();
    const r0 = rows[0], cols = [...r0.cells].map((c) => c.getBoundingClientRect().left); cols.push(r0.cells[4].getBoundingClientRect().right);
    const off = cols.map((x) => x - pages[0].left), dx = ((30 - 15) / 25.4) * 96; // trang chẵn dời trái
    const want = (pg) => off.map((x) => x - (pg % 2 ? dx : 0));
    let cross = 0;
    for (const l of v) { const p0 = pageOf(l.a + 1), p1 = pageOf(l.b - 1); if (p0 !== p1) bad.push(['đường kẻ vắt trang', p0, p1]); else if (!want(p0).some((x) => Math.abs(x + pages[p0].left - l.x) < 1.2)) bad.push(['đường kẻ sai chỗ', p0, Math.round(l.x - pages[p0].left)]); }
    for (const r of rows) for (const c of r.cells) {
      const q = c.getBoundingClientRect(), p0 = pageOf(q.top + 1), p1 = pageOf(q.bottom - 1);
      if (p1 > p0 && c.rowSpan > 1) cross++;
      if (r.dataset.mb === undefined && (p0 % 2 || p1 % 2)) bad.push(['viền thật còn ở trang chẵn', r.rowIndex, c.cellIndex]);
      const w = document.createTreeWalker(c, NodeFilter.SHOW_TEXT);
      for (let n; (n = w.nextNode());) { if (!n.data.trim()) continue; rg.selectNodeContents(n); for (const b of rg.getClientRects()) {
        const pg = pageOf(b.top + b.height / 2), y = b.top + b.height / 2, k = want(pg).map((x) => x + pages[pg].left);
        if (!k.some((x, i) => i < 5 && b.left >= x - 1 && b.right <= k[i + 1] + 1)) bad.push(['chữ ngoài ô', n.data.slice(0, 15), pg]);
        if (r.dataset.mb !== undefined && pg % 2) { const xs = v.filter((l) => y > l.a && y < l.b).length; if (xs < 6) bad.push(['thiếu đường kẻ', n.data.slice(0, 15), pg, xs]); }
      } }
    }
    return { n: pages.length, cross, bad, lines: v.length };
  });
  await step('ô gộp dọc vắt trang: đường kẻ và chữ đúng lề của từng trang', async () => {
    const g = await geo();
    expect.ok(g.n >= 4 && g.cross > 0 && g.lines > 0, JSON.stringify({ ...g, bad: 0 }));
    expect.equal(g.bad.length, 0, JSON.stringify(g.bad.slice(0, 6)));
  });
  await step('chỗ ngắt bảng không che mép trang và khung đầu trang; ô có tô nền vắt trang vẫn được che', async () => {
    const st = () => page.evaluate(() => [...document.querySelectorAll('.pg-ovl .pg-mask')].map((m) => getComputedStyle(m).backgroundImage !== 'none'));
    const a = await st(); expect.ok(a.length > 0 && a.every((x) => !x), JSON.stringify(a));
    await page.evaluate(() => { for (const c of document.querySelectorAll('.body-ed table td')) c.style.backgroundColor = '#ffeeaa'; const r = document.querySelector('.body-ed table').rows[1].cells[2]; const g = document.createRange(); g.selectNodeContents(r.querySelector('p') ?? r); g.collapse(false); r.closest('[contenteditable=true]').focus(); getSelection().removeAllRanges(); getSelection().addRange(g); });
    await page.keyboard.type(' a'); await W.settle(page, 700);
    const b = await st(); expect.ok(b.length > 0 && b.some((x) => x), JSON.stringify(b));
  });
  await step('gõ thêm ở đầu bảng cho ô gộp dời chỗ ngắt: vẫn đúng', async () => {
    for (let i = 0; i < 2; i++) {
      await page.evaluate(() => { const c = document.querySelector('.body-ed table').rows[1].cells[2], r = document.createRange(); r.selectNodeContents(c.querySelector('p') ?? c); r.collapse(false); c.closest('[contenteditable=true]').focus(); getSelection().removeAllRanges(); getSelection().addRange(r); });
      await page.keyboard.type(' thêm chữ để hàng này cao hơn'); await W.settle(page, 700);
      const g = await geo(); expect.equal(g.bad.length, 0, JSON.stringify(g.bad.slice(0, 6)));
    }
  });
};
