/* 23/12/2026 (Tập 6, BC KTKT): lề đối xứng + bảng dài nhiều trang – trình duyệt vẽ đường kẻ của bảng viền gộp theo cả bảng nên ở trang
   chẵn chữ dời theo lề mà đường kẻ, hàng tiêu đề lặp lại đứng yên (chữ đè lên đường kẻ); hàng vắt qua hai trang: phần sang trang giữ
   nguyên độ dời của trang trước. Kiểm: ở mọi trang, chữ trong ô nằm giữa hai đường kẻ dọc của trang đó, bảng nằm đúng lề của trang,
   tiêu đề lặp thẳng cột; bỏ lề đối xứng/lưu không để lại dấu. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const { readFileSync, writeFileSync } = require('node:fs');
const JSZip = require('jszip');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  step('tệp bảng dài, lề đối xứng trái 3 cm / phải 1,5 cm');
  const f0 = join(out, 'mirror-table-0.docx'), f = join(out, 'mirror-table.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_long_table.py'), f0]);
  const z = await JSZip.loadAsync(readFileSync(f0));
  const s = await z.file('word/settings.xml').async('string');
  z.file('word/settings.xml', s.replace(/(<w:settings[^>]*>)/, '$1<w:mirrorMargins/>'));
  const x = await z.file('word/document.xml').async('string');
  z.file('word/document.xml', x.replace(/w:left="\d+"( [^>]*)?(?=[^>]*w:header=)/, (m) => m.replace(/w:left="\d+"/, 'w:left="1701"')).replace(/(<w:pgMar[^>]*w:right=")\d+/, '$1851').replace(/(<w:pgMar[^>]*w:left=")\d+/, '$11701'));
  writeFileSync(f, await z.generateAsync({ type: 'nodebuffer' }));
  await W.openDocx(page, baseURL, f, /./); await W.settle(page, 900);

  const geo = () => page.evaluate(() => {
    const pages = Array.from(document.querySelectorAll('.sheet')).map((o) => o.getBoundingClientRect());
    const pageOf = (y) => pages.findIndex((p) => y >= p.top && y <= p.bottom);
    const t = document.querySelector('.body-ed table'), svg = document.querySelector('svg.pg-mbd');
    const flow = document.querySelector('.body-flow').getBoundingClientRect();
    const v = [], h = [];
    svg?.querySelectorAll('path').forEach((p) => { for (const m of p.getAttribute('d').matchAll(/M([-\d.]+) ([-\d.]+)([VH])([-\d.]+)/g)) (m[3] === 'V' ? v : h).push(m[3] === 'V' ? { x: +m[1] + flow.left, a: +m[2] + flow.top, b: +m[4] + flow.top } : { y: +m[2] + flow.top, a: +m[1] + flow.left, b: +m[4] + flow.left }); });
    const bad = []; const seen = new Set(); let split = 0;
    const rg = document.createRange();
    for (const r of t.rows) {
      if (r.classList.contains('pg-gap')) continue;
      const rows = new Set();
      for (const c of r.cells) {
        const q = c.getBoundingClientRect();
        const tw = document.createTreeWalker(c, NodeFilter.SHOW_TEXT);
        for (let n; (n = tw.nextNode());) {
          if (!n.data.trim() || n.parentElement.closest('.pg-gap')) continue;
          rg.selectNodeContents(n);
          for (const rc of rg.getClientRects()) {
            if (rc.width < 1) continue;
            const y = rc.top + rc.height / 2, pg = pageOf(y); if (pg < 0) continue;
            rows.add(pg); seen.add(pg);
            const sh = r.dataset.mb !== undefined;
            // đường kẻ dọc quanh chữ: hàng vẽ lại → svg; hàng thường → mép ô
            const xs = sh ? v.filter((l) => y > l.a - 1 && y < l.b + 1).map((l) => l.x) : [q.left, q.right];
            const L = Math.max(...xs.filter((k) => k <= rc.left + 1)), R = Math.min(...xs.filter((k) => k >= rc.right - 1));
            const ow = q.width; // bề rộng ô
            if (!isFinite(L) || !isFinite(R) || Math.abs(R - L - ow) > 1.5) bad.push([n.data.slice(0, 20), pg, 'y' + Math.round(y - pages[pg].top), xs.map((k) => Math.round(k)).join(), r.rowIndex, rc.left | 0, rc.right | 0, L, R, ow]);
            // mép trái bảng trên trang: lề trong/ngoài đổi bên
            if (sh) { const x0 = Math.min(...xs) - pages[pg].left; seen.add('m' + pg + ':' + Math.round(x0)); }
          }
        }
      }
      if (rows.size > 1) split++;
    }
    const hd = Array.from(document.querySelectorAll('.pg-ovl table.pg-hdr')).map((e) => { const r = e.getBoundingClientRect(), pg = pageOf(r.top + 2); const near = Math.min(...v.filter((l) => l.a < r.bottom + 40 && l.b > r.bottom + 2).map((l) => Math.abs(l.x - r.left))); return { pg, x: Math.round(r.left - pages[pg].left), near: isFinite(near) ? near : 0 }; });
    return { n: pages.length, bad, seen: [...seen], split, v: v.length, h: h.length, hd, mb: document.querySelectorAll('tr[data-mb]').length };
  });

  step('chữ trong ô nằm giữa hai đường kẻ dọc ở mọi trang; tiêu đề lặp theo đúng lề từng trang');
  const g = await geo();
  expect.ok(g.n >= 3 && g.v > 0 && g.h > 0 && g.mb > 0, 'phải có đường kẻ vẽ lại: ' + JSON.stringify({ ...g, bad: g.bad.length }));
  expect.equal(g.bad.length, 0, 'chữ lệch khỏi đường kẻ: ' + JSON.stringify(g.bad.slice(0, 4)));
  expect.ok(g.split > 0, 'tệp phải có hàng vắt qua hai trang');
  const odd = g.hd.filter((h) => h.pg % 2 === 0).map((h) => h.x), even = g.hd.filter((h) => h.pg % 2 === 1).map((h) => h.x);
  const dx = Math.round(((1701 - 851) / 1440) * 96);
  if (odd.length && even.length) expect.ok(Math.abs(odd[0] - even[0] - dx) <= 2, `tiêu đề lặp trang lẻ ${odd[0]}, trang chẵn ${even[0]}, lệch lề ${dx}`);
  expect.ok(g.hd.every((h) => h.near <= 1.5), 'tiêu đề lặp lệch cột với thân bảng: ' + JSON.stringify(g.hd));

  step('gõ thêm trong bảng → vẫn thẳng; lưu rồi mở lại → như cũ, tệp không có dấu bố cục');
  await page.evaluate(() => { const p = document.querySelector('.body-ed table').rows[3].cells[1].querySelector('p') ?? document.querySelector('.body-ed table').rows[3].cells[1]; const r = document.createRange(); r.selectNodeContents(p); r.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(r); document.querySelector('.body-ed').focus(); });
  await page.keyboard.type(' thêm chữ cho hàng cao hơn một chút để dòng sau dời đi'); await W.settle(page, 700);
  const g2 = await geo();
  expect.equal(g2.bad.length, 0, 'sau khi gõ: ' + JSON.stringify(g2.bad.slice(0, 4)));
  const f2 = join(out, 'mirror-table-2.docx');
  await W.saveDocx(page, f2);
  const xml = await (await JSZip.loadAsync(readFileSync(f2))).file('word/document.xml').async('string');
  expect.ok(!/pg-mbd|data-mb|mirw/.test(xml), 'tệp lưu còn dấu bố cục');
  await W.openDocx(page, baseURL, f2, /./); await W.settle(page, 900);
  const g3 = await geo();
  expect.equal(g3.bad.length, 0, 'mở lại: ' + JSON.stringify(g3.bad.slice(0, 4)));
  expect.equal(g3.n, g2.n);
};
