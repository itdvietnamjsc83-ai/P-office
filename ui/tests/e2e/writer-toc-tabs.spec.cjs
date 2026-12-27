/* 27/12/2026 – mục lục "14.1.<tab>chữ<tab>trang": số chỉ cách điểm dừng tab trái 0,35 pt, chữ vẫn phải bắt đầu ở điểm dừng đó và số trang nằm sát lề phải
   như Word (trước đây tab nhảy sang điểm dừng phải: dấu chấm hiện ngay sau số, số trang xuống dòng). Kiểm ở các cỡ trang và cả điện thoại, màn trong. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'toc-tabs.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_toc_tabs.py'), f]);
  const CM = 96 / 2.54;
  const read = () => page.evaluate(() => {
    const H = document.querySelector('.doc-host:not([hidden])'), rg = document.createRange();
    const box = (e, w) => { const tw = document.createTreeWalker(e, NodeFilter.SHOW_TEXT); let n; while ((n = tw.nextNode())) { const k = n.data.indexOf(w); if (k >= 0) { rg.setStart(n, k); rg.setEnd(n, k + 1); const a = rg.getBoundingClientRect(); rg.setEnd(n, k + w.length); const b = rg.getBoundingClientRect(); return { l: a.left, r: b.right, t: a.top }; } } return null; };
    const rows = [...H.querySelectorAll('.toc-row')], z = rows[0].getBoundingClientRect().width / parseFloat(getComputedStyle(rows[0]).width), x0 = rows[0].getBoundingClientRect().left;
    const o = rows.map((r) => { const m = /^([\d.]+)\s*(\D+?)\s*(\d+)$/.exec(r.textContent.replace(/\u00a0/g, ' ')), a = box(r, m[1]), b = box(r, m[2]), p = box(r.querySelector('.toc-p'), m[3]); return { n: m[1], text: (b.l - x0) / z, page: (p.r - x0) / z, oneLine: Math.abs(a.t - p.t) < 3 * z && Math.abs(a.t - b.t) < 3 * z, lead: r.querySelectorAll('.tabst.dots').length }; });
    const ps = [...H.querySelectorAll('.body-ed p')]; const at = (w) => { const p = ps.find((x) => x.textContent.includes(w)); return (box(p, w).l - x0) / z; };
    return { rows: o, near: at('SÁTTAB'), past: at('VƯỢTTAB') };
  });
  // WebKit làm tròn khung của Range ra số nguyên (trái xuống, phải lên) nên phép đo có thể lệch gần 1 px; điểm dừng sai thì lệch cả cm
  const T = (await page.evaluate(() => /AppleWebKit/.test(navigator.userAgent) && !/Chrome/.test(navigator.userAgent))) ? 1.1 : 0.6;
  const check = (r, where) => {
    expect.equal(r.rows.length, 5);
    for (const q of r.rows) {
      expect.ok(q.oneLine && q.lead === 1, `${where} ${q.n}: một dòng, chỉ tab trước số trang có dấu chấm ${JSON.stringify(q)}`);
      expect.ok(Math.abs(q.text - CM) < T, `${where} ${q.n}: chữ bắt đầu ở 1 cm (${q.text.toFixed(2)} px)`);
      expect.ok(Math.abs(q.page - (9062 / 1440) * 96) < Math.max(1, T), `${where} ${q.n}: số trang ở tab phải (${q.page.toFixed(2)} px)`);
    }
    expect.ok(Math.abs(r.near - CM) < T, `${where}: đoạn thường dừng ở 1 cm (${r.near.toFixed(2)})`);
    expect.ok(Math.abs(r.past - 3 * CM) < T, `${where}: chữ đã vượt 1 cm thì dừng ở 3 cm (${r.past.toFixed(2)})`);
  };
  for (const [ten, url, w, h] of [['máy tính', baseURL, 1366, 900], ['màn trong', baseURL + '?ff=tablet', 712, 829], ['điện thoại', baseURL + '?ff=phone', 390, 800]]) {
    step(ten + ': chữ ở điểm dừng trái, số trang ở điểm dừng phải');
    await page.setViewportSize({ width: w, height: h }); await page.goto('about:blank');
    await W.openDocx(page, url, f, /VƯỢTTAB/); await W.settle(page, 600);
    check(await read(), ten);
  }
};
