/* Luật co dòng căn đều của Word ở sát ngưỡng (24/12/2026): giữ chữ cuối dòng khi co/khoảng trắng ≤ ½ giãn/khoảng trắng và tổng co ≤ 25 %
   khoảng trắng – đúng cả ở thân bài và trong ô bảng (ô không bị hẹp đi vì viền). Chú thích "(1)" có hai dòng; viền trang nét dày ở ngoài. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  step('Tính bề rộng dòng để tỉ số co nằm ngay trên/dưới ngưỡng');
  await page.goto(baseURL);
  const meas = (words) => page.evaluate((words) => { const c = document.createElement('canvas').getContext('2d'); c.font = '1000px "Times New Roman"'; c.fontKerning = 'none'; return words.map((w) => c.measureText(w).width / 1000 * 13); }, words);
  const cases = [];
  for (const [head, last, ratio, cap] of [
    [Array(14).fill('nhanh'), 'tôi', 0.485, 0], [Array(14).fill('nhanh'), 'tôi', 0.515, 0], // ngưỡng một nửa mức giãn
    [Array(9).fill('thuyết'), 'nghiêng', 0, 0.242], [Array(9).fill('thuyết'), 'nghiêng', 0, 0.258], // ngưỡng 25 % khoảng trắng
  ]) {
    const w = await meas([...head, last, ' ']), S = w.pop(), n = head.length, X = w[n];
    const ov = ratio ? ratio * n * (X + S) / (n - 1 + ratio * n) : cap * S * n;
    cases.push({ t: [...head, last, 'và phần còn lại của đoạn văn nằm ở dòng dưới'].join(' '), w: w.reduce((a, b) => a + b, 0) + n * S - ov, last, keep: ratio ? ratio < 0.5 : cap < 0.25 });
  }
  const f = join(out, 'just-edge.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_just_edge.py'), f, JSON.stringify(cases.map((c) => [c.t, c.w]))]);
  await W.openDocx(page, baseURL, f, /nhanh/); await W.settle(page, 1200);
  step('Chữ cuối dòng ở lại hoặc xuống dòng đúng như Word');
  const got = await page.evaluate((lasts) => {
    const H = document.querySelector('.doc-host:not([hidden])');
    const ps = [...H.querySelectorAll('.body-ed p')].filter((p) => /còn lại của đoạn/.test(p.textContent));
    return ps.map((p, i) => {
      const last = lasts[i % lasts.length], tw = document.createTreeWalker(p, NodeFilter.SHOW_TEXT), r = document.createRange(); let top0 = null;
      for (let n = tw.nextNode(); n; n = tw.nextNode()) {
        if (top0 === null && n.data.trim()) { r.setStart(n, 0); r.setEnd(n, 1); top0 = r.getBoundingClientRect().top; }
        const k = n.data.indexOf(last); if (k >= 0) { r.setStart(n, k); r.setEnd(n, k + 1); return { cell: !!p.closest('td'), keep: Math.abs(r.getBoundingClientRect().top - top0) < 4 }; }
      }
      return null;
    });
  }, cases.map((c) => c.last));
  expect.equal(got.length, 8, 'đủ 4 đoạn + 4 ô');
  got.forEach((g, i) => expect.equal(g.keep, cases[i % 4].keep, `${g.cell ? 'ô bảng' : 'đoạn'} ${(i % 4) + 1}`));
  step('Chú thích: số nằm giữa hai dấu ngoặc, giữ dòng thứ hai');
  const fn = await page.evaluate(() => { const n = document.querySelector('.doc-host:not([hidden]) .fn-note'); return [n.querySelector('sup').textContent, n.textContent]; });
  expect.equal(fn[0], '(1)'); expect.ok(/^\(1\)\s?Chú thích một\nDòng hai/.test(fn[1]), JSON.stringify(fn[1]));
  step('Viền trang: nét dày 3 px ở ngoài, nét mảnh 1,5 px ở trong, cách chữ đúng w:space');
  const ln = await page.evaluate(() => [...document.querySelector('.doc-host:not([hidden]) .frame-svg').querySelectorAll('line')].map((l) => ['x1', 'y1', 'x2', 'y2', 'stroke-width'].map((a) => +l.getAttribute(a))));
  const left = ln.filter((l) => l[0] === l[2]).sort((a, b) => a[0] - b[0]);
  expect.equal(left.map((l) => +l[4].toFixed(1)).join(), '3,1.5,1.5,3', 'dày – mảnh | mảnh – dày');
  expect.ok(Math.abs(left[1][0] + 0.75 - (80 - 16 / 3)) < 0.3, `mép trong khung trái ${left[1][0] + 0.75}`);
};
