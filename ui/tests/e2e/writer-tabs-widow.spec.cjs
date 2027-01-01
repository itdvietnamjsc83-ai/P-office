/* Tệp BCĐXCT (20/12/2026): (1) dấu tab dừng ở điểm dừng của đoạn tính từ lề trái vùng chữ như Word – trước đây mọi tab của tệp
   rộng cố định 1,27 cm làm dòng dài ra, xuống dòng khác Word; (2) đoạn tắt kiểm soát dòng mồ côi (w:widowControl 0) được để 1 dòng
   ở cuối trang, đoạn bật thì cả đoạn sang trang sau. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'tabs-widow.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_tabs_widow.py'), f]);
  await W.openDocx(page, baseURL, f, /TABA/);
  await W.settle(page, 800);
  step('Tab trái 2 cm, tab mặc định sau thụt 1 cm (1,27 cm), tab phải 16 cm – đo từ lề trái');
  const tabs = await page.evaluate(() => {
    const H = document.querySelector('.doc-host:not([hidden])');
    const ps = [...H.querySelectorAll('.body-ed p')];
    const base = ps[0].getBoundingClientRect().left; // đoạn không thụt: mép trái = lề trái vùng chữ
    const z = ps[0].getBoundingClientRect().width / ps[0].offsetWidth;
    const rg = document.createRange();
    const word = (w) => { for (const p of ps) { const i = p.textContent.indexOf(w); if (i < 0) continue; const tw = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); let n; while ((n = tw.nextNode())) { const k = n.data.indexOf(w); if (k >= 0) { rg.setStart(n, k); rg.setEnd(n, k + w.length); const b = rg.getBoundingClientRect(); return { l: (b.left - base) / z, r: (b.right - base) / z }; } } } return null; };
    return { b: word('TABB'), c: word('TABC'), r: word('TABR') };
  });
  const CM = 96 / 2.54;
  expect.ok(Math.abs(tabs.b.l - 2 * CM) < 1.5, `TABB bắt đầu ở 2 cm (${(tabs.b.l / CM).toFixed(2)} cm)`);
  expect.ok(Math.abs(tabs.c.l - 1.27 * CM) < 1.5, `TABC bắt đầu ở điểm dừng mặc định 1,27 cm (${(tabs.c.l / CM).toFixed(2)} cm)`);
  expect.ok(Math.abs(tabs.r.r - 16 * CM) < 1.5, `TABR kết thúc ở tab phải 16 cm (${(tabs.r.r / CM).toFixed(2)} cm)`);
  step('Tắt kiểm soát dòng mồ côi: 1 dòng ở cuối trang 1; bật: cả đoạn sang trang 3');
  const wc = await page.evaluate(() => {
    const H = document.querySelector('.doc-host:not([hidden])');
    const pages = [...H.querySelectorAll('.sheet-ov')].map((p) => p.getBoundingClientRect());
    const pgOf = (y) => pages.findIndex((p) => y >= p.top - 1 && y <= p.bottom + 1);
    const rg = document.createRange();
    const linesBy = (key) => {
      const p = [...H.querySelectorAll('.body-ed p')].find((x) => x.textContent.startsWith(key));
      rg.selectNodeContents(p);
      const tops = [...new Set([...rg.getClientRects()].filter((r) => r.height > 4 && r.height < 40).map((r) => Math.round(r.top)))];
      return tops.map(pgOf);
    };
    return { off: linesBy('WCOFF'), on: linesBy('WCON') };
  });
  expect.ok(wc.off.length >= 4, `đoạn tắt có ${wc.off.length} dòng`);
  expect.equal(wc.off.filter((x) => x === 0).length, 1, `đoạn tắt: đúng 1 dòng ở trang 1 (${wc.off})`);
  expect.ok(wc.on.every((x) => x === 2), `đoạn bật: cả đoạn ở trang 3 (${wc.on})`);
};
