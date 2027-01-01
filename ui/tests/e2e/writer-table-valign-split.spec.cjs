/* Góp ý 20/12/2026: hàng bảng ngắt qua hai trang, ô ngắn căn giữa (STT, tên dịch vụ) – Word đặt chữ ở giữa PHẦN hàng trên trang
   trên; P.Office từng căn giữa theo cả hàng trải hai trang nên chữ rơi đúng chỗ ngắt trang, bị cắt. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'valign-split.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_valign_split.py'), f]);
  step('Mở tệp: ô căn giữa của hàng ngắt qua trang nằm trọn và ở giữa phần hàng trên trang trên');
  await W.openDocx(page, baseURL, f, /Dịch vụ hỗ trợ/);
  const geo = () => page.evaluate(() => {
    const H = document.querySelector('.doc-host:not([hidden])');
    const pages = [...H.querySelectorAll('.sheet-ov')].map((p) => p.getBoundingClientRect());
    const pgOf = (y) => pages.findIndex((p) => y >= p.top - 1 && y <= p.bottom + 1);
    const td = [...H.querySelectorAll('.body-ed td')];
    const rg = document.createRange();
    const box = (e) => { rg.selectNodeContents(e); const b = rg.getBoundingClientRect(); return { top: b.top, bottom: b.bottom }; };
    const row = td[0].parentElement.getBoundingClientRect();
    // đáy phần hàng trên trang trên = đáy dòng cuối của ô dài còn ở trang đó
    const p0 = pgOf(row.top);
    rg.selectNodeContents(td[2]);
    const lastLine = Math.max(...[...rg.getClientRects()].filter((r) => r.height > 2 && r.top >= pages[p0].top && r.bottom <= pages[p0].bottom).map((r) => r.bottom));
    const c = box(td[0].querySelector('p')), n = box(td[1].querySelector('p'));
    return { p0, c, n, cPg: [pgOf(c.top), pgOf(c.bottom)], nPg: [pgOf(n.top), pgOf(n.bottom)], rowTop: row.top, fragBot: lastLine, split: pgOf(row.bottom) > p0 };
  });
  let g = await geo();
  expect.ok(g.split, 'hàng ngắt qua trang');
  expect.deepEqual(g.cPg, [g.p0, g.p0], 'ô "16" nằm trọn trang trên');
  expect.deepEqual(g.nPg, [g.p0, g.p0], 'ô tên dịch vụ nằm trọn trang trên');
  const mid = (g.rowTop + g.fragBot) / 2, cm = (g.c.top + g.c.bottom) / 2;
  expect.ok(Math.abs(cm - mid) < 20, `ô "16" ở giữa phần trên (giữa ô ${cm.toFixed(0)}, giữa phần hàng ${mid.toFixed(0)})`);

  step('Gõ thêm chữ vào ô tên dịch vụ: hai ô căn giữa vẫn nằm trọn trang trên');
  await page.click('.doc-host:not([hidden]) .body-ed td:nth-child(2) p');
  await page.keyboard.press('End');
  await page.keyboard.type(' và cơ sở dữ liệu');
  await W.settle(page, 600);
  g = await geo();
  expect.deepEqual(g.cPg, [g.p0, g.p0], 'ô "16" vẫn nằm trọn trang trên');
  expect.deepEqual(g.nPg, [g.p0, g.p0], 'ô tên dịch vụ vẫn nằm trọn trang trên');
  expect.ok(Math.abs((g.n.top + g.n.bottom) / 2 - (g.rowTop + g.fragBot) / 2) < 20, 'ô tên dịch vụ ở giữa phần trên');
};
