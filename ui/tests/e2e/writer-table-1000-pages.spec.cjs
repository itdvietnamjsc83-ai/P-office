/* Một bảng khoảng 1.000 trang (01/01/2027, L42-03): "một file khoảng 1.000 trang, một bảng 1.000 trang, mà kéo thì nó sẽ dàn trang mất khoảng bao nhiêu giây".
   Kéo đường kẻ cột rồi thả: đo từ lúc thả chuột tới khi chia trang xong; đủ mọi hàng, chia trang như chia lại từ đầu, Hoàn tác về như cũ.
   Hạn giờ để rộng (máy thử chạy bốn luồng): bản 1.0.41 mất 13 giây trên Chromium, 28 giây trên WebKit; sau khi tối ưu 6 và 8 giây. */
const { execFileSync } = require('child_process');
const { join } = require('path');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'table-1000.docx');
  execFileSync('python3', ['-I', join(__dirname, '../fixtures/make_long_table_doc.py'), f, '10600']);
  page.setDefaultTimeout(180000);
  await page.addInitScript(() => window.addEventListener('mouseup', () => { window.__up = performance.now(); }, true));
  await W.openDocx(page, baseURL, f, /./);
  const calm = async () => { let last = '', same = 0; for (let i = 0; i < 200 && same < 3; i++) { await page.waitForTimeout(400); const k = await page.evaluate(() => document.querySelectorAll('.body-sec > .sheet').length + '|' + document.querySelectorAll('.pg-gap').length + '|' + !!document.querySelector('.po-live, .work-busy')); if (k === last && k.endsWith('false')) same++; else { same = 0; last = k; } } };
  await calm();
  const state = () => page.evaluate(() => {
    const t = document.querySelector('.body-ed table'), fl = document.querySelector('.body-flow').getBoundingClientRect(), rows = [...t.rows].filter((r) => !r.classList.contains('pg-gap'));
    return { pages: document.querySelectorAll('.body-sec > .sheet').length, rows: rows.length, shown: rows.filter((r) => r.getClientRects().length).length, w: rows[0].cells[1].getBoundingClientRect().width, tops: rows.map((r) => Math.round(r.getBoundingClientRect().top - fl.top)) };
  });
  const s0 = await state(); expect.ok(s0.pages > 950, `bảng ${s0.pages} trang`); expect.equal(s0.shown, 10601);

  step('Kéo đường kẻ cột: trong lúc kéo chỉ dàn phần đang thấy, thả chuột thì dàn lại cả bảng');
  const c = await page.evaluate(() => { const h = document.querySelector('.writer-scroll').getBoundingClientRect(), r = [...document.querySelector('.body-ed table').rows].find((x) => !x.classList.contains('pg-gap') && x.getBoundingClientRect().top > h.top + 150), q = r.cells[2].getBoundingClientRect(); return { x: q.left, y: q.top + q.height / 2 }; });
  await page.mouse.move(c.x + 30, c.y); await page.mouse.move(c.x + 32, c.y); await page.waitForSelector('.tt-colresize'); await page.waitForTimeout(300);
  await page.mouse.move(c.x, c.y); await page.mouse.down(); await page.mouse.move(c.x + 20, c.y); await page.mouse.move(c.x + 40, c.y);
  await page.evaluate(() => new Promise((r) => requestAnimationFrame(() => requestAnimationFrame(r))));
  expect.ok((await page.evaluate(() => document.querySelector('.po-live > table')?.rows.length ?? 1e9)) < 150, 'bảng đóng thế chỉ có các hàng quanh màn hình');
  await page.mouse.up();
  await page.waitForFunction(() => !document.querySelector('.po-live, .work-busy'));
  const ms = await page.evaluate(() => Math.round(performance.now() - window.__up)); await calm();
  console.log(`      dàn lại ${s0.pages} trang: ${ms} ms`);
  const s1 = await state();
  expect.ok(Math.abs(s1.w - s0.w - 40) < 1.5, 'cột rộng đúng đoạn kéo'); expect.equal(s1.shown, 10601, 'đủ mọi hàng'); expect.ok(s1.pages > s0.pages, 'cột bên hẹp lại, bảng dài thêm trang');
  expect.ok(ms < 40000, `dàn lại xong trong hạn (${ms} ms)`);

  step('Chia trang như chia lại từ đầu');
  await page.evaluate(() => { window.__pgFull = true; const p = document.querySelector('.body-ed').lastElementChild; p.setAttribute('data-x', '1'); p.removeAttribute('data-x'); window.dispatchEvent(new Event('resize')); }); await calm();
  const s2 = await state(); expect.ok(s1.tops.every((v, i) => Math.abs(v - s2.tops[i]) <= 1), 'từng hàng đúng chỗ');
  await page.evaluate(() => { delete window.__pgFull; });

  step('Hoàn tác');
  await page.evaluate(() => document.querySelector('.body-ed').focus()); await page.keyboard.press('Control+z'); await page.waitForTimeout(1000); await calm();
  const s3 = await state(); expect.equal(s3.pages, s0.pages); expect.ok(Math.abs(s3.w - s0.w) < 1, 'cột như cũ');
};
