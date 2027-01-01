/* 27/12/2026 (bấm mọi nút trên bảng 20.000 hàng, nhân của bản Mac): Xem › Bố cục trang dựng một lúc 870 trang, đứng 9 giây; các lệnh sau đó đều chậm theo.
   Chỉ dựng trang gần khung nhìn; cuộn tới đâu trang hiện tới đó, đủ chữ. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'layout-near.xlsx');
  execFileSync('python3', ['-I', '-c', `
import sys, openpyxl
wb = openpyxl.Workbook(); ws = wb.active
for r in range(1, 6001): ws.append(['Dòng %d' % r, r, r * 2])
wb.save(sys.argv[1])`, f]);
  await page.goto(baseURL);
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await ch.setFiles(f); await page.waitForSelector('td[data-a="B3"]', { timeout: 20000 });

  step('Bố cục trang của bảng 6.000 hàng: đủ số trang, chỉ dựng vài trang đầu');
  await page.click('.doc-host:not([hidden]) nav.tabs button.tab:text-is("Xem")');
  await page.locator('.doc-host:not([hidden]) .ribbon button', { hasText: 'Bố cục trang' }).first().click();
  await page.waitForSelector('.sheet-page .po-grid'); await page.waitForTimeout(500);
  const st = () => page.evaluate(() => { const L = [...document.querySelectorAll('.sheet-page')]; return { n: L.length, on: L.filter((e) => e.firstChild).length }; });
  const a = await st(); expect.ok(a.n > 80, `số trang ${a.n}`); expect.ok(a.on < 20, `dựng sẵn ${a.on}/${a.n} trang`);

  step('Cuộn tới giữa và cuối: trang trong khung nhìn có đủ nội dung, trang đã qua được gỡ');
  for (const at of [0.5, 1]) {
    await page.evaluate((k) => { const c = document.querySelector('.sheet-pages').closest('.sheet-scroll'); c.scrollTop = c.scrollHeight * k; }, at);
    await page.waitForTimeout(700);
    const v = await page.evaluate(() => { const b = document.querySelector('.sheet-pages').closest('.sheet-scroll').getBoundingClientRect(); return [...document.querySelectorAll('.sheet-page')].filter((e) => { const r = e.getBoundingClientRect(); return r.bottom > b.top + 5 && r.top < b.bottom - 5; }).map((e) => e.innerText.length); });
    expect.ok(v.length && v.every((x) => x > 30), `trang trong khung nhìn: ${JSON.stringify(v)}`);
    expect.ok((await st()).on < 20);
  }
  expect.ok(await page.evaluate(() => [...document.querySelectorAll('.sheet-page')].pop().innerText.includes('Dòng 6000')), 'trang cuối có hàng cuối');
};
