/* Góp ý 11:42–11:44 18/12/2026: đường xanh vùng in / ngắt trang lệch vào giữa ô (cả cạnh dưới và cạnh bên) – khi in vẫn đúng.
   Đường phải chạy đúng mép ô, kể cả khi hàng giãn theo chữ nhiều dòng. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'pb-align.xlsx');
  execFileSync('python3', ['-I', join(fixtures, 'make_pb_xlsx.py'), f]);
  await page.goto(baseURL);
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await ch.setFiles(f);
  await page.waitForSelector('.cells td[data-a="A1"]'); await page.waitForTimeout(500);
  const nb = page.locator('.namebox:visible').first();
  const go = async (a) => { await nb.fill(a); await nb.press('Enter'); };
  step('Sổ Times New Roman 13, hàng tự giãn theo chữ xuống dòng, vùng in A1:H60 – Xem ngắt trang: cạnh vùng in trùng mép ô H60');
  await page.locator('button.st-view[title="Xem ngắt trang"]').first().click();
  await page.waitForSelector('.pb-area');
  await go('H60');
  await page.waitForTimeout(400);
  const r = await page.evaluate(() => {
    const a = document.querySelector('.doc-host:not([hidden]) .pb-area').getBoundingClientRect();
    const td = document.querySelector('.doc-host:not([hidden]) .sheet-scroll:not(.pane) td[data-a="H60"]').getBoundingClientRect();
    const ln = document.querySelector('.doc-host:not([hidden]) .pb-line.row');
    const lr = ln?.getBoundingClientRect();
    const y = lr ? lr.top + 3 : null;
    const tops = [...document.querySelectorAll('.doc-host:not([hidden]) .sheet-scroll:not(.pane) td[data-a^="A"]')].map((t) => t.getBoundingClientRect().top);
    return { dr: a.right - td.right, db: a.bottom - td.bottom, line: y === null ? 0 : Math.min(...tops.map((t) => Math.abs(t - y))) };
  });
  expect.ok(Math.abs(r.dr) <= 2, 'cạnh phải lệch ' + r.dr);
  expect.ok(Math.abs(r.db) <= 2, 'cạnh dưới lệch ' + r.db);
  expect.ok(r.line <= 2, 'đường ngắt trang lệch mép hàng ' + r.line);
};
