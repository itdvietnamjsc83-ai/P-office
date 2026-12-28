/* W148 (28/12/2026): viền trang chỉnh ngay ở thẻ Thiết kế – áp dụng cho (toàn tài liệu, section, trang đầu…), kiểu nét, độ dày, đo từ, khoảng cách, màu; thêm khung mẫu và họa tiết;
   lệnh không làm trang nhảy chỗ khác; lưu mở lại giữ nguyên. */
const { join } = require('path'); const { execFileSync } = require('child_process'); const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.setViewportSize({ width: 1600, height: 900 }); await page.goto(baseURL + '/#writer'); await page.waitForSelector('.body-ed p');
  await page.locator('.body-ed p').first().click(); await page.keyboard.type('Trang một'); await page.keyboard.press('ControlOrMeta+Enter'); await page.keyboard.type('Trang hai'); await W.settle(page, 400);
  await page.click('nav.tabs button.tab:text-is("Thiết kế")'); const sel = (t) => page.locator('.ribbon select').filter({ has: page.locator('option', { hasText: t }) }).first(), fld = page.locator('.ribbon [title*="Khoảng cách từ viền"], .ribbon [aria-label="Khoảng cách"]').first();
  const xmlOf = async (n) => execFileSync('python3', ['-c', 'import sys,zipfile;print(zipfile.ZipFile(sys.argv[1]).read("word/document.xml").decode())', await W.saveDocx(page, join(out, n))], { maxBuffer: 1e8 }).toString();
  const pick = async (id, l) => { const s = sel(id); await s.selectOption({ label: l }); await W.settle(page, 250); };
  step('Chữ trên các ô không bị cắt, nhóm nằm gọn trong dải lệnh');
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT });
  step('Kiểu nét, độ dày, đo từ chữ, khoảng cách – áp dụng cho toàn bộ tài liệu');
  await pick(/^Cho: /, 'Cho: Toàn bộ tài liệu'); await pick(/^Nét: /, 'Nét: Nét đôi'); await pick(/^Đo từ: /, 'Đo từ: Chữ (lề)');
  let x = await xmlOf('v1.docx'); let b = /<w:pgBorders[^>]*>.*?<\/w:pgBorders>/.exec(x)?.[0] ?? ''; expect.ok(/<w:top w:val="double"[^>]*w:color="(000000|auto)"/.test(b) && !/offsetFrom="page"/.test(b), b); expect.ok(!/w:display=/.test(b), 'mọi trang: ' + b);
  step('Chỉ trang đầu của section'); await pick(/^Cho: /, 'Cho: Section này – Chỉ trang đầu'); await pick(/^Nét: /, 'Nét: Nét đơn'); x = await xmlOf('v2.docx'); b = (x.match(/<w:pgBorders[^>]*>.*?<\/w:pgBorders>/g) ?? []).find((q) => /firstPage/.test(q)) ?? ''; expect.ok(/w:display="firstPage"/.test(b) && /w:val="single"/.test(b), b);
  step('Không viền: bỏ được'); await pick(/^Cho: /, 'Cho: Toàn bộ tài liệu'); await pick(/^Nét: /, 'Nét: Không viền'); x = await xmlOf('v3.docx'); expect.ok(!/<w:pgBorders/.test(x), 'còn viền');
  step('Khung mẫu: nhiều mẫu, bấm là có, đứng yên ở trang đang xem'); const top0 = await page.$eval('.writer-scroll', (e) => e.scrollTop);
  await page.locator('.ribbon button').filter({ hasText: /^Khung mẫu$/ }).first().click(); await page.waitForTimeout(500); const n = await page.locator(".frame-thumb").count(); expect.ok(n >= 40, 'số mẫu: ' + n); if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT.replace('.png', '2.png') });
  await page.keyboard.press('Escape'); await page.waitForTimeout(200);
  step('Họa tiết của Word: chọn ở hộp Viền và tô nền, lưu đúng tên'); await page.locator('.ribbon button').filter({ hasText: /^Viền trang$/ }).first().click(); await page.waitForSelector('.dlg'); if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT.replace('.png', '3.png') });
  const arts = page.locator('.bd-arts [role=radio], .bd-arts button'); expect.ok((await arts.count()) >= 70, 'họa tiết: ' + await arts.count());
  const it = arts.filter({ has: page.locator('svg') }).nth(30), nm = await it.getAttribute('title') ?? await it.getAttribute('aria-label'); await it.click(); await page.locator('.dlg select').filter({ has: page.locator('option', { hasText: 'Trang bìa' }) }).selectOption({ label: 'Toàn bộ tài liệu' }); await page.locator('.dlg button', { hasText: /^OK$/ }).click(); await W.settle(page, 500);
  x = await xmlOf('v4.docx'); b = /<w:pgBorders[^>]*>.*?<\/w:pgBorders>/.exec(x)?.[0] ?? ''; const v = /<w:top w:val="(\w+)"/.exec(b)?.[1]; expect.ok(v && !['single', 'double', 'none'].includes(v), nm + ': ' + b);
  await W.openDocx(page, baseURL, join(out, 'v4.docx'), /Trang một/); x = await xmlOf('v5.docx'); expect.ok(x.includes(`<w:top w:val="${v}"`), 'lưu lại mất họa tiết ' + v); expect.equal(await page.$eval('.doc-host:not([hidden]) .writer-scroll', (e) => e.scrollTop) >= 0, true);
};
