/* W171: chuột phải vào ảnh: cắt xén, bỏ cắt, đổi ảnh, đường viền, đậm nhạt, căn vị trí, chú thích; Hoàn tác, lưu, mở lại giữ nguyên. */
const { join } = require('path');
const { execFileSync } = require('child_process');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  page.setDefaultTimeout(6000); const H = '.doc-host:not([hidden])', M = require('./lib/omenu.cjs')(page), errs = []; page.on('pageerror', (e) => errs.push(e.message));
  await page.goto(baseURL); await page.click('button.launch.launch-writer'); await page.waitForSelector('.body-ed'); await page.waitForTimeout(400);
  const src = await page.evaluate(() => { const c = document.createElement('canvas'); c.width = 200; c.height = 100; const g = c.getContext('2d'); ['red', 'lime', 'blue', 'yellow'].forEach((k, i) => { g.fillStyle = k; g.fillRect(i * 50, 0, 50, 100); }); return c.toDataURL('image/png'); });
  await M.set(`<p>dau</p><p><img src="${src}" style="width:200px;height:100px"></p><p>cuoi</p>`);
  const I = `${H} .body-ed img`, st = () => page.$eval(I, (e) => { const r = e.getBoundingClientRect(), c = getComputedStyle(e); return { w: Math.round(e.offsetWidth), h: Math.round(e.offsetHeight), crop: e.dataset.crop ?? '', ln: e.dataset.ln ?? '', op: c.opacity, ol: c.outlineStyle, al: getComputedStyle(e.closest('p')).textAlign, r: Math.round(r.width) }; });

  step('Cắt xén: kéo tay nắm trái vào 1/4 ảnh, bấm ra ngoài là xong; ảnh hẹp lại, phần còn lại không méo');
  await M.right('.body-ed img'); await page.screenshot({ path: join(out, 'pt-1.png') }); await M.cmd('Cắt xén'); await page.waitForSelector('.crop-box');
  const z = (await st()).r / 200, h = await page.locator('.crop-h.w').boundingBox(); await page.mouse.move(h.x + 11, h.y + 11); await page.mouse.down(); await page.mouse.move(h.x + 11 + 50 * z, h.y + 11, { steps: 5 }); await page.mouse.up(); await page.screenshot({ path: join(out, 'pt-2.png') });
  await page.locator(`${H} .body-ed p`).last().click(); await W.settle(page); expect.equal(await page.locator('.crop-box').count(), 0); let s = await st(); expect.ok(Math.abs(s.w - 150) <= 1 && s.h === 100, JSON.stringify(s)); expect.match(s.crop, /^2[45]/);
  await M.undo(); expect.equal((await st()).w, 200); await M.redo(); expect.ok(Math.abs((await st()).w - 150) <= 1);
  { const b = await page.locator(I).boundingBox(); await page.mouse.click(b.x + b.width / 2, b.y + b.height / 2); } const shot = async () => { const b = await page.locator(I).boundingBox(); const png = (await page.screenshot({ clip: { x: b.x + 3, y: b.y + b.height / 2, width: 1, height: 1 } })).toString('base64'); return page.evaluate(async (d) => { const i = new Image(); i.src = 'data:image/png;base64,' + d; await i.decode(); const c = document.createElement('canvas'); c.width = c.height = 1; const g = c.getContext('2d'); g.drawImage(i, 0, 0); return [...g.getImageData(0, 0, 1, 1).data].slice(0, 3).join(); }, png); };
  await page.locator(`${H} .body-ed p`).last().click(); expect.equal(await shot(), '0,255,0', 'mép trái giờ là dải thứ hai');

  step('Đường viền nét đứt đỏ 3 pt, đậm nhạt 50%, căn giữa');
  await M.right('.body-ed img'); await M.cmd('Đường viền ảnh', 'Kiểu nét', 'Nét đứt'); await M.right('.body-ed img'); await M.cmd('Đường viền ảnh', 'Độ dày', '3 pt');
  await M.right('.body-ed img'); await M.cmd('Căn vị trí', 'Giữa'); await M.right('.body-ed img'); await page.locator('.pop-menu [role="menuitem"]:has-text("Độ đậm nhạt")').click(); await page.waitForTimeout(150); await page.locator('.pop-menu').last().locator('[role="menuitem"]:has-text("50%")').first().click(); await W.settle(page);
  s = await st(); expect.equal([s.ol, s.op, s.al].join(), 'dashed,0.5,center'); await page.screenshot({ path: join(out, 'pt-3.png') });

  step('Lưu, mở lại: cắt, viền, đậm nhạt, căn giữa giữ nguyên; tệp ghi srcRect, a:ln, alphaModFix');
  const f = join(out, 'picture-tools.docx'); await W.saveDocx(page, f); const x = execFileSync('unzip', ['-p', f, 'word/document.xml']).toString(); expect.match(x, /<a:srcRect l="2[45]\d+"/); expect.match(x, /<a:ln w="38100"/); expect.match(x, /alphaModFix amt="50000"/);
  await W.openDocx(page, baseURL, f, /cuoi/); const t = await st(); expect.equal([t.w, t.h, t.ol, t.op, t.al].join(), [s.w, s.h, s.ol, s.op, s.al].join()); await M.right('.body-ed img'); await M.cmd('Đường viền ảnh', 'Bỏ viền'); expect.equal((await st()).ol, 'none');
  await M.right('.body-ed img'); await M.cmd('Bỏ phần đã cắt'); expect.ok(Math.abs((await st()).w - 200) <= 1);

  step('Đổi ảnh khác giữ chỗ và bề rộng; chú thích hình dưới ảnh');
  await M.right('.body-ed img'); const [fc] = await Promise.all([page.waitForEvent('filechooser'), page.locator('.pop-menu [role="menuitem"]:has-text("Đổi ảnh khác")').click()]); const old = await page.$eval(I, (e) => e.src); await fc.setFiles(join(fixtures, 'dot.png')); await W.settle(page, 500); expect.notEqual(await page.$eval(I, (e) => e.src), old);
  await M.right('.body-ed img'); await M.cmd('Thêm chú thích…'); await W.settle(page, 300); expect.match(await page.$eval(`${H} .body-ed`, (e) => e.textContent), /Hình 1/);
  expect.equal(errs.join('; '), '');
};
