/* W171: dùng ảnh làm ký tự đầu dòng: chọn từ chuột phải lên dấu, chữ không xê dịch, Hoàn tác, lưu DOCX (numPicBullet) và mở lại còn ảnh; đổi về ký tự thì hết ảnh. */
const { join } = require('path');
const { execFileSync } = require('child_process');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  page.setDefaultTimeout(6000); const H = '.doc-host:not([hidden])', M = require('./lib/omenu.cjs')(page), errs = []; page.on('pageerror', (e) => errs.push(e.message));
  await page.goto(baseURL); await page.click('button.launch.launch-writer'); await page.waitForSelector('.body-ed'); await page.waitForTimeout(400);
  const png = Buffer.from((await page.evaluate(() => { const c = document.createElement('canvas'); c.width = c.height = 40; const g = c.getContext('2d'); g.fillStyle = '#ff0000'; g.fillRect(0, 0, 40, 40); return c.toDataURL('image/png'); })).split(',')[1], 'base64');
  const mark = async (i) => { const p = await page.locator(`${H} .body-ed li`).nth(i).evaluate((el) => { const w = document.createTreeWalker(el, 4), t = w.nextNode(), r = document.createRange(); r.setStart(t, 0); r.setEnd(t, 1); const q = r.getClientRects()[0]; return { x: q.left - 19, y: q.top + q.height / 2, tx: Math.round(q.left) }; }); return p; };
  const right = async (i) => { const p = await mark(i); await page.mouse.click(p.x, p.y, { button: 'right' }); await page.waitForSelector('.pop-menu'); await page.waitForTimeout(150); };
  const pics = () => page.$$eval(`${H} .body-ed li`, (x) => x.map((e) => (/^url/.test(getComputedStyle(e, '::before').backgroundImage) ? 'A' : '-')).join(''));
  const red = async (i) => { const p = await mark(i), s = (await page.screenshot({ clip: { x: p.x - 8, y: p.y - 9, width: 26, height: 18 } })).toString('base64'); return page.evaluate(async (d) => { const im = new Image(); im.src = 'data:image/png;base64,' + d; await im.decode(); const c = document.createElement('canvas'); c.width = 26; c.height = 18; const g = c.getContext('2d'); g.drawImage(im, 0, 0); const a = g.getImageData(0, 0, 26, 18).data; let n = 0; for (let k = 0; k < a.length; k += 4) if (a[k] > 200 && a[k + 1] < 60) n++; return n; }, s); };
  const pick = async (i) => { await right(i); const [fc] = await Promise.all([page.waitForEvent('filechooser'), page.locator('.pop-menu [role="menuitem"]:has-text("Dùng ảnh làm ký tự")').click()]); await fc.setFiles({ name: 'a.png', mimeType: 'image/png', buffer: png }); await W.settle(page, 500); };
  step('Ba mục đầu dòng: đổi cả cấp sang ảnh; Hoàn tác, làm lại; chữ đứng yên');
  await M.set('<ul><li>mot</li><li>hai</li><li>ba</li></ul><p>cuoi</p>'); const x0 = (await mark(1)).tx; await pick(1); expect.equal(await pics(), 'AAA'); expect.ok((await red(1)) > 60, 'ảnh hiện ở chỗ dấu'); expect.equal((await mark(1)).tx, x0); await page.screenshot({ path: join(out, 'bp-1.png') });
  await M.undo(); expect.equal(await pics(), '---'); await M.redo(); expect.equal(await pics(), 'AAA');
  step('Lưu, mở lại còn ảnh; mở lại rồi lưu lần nữa vẫn đủ');
  const f = join(out, 'bullet-pic.docx'); await W.saveDocx(page, f); const nx = execFileSync('unzip', ['-p', f, 'word/numbering.xml']).toString(); expect.match(nx, /<w:numbering[^>]*><w:numPicBullet w:numPicBulletId="0">/); expect.match(nx, /<w:lvlPicBulletId w:val="0"\/>/); expect.match(execFileSync('unzip', ['-p', f, 'word/_rels/numbering.xml.rels']).toString(), /media\/image\d+\.png/);
  await W.openDocx(page, baseURL, f, /cuoi/); expect.equal(await pics(), 'AAA'); expect.ok((await red(0)) > 60);
  await page.locator(`${H} .body-ed p`).last().click(); await page.keyboard.type('z'); const g = join(out, 'bullet-pic-2.docx'); await W.saveDocx(page, g); await W.openDocx(page, baseURL, g, /cuoi/); expect.equal(await pics(), 'AAA');
  step('Đổi lại thành ký tự ✓: hết ảnh, lưu mở lại đúng');
  await right(0); await M.cmd('Đổi ký tự', '✓'); expect.equal(await pics(), '---'); await W.saveDocx(page, g); await W.openDocx(page, baseURL, g, /cuoi/); expect.equal(await pics(), '---');
  expect.equal(errs.join('; '), '');
};
