/* W169 (phần hai): đầu/chân trang thiết kế tự do ở nhiều section, trang đầu khác, mẫu lưu từ bản cũ, Thay thế tất cả trong ô bảng,
   trang thu nhỏ, bản in PDF; vẽ bằng ngón tay; mục trong bảng chọn không đè chữ, nút Đóng luôn thấy. */
const { join } = require('node:path');
const { writeFileSync } = require('node:fs');
const { execFileSync } = require('node:child_process');
module.exports = async ({ browser, page, baseURL, expect, step, out }) => {
  await page.setViewportSize({ width: 1366, height: 800 });
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  await page.evaluate(() => {
    localStorage.setItem('poffice.writer.hfTemplates', JSON.stringify([{ name: 'Mẫu bản cũ', part: 'hdr', s: ['ĐƠN VỊ CŨ', '', ''], st: 'band' }]));
  });
  await page.reload(); await page.waitForSelector('.body-ed');
  await page.evaluate(() => { const ed = document.querySelector('.body-ed'); ed.innerHTML = '<p id="a">Phần A</p><div class="brk" data-brk="page" contenteditable="false"><span>Ngắt trang</span></div><p id="b">Phần A tiếp</p><p id="c">Phần B</p>'; ed.dispatchEvent(new Event('input', { bubbles: true })); });
  const H = '.doc-host:not([hidden]) ';
  const tab = (t) => page.click(`${H}.tabs button:has-text("${t}")`);
  const btn = (l) => page.locator(`${H}.ribbon button`).filter({ hasText: new RegExp(`^${l}$`) }).first();
  const pick = async (b, it) => { await btn(b).click(); await page.locator('.pop-menu .pm-label').filter({ hasText: new RegExp(`^${it}$`) }).last().click(); };
  const color = async (b, hex) => { await btn(b).click(); await page.locator(`.pop-menu .pm-sw[aria-label*="${hex}"]`).last().click(); };
  const ov = (k) => `${H}.sheet-ov[data-hk="${k}"] `;
  await page.click('#b'); await page.keyboard.press('End');
  await tab('Bố cục'); await page.click(H + '.ribbon button:has-text("Ngắt")'); await page.click('.pop-menu .pm-item:has-text("Trang kế tiếp")');
  await page.waitForFunction((h) => document.querySelectorAll(h + '.sheet-ov').length === 3, H);

  step('mẫu lưu từ bản cũ áp được, sửa tiếp bằng công cụ mới');
  await page.dblclick(ov(1) + '.hf.hdr'); await page.waitForSelector(H + '.hf.hdr.editing');
  await pick('Mẫu có sẵn', 'Mẫu bản cũ');
  expect.match(await page.textContent(ov(1) + '.hf.hdr .s0'), /ĐƠN VỊ CŨ/);
  await pick('Kiểu nét', 'Nét đôi'); await pick('Vị trí', 'Khung chữ nhật'); await color('Màu nét', '#C00000');
  await btn('Kẻ bảng').click(); await page.locator('.pop-menu .pm-item[aria-label="2 cột × 1 hàng"]').click();
  await page.locator(ov(1) + '.hf-tb .slot').first().click(); await page.keyboard.type('Biểu mẫu cũ');

  step('mục trong bảng chọn: hình mẫu không đè lên chữ; nút Đóng luôn nằm trong cửa sổ');
  for (const m of ['Mẫu có sẵn', 'Kiểu nét', 'Độ dày', 'Vị trí', 'Cỡ dải', 'Cách mép', 'Chia cột', 'Sửa bảng']) {
    await btn(m).click(); await page.waitForSelector('.pop-menu .pm-item');
    const bad = await page.$$eval('.pop-menu .pm-item', (l) => l.filter((e) => { const i = e.querySelector('.pm-check > *'), t = e.querySelector('.pm-label'); return i && t && i.getBoundingClientRect().left < t.getBoundingClientRect().left && i.getBoundingClientRect().right > t.getBoundingClientRect().left + 0.5; }).map((e) => e.innerText));
    expect.deepEqual(bad, [], m + ': hình đè chữ'); await page.keyboard.press('Escape');
  }
  expect.ok(await page.$eval(H + '[data-g="hfclose"]', (e) => { const r = e.getBoundingClientRect(); return r.right <= innerWidth + 5 && r.left > 0 && e.contains(document.elementFromPoint(r.left + r.width / 2, r.top + 30)); }), 'nút Đóng nhìn thấy, bấm được');
  await page.$eval(H + '.ribbon', (e) => { e.scrollLeft = 0; }); { const r = await page.locator(H + '.ribbon').boundingBox(); await page.mouse.move(r.x + 300, r.y + 40); await page.mouse.wheel(0, 900); }
  await page.waitForFunction((h) => document.querySelector(h + '.ribbon').scrollLeft > 100, H);

  step('trang đầu khác có thiết kế riêng; section 2 bỏ liên kết, đặt dải màu riêng');
  await btn('Trang đầu khác').click(); await page.waitForTimeout(200);
  await page.keyboard.press('Escape'); await page.waitForSelector(H + '.hf.editing', { state: 'detached' });
  await page.dblclick(ov(0) + '.hf.hdr'); await page.waitForSelector(ov(0) + '.hf.hdr.editing');
  await pick('Mẫu có sẵn', 'Trống'); await pick('Kiểu nét', 'Lượn sóng');
  await page.keyboard.press('Escape'); await page.waitForSelector(H + '.hf.editing', { state: 'detached' });
  await page.dblclick(ov(2) + '.hf.hdr'); await page.waitForSelector(ov(2) + '.hf.hdr.editing');
  if (await page.$eval(ov(2) + '.hf.hdr .s0', (e) => e.classList.contains('linked'))) await page.locator(H + '.rb-split:has-text("Liên kết với trước") button').first().click();
  await color('Màu dải', '#0F766E'); await pick('Cỡ dải', 'Hết bề ngang trang giấy');
  await btn('Chữ nhật').click();
  { const r = await page.locator(ov(2)).boundingBox(); await page.mouse.move(r.x + 620, r.y + 90); await page.mouse.down(); await page.mouse.move(r.x + 700, r.y + 120, { steps: 5 }); await page.mouse.up(); }
  await page.keyboard.press('Escape'); await page.keyboard.press('Escape'); await page.waitForSelector(H + '.hf.editing', { state: 'detached' });
  const look = () => page.evaluate((h) => [0, 1, 2].map((k) => { const o = document.querySelector(`${h}.sheet-ov[data-hk="${k}"]`), e = o.querySelector('.hf.hdr'), t = o.getBoundingClientRect(), d = e.querySelector('.hf-dec')?.getBoundingClientRect();
    return { side: [...new Set([...e.querySelectorAll('.hf-ln')].map((x) => x.dataset.side))].sort().join(''), dec: d && [d.left - t.left, d.top - t.top, d.width, d.height].map(Math.round), bg: d && getComputedStyle(e.querySelector('.hf-dec')).backgroundColor, txt: [...e.querySelectorAll('.slot')].map((s) => s.textContent.replace(/\u200b/g, '')).join('|'), sh: document.querySelectorAll(`${h}[data-hk="${k}"] .hf-shapes [data-hs]`).length }; }), H);
  const a = await look();
  expect.equal(a.map((x) => x.side).join(), 'b,blrt,blrt', JSON.stringify(a)); expect.equal(a[2].sh, 1); expect.equal(a[1].sh, 0, 'hình của section 2 không lan sang section 1');
  expect.ok(a[2].bg === 'rgb(15, 118, 110)' && a[1].bg !== a[2].bg && a[2].dec[0] <= 0, JSON.stringify(a));

  step('Thay thế tất cả có cả chữ trong ô bảng của đầu trang');
  await page.keyboard.press('ControlOrMeta+h'); await page.waitForSelector('.dlg');
  const inp = page.locator('.dlg input[type="text"], .dlg input:not([type])'); await inp.nth(0).fill('Biểu mẫu cũ'); await inp.nth(1).fill('Biểu mẫu mới');
  await page.click('.dlg button:has-text("Thay thế tất cả"), .dlg button:has-text("Thay tất cả")'); await page.waitForTimeout(400);
  await page.keyboard.press('Escape'); await page.waitForTimeout(200); if (await page.$('.dlg')) await page.keyboard.press('Escape');
  expect.match(await page.textContent(ov(1) + '.hf-tb'), /Biểu mẫu mới/);

  step('lưu, mở lại: từng trang giữ đúng thiết kế của mình');
  const b = await look();
  await page.locator(ov(2) + '.hf.hdr').screenshot({ path: join(out, 'writer-hf-free-more-1.png') });
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]); const saved = join(out, 'writer-hf-free-more.docx'); await dl.saveAs(saved);
  await page.waitForTimeout(600); const fc = page.waitForEvent('filechooser'); await page.keyboard.press('ControlOrMeta+o'); await (await fc).setFiles(saved);
  await page.waitForFunction((h) => /writer-hf-free-more/.test(document.title) && document.querySelector(h + '.sheet-ov[data-hk="2"] .hf.hdr .hf-dec'), H); await page.waitForTimeout(500);
  const c = await look();
  c.forEach((x, k) => { x.dec?.forEach((v, i) => expect.ok(Math.abs(v - b[k].dec[i]) <= 1, `trang ${k + 1}: ${JSON.stringify(b[k])} → ${JSON.stringify(x)}`)); expect.equal(JSON.stringify({ ...x, dec: 0 }), JSON.stringify({ ...b[k], dec: 0 }), 'trang ' + (k + 1)); });

  step('trang thu nhỏ và bản in có đủ khung, dải màu, hình vẽ; không có lớp sửa');
  await page.keyboard.press('ControlOrMeta+p'); await page.waitForSelector('.print-page .big-print'); await page.waitForTimeout(500);
  await page.evaluate(() => { window.__poPrint = undefined; }); await page.click('.print-page .big-print'); await page.waitForFunction(() => !!window.__poPrint);
  const html = await page.evaluate(() => window.__poPrint.html); await page.keyboard.press('Escape');
  const pg = await browser.newPage(); await pg.setContent(html, { waitUntil: 'load' }); await pg.waitForTimeout(300);
  // C21: chữ đầu/chân trang in ra phải đúng phông, cỡ, giãn dòng đang thấy trên trang (luật .hf từng mất phông khi chép sang bản in)
  const font = (l) => l.map((e) => { const c = getComputedStyle(e); return [c.fontFamily, c.fontSize, c.lineHeight, c.color, c.fontWeight].join('/'); });
  const f0 = await page.$$eval(H + '.sheet-ov .hf .slot', font), f1 = await pg.$$eval('.po-page .sheet-ov .hf .slot', font);
  expect.deepEqual([...new Set(f1)].sort(), [...new Set(f0)].sort(), 'phông chữ trên bản in');
  const pr = await pg.$$eval('.po-page', (l) => l.map((e) => [e.querySelectorAll('.hf.hdr .hf-ln').length > 0, e.querySelectorAll('.hf-shapes [data-hs]').length, [...e.querySelectorAll('.hf-draw')].filter((x) => getComputedStyle(x).display !== 'none').length]));
  expect.equal(JSON.stringify(pr), JSON.stringify([[false, 0, 0], [true, 0, 0], [true, 0, 0], [true, 1, 0]]), 'trang bìa rồi ba trang');
  if (browser.browserType().name() === 'chromium') {
    const f = join(out, 'hf-free-more.pdf'); writeFileSync(f, await pg.pdf({ preferCSSPageSize: true, printBackground: false })); // tắt "in nền": dải màu, nét kẻ vẫn phải in
    execFileSync('pdftoppm', ['-r', '96', '-png', f, join(out, 'hf-free-more')]);
    const px = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json
from PIL import Image
r = []
for k in (2, 3, 4):
    m = Image.open(f'{sys.argv[1]}-{k}.png').convert('RGB').crop((0, 0, 793, 260)); d = m.getdata()
    n = lambda c: sum(1 for p in d if all(abs(p[i] - c[i]) < 24 for i in range(3)))
    r.append([n((192, 0, 0)), n((15, 118, 110))])
print(json.dumps(r))`, join(out, 'hf-free-more')]).toString());
    expect.ok(px[1][0] > 1500 && px[1][1] === 0 && px[2][1] > 10000, 'màu trên bản in: ' + JSON.stringify(px));
  }
  await pg.close();

  if (browser.browserType().name() !== 'chromium') return;
  step('màn hình cảm ứng: vẽ, kéo hình bằng ngón tay, trang không trôi');
  const cx = await browser.newContext({ viewport: { width: 1280, height: 800 }, hasTouch: true }), p = await cx.newPage(); await p.goto(baseURL + '#writer'); await p.waitForSelector('.body-ed');
  const cdp = await cx.newCDPSession(p), T = async (type, x, y) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: type === 'touchEnd' ? [] : [{ x, y }] });
  const drag = async (x, y, dx, dy) => { await T('touchStart', x, y); for (let i = 1; i <= 6; i++) { await T('touchMove', x + (dx * i) / 6, y + (dy * i) / 6); await p.waitForTimeout(16); } await T('touchEnd'); await p.waitForTimeout(250); };
  await p.dblclick(H + '.sheet-ov >> nth=0 >> .hf.hdr'); await p.waitForSelector(H + '.hf.hdr.editing'); await p.waitForTimeout(200);
  await p.locator(`:is(${H}.ribbon, .t-bar) button:visible`).filter({ hasText: /^Chữ nhật$/ }).first().tap();
  const scr = () => p.$eval(H + '.canvas, ' + H + '.stage', (e) => e.scrollTop).catch(() => 0), s0 = await scr();
  const box = await p.locator(H + '.hf.hdr.editing').boundingBox(); await drag(box.x + 60, box.y + 40, 90, 50);
  const R = () => p.$eval(H + '.sheet-ov .hf-shapes [data-hs] rect, ' + H + '.sheet .hf-shapes [data-hs] rect', (e) => { const r = e.getBoundingClientRect(); return [r.left, r.top, r.width, r.height].map(Math.round); });
  const r0 = await R(); expect.ok(Math.abs(r0[2] - 90) <= 8 && Math.abs(r0[3] - 50) <= 8, 'vẽ bằng ngón tay: ' + r0);
  await p.keyboard.press('Escape'); await drag(r0[0], r0[1] + 25, 40, 20); const r1 = await R();
  expect.ok(Math.abs(r1[0] - r0[0] - 40) <= 8 && Math.abs(r1[1] - r0[1] - 20) <= 8, `kéo bằng ngón tay: ${r0} → ${r1}`); expect.equal(await scr(), s0, 'trang không trôi khi vẽ');
  await cx.close();
};
