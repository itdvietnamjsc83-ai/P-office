/* 31/12/2026 – Mọi thứ trong đầu/chân trang chỉnh được đậm nhạt (chữ, ảnh, hình vẽ, dải màu, đường kẻ, bảng); ảnh bấm chọn, kéo đổi cỡ, đặt tự do;
   chuột phải chỉ có lệnh của đối tượng; Hoàn tác; lưu DOCX mở lại giữ đủ và chỉnh tiếp được; bản in có đủ. */
const { join } = require('node:path'); const fs = require('node:fs'); const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden]) ', hf = H + '.sheet-ov[data-hk="0"] .hf.hdr', PNG = join(out, 'logo-fade.png');
  execFileSync('python3', ['-c', `from PIL import Image;import sys;Image.new('RGB',(200,100),(200,30,30)).save(sys.argv[1])`, PNG]);
  const btn = (l) => page.locator(`${H}.ribbon button`).filter({ hasText: new RegExp(`^${l}$`) }).first();
  const mi = async (...items) => { for (const it of items) await page.locator('.pop-menu .pm-label').filter({ hasText: new RegExp(`^${it}`) }).last().click(); };
  const pick = async (b, ...items) => { await btn(b).click(); await mi(...items); };
  const color = async (b, hex) => { await btn(b).click(); await page.locator(`.pop-menu .pm-sw[aria-label*="${hex}"]`).last().click(); };
  const menu = () => page.$$eval('.pop-menu .pm-label', (e) => e.map((x) => x.textContent));
  const st = () => page.evaluate((hf) => { const h = document.querySelector(hf), im = h.querySelector('.slot img'), sh = document.querySelectorAll(hf.replace('.hf.hdr', '.hf-shapes [data-hs] > g[opacity]')); return { txt: getComputedStyle(h.querySelector('.s0 span') ?? h.querySelector('.s0')).color, img: im && [im.style.opacity, im.offsetHeight], band: h.querySelector('.hf-dec')?.style.background, ln: h.querySelector('.hf-ln') && getComputedStyle(h.querySelector('.hf-ln')).backgroundColor, ink: h.style.color, td: h.querySelector('.hf-td')?.style.borderTopColor, sh: Array.from(sh).map((g) => g.getAttribute('opacity')) }; }, hf);
  const edit = async () => { await page.click(H + '.tabs button:has-text("Chèn")'); await page.click(`${H}.ribbon button:has-text("Đầu trang")`); await page.click('.pop-menu .pm-item:has-text("Sửa đầu trang")'); await page.waitForSelector(hf + '.editing'); };
  await page.goto(baseURL + '#writer'); await page.waitForSelector('.body-ed p'); await page.locator(H + '.body-ed p').first().click(); /* trang đầu: bấm giữa thân bài thì trang nào tùy lúc chia trang xong */ await page.keyboard.type('Thân bài');

  step('chữ: chọn một phần rồi làm nhạt 50%; không chọn thì đổi cả đầu trang');
  await edit(); await page.locator(hf + ' > .slot.s0').click(); await page.keyboard.type('CÔNG TY MẪU');
  for (let i = 0; i < 3; i++) await page.keyboard.press('Shift+ArrowLeft');
  await pick('Đậm nhạt', 'Chữ đang chọn', '50%');
  expect.deepEqual(await page.$$eval(hf + ' .s0 span', (e) => e.map((x) => [x.textContent, x.style.color])), [['MẪU', 'rgba(0, 0, 0, 0.5)']]);
  await page.keyboard.press('End');
  await pick('Đậm nhạt', 'Chữ của đầu trang', '35%');
  expect.deepEqual(await page.$$eval(hf + ' .s0 span', (e) => e.map((x) => [x.textContent.replace(/\u200b/g, ''), x.style.color])), [['CÔNG TY ', 'rgba(0, 0, 0, 0.35)'], ['MẪU', 'rgba(0, 0, 0, 0.35)']]);

  step('ảnh: chèn vào ô phải, bấm chọn, kéo nút góc đổi cỡ, làm nhạt; chuột phải chỉ có lệnh của ảnh');
  await page.locator(hf + ' > .slot.s2').click();
  await page.setInputFiles(H + 'input[type=file][accept*="svg"]', PNG); await page.waitForSelector(hf + ' .s2 img');
  await page.waitForTimeout(150); await page.click(hf + ' .s2 img'); await page.waitForSelector(H + '.hf-pic');
  const h0 = (await st()).img[1], c = await page.locator(H + '.hf-pic i[data-c="01"]').boundingBox();
  await page.mouse.move(c.x + 5, c.y + 5); await page.mouse.down(); await page.mouse.move(c.x - 35, c.y + 25, { steps: 4 }); await page.mouse.up(); await page.waitForTimeout(100);
  const h1 = (await st()).img[1]; expect.ok(h1 > h0 + 10, `ảnh lớn lên ${h0} → ${h1}`);
  await page.locator(H + '.hf-pic').click({ button: 'right' }); await page.waitForSelector('.pop-menu');
  expect.deepEqual(await menu(), ['Độ đậm nhạt', 'Cỡ ảnh', 'Đặt tự do trên trang', 'Xóa ảnh']);
  await mi('Độ đậm nhạt', '20%'); expect.deepEqual((await st()).img, ['0.2', h1]);
  await page.screenshot({ path: process.env.SHOT ? process.env.SHOT + '-1.png' : join(out, 'hf-fade-1.png') });

  step('dải màu, đường kẻ, bảng, hình vẽ: mỗi thứ một mức; chữ trên dải tự đổi màu cho đọc được');
  await pick('Kiểu nét', 'Nét đơn'); await color('Màu nét', '#C00000'); await color('Màu dải', '#0F766E');
  expect.equal((await st()).ink, 'rgb(255, 255, 255)');
  await pick('Đậm nhạt', 'Dải màu', '20%'); await pick('Đậm nhạt', 'Đường kẻ, khung', '50%');
  let s = await st(); expect.deepEqual([s.band, s.ln, s.ink], ['rgb(207, 228, 226)', 'rgb(224, 128, 128)', 'rgb(0, 0, 0)']);
  await btn('Kẻ bảng').click(); await page.locator('.pop-menu .hf-pick').nth(9).click(); await pick('Đậm nhạt', 'Bảng', '50%');
  await btn('Chữ nhật').click();
  { const r = await page.$eval(H + '.hf-draw', (e) => { const q = e.getBoundingClientRect(); return [q.left, q.top, q.width / e.width.baseVal.value]; }); const P = (x, y) => [r[0] + x * r[2], r[1] + y * r[2]]; await page.mouse.move(...P(300, 8)); await page.mouse.down(); await page.mouse.move(...P(380, 30), { steps: 3 }); await page.mouse.up(); }
  await pick('Đậm nhạt', 'Hình đang chọn', '35%'); expect.deepEqual((await st()).sh, ['0.35']);
  { const q = await page.locator(H + '.hf-selbox').boundingBox(); await page.mouse.click(q.x + q.width / 2, q.y, { button: 'right' }); } await page.waitForSelector('.pop-menu');
  expect.deepEqual(await menu(), ['Độ đậm nhạt', 'Tô nền', 'Màu nét', 'Độ dày nét', 'Đưa ra sau chữ', 'Xóa hình']); await page.keyboard.press('Escape');

  step('Hoàn tác rồi Làm lại mức đậm nhạt của hình');
  await page.click(H + '.hf-draw', { position: { x: 5, y: 300 }, force: true }).catch(() => 0);
  await page.locator(H + 'button[aria-label^="Hoàn tác"], ' + H + 'button[title^="Hoàn tác"]').first().click(); await page.waitForTimeout(200); expect.deepEqual((await st()).sh, []);
  await page.locator(H + 'button[aria-label^="Làm lại"], ' + H + 'button[title^="Làm lại"]').first().click(); await page.waitForTimeout(200); expect.deepEqual((await st()).sh, ['0.35']);

  step('đặt ảnh tự do: kéo ảnh ra giữa trang, còn nguyên mức nhạt');
  if (!await page.locator(hf + '.editing').count()) await edit();
  await page.click(hf + ' .s2 img'); await page.waitForSelector(H + '.hf-pic');
  const b = await page.locator(H + '.hf-pic').boundingBox(); await page.mouse.move(b.x + b.width / 2, b.y + b.height / 2); await page.mouse.down(); await page.mouse.move(b.x - 150, b.y + 160, { steps: 5 }); await page.mouse.up(); await page.waitForTimeout(150);
  expect.equal(await page.locator(hf + ' .slot img').count(), 0); expect.deepEqual((await st()).sh, ['0.35', '0.2']);
  const pos = () => page.$eval(H + '.sheet-ov[data-hk="0"] .hf-shapes image', (e) => ['x', 'y', 'width', 'height'].map((k) => Math.round(+e.getAttribute(k)))); const p0 = await pos();
  await page.screenshot({ path: process.env.SHOT ? process.env.SHOT + '-2.png' : join(out, 'hf-fade-2.png') });

  step('lưu DOCX: đúng mã Word; mở lại đủ mức và chỉnh về đậm đủ lấy lại màu gốc');
  const f = join(out, 'hf-fade.docx'); const [d] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]); await d.saveAs(f);
  const x = execFileSync('python3', ['-I', '-c', `import zipfile,sys
z=zipfile.ZipFile(sys.argv[1]);print(''.join(z.read(n).decode() for n in z.namelist() if n.startswith('word/header')))`, f], { maxBuffer: 1e8 }).toString();
  for (const q of ['<w14:alpha w14:val="65000"/>', '<a:alphaModFix amt="20000"/>', '<a:alpha val="35000"/>', 'w:fill="CFE4E2"', 'w:color="E08080"', 'Ảnh đầu chân trang']) expect.ok(x.includes(q), 'tệp có ' + q);
  execFileSync('python3', ['-c', 'import docx,sys; docx.Document(sys.argv[1])', f]);
  const before = await st();
  await page.goto('about:blank'); await page.goto(baseURL); const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(f); await page.waitForSelector(hf);
  await page.waitForTimeout(400); s = await st(); expect.deepEqual(s, before); expect.ok((await pos()).every((v, i) => Math.abs(v - p0[i]) <= 1), 'ảnh đúng chỗ cũ');
  await edit(); await pick('Đậm nhạt', 'Dải màu', '100%'); await pick('Đậm nhạt', 'Đường kẻ, khung', '100%'); await pick('Đậm nhạt', 'Chữ của đầu trang', '100%');
  s = await st(); expect.deepEqual([s.band, s.ln, s.ink, s.txt], ['rgb(15, 118, 110)', 'rgb(192, 0, 0)', 'rgb(255, 255, 255)', 'rgb(0, 0, 0)']);

  step('đưa ảnh trở lại dòng chữ, xóa bằng Delete; xem trước khi in có hình nhạt');
  await page.locator(H + '.hf-draw [data-fill]').last().click({ button: 'right', force: true }); await mi('Đưa vào dòng chữ'); await page.waitForSelector(hf + ' .slot img');
  await page.click(hf + ' .slot img'); await page.waitForSelector(H + '.hf-pic'); await page.keyboard.press('Delete'); await page.waitForTimeout(150); expect.equal(await page.locator(hf + ' .slot img').count(), 0);
  await page.keyboard.press('Escape'); await page.keyboard.press('ControlOrMeta+p'); await page.waitForSelector(H + '.print-preview');
  await page.waitForFunction((H) => document.querySelector(H + '.print-preview .hf-shapes g[opacity="0.35"]'), H, { timeout: 6000 });
};
