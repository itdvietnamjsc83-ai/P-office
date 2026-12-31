/* Hình vẽ trên Slide dùng chung thẻ Định dạng hình và bảng chuột phải với Sheet, Writer: tô chuyển màu, tô bằng ảnh, trong suốt, viền, bóng đổ, đổi hình, màu và vị trí chữ,
   kích thước, nhóm; lưu PPTX mở lại còn nguyên; chép hình Sheet sang Slide và ngược lại vẫn là hình sửa được. */
const { execFileSync } = require('node:child_process'), { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  page.setDefaultTimeout(8000); await page.context().grantPermissions(['clipboard-read', 'clipboard-write'], { origin: new URL(baseURL).origin });
  await page.setViewportSize({ width: 1500, height: 860 }); await page.goto(baseURL + '#slide');
  const H = '.doc-host:not([hidden]) ', st = H + '.slide-stage .slide'; await page.waitForSelector(st);
  const shot = async (n) => { if (process.env.SHOT) await page.screenshot({ path: `${process.env.SHOT}-${n}.png` }); };
  const tab = (t) => page.click(`${H}.tabs button:text-is("${t}")`), rb = async (l) => { await page.locator(`${H}.ribbon button`, { hasText: l }).first().click(); await page.waitForTimeout(120); };
  const it = (l) => page.locator('.pop-menu .pm-item:visible', { hasText: l }).last(), sh = (n) => page.locator(`${st} > .sl-shape`).nth(n), tick = () => page.waitForTimeout(150);
  const lib = async (name) => { await tab('Chèn'); await rb('Hình khối'); await page.click(`.pm-item[title="${name}"]`); await page.keyboard.press('Enter'); await tick(); };
  const col = (c) => page.locator(`.pop-menu [title*="${c}"]:visible`).last().click(), html = (n) => sh(n).innerHTML();
  const labels = () => page.locator('.pop-menu .pm-label').allInnerTexts();
  const save = async (f) => { const [d] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('Control+s')]); await d.saveAs(join(out, f)); return join(out, f); };
  const xml = (f) => execFileSync('python3', ['-I', '-c', `import zipfile,sys
z=zipfile.ZipFile(sys.argv[1]); print(''.join(z.read(n).decode() for n in sorted(z.namelist()) if n.startswith('ppt/slides/slide'))); print([n for n in z.namelist() if 'media' in n])`, f], { encoding: 'utf8' });

  step('Thẻ Định dạng hình: tô chuyển màu, bóng đổ, đường viền, đổi hình');
  await page.click(H + '.slide-stage', { position: { x: 5, y: 5 } }); await page.keyboard.press('Control+m'); await tick();
  await lib('Hình chữ nhật'); await tab('Định dạng hình'); await shot(1);
  await rb('Tô chuyển màu'); await it('Tối dần xuống dưới').click(); await tick(); expect.ok((await html(0)).includes('linearGradient'));
  await rb('Bóng đổ'); await it('Dưới bên phải').click(); await tick(); expect.match(await sh(0).evaluate((e) => e.outerHTML), /drop-shadow/);
  await rb('Đổi hình'); await page.click('.pm-item[title="Lục giác"]'); await tick();

  step('Chuột phải: chỉ lệnh của hình; thêm chữ, màu chữ, vị trí chữ; Hoàn tác');
  await sh(0).click({ button: 'right' }); const m = await labels(); await shot(2);
  for (const w of ['Thêm chữ vào hình', 'Tô màu hình', 'Tô chuyển màu', 'Tô bằng ảnh…', 'Độ trong suốt', 'Bỏ màu nền', 'Đường viền hình', 'Bóng đổ', 'Đổi hình', 'Thứ tự lớp', 'Xoay, lật', 'Kích thước…', 'Xóa hình']) expect.ok(m.includes(w), 'thiếu ' + w);
  expect.ok(!m.some((x) => /trang chiếu|Bố cục|Trang mới|Định dạng nền/.test(x)), String(m));
  await it('Thêm chữ vào hình').click(); await page.waitForTimeout(250); await page.keyboard.type('Bước một'); await page.keyboard.press('Escape'); await tick(); expect.equal((await sh(0).innerText()).trim(), 'Bước một');
  await sh(0).click({ button: 'right' }); await it('Màu chữ').click(); await col('#FFC000'); await tick(); expect.match(await html(0), /rgb\(255, 192, 0\)|#FFC000/i);
  await sh(0).click({ button: 'right' }); await it('Vị trí chữ').click(); await it('Dưới cùng').click(); await tick();
  const low = () => sh(0).evaluate((e) => { const r = e.getBoundingClientRect(), g = document.createRange(); g.selectNodeContents(e.querySelector('.rt')); const q = g.getBoundingClientRect(); return (q.bottom - r.top) / r.height; }); expect.ok((await low()) > 0.85, 'chữ chưa xuống dưới');
  await page.keyboard.press('Control+z'); await tick(); expect.ok((await low()) < 0.85); await page.keyboard.press('Control+y'); await tick(); expect.ok((await low()) > 0.85);

  step('Tô bằng ảnh, bỏ ảnh; đặt kích thước 5 × 8 cm; nhóm hai hình, tô cả nhóm');
  await lib('Hình thoi'); await tab('Định dạng hình');
  const png = join(out, 'sfill.png'); execFileSync('python3', ['-I', '-c', `import zlib,struct,sys
def ch(t,d): return struct.pack('>I',len(d))+t+d+struct.pack('>I',zlib.crc32(t+d))
open(sys.argv[1],'wb').write(b'\\x89PNG\\r\\n\\x1a\\n'+ch(b'IHDR',struct.pack('>IIBBBBB',4,4,8,2,0,0,0))+ch(b'IDAT',zlib.compress(b''.join(b'\\0'+bytes([30,160,60])*4 for _ in range(4))))+ch(b'IEND',b''))`, png]);
  const img = async () => { await rb('Tô bằng ảnh'); const [fc] = await Promise.all([page.waitForEvent('filechooser'), it('Chọn ảnh từ máy').click()]); await fc.setFiles(png); await page.waitForSelector(st + ' pattern image', { state: 'attached' }); };
  await img(); await rb('Tô màu hình'); await it('Không tô màu').click(); await tick(); expect.equal(await page.locator(st + ' pattern').count(), 0); await img();
  await sh(1).click({ button: 'right' }); await it('Kích thước…').click(); await page.locator('.shp-size input').nth(0).fill('5'); await page.locator('.shp-size input').nth(1).fill('8'); await page.locator('button.btn.primary:text-is("Đồng ý"):visible').last().click(); await tick();
  const r = await sh(1).boundingBox(); expect.ok(Math.abs(r.width / r.height - 1.6) < 0.02, JSON.stringify(r)); await shot(3);
  await page.mouse.move(r.x + r.width / 2, r.y + r.height / 2); await page.mouse.down(); await page.mouse.move(r.x + r.width / 2 + 220, r.y + r.height / 2 + 60, { steps: 4 }); await page.mouse.up(); await tick();
  const f1 = await save('ss1.pptx'), x1 = xml(f1); for (const w of [/<a:gradFill/, /<a:blipFill|<p:blipFill/, /<a:outerShdw/, /prst="hexagon"/, /anchor="b"/, /FFC000/, /media/]) expect.match(x1, w);

  step('Mở lại tệp: hình, tô, bóng, chữ còn nguyên; sửa một hình rồi lưu, hình kia giữ nguyên XML');
  const look = async () => page.$$eval(`${st} > .sl-shape`, (l) => l.map((e) => [!!e.querySelector('linearGradient'), !!e.querySelector('pattern image'), /drop-shadow/.test(e.outerHTML), e.textContent.trim(), Math.round(e.offsetWidth), Math.round(e.offsetHeight)]));
  const l0 = await look(); await page.goto('about:blank'); await page.goto(baseURL); { const [c] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await c.setFiles(f1); } await page.waitForSelector(st); await page.waitForTimeout(400);
  await page.locator(H + '.thumbs .thumb').nth(1).click(); await tick(); expect.deepEqual(await look(), l0);
  await sh(1).click(); await tab('Định dạng hình'); await rb('Đường viền'); await col('#C00000'); await tick(); const x2 = xml(await save('ss2.pptx'));
  const sp = (x, g) => x.split('<p:sp>').find((q) => q.includes(`prst="${g}"`)).split('</p:sp>')[0]; expect.equal(sp(x2, 'hexagon'), sp(x1, 'hexagon')); expect.match(sp(x2, 'diamond'), /C00000/);

  step('Chọn hai hình, nhóm; bảng chuột phải của nhóm tô được cả nhóm; bỏ nhóm');
  await page.click(st + ' > .sl-shape >> nth=0'); await page.keyboard.down('Shift'); await sh(1).click(); await page.keyboard.up('Shift'); await page.keyboard.press('Control+g'); await tick(); expect.equal(await page.locator(`${st} > .sl-shape`).count(), 1);
  { const b = await sh(0).boundingBox(); await page.mouse.click(b.x + b.width * 0.3, b.y + b.height * 0.35, { button: 'right' }); } const g = await labels(); expect.ok(g.includes('Xóa nhóm hình') && g.includes('Tô màu hình') && !g.includes('Thêm chữ vào hình'), String(g));
  await it('Tô màu hình').click(); await col('#00B050'); await tick(); expect.equal(await page.locator(`${st} linearGradient, ${st} pattern`).count(), 0); await page.keyboard.press('Control+z'); await tick(); await page.keyboard.press('Control+Shift+g'); await tick(); expect.equal(await page.locator(`${st} > .sl-shape`).count(), 2);

  step('Chép hình Slide sang Sheet, chép hình Sheet về Slide: vẫn là hình, đúng cỡ, sửa được');
  await page.keyboard.press('Escape'); await page.click(H + '.slide-stage', { position: { x: 5, y: 5 } }); await sh(0).click(); await page.keyboard.press('Control+c'); await page.waitForTimeout(400);
  const cm = async () => { await tab('Định dạng hình'); return page.locator(`${H}.ribbon input`).evaluateAll((l) => l.map((e) => e.value).filter((v) => /^\d+,\d\d$/.test(v))); }; const c0 = await cm();
  await page.goto('about:blank'); await page.goto(baseURL + '#sheet'); await page.waitForSelector(H + '.cells td'); await page.click(H + 'td[data-a="B2"]'); await page.keyboard.press('Control+v'); await page.waitForSelector(H + '.sh-pic.shp'); await tick();
  const c1 = await cm(); expect.ok(c0.length === 2 && c0.every((v, i) => Math.abs(parseFloat(v.replace(',', '.')) - parseFloat(c1[i].replace(',', '.'))) < 0.06), JSON.stringify([c0, c1])); await shot(4);
  const o = await page.locator(H + '.sh-pic.shp').evaluate((e) => [e.textContent.trim(), !!e.querySelector('linearGradient'), /drop-shadow/.test(e.outerHTML)]); expect.deepEqual(o, ['Bước một', true, true]);
  await page.locator(H + '.sh-pic.shp').click(); await page.keyboard.press('Control+c'); await page.waitForTimeout(500);
  await page.goto('about:blank'); await page.goto(baseURL + '#slide'); await page.waitForSelector(st); await page.click(H + '.slide-stage', { position: { x: 5, y: 5 } }); await page.keyboard.press('Control+v'); await page.waitForSelector(st + ' > .sl-shape linearGradient', { state: 'attached' }); await tick();
  const c2 = await cm(); expect.ok(c0.every((v, i) => Math.abs(parseFloat(v.replace(',', '.')) - parseFloat(c2[i].replace(',', '.'))) < 0.06), JSON.stringify([c0, c2])); expect.equal((await sh(0).innerText()).trim(), 'Bước một'); await shot(5);
};
