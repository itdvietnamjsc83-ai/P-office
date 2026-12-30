/* W169: đầu/chân trang thiết kế tự do – kiểu nét, khung, dải màu, hình vẽ, bảng, chia cột, cách mép nhập tay; Hoàn tác, lưu mẫu,
   lưu DOCX rồi mở lại giữ đủ và vẫn sửa được; xem trước khi in có đủ. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  await page.evaluate(() => {
    localStorage.removeItem('poffice.writer.hfTemplates');
    const ed = document.querySelector('.body-ed');
    ed.innerHTML = '<p>Trang một</p><div class="brk" data-brk="page" contenteditable="false"><span>Ngắt trang</span></div><p>Trang hai</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  const H = '.doc-host:not([hidden]) ';
  const btn = (l) => page.locator(`${H}.ribbon button`).filter({ hasText: new RegExp(`^${l}$`) }).first();
  const pick = async (b, ...items) => { await btn(b).click(); for (const it of items) { const m = page.locator('.pop-menu .pm-label').filter({ hasText: new RegExp(`^${it}$`) }).last(); await m.click(); } };
  const color = async (b, hex) => { await btn(b).click(); await page.locator(`.pop-menu .pm-sw[aria-label*="${hex}"]`).last().click(); };
  const open = async (part) => { await page.click(H + '.tabs button:has-text("Chèn")'); await page.click(`${H}.ribbon button:has-text("${part}")`); await page.click(`.pop-menu .pm-item:has-text("Sửa ${part.toLowerCase()}")`); await page.waitForSelector(H + '.hf.editing'); };
  const slot = (i) => page.locator(`${H}.hf.editing > .slot.s${i}`);
  const type = async (i, t) => { await slot(i).click(); await page.keyboard.press('ControlOrMeta+a'); await page.keyboard.press('Delete'); await page.keyboard.type(t); };
  const sides = (p) => page.$$eval(`${H}.hf.${p}`, (e) => e.map((x) => Array.from(new Set(Array.from(x.querySelectorAll('.hf-ln')).map((l) => l.dataset.side))).sort().join('')));
  /** kéo trên trang đang sửa, tọa độ theo px của trang giấy */
  const dragOn = async (a, b, mid = []) => {
    const r = await page.$eval(H + '.hf-draw', (e) => { const q = e.getBoundingClientRect(); return { x: q.left, y: q.top, k: q.width / e.width.baseVal.value }; });
    const P = (q) => [r.x + q[0] * r.k, r.y + q[1] * r.k];
    await page.mouse.move(...P(a)); await page.mouse.down(); for (const m of mid) await page.mouse.move(...P(m), { steps: 3 }); await page.mouse.move(...P(b), { steps: 4 }); await page.mouse.up();
  };
  const shapes = () => page.$$eval(`${H}.sheet-ov[data-hk="0"] .hf-shapes [data-hs], ${H}.sheet[data-hk="0"] .hf-shapes [data-hs]`, (e) => e.map((x) => x.dataset.hs).sort());

  step('kiểu nét, độ dày, màu, vị trí: khung nét đôi màu đỏ');
  await open('Đầu trang');
  await type(0, 'CÔNG TY A'); await type(2, 'Trang ');
  await btn('Số trang tại con trỏ').click();
  await pick('Kiểu nét', 'Nét đôi'); await pick('Độ dày', '1,5 pt'); await color('Màu nét', '#C00000'); await pick('Vị trí', 'Khung chữ nhật');
  const s1 = await sides('hdr');
  expect.ok(s1.length >= 2 && s1.every((x) => x === 'blrt'), 'mọi trang có khung bốn cạnh: ' + s1);
  const ln = await page.$$eval(H + '.sheet-ov[data-hk="0"] .hf.hdr .hf-ln[data-side="t"]', (e) => e.map((x) => [Math.round(x.offsetHeight), getComputedStyle(x).backgroundColor]));
  expect.equal(JSON.stringify(ln), JSON.stringify([[2, 'rgb(192, 0, 0)'], [2, 'rgb(192, 0, 0)']]), 'hai nét 1,5 pt = 2 px');
  expect.match(await page.textContent(H + '.sheet-ov[data-hk="0"] .hf.hdr .s0'), /CÔNG TY A/);
  step('đủ mọi kiểu nét, mọi vị trí vẽ ra được');
  for (const l of ['Nét đơn', 'Nét ba', 'Nét đứt', 'Nét chấm', 'Gạch chấm', 'Dày trên, mảnh dưới', 'Mảnh trên, dày dưới', 'Lượn sóng']) { await pick('Kiểu nét', l); expect.ok((await page.$$(H + '.sheet-ov[data-hk="0"] .hf.hdr .hf-ln')).length >= 4, l); }
  for (const [l, w] of [['Một nét sát thân trang', 'b'], ['Một nét phía mép giấy', 't'], ['Trên và dưới', 'bt'], ['Bên trái', 'l'], ['Bên phải', 'r'], ['Hai bên', 'lr'], ['Khung chữ nhật', 'blrt']]) { await pick('Vị trí', l); expect.equal((await sides('hdr'))[0], w, l); }
  await pick('Kiểu nét', 'Nét đôi');

  step('dải màu, màu chữ, cỡ dải nhập tay, hết bề ngang trang');
  await color('Màu dải', '#0F766E');
  await btn('Cỡ dải').click(); await page.locator('.pop-menu .pm-item:has-text("Nhập số khác")').click();
  await page.locator('.dlg input').fill('7,5'); await page.click('.dlg button:has-text("Đồng ý")');
  const b0 = await page.$eval(H + '.sheet-ov[data-hk="0"] .hf.hdr', (e) => [e.style.paddingTop, getComputedStyle(e).color, e.querySelector('.hf-dec').offsetWidth === e.offsetWidth]);
  expect.equal(JSON.stringify(b0), JSON.stringify(['16px', 'rgb(255, 255, 255)', true]), 'chừa 10 px + nét đôi 6 px, chữ trắng');
  await pick('Cỡ dải', 'Hết bề ngang trang giấy');
  expect.ok(await page.$eval(H + '.sheet-ov[data-hk="0"]', (o) => { const a = o.getBoundingClientRect(), d = o.querySelector('.hf.hdr .hf-dec').getBoundingClientRect(); return Math.abs(a.left - d.left) < 1.5 && Math.abs(a.right - d.right) < 1.5; }), 'dải màu chạm hai mép giấy');
  await page.screenshot({ path: join(out, 'writer-hf-free-1.png') });
  await pick('Cỡ dải', 'Rộng bằng vùng chữ');

  step('vẽ: đường thẳng gần ngang tự nắn thẳng, chữ nhật có nền, nét bút; kéo dời, đổi cỡ, xóa, Hoàn tác');
  await btn('Đường thẳng').click(); await dragOn([120, 30], [400, 34]);
  await btn('Chữ nhật').click(); await dragOn([500, 12], [560, 32]);
  await btn('Bút').click(); await dragOn([600, 20], [680, 24], [[620, 10], [640, 30], [660, 10]]);
  expect.equal((await shapes()).join(), 'hdr0,hdr1,hdr2');
  const l0 = await page.$eval(H + '.sheet-ov[data-hk="0"] [data-hs="hdr0"] line', (e) => [e.getAttribute('y1') === e.getAttribute('y2'), Math.round(e.getAttribute('x2') - e.getAttribute('x1'))]);
  expect.equal(l0[0], true, 'đường thẳng nằm ngang'); expect.ok(Math.abs(l0[1] - 280) <= 2, 'dài ' + l0[1]);
  expect.equal(await page.$$eval(H + '.sheet-ov .hf-shapes [data-hs="hdr2"]', (e) => e.length), 2, 'hình lặp lại ở mọi trang');
  await page.keyboard.press('Escape'); // thôi vẽ, chưa đóng đầu trang
  expect.ok(await page.$(H + '.hf.editing'), 'Esc lần đầu chỉ thôi vẽ');
  const rx = () => page.$eval(H + '.sheet-ov[data-hk="0"] [data-hs="hdr1"] rect', (e) => ['x', 'y', 'width', 'height'].map((k) => Math.round(+e.getAttribute(k))));
  const r0 = await rx();
  await dragOn([500, 22], [540, 172]);
  const r1 = await rx();
  expect.ok(Math.abs(r1[0] - r0[0] - 40) <= 2 && Math.abs(r1[1] - r0[1] - 150) <= 2, 'kéo dời: ' + r0 + ' → ' + r1);
  await dragOn([r1[0] + r1[2], r1[1] + r1[3]], [r1[0] + r1[2] + 30, r1[1] + r1[3] + 20]);
  const r2 = await rx();
  expect.ok(Math.abs(r2[2] - r1[2] - 30) <= 2 && Math.abs(r2[3] - r1[3] - 20) <= 2 && r2[0] === r1[0], 'kéo góc đổi cỡ: ' + r2);
  await color('Tô nền', '#FFFF00');
  await pick('Nét vẽ', 'Nét ba');
  await page.keyboard.press('Delete');
  expect.equal((await shapes()).join(), 'hdr0,hdr1', 'Delete xóa hình đang chọn');
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForFunction((h) => document.querySelectorAll(h + '.sheet-ov[data-hk="0"] .hf-shapes [data-hs]').length === 3, H);
  expect.ok((await page.$$(H + '.sheet-ov[data-hk="0"] [data-hs="hdr1"] rect')).length >= 4, 'Hoàn tác trả lại hình nền vàng, nét ba');

  step('bảng: kẻ 3 cột × 2 hàng, gõ chữ, kẻ chéo, tô nền, thêm cột');
  await btn('Kẻ bảng').click(); await page.locator('.pop-menu .pm-item[aria-label="3 cột × 2 hàng"]').click();
  const td = (i) => page.locator(H + '.sheet-ov[data-hk="0"] .hf.hdr .hf-tb .slot').nth(i);
  await td(0).click(); await page.keyboard.type('Mã số'); await page.keyboard.press('Tab'); await page.keyboard.type('BM-01');
  await pick('Sửa bảng', 'Kẻ chéo ô xuống');
  await td(2).click(); await btn('Sửa bảng').click(); await page.locator('.pop-menu .pm-item').filter({ hasText: /^Tô nền ô$/ }).click(); await page.locator('.pop-menu .pm-sw[aria-label*="#FFC000"]').last().click();
  await td(2).click(); await pick('Sửa bảng', 'Thêm cột bên phải');
  const tb = await page.$$eval(H + '.sheet-ov[data-hk="1"] .hf-tb .hf-tr', (e) => e.map((r) => Array.from(r.children).map((c) => c.textContent.replace(/\u200b/g, '') + (c.querySelector('.hf-dg') ? '/' : '') + (c.style.background ? '*' : ''))));
  expect.equal(JSON.stringify(tb), JSON.stringify([['Mã số', 'BM-01/', '*', ''], ['', '', '', '']]), 'bảng hiện đủ ở trang hai');
  await page.screenshot({ path: join(out, 'writer-hf-free-2.png') });

  step('chân trang: chia hai cột, lượn sóng, cách mép 17,5 mm');
  await page.keyboard.press('Escape'); await page.waitForSelector(H + '.hf.editing', { state: 'detached' });
  await open('Chân trang');
  await type(1, 'Phòng Kế hoạch');
  await pick('Chia cột', 'Hai cột: trái, phải');
  expect.match(await slot(0).textContent(), /Phòng Kế hoạch/, 'chữ của cột bỏ đi chuyển sang cột còn lại');
  await pick('Kiểu nét', 'Lượn sóng');
  await btn('Cách mép').click(); await page.locator('.pop-menu .pm-item:has-text("Nhập số khác")').click();
  await page.locator('.dlg input').fill('17,5'); await page.click('.dlg button:has-text("Đồng ý")');
  expect.ok(Math.abs(parseFloat(await page.$eval(H + '.hf.ftr', (e) => e.style.bottom)) - 66.14) < 0.1, 'cách mép dưới 17,5 mm');
  await btn('Mũi tên').click(); await dragOn([200, 1090], [300, 1060]);
  await page.keyboard.press('Escape'); await page.keyboard.press('Escape'); await page.waitForSelector(H + '.hf.editing', { state: 'detached' });

  const look = () => page.evaluate((h) => { const o = document.querySelector(h + '.sheet-ov[data-hk="0"]'), q = (p) => { const e = o.querySelector('.hf.' + p); return { cls: e.className.replace(/ hf-mode| editing/g, ''), txt: Array.from(e.querySelectorAll('.slot')).map((s) => s.textContent.replace(/\u200b/g, '').trim()), h: e.offsetHeight, w: e.offsetWidth, ln: Array.from(e.querySelectorAll('.hf-ln')).map((l) => [l.dataset.side, l.offsetHeight > l.offsetWidth ? l.offsetWidth : l.offsetHeight, l.style.backgroundImage.slice(0, 40), l.style.background.slice(0, 20)]), bg: e.querySelector('.hf-dec')?.style.background, ink: getComputedStyle(e).color, td: Array.from(e.querySelectorAll('.hf-td')).map((d) => [d.style.background, d.style.border, !!d.querySelector('.hf-dg'), Math.round(d.offsetWidth)]) }; };
    return { hdr: q('hdr'), ftr: q('ftr'), sh: Array.from(document.querySelectorAll(h + '[data-hk="0"] .hf-shapes [data-hs]')).map((g) => { const b = g.getBBox(); return [g.dataset.hs, Math.round(b.x), Math.round(b.y), Math.round(b.width), Math.round(b.height), g.querySelector('[stroke]').getAttribute('stroke').toUpperCase(), g.querySelectorAll('line, rect, path').length, !!g.closest('.sheet')]; }) }; }, H);
  const a = await look();
  step('lưu DOCX: viền, nền, bảng lồng, hình vẽ là đối tượng thật của Word');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const saved = join(out, 'writer-hf-free.docx'); await dl.saveAs(saved);
  const j = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, re, zipfile
import xml.dom.minidom as M
z = zipfile.ZipFile(sys.argv[1]); r = {}
for n in z.namelist():
    if n.endswith('.xml'): M.parseString(z.read(n))
    if re.match(r'word/(header|footer)[^/]*\\.xml$', n):
        x = z.read(n).decode()
        k = 'h' if 'BM-01' in x else 'f' if 'Phòng Kế hoạch' in x else None
        if k: r[k] = [len(re.findall('<w:tbl>', x)), 'w:val="double" w:sz="12"' in x, 'w:fill="0F766E"' in x, 'w:tl2br' in x, x.count('<wps:wsp>'), 'cmpd="tri"' in x, 'w:val="wave"' in x, 'tailEnd' in x]
print(json.dumps(r))`, saved]).toString());
  expect.equal(JSON.stringify(j), JSON.stringify({ h: [2, true, true, true, 3, true, false, false], f: [1, false, false, false, 1, true, true, true] }));

  step('mở lại: giống hệt lúc lưu, lưu lần nữa phần không sửa giữ nguyên, vẫn sửa được');
  const fcP = page.waitForEvent('filechooser');
  await page.keyboard.press('ControlOrMeta+o');
  await (await fcP).setFiles(saved);
  await page.waitForFunction((h) => /writer-hf-free/.test(document.title) && document.querySelector(h + '.hf.hdr .hf-tb'), H);
  await page.waitForTimeout(400);
  const b = await look();
  expect.equal(JSON.stringify(b, null, 1), JSON.stringify(a, null, 1), 'sau khi mở lại');
  await page.dblclick(H + '.sheet-ov[data-hk="0"] .hf.hdr');
  await page.waitForSelector(H + '.hf.hdr.editing');
  await pick('Vị trí', 'Trên và dưới');
  expect.equal((await sides('hdr'))[0], 'bt');
  await dragOn([200, a.sh.find((x) => x[0] === 'hdr0')[2]], [200, 60]);
  expect.equal((await shapes()).length, 4, 'dời hình đọc từ tệp');

  step('Lưu mẫu giữ cả hình vẽ, bảng; áp lại từ Mẫu có sẵn');
  await btn('Lưu mẫu').click(); await page.locator('.dlg input').fill('Mẫu đủ'); await page.click('.dlg button:has-text("Lưu mẫu")');
  const t = await page.evaluate(() => JSON.parse(localStorage.getItem('poffice.writer.hfTemplates'))[0]);
  expect.ok(t.x.sh.length === 3 && t.x.tb.t.length === 2 && t.x.fill === '#0F766E' && t.x.ln.p === 'tb', JSON.stringify(t).slice(0, 300));
  await pick('Mẫu có sẵn', 'Trống');
  expect.equal((await sides('hdr'))[0], '');
  await pick('Kẻ bảng', 'Bỏ bảng');
  expect.equal(await page.$(H + '.hf-tb'), null);
  await pick('Mẫu có sẵn', 'Mẫu đủ');
  expect.ok((await sides('hdr'))[0] === 'bt' && (await page.$(H + '.hf-tb')) && (await shapes()).length === 4, 'mẫu trả lại đủ');
  await page.keyboard.press('Escape'); await page.keyboard.press('Escape');

  step('xem trước khi in: đủ khung, bảng, hình; không có lớp sửa');
  await page.keyboard.press('ControlOrMeta+p');
  await page.waitForTimeout(1200);
  await page.screenshot({ path: join(out, 'writer-hf-free-3.png') });
};
