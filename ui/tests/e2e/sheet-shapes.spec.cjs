/* Hình vẽ trên Sheet: chèn từ Hình khối và Hộp văn bản, gõ chữ, tô, viền, bóng, xoay, đổi hình, đổi cỡ, nhóm, bám theo ô, chuột phải chỉ có lệnh của hình,
   chép dán, hoàn tác, bản in giống màn hình, lưu XLSX rồi mở lại; mở hình của Excel, chỉ vá phần đã sửa. */
const { execFileSync } = require('node:child_process'), { join } = require('node:path');
const { sheetKit } = require('./lib/sheet.cjs');
module.exports = async ({ page, browser, baseURL, expect, step, out }) => {
  page.setDefaultTimeout(8000);
  const K = sheetKit({ page, out }), H = K.H, S = H + '.sh-pic.shp', shot = async (n) => { if (process.env.SHOT) await page.screenshot({ path: `${process.env.SHOT}-${n}.png` }); };
  const drw = (f) => execFileSync('python3', ['-I', '-c', `import zipfile,sys
z=zipfile.ZipFile(sys.argv[1]); print(z.read('xl/drawings/drawing1.xml').decode())`, f], { encoding: 'utf8' });
  const box = (n = 0) => page.locator(S).nth(n).boundingBox(), sub = async (a, b) => { await K.mi(a).click(); await page.waitForTimeout(150); await page.locator('.pop-menu button:visible', { hasText: b }).last().click(); await page.waitForTimeout(150); };
  const menuAt = async (n = 0) => { const b = await box(n); await page.mouse.click(b.x + b.width / 2, b.y + 6, { button: 'right' }); await page.waitForSelector('.pop-menu'); };
  const insert = async (name) => { await K.tab('Chèn'); await K.rb('Hình khối'); await page.locator(`.pop-menu .pm-item[title="${name}"]`).click(); await page.keyboard.press('Enter'); await page.waitForTimeout(200); };
  const drag = async (x, y, dx, dy) => { await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x + dx / 2, y + dy / 2); await page.mouse.move(x + dx, y + dy); await page.mouse.up(); await page.waitForTimeout(150); };
  await page.goto(baseURL + '#sheet'); await page.waitForSelector('.cells td');
  const f = K.make('sp0.xlsx', `for r in range(1,40): s.append(['Hàng %d'%r, r, r*2])`);
  await K.open(f); await page.waitForFunction(() => [...document.querySelectorAll('td[data-a="A1"]')].some((t) => t.textContent.includes('Hàng 1')));

  step('Chèn hình bo góc tại ô đang chọn, mở thẻ Định dạng hình, gõ thẳng chữ vào hình');
  await K.go('E3'); await insert('Chữ nhật bo góc');
  expect.equal(await page.locator(S + '.on').count(), 1); await page.waitForSelector(H + '.tabs button:text-is("Định dạng hình")');
  const c = await K.cell('E3').boundingBox(), b0 = await box(); expect.ok(Math.abs(c.x - b0.x) < 3 && Math.abs(c.y - b0.y) < 3, JSON.stringify([c, b0]));
  await page.keyboard.type('Ban quản lý dự án'); await page.waitForSelector(S + '.editing'); await page.keyboard.press('Escape'); await page.waitForTimeout(150);
  expect.equal((await page.locator(S).innerText()).trim(), 'Ban quản lý dự án'); expect.equal(await K.text('E3'), '');
  await shot('1');

  step('Dời, đổi cỡ, xoay bằng chuột; Hoàn tác trả lại từng bước');
  let b = await box(); await drag(b.x + 20, b.y + 12, 60, 40); let n = await box(); expect.ok(Math.abs(n.x - b.x - 60) < 2 && Math.abs(n.y - b.y - 40) < 2);
  let h = await page.locator(S + ' .shp-h.se').boundingBox(); await drag(h.x + 6, h.y + 6, 50, -30); let m = await box(); expect.ok(Math.abs(m.width - n.width - 50) < 3 && Math.abs(m.height - n.height + 30) < 3, JSON.stringify([n, m]));
  h = await page.locator(S + ' .shp-rot').boundingBox(); await drag(h.x + 7, h.y + 7, 200, 26 + m.height / 2 + 7); expect.equal(await page.locator(S).evaluate((e) => e.style.rotate), '90deg');
  await page.keyboard.press('Control+z'); await page.keyboard.press('Control+z'); await page.waitForTimeout(150); m = await box(); expect.ok(Math.abs(m.width - n.width) < 2); await page.keyboard.press('Control+y'); await page.waitForTimeout(150);

  step('Chuột phải: đúng lệnh của hình, không có lệnh của ô; tô chuyển màu, bóng đổ, màu chữ, đổi hình');
  await menuAt(); const items = await page.locator('.pop-menu .pm-label').allInnerTexts();
  for (const x of ['Sửa chữ trong hình', 'Màu chữ', 'Vị trí chữ', 'Xóa chữ trong hình', 'Tô màu hình', 'Tô chuyển màu', 'Tô bằng ảnh…', 'Độ trong suốt', 'Bỏ màu nền', 'Đường viền hình', 'Bóng đổ', 'Đổi hình', 'Cắt', 'Sao chép', 'Thứ tự lớp', 'Xoay, lật', 'Bám theo ô', 'Kích thước…', 'Xóa hình']) expect.ok(items.includes(x), 'thiếu ' + x + ': ' + items);
  expect.ok(!items.some((x) => /Chèn hàng|Xóa cột|Sắp xếp|Lọc|Định dạng ô/.test(x)), 'thừa: ' + items); await shot('2');
  await sub('Tô chuyển màu', 'Tối dần xuống dưới'); expect.equal(await page.locator(S + ' linearGradient').count(), 1);
  await menuAt(); await sub('Bóng đổ', 'Dưới bên phải'); expect.ok(/drop-shadow/.test(await page.locator(S + ' svg').first().evaluate((e) => e.style.filter)));
  await menuAt(); await K.mi('Màu chữ').click(); await page.locator('.pop-menu [title*="#FFC000"]:visible').last().click(); await page.waitForTimeout(120);
  expect.equal(await page.locator(S + ' .rt span').first().evaluate((e) => getComputedStyle(e).color), 'rgb(255, 192, 0)');
  await menuAt(); await sub('Vị trí chữ', 'Dưới cùng'); expect.equal(await page.locator(S + ' .rt-box').evaluate((e) => e.style.justifyContent), 'flex-end');
  const d0 = await page.locator(S + ' svg path').first().getAttribute('d');
  await menuAt(); await K.mi('Đổi hình').click(); await page.locator('.pop-menu .pm-item[title="Lục giác"]').click(); await page.waitForTimeout(150);
  expect.notEqual(await page.locator(S + ' svg path').first().getAttribute('d'), d0); expect.equal((await page.locator(S).innerText()).trim(), 'Ban quản lý dự án');

  step('Trang đầu: đậm, cỡ chữ áp vào chữ trong hình, ô không đổi; đang gõ có bôi đen thì chỉ phần bôi đen');
  await K.tab('Trang đầu'); await page.locator(H + '.ribbon button[aria-label="Đậm"]').click(); await page.waitForTimeout(120);
  expect.ok(+(await page.locator(S + ' .rt span').first().evaluate((e) => getComputedStyle(e).fontWeight)) >= 700);
  b = await box(); await page.mouse.dblclick(b.x + b.width / 2, b.y + b.height - 14); await page.waitForSelector(S + '.editing'); await page.keyboard.press('End');
  for (let i = 0; i < 5; i++) await page.keyboard.press('Shift+ArrowLeft'); await page.locator(H + '.ribbon button[aria-label="Nghiêng"]').click(); await page.waitForTimeout(150);
  expect.equal(await page.evaluate(() => getSelection().toString()), 'dự án'); await page.keyboard.press('Escape'); await page.waitForTimeout(120);
  expect.deepEqual(await page.locator(S + ' .rt span').evaluateAll((l) => l.map((e) => [e.textContent, getComputedStyle(e).fontStyle])), [['Ban quản lý ', 'normal'], ['dự án', 'italic']]);

  step('Tô bằng ảnh rồi hoàn tác; kéo ra ngoài hình không làm đổi vùng ô đang chọn');
  const png = join(out, 'shp.png'); K.py(`import zlib,struct,sys
def ch(t,d): return struct.pack('>I',len(d))+t+d+struct.pack('>I',zlib.crc32(t+d))
open(sys.argv[1],'wb').write(b'\\x89PNG\\r\\n\\x1a\\n'+ch(b'IHDR',struct.pack('>IIBBBBB',4,4,8,2,0,0,0))+ch(b'IDAT',zlib.compress(b''.join(b'\\0'+bytes([30,160,60])*4 for _ in range(4))))+ch(b'IEND',b''))`, png);
  await K.tab('Định dạng hình'); await K.rb('Tô bằng ảnh'); const [fc] = await Promise.all([page.waitForEvent('filechooser'), K.mi('Chọn ảnh từ máy').click()]); await fc.setFiles(png); await page.waitForSelector(S + ' pattern image', { state: 'attached' });
  await K.rb('Tô bằng ảnh'); await K.mi('Bỏ ảnh tô').click(); await page.waitForTimeout(100); expect.equal(await page.locator(S + ' pattern').count(), 0);
  await page.keyboard.press('Control+z'); await page.keyboard.press('Control+z'); await page.waitForTimeout(150); expect.equal(await page.locator(S + ' linearGradient').count(), 1);
  expect.equal(await page.locator(H + 'thead th.hl').count(), 1, 'vùng chọn ô bị kéo giãn');

  step('Hộp văn bản, đường nối có mũi tên: thẻ Định dạng hình chỉ bật lệnh dùng được');
  await K.go('E16'); await K.tab('Chèn'); await K.rb('Hộp văn bản'); await page.keyboard.press('Enter'); await page.waitForSelector(S + '.editing'); await page.keyboard.type('Ghi chú dự án'); await page.keyboard.press('Escape');
  await K.go('I8'); await insert('Đường nối gấp khúc có mũi tên'); expect.equal(await page.locator(S + '.line.on .shp-end').count(), 2);
  expect.equal(await page.locator(H + '.ribbon button:has(.rb-label:text-is("Tô màu hình"))').count(), 0); expect.ok(await page.locator(H + '.ribbon button:has(.rb-label:text-is("Đổi hình"))').first().isDisabled());
  const e1 = await page.locator(S + '.line .shp-end').nth(1).boundingBox(); await drag(e1.x + 6, e1.y + 6, 40, 50);
  await page.keyboard.press('Escape'); await page.waitForTimeout(100); await shot('3');

  step('Nhóm hai hình bằng Ctrl+bấm, Ctrl+G; tách nhóm; chép dán; căn mép trái');
  const clickAt = async (i, mod) => { const q = await box(i); if (mod) await page.keyboard.down('Control'); await page.mouse.click(q.x + 12, q.y + q.height / 2); if (mod) await page.keyboard.up('Control'); await page.waitForTimeout(100); };
  await clickAt(0); await clickAt(1, true); await page.keyboard.press('Control+g'); await page.waitForTimeout(200); expect.equal(await page.locator(S).count(), 2);
  await menuAt(1); expect.ok((await page.locator('.pop-menu .pm-label').allInnerTexts()).includes('Xóa nhóm hình')); await sub('Nhóm hình', 'Tách nhóm'); expect.equal(await page.locator(S).count(), 3);
  await K.tab('Định dạng hình'); await K.rb('Căn hình'); await K.mi('Căn mép trái').click(); await page.waitForTimeout(150);
  const xs = await page.locator(S + '.on').evaluateAll((l) => l.map((e) => Math.round(parseFloat(e.style.left)))); expect.equal(xs.length, 2); expect.ok(Math.abs(xs[0] - xs[1]) < 2, String(xs));
  await page.keyboard.press('Escape'); await K.go('K20'); const last = (await page.locator(S).count()) - 1; await clickAt(last); await page.keyboard.press('Control+c'); await page.waitForTimeout(500); await K.go('K22'); await page.keyboard.press('Control+v'); await page.waitForTimeout(300);
  expect.equal(await page.locator(S).count(), 4); await page.keyboard.press('Delete'); await page.waitForTimeout(100); expect.equal(await page.locator(S).count(), 3); await shot('4');

  step('Chèn hàng phía trên: hình dời theo ô; Đứng yên thì không dời');
  const hex = page.locator(S, { hasText: 'Ban quản lý' }), y0 = await hex.evaluate((e) => parseFloat(e.style.top));
  await K.go('A2'); await page.keyboard.press('Shift+Space'); await page.keyboard.press('Control+Shift+Equal'); await page.waitForTimeout(250); const y1 = await hex.evaluate((e) => parseFloat(e.style.top)); expect.ok(y1 - y0 > 10, `${y0} ${y1}`);
  await page.keyboard.press('Control+z'); await page.waitForTimeout(150);

  step('Bản in có đủ hình như màn hình');
  await page.keyboard.press('Control+p');
  await page.waitForFunction(() => [document, ...[...document.querySelectorAll('iframe')].map((q) => q.contentDocument).filter(Boolean)].some((d) => d.querySelector('.po-page .po-obj .rt')));
  const pr = await page.evaluate(() => { const o = []; for (const d of [document, ...[...document.querySelectorAll('iframe')].map((q) => q.contentDocument).filter(Boolean)]) d.querySelectorAll('.po-page .po-obj').forEach((e) => o.push([e.textContent, e.querySelectorAll('svg path').length, getComputedStyle(e.querySelector('.rt-box') ?? e).position, getComputedStyle(e.querySelector('.rt-p') ?? e).position])); return o; });
  expect.ok(pr.some((x) => x[0] === 'Ban quản lý dự án' && x[1] > 0 && x[2] === 'absolute' && x[3] === 'relative'), JSON.stringify(pr)); await shot('5'); await page.keyboard.press('Escape'); await page.waitForTimeout(200);

  step('Lưu XLSX: hình ghi đúng cách của Excel, mở lại còn nguyên');
  const f1 = await K.save('sp1.xlsx'), x1 = drw(f1); await page.waitForTimeout(100);
  for (const q of ['<xdr:sp macro="" textlink="">', 'prst="hexagon"', '<a:gradFill', '<a:outerShdw', 'FFC000', 'dự án', '<xdr:cxnSp', 'prst="bentConnector3"', 'type="triangle"', 'txBox="1"']) expect.ok(x1.includes(q), 'thiếu ' + q);
  expect.ok(!/<p:|xmlns:p=/.test(x1)); K.py('import sys,xml.dom.minidom as m; m.parseString(sys.argv[1])', x1); K.read(f1, 'print(json.dumps(len(b.sheetnames)))');
  const sig = () => page.locator(S).evaluateAll((l) => l.map((e) => [e.style.width, e.style.height, e.textContent, e.querySelector('path').getAttribute('d')?.length]));
  const before = await sig(); await page.goto('about:blank'); await page.goto(baseURL + '#sheet'); await page.waitForSelector('.cells td'); await K.open(f1); await page.waitForSelector(S);
  const after = await sig(); expect.equal(after.length, before.length); after.forEach((q, i) => { expect.equal(q[2], before[i][2]); expect.ok(Math.abs(parseFloat(q[0]) - parseFloat(before[i][0])) < 1.5, JSON.stringify([q, before[i]])); });
  await shot('6');

  step('Tệp của Excel: hình theo kiểu chủ đề, xoay 90 độ, nhóm; sửa một màu thì phần còn lại của XML giữ nguyên');
  const x2 = join(out, 'sp2.xlsx'); K.py(`import sys,zipfile
D='''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
<xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>6</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="2" name="Rectangle 1" descr="Mô tả gốc"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1219200" cy="762000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:sp3d prstMaterial="matte"/></xdr:spPr><xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr></a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef><a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style><xdr:txBody><a:bodyPr vertOverflow="clip" rtlCol="0" anchor="t"/><a:lstStyle/><a:p><a:pPr algn="l"/><a:r><a:rPr lang="vi-VN" sz="1100"/><a:t>Hình Excel</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>
<xdr:twoCellAnchor><xdr:from><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>12</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="3" name="Mũi tên"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm rot="5400000"><a:off x="0" y="0"/><a:ext cx="1905000" cy="609600"/></a:xfrm><a:prstGeom prst="rightArrow"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></xdr:spPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>
<xdr:twoCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>14</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>8</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>18</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="4" name="Group 3"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="1000000"/><a:chOff x="0" y="0"/><a:chExt cx="2000000" cy="1000000"/></a:xfrm></xdr:grpSpPr><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="5" name="A"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="1000000"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="00B050"/></a:solidFill></xdr:spPr></xdr:sp><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="6" name="B"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="1000000" y="0"/><a:ext cx="1000000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="7030A0"/></a:solidFill></xdr:spPr></xdr:sp></xdr:grpSp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>'''
a=zipfile.ZipFile(sys.argv[1]); o=zipfile.ZipFile(sys.argv[2],'w',zipfile.ZIP_DEFLATED)
for i in a.infolist(): o.writestr(i, D.encode() if i.filename=='xl/drawings/drawing1.xml' else a.read(i.filename))
o.close()`, f1, x2);
  await page.goto('about:blank'); await page.goto(baseURL + '#sheet'); await page.waitForSelector('.cells td'); await K.open(x2); await page.waitForSelector(S); expect.equal(await page.locator(S).count(), 3); expect.equal(await page.locator(H + '.sh-pic.keep').count(), 0);
  expect.ok(await page.locator(S).first().evaluate((e) => { const p = e.querySelector('path'); return p.getAttribute('fill') !== 'none' && p.getAttribute('stroke') !== 'none' && getComputedStyle(e.querySelector('.rt span')).color === 'rgb(255, 255, 255)'; }));
  const ar = await box(1), ci = await K.cell('I3').boundingBox(); expect.ok(Math.abs(ar.x - ci.x) < 3 && Math.abs(ar.width - ci.width) < 3 && ar.height > ar.width * 2, JSON.stringify([ar, ci])); await shot('7');
  await menuAt(0); await K.mi('Tô màu hình').click(); await page.locator('.pop-menu [title*="#FFC000"]:visible').last().click(); await page.waitForTimeout(150);
  await clickAt(1); await page.keyboard.press('ArrowDown'); await page.waitForTimeout(100);
  const x3 = drw(await K.save('sp3.xlsx'));
  for (const q of ['descr="Mô tả gốc"', '<a:sp3d prstMaterial="matte"/>', '<a:lnRef idx="2">', 'vertOverflow="clip"', '<a:srgbClr val="FFC000"/>', 'rot="5400000"', '<a:chExt cx="2000000" cy="1000000"/>']) expect.ok(x3.includes(q), 'thiếu ' + q + '\n' + x3.slice(0, 3000));
  expect.ok(!/<p:|xmlns:p=/.test(x3)); K.py('import sys,xml.dom.minidom as m; m.parseString(sys.argv[1])', x3);

  step('Điện thoại: chạm chọn hình, kéo bằng ngón tay, chạm đúp gõ chữ, giữ ngón mở bảng lệnh của hình');
  const ctx = await browser.newContext({ viewport: { width: 412, height: 892 }, hasTouch: true, isMobile: true }), ph = await ctx.newPage(); ph.setDefaultTimeout(8000);
  await ph.goto(baseURL + '?ff=phone'); { const [q] = await Promise.all([ph.waitForEvent('filechooser'), ph.click('button.launch.open')]); await q.setFiles(x2); } await ph.waitForSelector(S);
  await ph.evaluate((h) => { document.querySelector(h + '.sheet-scroll').scrollLeft = 180; }, H); await ph.waitForTimeout(200);
  const cdp = await ctx.newCDPSession(ph), T = (type, p) => cdp.send('Input.dispatchTouchEvent', { type, touchPoints: p }), one = ph.locator(S).first(), pb = async () => { const q = await one.boundingBox(); return { x: q.x + q.width / 2, y: q.y + q.height / 2 }; };
  let p0 = await pb(); await ph.touchscreen.tap(p0.x, p0.y); await ph.waitForTimeout(400); expect.equal(await ph.locator(S + '.on').count(), 1);
  await T('touchStart', [p0]); for (let i = 1; i <= 8; i++) await T('touchMove', [{ x: p0.x + 5 * i, y: p0.y + 6 * i }]); await T('touchEnd', []); await ph.waitForTimeout(300);
  const p1 = await pb(); expect.ok(Math.abs(p1.x - p0.x - 40) < 6 && Math.abs(p1.y - p0.y - 48) < 6, JSON.stringify([p0, p1])); if (process.env.SHOT) await ph.screenshot({ path: process.env.SHOT + '-8.png' });
  await T('touchStart', [p1]); await ph.waitForTimeout(1700); await T('touchEnd', []); await ph.waitForTimeout(300); const pi = await ph.locator('.pop-menu .pm-label').allInnerTexts(); expect.ok(pi.includes('Đổi hình') && !pi.includes('Dán đặc biệt…'), String(pi)); if (process.env.SHOT) await ph.screenshot({ path: process.env.SHOT + '-9.png' });
  await ctx.close();
};
