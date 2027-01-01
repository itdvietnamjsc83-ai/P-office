/* Sổ kịch bản vận hành thử của người dùng (31/12/2026), ca P0 Sheet trên tệp mẫu Dutoan.xlsx (Lô 1, Lô 2) và Lon.xlsx (20.000 bản ghi):
   KB-013, 014, 015 kéo cột, hàng chỉ đổi đúng cái đó; KB-020 tính thủ công, F9; KB-021 điền công thức có $, dán giá trị; KB-022 tay nắm điền, hoàn tác;
   KB-040 kéo cột trên sổ lớn, chuyển sổ. Đo theo số hiển thị trong hộp Cỡ hàng và cột (đơn vị Excel). */
const kb = require('./lib/kb.cjs'), ks = require('./lib/kbs.cjs'), mau = require('./lib/kbm.cjs');
const S = (t) => { const s = ks(t), { page, H } = t, G = s.G;
  const th = (L) => page.locator(`${G} .cells thead th`).filter({ hasText: new RegExp('^' + L + '$') }).first();
  const rh = (n) => page.locator(`${G} .cells tbody tr:has(td[data-a="A${n}"]) th`).first();
  /** mở hộp Cỡ hàng và cột cho cột L hoặc hàng n, đơn vị Excel; v: đặt giá trị rồi OK; không có v: đọc rồi Hủy */
  const size = async (k, v) => { const col = typeof k === 'string'; await (col ? th(k) : rh(k)).click(); await (col ? th(k) : rh(k)).click({ button: 'right' }); await page.locator('.pop-menu button', { hasText: col ? 'Độ rộng cột…' : 'Chiều cao hàng…' }).first().click(); await page.waitForSelector('.dlg');
    await page.locator('.dlg select[aria-label="Đơn vị"]').selectOption('xl'); const inp = page.locator(`.dlg input[aria-label="${col ? 'Độ rộng cột' : 'Chiều cao hàng'}"]`);
    if (v === undefined) { const x = +(await inp.inputValue()).replace(',', '.'); await page.keyboard.press('Escape'); await page.waitForTimeout(120); return x; }
    await inp.fill(String(v).replace('.', ',')); await page.locator('.dlg button.primary').last().click(); await page.waitForTimeout(200); };
  const px = (L) => th(L).evaluate((e) => e.getBoundingClientRect().width), py = (n) => rh(n).evaluate((e) => e.getBoundingClientRect().height);
  const drag = async (h, dx, dy) => { const b = await h.boundingBox(); const x = b.x + b.width / 2, y = b.y + b.height / 2; await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x + dx / 2, y + dy / 2, { steps: 4 }); await page.mouse.move(x + dx, y + dy, { steps: 4 }); await page.mouse.up(); await page.waitForTimeout(200); };
  const dragCol = (L, dx) => drag(th(L).locator('.col-rsz'), dx, 0), dragRow = (n, dy) => drag(page.locator(`${G} .cells tbody tr:has(td[data-a="A${n}"]) .row-rsz`).first(), 0, dy);
  /** điểm ảnh của một đơn vị độ rộng (chữ số rộng nhất của phông chuẩn) */
  const mdw = async () => { await size('B', 18); const a = await px('B'); await size('B', 28); const b = await px('B'); await size('B', 18); return (b - a) / 10; };
  const sw = async () => { await page.locator(`${H} .ribbon button:has-text("Định dạng"):visible`).last().click(); await page.waitForSelector('.pop-menu'); const r = await page.$$eval('.pop-menu button[aria-checked]', (b) => b.map((e) => [e.textContent.trim(), e.getAttribute('aria-checked')])); await page.keyboard.press('Escape'); return Object.fromEntries(r); };
  return { ...s, th, rh, size, px, py, dragCol, dragRow, mdw, sw };
};
const open = async (t, k = 'dutoan') => { await t.open(mau(k), 'td[data-a="A1"]'); await t.page.waitForTimeout(500); };
const near = (a, b, d = 0.15) => Math.abs(a - b) <= d;
module.exports = kb({
  KB013: async (t) => {
    const s = S(t); await open(t); const fit = await s.sw(); t.ok(fit['Hàng tự co theo cột'] === 'false' && fit['Cột tự co theo hàng'] === 'false', 'tự co mặc định tắt', fit);
    const m = await s.mdw(); await s.size('C', 14); const A0 = await s.size('A'), h6 = await s.size(6), h8 = await s.size(8); t.note(`1 đơn vị = ${m.toFixed(2)} điểm ảnh; A=${A0}, hàng 6=${h6}, 8=${h8}`);
    await s.dragCol('B', 10 * m); t.ok(near(await s.size('B'), 28, 0.3), 'kéo B lên 28', await s.size('B')); await s.dragCol('B', -16 * m); const B = await s.size('B');
    await s.dragRow(7, 16); const r7 = await s.size(7); const A = await s.size('A'), C = await s.size('C'), r6 = await s.size(6), r8 = await s.size(8);
    t.ok(near(B, 12, 0.3), 'thu B về 12', B); t.ok(near(r7, 36, 0.8), 'hàng 7 là 36 pt', r7); t.ok(A === A0 && C === 14 && r6 === 24 && r8 === 24, 'A, C, hàng 6, 8 giữ nguyên', { A0, A, C, r6, r8 });
    t.ok((await s.txt('F2')) === '70', 'tổng F2 vẫn 70', await s.txt('F2'));
  },
  KB014: async (t) => {
    const { page, H } = t, s = S(t); await open(t); await s.size('B', 18); await s.size('C', 14);
    await s.th('C').click(); await s.key('Control+0'); await page.waitForTimeout(200); t.ok((await s.th('C').count()) === 0 || (await s.px('C')) < 3, 'đã ẩn C');
    await s.th('B').click(); const b0 = await s.px('B'); const h = await s.th('B').locator('.col-rsz').boundingBox(); await page.mouse.dblclick(h.x + h.width / 2, h.y + h.height / 2); await page.waitForTimeout(300);
    const b1 = await s.px('B'); t.note('sau bấm đúp: C ' + ((await s.th('C').count()) ? await s.px('C') : 'ẩn')); t.ok(b1 > b0 + 40, 'bấm đúp biên B: B tự vừa chữ dài ở B8', [b0, b1]); await s.dragCol('B', -40); const b2 = await s.px('B'); t.ok(Math.abs(b2 - (b1 - 40)) < 3, 'thu B bằng tay theo chuột', [b1, b2]);
    await s.th('B').click(); await page.keyboard.down('Shift'); await s.th('D').click(); await page.keyboard.up('Shift'); await s.key('Control+Shift+0'); await page.waitForTimeout(250);
    t.ok((await s.size('C')) === 14, 'hiện C: C vẫn 14, tự vừa chỉ tác động B', await s.size('C'));
    await s.sheet('Lô 2');
    const l2 = await s.size('B'); t.note('B Lô 2 = ' + l2); t.ok(l2 > 17 && l2 < 18.1, 'B của Lô 2 vẫn 18 (như trong tệp)', l2); void H;
    await s.sheet('Lô 1'); await s.th('C').click(); await s.key('Control+0'); await page.waitForTimeout(200); const f = '/tmp/kb/out/kb014-' + process.pid + '.xlsx'; await t.save(f); await t.open(f, 'td[data-a="A1"]'); await page.waitForTimeout(400);
    await s.th('B').click(); await page.keyboard.down('Shift'); await s.th('D').click(); await page.keyboard.up('Shift'); await s.key('Control+Shift+0'); await page.waitForTimeout(250); t.ok((await s.size('C')) === 14, 'ẩn C, lưu, mở lại rồi hiện: C vẫn 14', await s.size('C'));
  },
  KB015: async (t) => {
    const { page } = t, s = S(t); await open(t); await s.put('B10', 'Tiêu đề gộp'); await s.go('B10:D10'); await page.locator(`${t.H} .ribbon button[aria-label="Gộp & căn giữa"], ${t.H} .ribbon button:has-text("Gộp & căn giữa")`).first().click(); await page.waitForTimeout(200);
    await s.go('C3'); await t.tab('Xem'); await page.locator(`${t.H} .ribbon button`).filter({ hasText: /^Cố định ngăn$/ }).first().click(); await page.locator('.pop-menu button', { hasText: /^Cố định ngăn/ }).first().click(); await page.waitForTimeout(300);
    const L = ['A', 'B', 'C', 'D', 'E'], w0 = {}; for (const c of L) w0[c] = await s.size(c); const m = (await s.px('C')) / (w0.C + 5 / ((await s.px('C')) / w0.C) || 1); void m;
    const p0 = await s.px('C'); await s.size('C', w0.C + 5); const step = (await s.px('C')) - p0; await s.size('C', w0.C); await s.dragCol('C', step);
    const w1 = {}; for (const c of L) w1[c] = await s.size(c); t.ok(near(w1.C, w0.C + 5, 0.3), 'kéo C thêm 5 đơn vị', [w0.C, w1.C]); t.ok(L.filter((c) => c !== 'C').every((c) => w1[c] === w0[c]), 'B, D và cột khác không tự chia lại', { w0, w1 });
    await s.go('B10'); await t.tab('Trang đầu'); await page.locator(`${t.H} .ribbon button[aria-label="Gộp & căn giữa"], ${t.H} .ribbon button:has-text("Gộp & căn giữa")`).first().click(); await page.waitForTimeout(200);
    await page.evaluate((G) => { const e = document.querySelector(G); e.scrollLeft += 600; }, s.G); await page.waitForTimeout(250); await page.evaluate((G) => { document.querySelector(G).scrollLeft = 0; }, s.G); await page.waitForTimeout(200);
    const w2 = {}; for (const c of L) w2[c] = await s.size(c); t.ok(JSON.stringify(w2) === JSON.stringify(w1), 'bỏ gộp, cuộn ngang: độ rộng giữ nguyên', w2); t.ok((await s.txt('B10')) === 'Tiêu đề gộp', 'ô B10 giữ tiêu đề', await s.txt('B10'));
  },
  KB020: async (t) => {
    const { page } = t, s = S(t); await open(t); await t.tab('Công thức'); await page.locator(`${t.H} .ribbon button`).filter({ hasText: /^Tính tự động$/ }).first().click(); await page.locator('.pop-menu button', { hasText: 'Thủ công' }).first().click(); await page.waitForTimeout(200);
    await s.put('D2', '8'); const e0 = await s.txt('E2'); await s.key('F9'); await page.waitForTimeout(300); const e1 = await s.txt('E2'), f1 = await s.txt('F2'); t.note(`trước F9 E2=${e0}`);
    t.ok(e1 === '16' && f1 === '76', 'sau F9: E2 = 16, F2 = 76', [e1, f1]);
    await page.locator(`${t.H} .ribbon button`).filter({ hasText: /^Tính thủ công$/ }).first().click(); await page.locator('.pop-menu button', { hasText: /^Tự động/ }).first().click(); await page.waitForTimeout(200); await s.put('D2', '5'); await page.waitForTimeout(200);
    t.ok((await s.txt('F2')) === '70', 'tự động, trả D2 về 5: F2 về 70', await s.txt('F2')); await s.sheet('Lô 2'); t.ok((await s.txt('F2')) === '70', 'Lô 2 vẫn 70', await s.txt('F2'));
  },
  KB021: async (t) => {
    const { page } = t, s = S(t); await open(t); await s.put('H2', '1'); await s.put('H3', '2'); await s.put('H4', '3'); await s.put('K1', '10'); await s.put('I2', '=H2*$K$1');
    await s.go('I2'); await s.key('Control+c'); await s.go('I3:I4'); await s.key('Control+v'); await page.waitForTimeout(200); await s.put('K1', '12');
    await s.go('I2:I4'); await s.key('Control+c'); await s.go('J2'); await s.td('J2').click({ button: 'right' }); await page.waitForTimeout(150); await page.locator('.pop-menu button[title="Dán giá trị"], .pop-menu button[aria-label="Dán giá trị"], .pop-menu button:has-text("Dán giá trị")').first().click(); await page.waitForTimeout(250);
    await s.put('K1', '10'); await page.waitForTimeout(200); const I = [await s.txt('I2'), await s.txt('I3'), await s.txt('I4')], J = [await s.txt('J2'), await s.txt('J3'), await s.txt('J4')], f3 = await s.raw('I3'), j3 = await s.raw('J3');
    t.ok(I.join() === '10,20,30', 'I là 10, 20, 30', I); t.ok(J.join() === '12,24,36' && !j3.startsWith('='), 'J là 12, 24, 36 (giá trị)', [J, j3]); t.ok(f3 === '=H3*$K$1', 'không mất dấu $ khi điền', f3);
  },
  KB022: async (t) => {
    const { page } = t, s = S(t); await open(t); await s.put('H2', '10'); await s.put('H3', '20'); await s.put('H9', 'DỪNG'); await s.go('H2:H3'); await page.waitForTimeout(150);
    const fh = await page.locator(`${s.G} .fill-handle, ${s.G} .sel-handle, ${s.G} .fh`).first().boundingBox(); const to = await s.td('H8').boundingBox();
    await page.mouse.move(fh.x + fh.width / 2, fh.y + fh.height / 2); await page.mouse.down(); await page.mouse.move(to.x + to.width / 2, to.y + to.height / 2, { steps: 8 }); await page.mouse.up(); await page.waitForTimeout(300);
    t.ok((await s.txt('H8')) === '70' && (await s.txt('H9')) === 'DỪNG', 'kéo tay nắm tới H8: H8 = 70, H9 giữ nguyên', [await s.txt('H8'), await s.txt('H9')]);
    await s.key('Control+z'); await page.waitForTimeout(250); const e = []; for (let r = 4; r <= 8; r++) e.push(await s.txt('H' + r)); t.ok(e.every((x) => x === ''), 'hoàn tác: H4:H8 trống', e);
    await s.key('Control+y'); await page.waitForTimeout(250); t.ok((await s.txt('H8')) === '70' && (await s.txt('H9')) === 'DỪNG', 'làm lại: H8 = 70', await s.txt('H8'));
  },
  KB040: async (t) => {
    const { page, H } = t, s = S(t); await open(t, 'lon'); await page.locator('.doc-tab.home').click(); await page.waitForTimeout(200);
    const [fc] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await fc.setFiles(mau('dutoan')); await page.waitForSelector(H + ' td[data-a="A1"]'); await page.waitForTimeout(500);
    const tabs = page.locator('.doc-tab:not(.home)'); const nT = await tabs.count(); t.ok(nT >= 2, 'mở thêm Dutoan.xlsx: hai sổ', nT);
    const toLon = () => tabs.filter({ has: page.locator('.dt-name', { hasText: /^lon/ }) }).first().click(), toDu = () => tabs.filter({ has: page.locator('.dt-name', { hasText: /^dutoan/ }) }).first().click();
    await toLon(); await page.waitForTimeout(400); const c0 = await s.size('C'), lat = [];
    for (let i = 0; i < 5; i++) { const t0 = Date.now(); await s.dragCol('B', 60); lat.push(Date.now() - t0 - 200); const t1 = Date.now(); await s.dragCol('B', -60); lat.push(Date.now() - t1 - 200); await toDu(); await page.waitForTimeout(250); await toLon(); await page.waitForTimeout(250); }
    t.note('mỗi lần kéo (ms): ' + lat.join(', ')); t.ok(Math.max(...lat) < 1000, 'mỗi lệnh kéo dưới 1 giây', lat);
    await s.put('D20001', '20001'); await page.waitForTimeout(400); const f2 = await s.raw('F2').then(() => s.see('F2')); s.docDu = true; const f2b = await s.txt('F2'); s.docDu = false;
    t.ok(/200010001/.test((f2b ?? f2).replace(/\D/g, '')), 'F2 tăng lên 200010001', [f2, f2b]); t.ok((await s.size('C')) === c0, 'C không đổi', [c0, await s.size('C')]);
    await toDu(); await page.waitForTimeout(300); t.ok((await s.txt('F2')) === '70', 'sổ nhỏ vẫn 70', await s.txt('F2')); void H;
  },
});
