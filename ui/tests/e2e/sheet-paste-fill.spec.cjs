/* Sheet – chép, dán, kéo ô như Excel (S62–S64):
   mọi kiểu dán lặp đầy vùng đích nhiều ô; vùng đang kéo có viền đậm và nền; nút tùy chọn sau khi kéo, sau khi dán;
   kéo ngược để xóa, kéo bằng nút phải, kéo viền để dời ô, Enter để dán. */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  const nb = page.locator('.namebox:visible').first(), fx = page.locator('textarea.fx-input:visible').last();
  const go = async (ref) => { await nb.fill(ref); await nb.press('Enter'); };
  const td = (a) => page.locator(`td[data-a="${a}"]`);
  const type = async (a, v) => { await go(a); await page.keyboard.type(v); await page.keyboard.press('Enter'); };
  const raw = async (a) => { await go(a); return fx.inputValue(); };
  const raws = async (...l) => { const o = []; for (const a of l) o.push(await raw(a)); return o; };
  const txt = (...l) => page.evaluate((x) => x.map((a) => document.querySelector(`td[data-a="${a}"]`).textContent.trim()), l);
  const sel = () => page.$$eval('.cells td.sel', (l) => l.map((e) => e.dataset.a).join(','));
  const key = (k) => page.keyboard.press(k);
  const special = async (name) => { await td(await page.locator('.cells td.focus').first().getAttribute('data-a')).click({ button: 'right' }); await page.getByText('Dán đặc biệt', { exact: true }).last().hover(); await page.locator('.menu-pop, .menu, [role="menu"]').getByText(name, { exact: true }).last().click(); await page.waitForTimeout(60); };
  const mid = async (a) => { const b = await td(a).boundingBox(); return [b.x + b.width / 2, b.y + b.height / 2]; };
  const handle = async () => { const b = await page.locator('.fill-handle').first().boundingBox(); return [b.x + 3, b.y + 3]; };
  const pull = async (a, o = {}) => { await page.mouse.move(...(await handle())); await page.mouse.down({ button: o.button }); await page.mouse.move(...(await mid(a)), { steps: 4 }); if (o.see) { await page.waitForTimeout(120); await o.see(); } await page.mouse.up({ button: o.button }); await page.waitForTimeout(80); };
  const edge = async (from, to, o = {}) => { const b = await td(from).boundingBox(); await page.mouse.move(b.x + b.width / 2, b.y + 1); if (o.see0) await o.see0(); await page.mouse.down({ button: o.button }); await page.mouse.move(...(await mid(to)), { steps: 4 }); if (o.see) { await page.waitForTimeout(120); await o.see(); } await page.mouse.up({ button: o.button }); await page.waitForTimeout(80); };
  const opt = async (name) => { await page.locator('.after-btn').click(); await page.getByText(name, { exact: true }).last().click(); await page.waitForTimeout(80); };

  await key('Shift+F11');
  for (let i = 1; i <= 6; i++) { await type('A' + i, String(i)); await type('B' + i, String(i * 10)); }
  await type('C1', '=A1*B1');

  step('S62: chép một ô công thức, chọn nhiều ô, Dán công thức: ô nào cũng có công thức dời theo hàng');
  await go('C1'); await key('Control+c'); await go('C2:C6'); await special('Dán công thức');
  expect.deepEqual(await raws('C2', 'C4', 'C6'), ['=A2*B2', '=A4*B4', '=A6*B6']);
  expect.deepEqual(await txt('C2', 'C6'), ['40', '360']);
  await key('Control+z'); expect.deepEqual(await txt('C2', 'C6'), ['', ''], 'Hoàn tác một bước');

  step('S62: các vùng rời nhau chọn bằng Ctrl đều được dán; dán giá trị, phép tính cũng lặp đầy vùng');
  await go('C1'); await key('Control+c'); await td('C3').click(); await td('C5').click({ modifiers: ['Control'] }); await td('D2').click({ modifiers: ['Control'] });
  await special('Dán công thức');
  expect.deepEqual(await raws('C3', 'C5', 'D2', 'C4'), ['=A3*B3', '=A5*B5', '=B2*C2', '']);
  await go('A6'); await key('Control+c'); await go('E1:F2'); await special('Dán giá trị');
  expect.deepEqual(await txt('E1', 'F1', 'E2', 'F2'), ['6', '6', '6', '6']);
  await go('A2'); await key('Control+c'); await go('E1:F2'); await key('Control+Alt+v');
  await page.getByLabel('Nhân', { exact: true }).check(); await page.locator('.dialog, [role="dialog"]').getByText('OK', { exact: true }).click(); await page.waitForTimeout(60);
  expect.deepEqual(await txt('E1', 'F1', 'E2', 'F2'), ['12', '12', '12', '12'], 'nhân 2 cho cả vùng');
  await go('A1:B1'); await key('Control+c'); await go('E4'); await special('Chuyển vị (hàng ↔ cột)'); expect.deepEqual(await txt('E4', 'E5'), ['1', '10']);
  await go('A1'); await key('Control+c'); await go('G1:G2'); await special('Dán liên kết'); expect.deepEqual(await raws('G1', 'G2'), ['=$A$1', '=$A$1']);

  step('S62: dán xong có nút tùy chọn dán, đổi sang giá trị rồi Hoàn tác một bước về trước khi dán');
  await go('C1'); await key('Control+c'); await go('H1:H3'); await key('Control+v'); await page.waitForTimeout(250);
  expect.equal(await raw('H2'), '=F2*G2');
  await opt('Dán giá trị'); expect.deepEqual(await raws('H1', 'H3'), ['10', '10']);
  await opt('Dán công thức'); expect.equal(await raw('H3'), '=F3*G3');
  await key('Control+z'); expect.deepEqual(await txt('H1', 'H2', 'H3'), ['', '', '']); expect.equal(await page.locator('.after-btn').count(), 0);

  step('S62: Enter dán vùng vừa chép rồi thôi đường viền chạy; đã sửa ô khác thì Enter chỉ xuống ô');
  await go('C1'); await key('Control+c'); expect.equal(await page.locator('.ants').count(), 1); await go('C2:C3'); await key('Enter');
  expect.deepEqual(await raws('C2', 'C3'), ['=A2*B2', '=A3*B3']); expect.equal(await page.locator('.ants').count(), 0);
  await go('C1'); await key('Control+c'); await type('J1', 'x'); expect.equal(await page.locator('.ants').count(), 0); await go('J2'); await key('Enter'); expect.deepEqual(await txt('J2'), ['']);
  await key('Control+v'); await page.waitForTimeout(250); expect.equal(await raw('J3'), '=H3*I3', 'Ctrl+V vẫn dán được'); await key('Control+z');

  step('S63: đang kéo điền: viền đậm liền nét quanh cả vùng, ô sẽ điền có nền; thả ra cả vùng được chọn');
  await go('C1:C6'); await key('Delete'); await type('C1', '=A1*B1'); await go('C1');
  await pull('C6', { see: async () => {
    const o = await page.evaluate(() => { const q = (a) => document.querySelector(`td[data-a="${a}"] > .dg`), g = (a) => { const s = getComputedStyle(q(a)); return [s.borderTopWidth, s.borderBottomWidth, s.borderLeftWidth, s.borderRightWidth, s.borderLeftStyle, s.backgroundColor !== 'rgba(0, 0, 0, 0)'].join(' '); }; return [g('C1'), g('C3'), g('C6'), !!q('C7'), !!q('D3')]; });
    expect.deepEqual(o, ['2px 0px 2px 2px solid false', '0px 0px 2px 2px solid true', '0px 2px 2px 2px solid true', false, false]);
  } });
  expect.equal(await sel(), 'C1,C2,C3,C4,C5,C6'); expect.equal(await raw('C6'), '=A6*B6');

  step('S63: kéo một số thì chép lại, đổi sang Điền chuỗi bằng nút tùy chọn; Ctrl khi kéo làm ngược lại');
  await type('L1', '5'); await go('L1'); await pull('L4', { see: async () => expect.equal(await page.locator('.drag-tip').textContent(), '5') });
  expect.deepEqual(await txt('L2', 'L4'), ['5', '5']);
  await opt('Điền chuỗi'); expect.deepEqual(await txt('L1', 'L2', 'L3', 'L4'), ['5', '6', '7', '8']);
  await key('Control+z'); expect.deepEqual(await txt('L1', 'L2'), ['5', '']);
  await go('L1'); await page.mouse.move(...(await handle())); await page.mouse.down(); await page.keyboard.down('Control'); await page.mouse.move(...(await mid('L3')), { steps: 3 }); await page.mouse.up(); await page.keyboard.up('Control'); expect.deepEqual(await txt('L2', 'L3'), ['6', '7']);

  step('S63: ngày kéo ra chuỗi ngày, đổi sang tháng, ngày làm việc; kéo sang trái và lên trên');
  await type('M1', '31/01/2026'); await go('M1'); await pull('M3'); expect.deepEqual(await txt('M2', 'M3'), ['01/02/2026', '02/02/2026']);
  await opt('Điền theo tháng'); expect.deepEqual(await txt('M2', 'M3'), ['28/02/2026', '31/03/2026']);
  await opt('Điền theo ngày làm việc'); expect.deepEqual(await txt('M2', 'M3'), ['02/02/2026', '03/02/2026']);
  await type('F10', '=F9'); await go('F10'); await pull('D10'); expect.deepEqual(await raws('E10', 'D10'), ['=E9', '=D9']); expect.equal((await go('D10:F10'), await sel()), 'D10,E10,F10');
  await type('E12', 'Quý 3'); await go('E12'); await pull('E11'); expect.deepEqual(await txt('E11'), ['Quý 2']);

  step('S63: kéo ngược vào trong vùng chọn thì xóa phần chừa ra; kéo bằng nút phải thì hỏi cách điền');
  await go('L1:L3'); await pull('L1', { see: async () => expect.equal(await page.locator('.dg.off').count(), 2) }); expect.deepEqual(await txt('L1', 'L2', 'L3'), ['5', '', '']);
  await go('L1'); await pull('L3', { button: 'right' }); expect.deepEqual(await txt('L2'), ['']); await page.getByText('Điền chuỗi', { exact: true }).last().click(); await page.waitForTimeout(60); expect.deepEqual(await txt('L2', 'L3'), ['6', '7']);

  step('S63: chỉ điền định dạng giữ nội dung ô đích; điền không kèm định dạng giữ định dạng ô đích');
  await go('L1'); await key('Control+b'); await type('N1', 'x'); await go('L1:L1'); await pull('L3'); await opt('Chỉ điền định dạng');
  expect.deepEqual(await txt('L2', 'L3'), ['6', '7']); expect.equal(await td('L3').evaluate((e) => getComputedStyle(e).fontWeight), '700');
  await key('Control+z'); await go('L1'); await pull('L2'); await opt('Điền không kèm định dạng'); expect.deepEqual(await txt('L2'), ['5']); expect.ok(+(await td('L2').evaluate((e) => getComputedStyle(e).fontWeight)) < 600);

  step('S64: kéo viền vùng chọn để dời ô, công thức trỏ tới đi theo; đích có dữ liệu thì hỏi; giữ Ctrl thì chép');
  await type('A9', '=A1+1'); await go('A1');
  await edge('A1', 'H9', { see0: async () => expect.equal(await td('A1').evaluate((e) => e.style.cursor), 'move'), see: async () => { expect.equal(await page.locator('.drag-tip').textContent(), 'H9'); expect.equal(await td('H9').locator('.dg.on').count(), 1); } });
  expect.deepEqual(await txt('A1', 'H9'), ['', '1']); expect.equal(await raw('A9'), '=H9+1');
  await key('Control+z'); expect.deepEqual(await txt('A1', 'H9'), ['1', '']);
  await go('A1'); await edge('A1', 'B2'); expect.equal(await page.getByText('Vùng đích đã có dữ liệu').count(), 1); await page.locator('.dialog, [role="dialog"]').getByText('Hủy', { exact: true }).click(); expect.deepEqual(await txt('A1', 'B2'), ['1', '20']);
  await go('A2'); { const b = await td('A2').boundingBox(); await page.mouse.move(b.x + 30, b.y + 1); await page.mouse.down(); await page.keyboard.down('Control'); await page.mouse.move(...(await mid('H10')), { steps: 3 }); await page.mouse.up(); await page.keyboard.up('Control'); await page.waitForTimeout(60); }
  expect.deepEqual(await txt('A2', 'H10'), ['2', '2']);
  await go('A3'); await edge('A3', 'H11', { button: 'right' }); await page.getByText('Tạo liên kết tới đây', { exact: true }).click(); await page.waitForTimeout(60); expect.equal(await raw('H11'), '=$A$3');

  step('S64: bấm sát mép ô đang chọn không dời gì; bấm đúp ô vuông điền xuống theo cột bên phải khi bên trái trống');
  await go('A4'); { const b = await td('A4').boundingBox(); await page.mouse.click(b.x + 30, b.y + 1); } expect.equal(await sel(), 'A4'); expect.deepEqual(await txt('A4'), ['4']);
  for (const a of ['Q1', 'Q2', 'Q3', 'Q4']) await type(a, 'k'); await type('P1', '=Q1'); await go('P1'); await page.locator('.fill-handle').first().dblclick(); await page.waitForTimeout(80); expect.equal(await raw('P4'), '=Q4');

  step('S62: dán một ô công thức vào các ô gộp giữ nguyên ô gộp; ô gộp kéo xuống ra ô gộp');
  await go('S1:T1'); await page.locator('.ribbon button[title^="Gộp"]').first().click(); await page.waitForTimeout(80);
  await go('S1'); await key('7'); await key('Enter'); await td('S1').click(); await pull('S3');
  expect.deepEqual(await txt('S1', 'S2', 'S3'), ['7', '7', '7']); expect.equal(await td('S3').getAttribute('colspan'), '2');
  await go('C1'); await key('Control+c'); await td('S1').click(); await page.keyboard.down('Shift'); await td('S3').click(); await page.keyboard.up('Shift'); await special('Dán công thức');
  expect.equal(await td('S2').getAttribute('colspan'), '2'); await td('S2').click(); expect.equal(await fx.inputValue(), '=Q2*R2');

  step('S66: nút Lọc và nút danh sách trên ô đang chọn bấm được, ô vuông điền không che');
  await key('Shift+F11'); await type('A1', 'Tên'); await type('B1', 'Số'); await type('A2', 'x'); await type('B2', '1'); await go('A1'); await key('Control+Shift+L'); await page.waitForTimeout(150);
  for (const a of ['A1', 'B1']) { await go(a); await td(a).locator('.flt-btn').click({ timeout: 3000 }); expect.equal(await page.locator('.flt-pop').count(), 1, 'nút Lọc ' + a); await key('Escape'); await page.waitForTimeout(80); }
  const hit = await td('B1').evaluate((e) => { const b = e.getBoundingClientRect(); return document.elementFromPoint(b.right - 2, b.bottom - 2)?.className; }); expect.equal(hit, 'fill-handle', 'góc ô vẫn kéo điền được');
};
