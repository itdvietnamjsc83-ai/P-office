/* 31/12/2026 10:51, 10:55 (S86): kéo giãn hàng, cột tự do, tắt được tự co; chữ và số trong ô luôn hiện đủ, không bị cắt, không ra ####;
   đặt cỡ theo số (cm, mm, đơn vị Excel, điểm ảnh). Tệp Excel mở ra giữ nguyên cỡ gốc.
   31/12/2026 20:16 (S99): ba công tắc tự co mặc định TẮT, kéo gì chỉ đổi cái đó; bật lên mới tự co. */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.setViewportSize({ width: 1366, height: 768 });
  await page.goto(baseURL + '#sheet'); await page.waitForSelector('.cells td'); await page.keyboard.press('Shift+F11');
  const H = '.doc-host:not([hidden]) ', td = (a) => page.locator(`${H}td[data-a="${a}"]`).first(), w = (a) => td(a).evaluate((e) => Math.round(e.getBoundingClientRect().width)), h = (a) => td(a).evaluate((e) => Math.round(e.getBoundingClientRect().height));
  const go = async (a) => { await page.locator(`${H}.namebox`).first().fill(a); await page.keyboard.press('Enter'); await page.waitForTimeout(80); };
  const put = async (a, t) => { await go(a); await page.keyboard.type(t); await page.keyboard.press('Enter'); await page.waitForTimeout(60); };
  const near = (a, b, tol, m) => expect.ok(Math.abs(a - b) <= tol, `${m}: ${a} ≈ ${b}`);
  const dragCol = async (n, dx) => { const b = await page.locator(`${H}thead .col-rsz`).nth(n).boundingBox(); await page.mouse.move(b.x + b.width / 2, b.y + 8); await page.mouse.down(); await page.mouse.move(b.x + b.width / 2 + dx, b.y + 8, { steps: 6 }); await page.mouse.up(); await page.waitForTimeout(150); };
  const dragRow = async (a, dy) => { const b = await page.locator(`${H}tbody tr:has(td[data-a="${a}"]) .row-rsz`).first().boundingBox(); await page.mouse.move(b.x + 10, b.y + b.height / 2); await page.mouse.down(); await page.mouse.move(b.x + 10, b.y + b.height / 2 + dy, { steps: 6 }); await page.mouse.up(); await page.waitForTimeout(150); };
  /** chữ của ô nằm trọn trong ô (không bị cắt trên, dưới) */
  const full = (a) => td(a).evaluate((d) => { const g = document.createRange(); g.selectNodeContents(d); const x = g.getBoundingClientRect(), q = d.getBoundingClientRect(); return x.height <= q.height + 1.5; });
  const sw = async (n) => { await page.locator('.ribbon button:has-text("Định dạng"):visible').last().click(); await page.locator('.pop-menu button', { hasText: n }).first().click(); await page.waitForTimeout(120); await page.keyboard.press('Escape'); };

  step('Mặc định: kéo cột, hàng tự do, không kéo theo gì khác');
  await put('A1', '123456789'); await put('B1', 'Máy chủ cơ sở dữ liệu và thiết bị lưu trữ dự phòng'); await go('B1'); await page.locator('.ribbon button:has-text("Xuống dòng"):visible, .ribbon button[aria-label="Xuống dòng"]:visible').first().click(); await page.waitForTimeout(150);
  { const w0 = await w('B1'), h0 = await h('A1'); await dragCol(0, -70); near(await w('A1'), 26, 2, 'cột A hẹp đúng theo chuột'); near(await w('B1'), w0, 1, 'cột B giữ nguyên'); near(await h('A1'), h0, 1, 'hàng 1 giữ nguyên');
    await dragCol(1, 60); near(await h('A1'), h0, 1, 'kéo rộng cột B: hàng giữ nguyên'); await dragRow('A1', -(h0 - 24)); near(await h('A1'), 24, 2, 'hàng thấp đúng theo chuột'); near(await w('B1'), w0 + 60, 1, 'kéo hàng: cột giữ nguyên'); }
  await page.keyboard.press('Shift+F11'); await page.waitForTimeout(200);

  step('Bật Luôn hiện đủ nội dung và hai công tắc tự co. Cột có số: kéo hẹp tối đa vẫn đủ số, không ra ####');
  for (const n of ['Luôn hiện đủ nội dung', 'Hàng tự co theo cột', 'Cột tự co theo hàng']) await sw(n);
  await put('A1', '123456789'); await put('B1', 'Máy chủ cơ sở dữ liệu và thiết bị lưu trữ dự phòng cho trung tâm'); await put('C1', 'x');
  await dragCol(0, -80);
  expect.equal((await td('A1').innerText()).trim(), '123456789'); const wA = await w('A1'); expect.ok(wA > 50 && wA < 96, `cột A dừng ở mức vừa đủ (${wA})`);

  step('Ô Xuống dòng: thu hẹp cột thì hàng tự cao thêm; kéo hàng thấp thì cột tự rộng ra; chữ luôn đủ');
  await go('B1'); await page.locator('.ribbon button:has-text("Xuống dòng"):visible, .ribbon button[aria-label="Xuống dòng"]:visible').first().click(); await page.waitForTimeout(150);
  const h1 = await h('B1'); await dragCol(1, -26); const h2 = await h('B1'); expect.ok(h2 > h1 && await full('B1'), `hàng cao thêm (${h1} → ${h2})`);
  const wb = await w('B1'); await dragRow('B1', -Math.round(h2 / 2)); expect.ok(await w('B1') > wb + 20 && await full('B1'), `cột rộng ra (${wb} → ${await w('B1')})`);
  await page.keyboard.press('Control+z'); await page.waitForTimeout(120); near(await h('B1'), h2, 1, 'Hoàn tác trả chiều cao'); near(await w('B1'), wb, 1, 'Hoàn tác trả độ rộng');

  step('Tắt Hàng tự co theo cột, Cột tự co theo hàng: kéo cái nào chỉ đổi cái đó');
  await sw('Hàng tự co theo cột'); await sw('Cột tự co theo hàng');
  const h3 = await h('B1'); await dragCol(1, 120); near(await h('B1'), h3, 1, 'hàng giữ nguyên khi kéo cột');
  const w3 = await w('B1'); await dragRow('B1', 40); near(await w('B1'), w3, 1, 'cột giữ nguyên khi kéo hàng'); near(await h('B1'), h3 + 40, 2, 'hàng cao theo chuột');
  await dragRow('B1', -200); expect.ok(await full('B1') && await h('B1') > 20, 'kéo thấp quá thì dừng ở mức đủ chữ');
  await sw('Hàng tự co theo cột'); await sw('Cột tự co theo hàng');

  step('Gõ số vào ô Rộng, Cao trên Ribbon; đổi đơn vị');
  const inp = (n) => page.locator(`.ribbon input[aria-label="${n}"]:visible`).first();
  await go('D1'); await inp('Rộng').fill('5'); await page.keyboard.press('Enter'); await page.waitForTimeout(150); near(await w('D1'), 189, 1, '5 cm = 189 điểm ảnh');
  await go('D3'); await inp('Cao').fill('1,5'); await page.keyboard.press('Enter'); await page.waitForTimeout(150); near(await h('D3'), 57, 1, '1,5 cm = 57 điểm ảnh');
  await page.screenshot({ path: join(out, 'sheet-size-ribbon.png') });

  step('Hộp Cỡ hàng và cột: nhiều cột một lúc, xem trước, Hủy trả lại, Vừa bề ngang trang in');
  await go('E1:G1'); const open = async () => { await page.locator('.ribbon button:has-text("Định dạng"):visible').last().click(); await page.locator('.pop-menu button', { hasText: 'Độ rộng cột…' }).first().click(); await page.waitForSelector('.dlg .rc-size'); };
  await open(); const box = page.locator('.dlg input[aria-label="Độ rộng cột"]'); expect.equal(await box.inputValue(), '2,54', '96 điểm ảnh = 2,54 cm');
  await box.fill('30'); await page.locator('.dlg select[aria-label="Đơn vị"]').selectOption('mm'); await page.screenshot({ path: join(out, 'sheet-size-dialog.png') });
  await box.fill('30'); await page.locator('.dlg button:text-is("OK")').click(); await page.waitForTimeout(150); for (const a of ['E1', 'F1', 'G1']) near(await w(a), 113, 1, `${a} rộng 30 mm`);
  await open(); await page.locator('.dlg button:text-is("Về mặc định")').click(); await page.waitForTimeout(120); near(await w('F1'), 96, 1, 'thấy ngay trên trang'); await page.locator('.dlg button:text-is("Hủy")').click(); await page.waitForTimeout(120); near(await w('F1'), 113, 1, 'Hủy trả lại');
  await open(); await box.fill('0,5'); expect.equal(await page.locator('.dlg .rc-note').count(), 1); await page.locator('.dlg button:text-is("Hủy")').click();
  const b0 = await w('B1'); await go('A1:D1'); await open(); await page.locator('.dlg button:text-is("Vừa bề ngang trang in")').click(); await page.waitForTimeout(150); await page.locator('.dlg button:text-is("OK")').click(); await page.waitForTimeout(150);
  const sum = (await Promise.all(['A1', 'B1', 'C1'].map(w))).reduce((a, b) => a + b, 0); expect.ok(sum > 560 && sum < 700, `ba cột có nội dung vừa bề ngang giấy A4 (${sum})`);
  await page.keyboard.press('Control+z'); await page.waitForTimeout(120); near(await w('B1'), b0, 1, 'một bước hoàn tác');

  step('Lưu rồi mở lại: cỡ hàng, cột và công tắc giữ nguyên');
  await sw('Cột tự co theo hàng'); const all = async () => { const o = {}; for (const a of ['A1', 'B1', 'C1', 'D1', 'E1', 'F1', 'D3']) o[a] = [await w(a), await h(a)]; return o; }, before = await all();
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('Control+s')]); const f = join(out, 'size-free.xlsx'); await dl.saveAs(f);
  await page.goto('about:blank'); await page.goto(baseURL); await page.waitForSelector('button.launch.open');
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.locator('button.launch.open:visible').first().click()]); await ch.setFiles(f);
  await page.waitForSelector('.cells td[data-a="A1"]'); await page.waitForSelector('.work-loading', { state: 'detached' }); await page.waitForTimeout(300);
  const after = await all(); for (const k in before) { near(after[k][0], before[k][0], 1, `${k} độ rộng`); near(after[k][1], before[k][1], 1, `${k} chiều cao`); }
  const w5 = await w('B1'); await dragRow('B1', 30); near(await w('B1'), w5, 1, 'công tắc Cột tự co theo hàng vẫn đang tắt');
};
