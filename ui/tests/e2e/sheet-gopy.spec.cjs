const cellLine = require('./lib/cell-line.cjs');
/* Sheet – góp ý chạy thử 1.0.0: kéo độ rộng cột mượt, bấm đúp đường chia để tự vừa các cột/hàng đang chọn,
   Ctrl chọn nhiều vùng, chép định dạng cho cả cột/nhiều vùng, viền trên/trái không bị lưới che,
   nút phân cách hàng nghìn, tab trang tính tô kín màu */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL + '#sheet');
  await page.waitForSelector('.cells td');
  await page.click('.sheet-tabs .add'); await page.waitForTimeout(300);
  const td = (r, c) => `.cells tbody tr:nth-child(${r}) td:nth-of-type(${c})`;
  const type = async (r, c, t) => { await page.click(td(r, c)); await page.keyboard.type(t); await page.keyboard.press('Enter'); };
  const thW = (i) => page.$eval(`.cells thead th:nth-child(${i + 1})`, (e) => Math.round(e.getBoundingClientRect().width));
  await type(2, 2, 'Nội dung khá dài trong ô B2 cần tự vừa');
  await type(3, 3, '2000000');
  await type(4, 4, 'Ngắn');

  step('Viền: tô "Tất cả viền" thì cạnh trên và cạnh trái vùng hiện đủ (không bị đường lưới ô kề che)');
  await page.click(td(5, 2)); await page.click(td(8, 4), { modifiers: ['Shift'] });
  await page.click('.ribbon button.rb-caret[title="Viền ô – tùy chọn"]'); await page.click('.pop-menu .pm-item:has-text("Tất cả viền")'); await page.waitForTimeout(100);
  expect.equal((await cellLine(page, 'B5', 'top')).color, 'rgb(17, 17, 17)', 'cạnh trên (đáy ô B4)');
  expect.equal((await cellLine(page, 'B5', 'left')).color, 'rgb(17, 17, 17)', 'cạnh trái (phải ô A5)');

  step('Kéo độ rộng cột: cột thu/giãn ngay khi kéo, vùng chọn không nhảy');
  await page.click(td(2, 2));
  const h = await page.locator('.cells thead th').nth(2).locator('.col-rsz').boundingBox();
  const w0 = await thW(2);
  await page.mouse.move(h.x + 2, h.y + 5); await page.mouse.down();
  const live = [];
  for (let i = 1; i <= 4; i++) { await page.mouse.move(h.x + 2 - i * 8, h.y + 5 + (i % 2) * 250); live.push(await thW(2)); }
  const selDuring = await page.$$eval('.cells td.sel', (x) => x.map((e) => e.dataset.a).join(','));
  await page.mouse.up(); await page.waitForTimeout(100);
  expect.equal(live.join(','), [w0 - 8, w0 - 16, w0 - 24, w0 - 32].join(','), 'độ rộng đổi từng bước khi kéo');
  expect.equal(selDuring, 'B2', 'vùng chọn giữ nguyên khi kéo qua các ô');
  expect.equal(await thW(2), w0 - 32, 'độ rộng sau khi thả');

  step('Bấm đúp đường chia cột trong vùng chọn B2:D4 → B, C, D đều vừa khít chữ');
  await page.click(td(2, 2)); await page.click(td(4, 4), { modifiers: ['Shift'] });
  const e0 = await thW(5);
  await page.locator('.cells thead th').nth(3).locator('.col-rsz').dblclick(); await page.waitForTimeout(150);
  const [sw, cw] = await page.$eval(td(2, 2), (e) => [e.scrollWidth, e.clientWidth]);
  expect.ok(sw <= cw, `B2 không bị cắt chữ (${sw} ≤ ${cw})`);
  expect.ok((await thW(4)) < 70, 'cột D (chữ ngắn) thu nhỏ vừa chữ');
  expect.equal(await thW(5), e0, 'cột E ngoài vùng chọn giữ nguyên');
  step('Bấm đúp đường chia hàng trong vùng chọn → các hàng tự vừa chiều cao');
  await page.click(td(2, 2)); await page.click('.ribbon button[title^="Xuống dòng"]').catch(() => {});
  await page.locator('.cells thead th').nth(2).locator('.col-rsz').hover();
  await page.click(td(2, 2)); await page.click(td(3, 2), { modifiers: ['Shift'] });
  await page.locator('.cells tbody tr:nth-child(2) th .row-rsz').dblclick(); await page.waitForTimeout(150);
  const rh = await page.$eval('.cells tbody tr:nth-child(2)', (e) => e.getBoundingClientRect().height);
  expect.ok(rh >= 22, 'chiều cao hàng hợp lệ sau khi tự vừa');

  step('Ctrl + bấm/kéo chọn nhiều vùng rời nhau, định dạng áp cho tất cả');
  await page.click(td(10, 1)); await page.click(td(12, 3), { modifiers: ['ControlOrMeta'] });
  const p1 = await page.locator(td(14, 5)).boundingBox(), p2 = await page.locator(td(15, 6)).boundingBox();
  await page.keyboard.down('ControlOrMeta'); await page.mouse.move(p1.x + 5, p1.y + 5); await page.mouse.down(); await page.mouse.move(p2.x + 5, p2.y + 5, { steps: 4 }); await page.mouse.up(); await page.keyboard.up('ControlOrMeta');
  expect.equal(await page.$$eval('.cells td.sel', (x) => x.map((e) => e.dataset.a).join(',')), 'A10,C12,E14,F14,E15,F15', 'ba vùng được chọn');
  await page.keyboard.press('ControlOrMeta+b'); await page.waitForTimeout(100);
  expect.equal(await page.$$eval('.cells td', (x) => x.filter((e) => e.style.fontWeight === '700').map((e) => e.dataset.a).join(',')), 'A10,C12,E14,F14,E15,F15', 'in đậm cả ba vùng');
  await page.click(td(11, 2));
  expect.equal(await page.$$eval('.cells td.sel', (x) => x.length), 1, 'bấm thường bỏ chọn nhiều vùng');

  step('Chép định dạng: nguồn A10 → bấm tiêu đề cột G (cả cột) và hàng giữ Ctrl');
  await page.click(td(10, 1));
  await page.click('.ribbon button[title^="Chép định dạng"]');
  await page.click('.cells thead th:nth-child(8)'); await page.waitForTimeout(150);
  expect.ok((await page.$$eval('.cells td[data-a^="G"]', (x) => x.filter((e) => e.style.fontWeight === '700').length)) >= 10, 'cả cột G (phần đã dùng) nhận định dạng');
  expect.ok(!(await page.$('.grid.painting')), 'bấm một lần: tự tắt sau khi áp dụng');

  step('Nút phân cách hàng nghìn: bấm để bật, bấm lại để bỏ; cột tự giãn khi số dài ra');
  await page.click(td(3, 3));
  const c0w = await thW(3);
  await page.click('.ribbon button[title^="Phân cách hàng nghìn"]'); await page.waitForTimeout(100);
  expect.equal(await page.$eval(td(3, 3), (e) => e.textContent), '2.000.000');
  // chữ nằm trọn trong ô: cột đặt sẵn độ rộng chỉ nới khi số thật sự thiếu chỗ (S86), không nới vì vài điểm ảnh lề
  const [s1, c1] = await page.$eval(td(3, 3), (e) => { const g = document.createRange(); g.selectNodeContents(e); const a = g.getBoundingClientRect(), b = e.getBoundingClientRect(); return [Math.round(b.left - a.left), Math.round(a.right - b.right)]; });
  expect.ok(s1 <= 0 && c1 <= 0 && (await thW(3)) >= c0w, 'cột C đủ chỗ cho 2.000.000 ' + [s1, c1]);
  await page.click('.ribbon button[title^="Phân cách hàng nghìn"]'); await page.waitForTimeout(100);
  expect.equal(await page.$eval(td(3, 3), (e) => e.textContent), '2000000');

  step('Tab trang tính: tab đang mở nền đậm; tab có màu tô kín cả tab');
  expect.equal(await page.$eval('.sheet-tabs button.on', (e) => getComputedStyle(e).color), 'rgb(255, 255, 255)', 'chữ trắng trên nền màu Sheet');
  const tong = await page.$eval('.sheet-tabs button:has-text("Tổng hợp")', (e) => [getComputedStyle(e).backgroundColor, e.className]);
  expect.equal(tong[0], 'rgb(157, 23, 77)', 'tab Tổng hợp tô kín màu');

  step('Chép định dạng như Writer/Word: bấm một lần áp một lần; bấm đúp chép hàng loạt; tắt bằng Esc, phím bất kỳ, bấm lại nút');
  await page.click('.sheet-tabs button >> nth=0'); await page.waitForTimeout(200);
  const on = () => page.$('.grid.painting').then((x) => !!x);
  const btn = '.ribbon button[title^="Chép định dạng"]';
  const fill = (r, c) => page.$eval(td(r, c), (e) => e.style.background || e.style.backgroundColor);
  await page.click(td(1, 1)); await page.click(btn); expect.ok(await on(), 'bật');
  await page.click(td(20, 1)); await page.waitForTimeout(100);
  expect.equal(await fill(20, 1), 'rgb(15, 118, 110)', 'áp dụng một lần'); expect.ok(!(await on()), 'tự tắt');
  await page.click(td(1, 1)); await page.click(btn); await page.keyboard.press('Escape'); expect.ok(!(await on()), 'Esc tắt');
  await page.click(td(1, 1)); await page.click(btn); await page.waitForTimeout(600); await page.click(btn); expect.ok(!(await on()), 'bấm lại nút tắt');
  await page.click(td(1, 1)); await page.dblclick(btn); expect.ok(await on(), 'bấm đúp: hàng loạt');
  await page.click(td(22, 1)); await page.waitForTimeout(80); await page.click(td(24, 2)); await page.waitForTimeout(80);
  expect.equal(`${await fill(22, 1)}|${await fill(24, 2)}`, 'rgb(15, 118, 110)|rgb(15, 118, 110)', 'áp dụng liên tiếp hai vùng'); expect.ok(await on(), 'vẫn bật');
  expect.match(await page.$eval('.st-badge', (e) => e.textContent), /hàng loạt/, 'thanh trạng thái báo chế độ');
  await page.keyboard.press('Shift'); expect.ok(await on(), 'phím bổ trợ không tắt');
  await page.keyboard.press('x'); await page.waitForTimeout(50); expect.ok(!(await on()), 'phím bất kỳ tắt');

  step('Ẩn hàng như Excel: hàng 4–5 biến mất khỏi lưới, dấu kép ở số hàng 6, mũi tên nhảy qua; Hiện hàng trả lại');
  const rowTh = (n) => page.locator('.cells tbody tr th').filter({ hasText: new RegExp('^' + n + '$') }).first();
  const has = (a) => page.$(`td[data-a="${a}"]`).then((x) => !!x);
  await rowTh(4).click(); await rowTh(5).click({ modifiers: ['Shift'] }); await rowTh(5).click({ button: 'right' });
  await page.getByText('Ẩn hàng', { exact: true }).click(); await page.waitForTimeout(150);
  expect.equal(`${await has('A3')}|${await has('A4')}|${await has('A5')}|${await has('A6')}`, 'true|false|false|true', 'hàng 4–5 không còn trên lưới');
  expect.ok(await rowTh(6).evaluate((e) => e.classList.contains('hidr-above')), 'dấu hàng ẩn ở số hàng 6');
  await page.click('td[data-a="B3"]'); await page.keyboard.press('ArrowDown');
  expect.equal(await page.$eval('input.namebox', (e) => e.value), 'B6', 'mũi tên xuống từ B3 sang B6');
  await rowTh(3).click(); await rowTh(6).click({ modifiers: ['Shift'] }); await rowTh(6).click({ button: 'right' });
  await page.getByText('Hiện hàng', { exact: true }).click(); await page.waitForTimeout(150);
  expect.ok((await has('A4')) && (await has('A5')), 'hiện lại hàng 4–5');

  step('Con trỏ như Excel: mũi tên chỉ xuống ở tiêu đề cột, chỉ sang phải ở số hàng; đường chia vẫn là con trỏ kéo giãn');
  const cur = await page.evaluate(() => { const c = document.querySelectorAll('.cells thead th')[2], r = document.querySelector('.cells tbody th'); const g = (e) => getComputedStyle(e).cursor; return [g(c).includes('8 14'), g(r).includes('14 8'), g(c.querySelector('.col-rsz')), g(r.querySelector('.row-rsz'))].join('|'); });
  expect.equal(cur, 'true|true|col-resize|row-resize', 'con trỏ tiêu đề cột/hàng');

  step('Sửa ô: bấm đúp vào ô rồi bấm tiếp trong ô chỉ đặt con trỏ, không thoát sửa; bấm ô khác mới lưu và thoát');
  await page.click('td[data-a="H30"]'); await page.keyboard.type('Hà Nội 2026'); await page.keyboard.press('Enter');
  await page.dblclick('td[data-a="H30"]');
  const ib = await page.locator('td[data-a="H30"] .cell-input').boundingBox();
  await page.mouse.click(ib.x + 22, ib.y + ib.height / 2); await page.waitForTimeout(100);
  expect.equal(await page.locator('td[data-a="H30"] .cell-input').count(), 1, 'vẫn đang sửa sau khi bấm trong ô');
  await page.keyboard.type('X');
  await page.mouse.dblclick(ib.x + 60, ib.y + ib.height / 2); await page.waitForTimeout(100);
  expect.equal(await page.$eval('.cell-input', (i) => i.value), 'HàX Nội 2026', 'bấm đúp trong ô không nạp lại nội dung cũ');
  await page.click('td[data-a="J32"]'); await page.waitForTimeout(100);
  expect.equal(`${await page.locator('.cell-input').count()}|${await page.locator('td[data-a="H30"]').innerText()}`, '0|HàX Nội 2026', 'bấm ô khác: lưu và thoát sửa');

  step('Xem ngắt trang: màu ô như chế độ thường; khung trang khớp đúng cột/hàng thật');
  await page.click('.st-view[title="Xem ngắt trang"]'); await page.waitForTimeout(200);
  const bgs = await page.evaluate(() => [getComputedStyle(document.querySelector('.grid')).backgroundColor, getComputedStyle(document.querySelector('td[data-a="G20"]')).backgroundColor].join('|'));
  expect.equal(bgs, 'rgba(0, 0, 0, 0)|rgba(0, 0, 0, 0)', 'không phủ nền xám');
  const fit = await page.evaluate(() => {
    const boxes = [...document.querySelectorAll('.page-wm')]; if (!boxes.length) return 'không có khung trang';
    const tds = [...document.querySelectorAll('.cells td[data-a]')].map((t) => t.getBoundingClientRect());
    const near = (v, list) => list.some((x) => Math.abs(x - v) <= 2);
    const xs = tds.flatMap((t) => [t.left, t.right]), ys = tds.flatMap((t) => [t.top, t.bottom]);
    return boxes.every((d) => { const b = d.getBoundingClientRect(); return near(b.left, xs) && near(b.right, xs) && near(b.top, ys) && near(b.bottom, ys); }) ? 'khớp' : boxes.map((d) => JSON.stringify(d.getBoundingClientRect())).join(' ');
  });
  expect.equal(fit, 'khớp', 'cạnh khung trang trùng cạnh ô');

  step('Xem ngắt trang › chuột phải: chèn/bỏ ngắt trang tại ô vừa bấm, đặt lại, vùng in');
  await page.click('td[data-a="C8"]', { button: 'right' }); await page.waitForTimeout(100);
  await page.getByText('Chèn ngắt trang tại ô C8').click(); await page.waitForTimeout(150);
  const nPages = await page.$$eval('.page-wm', (d) => d.length);
  expect.ok(nPages >= 4, 'chèn ngắt ngang + dọc tạo thêm trang: ' + nPages);
  await page.click('td[data-a="C8"]', { button: 'right' }); await page.getByText('Đặt lại tất cả ngắt trang').click(); await page.waitForTimeout(150);
  expect.ok((await page.$$eval('.page-wm', (d) => d.length)) < nPages, 'đặt lại ngắt trang');
  await page.click('.st-view[title="Thường"]');

  step('Chèn cột/hàng giữa vùng có viền: cột/hàng mới lấy viền như Excel; chuột phải tiêu đề cột ngoài vùng chọn thì chèn đúng cột đó');
  await page.click('td[data-a="P3"]'); await page.click('td[data-a="S8"]', { modifiers: ['Shift'] });
  await page.click('.tabs button:text-is("Trang đầu")').catch(() => {});
  await page.click('.ribbon button.rb-caret[title="Viền ô – tùy chọn"]'); await page.locator('.popup-menu button, [role=menu] button').filter({ hasText: 'Tất cả viền' }).first().click();
  await page.click('td[data-a="A30"]');
  const thR = page.locator('.cells thead th').filter({ hasText: /^R$/ }).first();
  await thR.click({ button: 'right' }); await page.getByText('Chèn cột', { exact: true }).click(); await page.waitForTimeout(150);
  const bd = (a) => Promise.all(['top', 'left', 'bottom', 'right'].map((k) => cellLine(page, a, k))).then((x) => (x.every((q) => q.color === 'rgb(17, 17, 17)') ? 'viền' : 'trống'));
  expect.equal(`${await bd('R5')}|${await bd('S5')}|${await bd('T5')}|${await bd('U5')}`, 'viền|viền|viền|trống', 'cột R mới có viền, vùng dời sang phải đúng 1 cột');

  step('Thiết lập trang › Trang tính: chọn hàng lặp lại bằng chuột; thứ tự trang có hình minh họa');
  await page.click('.tabs button:text-is("Bố cục trang")');
  await page.click('.ribbon .rb-launch[title="Mở hộp thoại Thiết lập trang"]');
  await page.click('.dlg .seg button:has-text("Trang tính")');
  expect.equal(await page.$$eval('.po-card svg', (x) => x.length), 2, 'hai hình minh họa thứ tự trang');
  await page.click('.ref-field:has-text("Hàng lặp lại") .icon-btn'); await page.waitForSelector('.pick-bar');
  const rTh = (n) => page.locator('.cells tbody tr th').filter({ hasText: new RegExp('^' + n + '$') }).first();
  await rTh(1).click(); await rTh(2).click({ modifiers: ['Shift'] });
  expect.equal(await page.$eval('.pick-bar input', (i) => i.value), '$1:$2', 'chọn hàng 1–2 trên lưới');
  await page.keyboard.press('Enter'); await page.waitForTimeout(100);
  expect.equal(await page.$eval('.ref-field:has-text("Hàng lặp lại") input', (i) => i.value), '$1:$2', 'quay về hộp thoại giữ giá trị');
  await page.click('.dlg .btn:has-text("Hủy")');

  step('Trang tính: Ctrl + bấm tab (Mac: sự kiện chuột phải có Ctrl) thêm vào nhóm, không mở menu');
  await page.evaluate(() => { const t = document.querySelectorAll('.sheet-tabs button:not(.add)')[1]; t.dispatchEvent(new MouseEvent('contextmenu', { bubbles: true, cancelable: true, ctrlKey: true, button: 0 })); });
  await page.waitForTimeout(100);
  expect.equal(`${await page.$$eval('.sheet-tabs button.grouped', (x) => x.length)}|${await page.locator('[role=menu]').count()}`, '2|0', 'nhóm 2 trang tính, không mở menu');
  await page.click('.sheet-tabs button:not(.add) >> nth=0');
};
