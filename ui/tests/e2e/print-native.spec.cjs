/* In trực tiếp tới máy in của máy tính và Xuất PDF không treo (góp ý chạy thử 1.0.0).
   Giả lập vỏ ứng dụng (window.__TAURI__) để kiểm phần giao diện: bảng In liệt kê máy in thật,
   mặc định chọn máy in mặc định, bấm In gửi thẳng (print_native) kèm chế độ hai mặt;
   Lưu thành PDF hỏi nơi lưu rồi dựng tệp (không qua hộp thoại in); hủy / lỗi được báo rõ;
   cửa sổ in chế độ native gọi native_render và chuyển sang nút “In…” khi vỏ báo lỗi. */
const { join } = require('node:path');

const stub = () => {
  const calls = [];
  window.__calls = calls;
  window.__nativeResult = null; // null: thành công; chuỗi: lỗi trả về
  const ok = (v) => Promise.resolve(v);
  const win = { label: 'main', setTitle: () => ok(), close: () => ok(), destroy: () => ok(), isFullscreen: () => ok(false), setFullscreen: () => ok(), onCloseRequested: () => ok(() => {}) };
  window.__TAURI__ = {
    core: {
      invoke: (cmd, args) => {
        calls.push({ cmd, args: args && typeof args === 'object' && !(args instanceof Uint8Array) ? JSON.parse(JSON.stringify(args)) : null });
        switch (cmd) {
          case 'list_printers': return ok([{ name: 'HP_LaserJet_M404', label: 'HP LaserJet M404', isDefault: true }, { name: 'Canon_LBP', label: 'Canon LBP', isDefault: false }]);
          case 'print_native':
            if (window.__nativeResult) return Promise.reject(window.__nativeResult);
            return ok(args.job.mode === 'pdf' ? args.job.path : `Đã gửi tới máy in ${args.job.printer.replace(/_/g, ' ')}`);
          case 'take_print': return ok('<!DOCTYPE html><html><head><style>body{margin:16px}</style></head><body><div class="po-page">Trang thử</div></body></html>');
          case 'take_pending_files': return ok([]);
          default: return ok(null);
        }
      },
    },
    dialog: {
      open: () => ok(null),
      save: (o) => { calls.push({ cmd: 'dialog.save', args: o }); return ok(window.__savePath === undefined ? '/tmp/Bao_cao' : window.__savePath); },
      ask: () => ok(true),
      message: () => ok(),
    },
    window: { getCurrentWindow: () => win },
    webview: { getCurrentWebview: () => ({ setZoom: () => ok(), onDragDropEvent: () => ok(() => {}) }) },
  };
};

module.exports = async ({ page, ctx, baseURL, expect, step, out }) => {
  await page.addInitScript(stub);
  const calls = (cmd) => page.evaluate((c) => window.__calls.filter((x) => x.cmd === c), cmd);
  const clear = () => page.evaluate(() => { window.__calls.length = 0; });
  const toast = (re) => page.waitForFunction((s) => Array.from(document.querySelectorAll('.toast')).some((t) => new RegExp(s).test(t.textContent)), re.source, { timeout: 5000 });
  const pick = async (aria, label) => {
    await page.click(`.print-opts .vsel[aria-label="${aria}"]`);
    await page.click(`.pop-menu .pm-item:has-text("${label}")`);
  };
  const openPrint = async () => {
    await page.keyboard.press('ControlOrMeta+p');
    await page.waitForSelector('.print-page .print-opts');
    await page.waitForFunction(() => window.__calls.some((c) => c.cmd === 'list_printers'));
  };

  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.writer-scroll .body-sec > .sheet');

  step('Bảng In: liệt kê máy in của máy tính (tên hiển thị), mặc định chọn máy in mặc định');
  await openPrint();
  await page.waitForFunction(() => /HP LaserJet M404 \(mặc định\)/.test(document.querySelector('.print-opts .vsel[aria-label="Máy in"]')?.textContent ?? ''));
  expect.match(await page.textContent('.print-page .big-print'), /In$/);
  await page.click('.print-opts .vsel[aria-label="Máy in"]');
  const items = await page.$$eval('.pop-menu .pm-item', (e) => e.map((x) => x.textContent.trim()));
  expect.deepEqual(items.map((x) => x.replace(/^PDF/, '')), ['HP LaserJet M404 (mặc định)', 'Canon LBP', 'Hộp thoại in của hệ thống…', 'Lưu thành PDF']);
  await page.keyboard.press('Escape');
  await page.screenshot({ path: join(out, 'print-native-panel.png') });

  step('Bấm In → gửi thẳng tới máy in mặc định, không mở hộp thoại in');
  await clear();
  await page.click('.print-page .big-print');
  await toast(/Đã gửi tới máy in HP LaserJet M404 \(\d+ trang\)/);
  let pn = await calls('print_native');
  expect.equal(pn.length, 1);
  expect.equal(pn[0].args.job.mode, 'print');
  expect.equal(pn[0].args.job.printer, 'HP_LaserJet_M404');
  expect.equal(pn[0].args.job.duplex, 'one');
  expect.ok(pn[0].args.job.wMm > 200 && pn[0].args.job.hMm > 280, 'khổ A4 dọc');
  expect.match(pn[0].args.html, /class="po-page"/);
  expect.equal((await calls('print_html')).length, 0, 'không mở cửa sổ hộp thoại in');

  step('Chọn máy in khác + in hai mặt lật cạnh dài → gửi kèm chế độ hai mặt cho máy in');
  await openPrint();
  await pick('Máy in', 'Canon LBP');
  await pick('In một mặt hay hai mặt', 'lật theo cạnh dài');
  await clear();
  await page.click('.print-page .big-print');
  await toast(/Đã gửi tới máy in Canon LBP/);
  pn = await calls('print_native');
  expect.equal(pn[0].args.job.printer, 'Canon_LBP');
  expect.equal(pn[0].args.job.duplex, 'long');
  expect.equal(await page.evaluate(() => localStorage.getItem('poffice.print.printer')), 'printer:Canon_LBP', 'nhớ máy in đã chọn');

  step('Lưu thành PDF: hỏi nơi lưu, tự thêm đuôi .pdf, dựng tệp thẳng; số bản không nhân vào PDF');
  await openPrint();
  await pick('In một mặt hay hai mặt', 'In một mặt');
  await page.fill('.print-opts input[type=number]', '3');
  await pick('Máy in', 'Lưu thành PDF');
  expect.match(await page.textContent('.print-page .big-print'), /Lưu PDF/);
  await clear();
  await page.click('.print-page .big-print');
  await toast(/Đã lưu PDF: Bao_cao\.pdf/);
  const sv = await calls('dialog.save');
  expect.equal(sv.length, 1);
  expect.match(sv[0].args.defaultPath, /\.pdf$/);
  pn = await calls('print_native');
  expect.equal(pn[0].args.job.mode, 'pdf');
  expect.equal(pn[0].args.job.path, '/tmp/Bao_cao.pdf');
  const pdfPages = await page.evaluate(() => window.__poPrint.pages);

  step('Số bản 3 khi in ra giấy vẫn nhân bản (đối chiếu số trang với PDF)');
  await openPrint();
  await pick('Máy in', 'HP LaserJet M404');
  await page.fill('.print-opts input[type=number]', '3');
  await clear();
  await page.click('.print-page .big-print');
  await toast(/Đã gửi tới máy in HP LaserJet M404/);
  expect.equal(await page.evaluate(() => window.__poPrint.pages), pdfPages * 3);
  await openPrint();

  step('Hủy hộp thoại chọn nơi lưu → không làm gì; đóng cửa sổ in giữa chừng → báo đã hủy; lỗi → báo rõ, gợi ý hộp thoại in');
  await pick('Máy in', 'Lưu thành PDF');
  await page.evaluate(() => { window.__savePath = null; });
  await clear();
  await page.click('.print-page .big-print');
  await page.waitForFunction(() => window.__calls.some((c) => c.cmd === 'dialog.save'));
  await page.waitForTimeout(300);
  expect.equal((await calls('print_native')).length, 0);
  await page.evaluate(() => { window.__savePath = undefined; window.__nativeResult = 'Đã đóng cửa sổ in trước khi xong'; });
  await openPrint();
  await page.click('.print-page .big-print');
  await toast(/Đã hủy xuất PDF/);
  await page.evaluate(() => { window.__nativeResult = 'Không tạo được tệp PDF'; });
  await openPrint();
  await page.click('.print-page .big-print');
  await toast(/Chưa xuất được PDF: Không tạo được tệp PDF.*In…/);
  await page.evaluate(() => { window.__nativeResult = null; });

  step('Chọn “Hộp thoại in của hệ thống…” → mở cửa sổ in với hộp thoại của hệ điều hành như trước');
  await openPrint();
  await pick('Máy in', 'Hộp thoại in của hệ thống');
  await clear();
  await page.click('.print-page .big-print');
  await page.waitForFunction(() => window.__calls.some((c) => c.cmd === 'print_html'));
  expect.equal((await calls('print_native')).length, 0);

  step('Tệp › Xuất › Xuất PDF → hỏi nơi lưu, dựng PDF thẳng');
  await page.keyboard.press('Escape');
  await page.click('.tabs button:has-text("Tệp")');
  await page.click('.backstage aside button:has-text("Xuất")');
  expect.match(await page.textContent('.backstage .info-card.wide'), /Chọn nơi lưu/);
  await clear();
  await page.click('.backstage .info-card button:has-text("Xuất PDF")');
  await toast(/Đã lưu PDF: Bao_cao\.pdf/);
  expect.equal((await calls('print_native'))[0].args.job.mode, 'pdf');

  step('Cửa sổ in (native): hiển thị tài liệu, gọi native_render; vỏ báo lỗi → hiện nút “In…” (hộp thoại hệ điều hành)');
  const p2 = await ctx.newPage();
  await p2.addInitScript(stub);
  await p2.goto(baseURL + '#__print:n7;native');
  await p2.waitForFunction(() => window.__calls.some((c) => c.cmd === 'native_render'));
  expect.deepEqual((await p2.evaluate(() => window.__calls.find((c) => c.cmd === 'native_render').args)), { id: 'n7' });
  expect.match(await p2.textContent('.po-print-bar'), /Đang dựng tài liệu/);
  expect.equal(await p2.isVisible('.po-print-bar button[data-a=print]'), false, 'đang dựng: ẩn nút In…');
  expect.match(await p2.textContent('.po-page'), /Trang thử/);
  await p2.evaluate(() => window.__poNativeFail('Máy in không sẵn sàng'));
  expect.equal(await p2.isVisible('.po-print-bar button[data-a=print]'), true);
  expect.match(await p2.textContent('.po-print-bar'), /Máy in không sẵn sàng.*In…/);
  await p2.screenshot({ path: join(out, 'print-native-fail.png') });
  await p2.click('.po-print-bar button[data-a=print]');
  await p2.waitForFunction(() => window.__calls.some((c) => c.cmd === 'print_window'));
  await p2.close();
};
