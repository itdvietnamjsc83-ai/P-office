/* Cấp phép dùng thử (yêu cầu 27/12/2026, kế hoạch Mục 7.12): chưa có giấy phép thì mở và đọc được tệp nhưng không sửa, không lưu,
   không tạo tệp mới được ở cả Writer, Sheet, Slide; nhập mã kích hoạt xong thì sửa và lưu được ngay.
   Giả lập vỏ ứng dụng (window.__TAURI__) và máy chủ cấp phép. */
const { readFileSync } = require('node:fs');
const { join } = require('node:path');

const stub = ({ files, state }) => {
  const calls = []; window.__calls = calls;
  const base = { required: true, canWrite: false, state: 'none', name: '', expires: 0, stale: false, device: 'd'.repeat(32), deviceName: 'May thu', platform: 'linux', url: 'https://lic.test', token: '' };
  const ok = { ...base, canWrite: true, state: 'ok', name: 'Nguyễn Văn Thử', expires: Math.floor(Date.now() / 1000) + 30 * 86400, token: 'a.b' };
  window.__lic = state === 'ok' ? ok : base;
  const p = (v) => Promise.resolve(v), win = { label: 'main', setTitle: () => p(), close: () => p(), destroy: () => p(), isFullscreen: () => p(false), setFullscreen: () => p(), onCloseRequested: () => p(() => {}) };
  window.__TAURI__ = {
    core: { invoke: (cmd, args, opts) => {
      calls.push({ cmd, path: opts?.headers?.['x-path'], token: args?.token });
      if (cmd === 'license_status') return p(window.__lic);
      if (cmd === 'license_install') { window.__lic = ok; return p(ok); }
      if (cmd === 'license_clear') { window.__lic = base; return p(base); }
      if (cmd === 'take_pending_files') return p([]);
      if (cmd === 'read_file') return p(Uint8Array.from(atob(files[args.path.split('/').pop()]), (c) => c.charCodeAt(0)).buffer);
      if (cmd === 'write_file') return window.__lic.canWrite ? p(null) : Promise.reject('Đang ở chế độ xem');
      return p(null);
    } },
    dialog: { open: () => p(null), save: () => p('/tmp/moi.docx'), ask: () => p(true), message: () => p() },
    window: { getCurrentWindow: () => win },
    webview: { getCurrentWebview: () => ({ setZoom: () => p(), onDragDropEvent: () => p(() => {}) }) },
  };
};

module.exports = async ({ page, ctx, baseURL, expect, step, fixtures, out }) => {
  const files = {}; for (const f of ['sample1.docx', 'sample1.xlsx', 'sample1.pptx']) files[f] = readFileSync(join(fixtures, f)).toString('base64');
  // máy chủ giả luôn trả 200: mã lỗi HTTP làm trình duyệt ghi lỗi ra console và bộ chạy tính là hỏng
  let reply = { body: { token: 'a.b', devices: 1, maxDevices: 2 } }; const asked = [];
  await ctx.route('https://lic.test/**', (r) => { asked.push([new URL(r.request().url()).pathname, JSON.parse(r.request().postData())]); return r.fulfill({ status: 200, headers: { 'access-control-allow-origin': '*' }, contentType: 'application/json', body: JSON.stringify(reply.body) }); });
  await page.addInitScript(stub, { files });
  await page.goto(baseURL);
  await page.waitForSelector('.lic-line');
  const open = (f) => page.evaluate((x) => window.__poOpenPaths([x]), '/tmp/' + f);
  const host = '.doc-host:not([hidden])';
  const writes = () => page.evaluate(() => window.__calls.filter((c) => c.cmd === 'write_file').length);
  const toasts = () => page.locator('.toast').allTextContents();
  const closeDlg = async () => { await page.waitForSelector('.dlg:has-text("Giấy phép P.Office")'); await page.keyboard.press('Escape'); await page.waitForSelector('.dlg', { state: 'detached' }); };
  const dirty = () => page.locator(`${host} .save-state`).first().textContent();
  /** bấm mọi lệnh của mọi thẻ: lệnh còn bật không được đổi tài liệu */
  const enabled = async () => {
    const r = []; const tabs = page.locator(`${host} nav.tabs > .tab:not(.file)`);
    for (let i = 0; i < await tabs.count(); i++) { await tabs.nth(i).click(); r.push(...await page.locator(`${host} .ribbon button:not([disabled])`).evaluateAll((l) => l.map((b) => b.getAttribute('title') || b.textContent.trim()))); }
    await tabs.first().click(); return r;
  };

  step('Trang chủ: báo chế độ xem; tạo tệp mới thì mở hộp nhập mã');
  expect.match(await page.locator('.lic-line').textContent(), /Chế độ xem/);
  await page.click('.launch-writer'); await closeDlg();
  expect.equal(await page.locator('.doc-host[data-doc]:not([data-doc="center"])').count(), 0);

  step('Writer: mở đọc được, không gõ, dán, xóa, định dạng, hoàn tác, lưu được');
  await open('sample1.docx'); await page.waitForSelector(`${host} .lic-bar`); await page.waitForFunction(() => !document.querySelector('.work-loading') && document.querySelector('.body-ed')?.textContent.length > 50);
  await page.waitForTimeout(600); expect.deepEqual((await toasts()).filter((t) => /chế độ xem/i.test(t)), [], 'mở tệp không tự nhắc');
  const ed = page.locator(`${host} .body-ed`).first(), w0 = await ed.textContent();
  const pt = await ed.locator('p').filter({ hasText: /\S{3}/ }).first().boundingBox();
  await page.mouse.click(pt.x + 30, pt.y + 8); await page.keyboard.type('abc'); await page.keyboard.press('Enter'); await page.keyboard.press('Delete');
  await page.waitForFunction(() => [...document.querySelectorAll('.toast')].some((t) => /chế độ xem/.test(t.textContent)));
  await page.mouse.dblclick(pt.x + 30, pt.y + 8); for (const k of ['ControlOrMeta+b', 'ControlOrMeta+v', 'ControlOrMeta+x', 'ControlOrMeta+z', 'Backspace']) await page.keyboard.press(k);
  expect.equal(await ed.textContent(), w0); expect.match(await dirty(), /Đã lưu/);
  expect.ok((await page.evaluate(() => getSelection().toString())).length > 0, 'vẫn bôi đen để chép được');
  await page.keyboard.press('ControlOrMeta+s'); await closeDlg(); await page.keyboard.press('F12'); await closeDlg();
  let on = await enabled(); expect.ok(on.length > 5, 'còn lệnh xem'); expect.deepEqual(on.filter((t) => /^(Dán|Cắt|Đậm|Nghiêng|Xóa|Bảng|Ảnh|Mục lục|Lề|Theo dõi|Chính tả|Thay thế)/.test(t)), []);
  await page.mouse.click(pt.x + 30, pt.y + 8, { button: 'right' }); await page.waitForSelector('.pop-menu');
  expect.deepEqual(await page.locator('.pop-menu .pm-item').evaluateAll((l) => l.map((x) => x.textContent).filter((t) => /Dán|Cắt|Xóa/.test(t))), []); await page.keyboard.press('Escape');
  await page.screenshot({ path: join(out, 'license-writer.png') });

  step('Ô tìm lệnh không đưa ra lệnh sửa');
  const q = page.locator(`${host} .cmd-search input`).first(); await q.click(); await q.fill('đậm'); await page.waitForTimeout(150);
  expect.equal(await page.locator('.search-pop button').count(), 0); await q.fill(''); await page.keyboard.press('Escape');

  step('Sheet: chọn ô, xem công thức được; không sửa ô, hàng, cột, trang tính được');
  await open('sample1.xlsx'); await page.waitForSelector(`${host} .cells td`); await page.waitForTimeout(500);
  const cells = page.locator(`${host} .cells`).first(), txt = async () => (await cells.innerText()).replace(/\s+/g, ' '), s0 = await txt();
  const td = page.locator(`${host} .cells td`).nth(3); await td.click(); await page.keyboard.type('99'); await page.keyboard.press('Delete'); await td.dblclick();
  expect.equal(await page.locator(`${host} .cell-input`).count(), 0, 'bấm đúp không vào sửa ô');
  await page.locator(`${host} textarea.fx-input`).click(); await page.keyboard.type('=1+1'); await page.keyboard.press('Enter');
  await td.click(); for (const k of ['ControlOrMeta+v', 'ControlOrMeta+d', 'ControlOrMeta+b', 'F4', 'F2', 'ControlOrMeta+Shift+=']) await page.keyboard.press(k);
  const rz = await page.locator(`${host} .col-rsz`).nth(1).boundingBox(); await page.mouse.move(rz.x + 2, rz.y + 5); await page.mouse.down(); await page.mouse.move(rz.x + 90, rz.y + 5); await page.mouse.up();
  expect.equal(await page.locator('.dlg').count(), 0); expect.equal(await txt(), s0); expect.match(await dirty(), /Đã lưu/);
  const rz2 = await page.locator(`${host} .col-rsz`).nth(1).boundingBox(); expect.ok(Math.abs(rz2.x - rz.x) < 2, 'bề rộng cột giữ nguyên');
  await td.click({ button: 'right' }); await page.waitForSelector('.pop-menu'); expect.deepEqual(await page.locator('.pop-menu .pm-item').evaluateAll((l) => l.map((x) => x.textContent).filter((t) => /Dán|Cắt|Xóa|Chèn|Định dạng/.test(t))), []); await page.keyboard.press('Escape');
  await page.keyboard.press('ControlOrMeta+s'); await closeDlg();
  on = await enabled(); expect.deepEqual(on.filter((t) => /^(Dán|Cắt|Đậm|Xóa|Chèn|Lọc|Sắp xếp|Gộp|Biểu đồ)/.test(t)), []);
  await page.screenshot({ path: join(out, 'license-sheet.png') });

  step('Slide: xem, trình chiếu được; không gõ, kéo, xóa, thêm trang được');
  await open('sample1.pptx'); await page.waitForSelector(`${host} .slide-stage .slide`); await page.waitForTimeout(600);
  expect.deepEqual((await toasts()).filter((t) => /tạo|lỗi/i.test(t)), []);
  const html = () => page.locator(`${host} .slide-stage .slide`).first().evaluate((e) => e.innerText + [...e.querySelectorAll('.sl-ph, .sl-shape')].map((x) => x.style.cssText).join()), p0 = await html(), n0 = await page.locator(`${host} .thumb`).count();
  const ph = await page.locator(`${host} .slide-stage .sl-ph, ${host} .slide-stage .sl-shape`).first().boundingBox();
  await page.mouse.dblclick(ph.x + ph.width / 2, ph.y + ph.height / 2); await page.keyboard.type('zz'); await page.keyboard.press('Escape');
  await page.mouse.move(ph.x + 4, ph.y + 4); await page.mouse.down(); await page.mouse.move(ph.x + 90, ph.y + 60, { steps: 4 }); await page.mouse.up();
  await page.locator(`${host} .thumb`).first().click(); for (const k of ['Delete', 'Enter', 'ControlOrMeta+m', 'ControlOrMeta+d', 'ControlOrMeta+v']) await page.keyboard.press(k);
  expect.equal(await html(), p0); expect.equal(await page.locator(`${host} .thumb`).count(), n0); expect.match(await dirty(), /Đã lưu/);
  on = await enabled(); expect.deepEqual(on.filter((t) => /^(Dán|Cắt|Đậm|Xóa|Trang mới|Hình|Bảng|Thay thế)/.test(t)), []);
  await page.screenshot({ path: join(out, 'license-slide.png') });
  await page.keyboard.press('F5'); await page.waitForSelector('.show-slide'); await page.keyboard.press('Space'); await page.keyboard.press('Escape'); await page.waitForSelector('.show', { state: 'detached' });
  expect.equal(await writes(), 0);

  step('Nhập mã: mã sai báo rõ; mã đúng thì mở khóa mọi tệp đang mở, lưu được');
  await page.click(`${host} .lic-bar button`); const code = page.locator('.dlg input[aria-label="Mã kích hoạt"]');
  await code.fill('abcde12345fghjk67890'); expect.equal(await code.inputValue(), 'ABCDE-12345-FGHJK-67890');
  reply = { body: { error: 'unknown_code' } }; await page.keyboard.press('Enter'); await page.waitForSelector('.lic-err'); expect.match(await page.locator('.lic-err').textContent(), /không đúng/);
  await page.screenshot({ path: join(out, 'license-dialog.png') });
  reply = { body: { token: 'a.b', devices: 1, maxDevices: 2 } }; await page.click('.dlg .btn.primary'); await page.waitForSelector('.dlg', { state: 'detached' });
  expect.equal(asked.at(-1)[0], '/api/activate'); expect.deepEqual(Object.keys(asked.at(-1)[1]).sort(), ['code', 'device', 'deviceName', 'platform', 'version'], 'chỉ gửi mã và thông tin máy');
  expect.equal(await page.locator('.lic-bar').count(), 0);
  await page.locator('.doc-tabs').getByText('sample1.docx').click(); await page.waitForSelector(`${host} .body-sec`);
  await page.waitForTimeout(200); const pt2 = await ed.locator('p').filter({ hasText: /\S{3}/ }).first().boundingBox(); // dải thông báo mất đi thì trang dời lên
  await page.mouse.click(pt2.x + 30, pt2.y + 8); await page.keyboard.press('End'); await page.keyboard.type(' Đã sửa'); expect.match(await ed.textContent(), /Đã sửa/);
  await page.keyboard.press('ControlOrMeta+s'); await page.waitForFunction(() => window.__calls.some((c) => c.cmd === 'write_file'));

  step('Bị thu hồi khi mở lại: về chế độ xem và nói rõ lý do');
  reply = { body: { error: 'revoked' } };
  await page.evaluate(() => { window.__lic = { ...window.__lic, stale: true }; window.dispatchEvent(new Event('online')); });
  await page.waitForSelector(`${host} .lic-bar`); expect.match(await page.locator(`${host} .lic-bar`).textContent(), /thu hồi/);

  step('Mở bản phục hồi ở chế độ xem: không lưu được nên bản phục hồi còn nguyên trong danh sách');
  await page.evaluate((b64) => new Promise((res, rej) => { const rq = indexedDB.open('poffice', 1); rq.onsuccess = () => { const t = rq.result.transaction('recovery', 'readwrite');
    t.objectStore('recovery').put({ key: 'cu:1', session: 'cu', docId: 1, app: 'writer', name: 'Phuc_hoi.docx', time: Date.now(), bytes: Uint8Array.from(atob(b64), (c) => c.charCodeAt(0)) }); t.oncomplete = () => { rq.result.close(); res(); }; t.onerror = rej; }; rq.onerror = rej; }), files['sample1.docx']);
  await page.goto('about:blank'); await page.goto(baseURL);
  await page.locator('.recov-row, [class*="recov"]').getByRole('button', { name: /Mở|Phục hồi/ }).first().click();
  await page.waitForSelector(`${host} .lic-bar`); await page.waitForTimeout(500);
  expect.equal(await page.evaluate(() => new Promise((res) => { const rq = indexedDB.open('poffice', 1); rq.onsuccess = () => { const g = rq.result.transaction('recovery').objectStore('recovery').get('cu:1'); g.onsuccess = () => { rq.result.close(); res(!!g.result); }; }; })), true);
};
