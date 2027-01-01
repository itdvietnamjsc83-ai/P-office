/* In đen trắng như Word (W21, góp ý 17/12/2026): máy in đặt in mực đen thì chữ màu nhạt/màu khác
   vẫn in ĐEN đậm (không mờ theo màu trên trang); chữ trắng trên nền sẫm giữ trắng; chỉ khi máy in
   đặt in màu mới in theo màu. Bảng In có mục “Màu”: Theo cài đặt máy in (mặc định) / In màu / In đen trắng.
   Giả lập vỏ ứng dụng: máy in HP đặt đen trắng, Canon đặt màu. */
const { join } = require('node:path');

const stub = () => {
  const calls = [];
  window.__calls = calls;
  const ok = (v) => Promise.resolve(v);
  const win = { label: 'main', setTitle: () => ok(), close: () => ok(), destroy: () => ok(), isFullscreen: () => ok(false), setFullscreen: () => ok(), onCloseRequested: () => ok(() => {}) };
  window.__TAURI__ = {
    core: {
      invoke: (cmd, args) => {
        calls.push({ cmd, args: args && typeof args === 'object' && !(args instanceof Uint8Array) ? JSON.parse(JSON.stringify(args)) : null });
        switch (cmd) {
          case 'list_printers': return ok([{ name: 'HP_LaserJet_M404', label: 'HP LaserJet M404', isDefault: true, mono: true }, { name: 'Canon_Color', label: 'Canon Color', isDefault: false, mono: false }]);
          case 'print_native': return ok(args.job.mode === 'pdf' ? args.job.path : `Đã gửi tới máy in ${args.job.printer.replace(/_/g, ' ')}`);
          case 'take_pending_files': return ok([]);
          default: return ok(null);
        }
      },
    },
    dialog: { open: () => ok(null), save: () => ok('/tmp/Mau'), ask: () => ok(true), message: () => ok() },
    window: { getCurrentWindow: () => win },
    webview: { getCurrentWebview: () => ({ setZoom: () => ok(), onDragDropEvent: () => ok(() => {}) }) },
  };
};

module.exports = async ({ page, baseURL, expect, step, out }) => {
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
  // màu chữ khi in: dựng lại tài liệu in trong một khung để đo màu thật
  const printedColors = async (html) => page.evaluate(async (h) => {
    const f = document.createElement('iframe');
    f.style.cssText = 'position:fixed;left:-3000px;top:0;width:900px;height:1200px';
    document.body.appendChild(f);
    f.srcdoc = h;
    await new Promise((r) => { f.onload = r; });
    const d = f.contentDocument;
    const col = (id) => { const e = d.getElementById(id); return e ? d.defaultView.getComputedStyle(e).color : 'none'; };
    const r = { light: col('t-light'), red: col('t-red'), inner: col('t-inner'), white: col('t-white'), mono: d.documentElement.classList.contains('po-mono') };
    f.remove();
    return r;
  }, html);

  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.writer-scroll .body-sec > .sheet');
  await page.evaluate(() => {
    const ed = document.querySelector('.writer-scroll .body-ed');
    ed.innerHTML = '<p><span id="t-light" style="color:#d9d9d9">Chữ xám rất nhạt</span> <span id="t-red" style="color:#ff6666">chữ đỏ nhạt <b id="t-inner">đậm</b></span></p>'
      + '<p style="background:#1f3864"><span id="t-white" style="color:#ffffff">Chữ trắng trên nền sẫm</span></p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await page.waitForTimeout(300);

  step('Bảng In có mục “Màu”, mặc định Theo cài đặt máy in; máy in mặc định HP đang đặt đen trắng');
  await openPrint();
  await page.waitForFunction(() => /HP LaserJet M404/.test(document.querySelector('.print-opts .vsel[aria-label="Máy in"]')?.textContent ?? ''));
  await page.waitForFunction(() => /Theo cài đặt máy in \(đang đặt: đen trắng\)/.test(document.querySelector('.print-opts .vsel[aria-label="Màu in"]')?.textContent ?? ''));
  await page.click('.print-opts .vsel[aria-label="Màu in"]');
  const items = await page.$$eval('.pop-menu .pm-item', (e) => e.map((x) => x.textContent.trim()));
  expect.deepEqual(items, ['Theo cài đặt máy in (đang đặt: đen trắng)', 'In màu', 'In đen trắng – chữ mọi màu in đen']);
  expect.equal(await page.$$eval('.pop-menu .pm-item', (e) => e.filter((x) => x.querySelector('svg')).length), 3, 'mục nào cũng có biểu tượng');
  await page.keyboard.press('Escape');

  step('Bản xem trước theo máy in đen trắng: chữ nhạt/đỏ hiện đen, chữ trắng trên nền sẫm giữ trắng');
  await page.waitForSelector('.print-preview .pp-pages.po-mono');
  const pv = await page.evaluate(() => {
    const c = (id) => getComputedStyle(document.querySelector(`.print-preview [id="${id}"]`) || document.body).color;
    return { light: c('t-light'), red: c('t-red'), inner: c('t-inner'), white: c('t-white'), n: document.querySelectorAll('.print-preview #t-light').length };
  });
  expect.ok(pv.n >= 1, 'bản xem trước có đoạn chữ thử');
  expect.equal(pv.light, 'rgb(0, 0, 0)');
  expect.equal(pv.red, 'rgb(0, 0, 0)');
  expect.equal(pv.inner, 'rgb(0, 0, 0)');
  expect.equal(pv.white, 'rgb(255, 255, 255)');
  await page.screenshot({ path: join(out, 'print-mono-preview.png') });

  step('Bấm In tới HP (đặt đen trắng) → gửi kèm in đen trắng, tài liệu in có chữ đen');
  await clear();
  await page.click('.print-page .big-print');
  await toast(/Đã gửi tới máy in HP LaserJet M404/);
  let pn = await calls('print_native');
  expect.equal(pn.length, 1);
  expect.equal(pn[0].args.job.mono, true);
  let pc = await printedColors(pn[0].args.html);
  expect.deepEqual(pc, { light: 'rgb(0, 0, 0)', red: 'rgb(0, 0, 0)', inner: 'rgb(0, 0, 0)', white: 'rgb(255, 255, 255)', mono: true });

  step('Chọn máy in Canon (đặt in màu) → in theo màu trên trang');
  await openPrint();
  await pick('Máy in', 'Canon Color');
  await page.waitForFunction(() => /\(đang đặt: màu\)/.test(document.querySelector('.print-opts .vsel[aria-label="Màu in"]')?.textContent ?? ''));
  expect.equal(await page.$$eval('.print-preview .pp-pages.po-mono', (e) => e.length), 0, 'xem trước in màu');
  await clear();
  await page.click('.print-page .big-print');
  await toast(/Đã gửi tới máy in Canon Color/);
  pn = await calls('print_native');
  expect.equal(pn[0].args.job.mono, false);
  pc = await printedColors(pn[0].args.html);
  expect.equal(pc.mono, false);
  expect.equal(pc.light, 'rgb(217, 217, 217)');
  expect.equal(pc.red, 'rgb(255, 102, 102)');

  step('Máy in màu nhưng chọn “In đen trắng” → chữ đen; lựa chọn được nhớ cho lần in sau');
  await openPrint();
  await pick('Màu in', 'In đen trắng');
  await page.waitForSelector('.print-preview .pp-pages.po-mono');
  await clear();
  await page.click('.print-page .big-print');
  await toast(/Đã gửi tới máy in Canon Color/);
  pn = await calls('print_native');
  expect.equal(pn[0].args.job.mono, true);
  expect.equal(JSON.parse(await page.evaluate(() => localStorage.getItem('poffice.print.opts'))).color, 'mono');

  step('Máy in đen trắng nhưng chọn “In màu” → giữ màu (để máy in tự xử lý như Word)');
  await openPrint();
  await pick('Máy in', 'HP LaserJet M404');
  await pick('Màu in', 'In màu');
  expect.equal(await page.$$eval('.print-preview .pp-pages.po-mono', (e) => e.length), 0);
  await clear();
  await page.click('.print-page .big-print');
  await toast(/Đã gửi tới máy in HP LaserJet M404/);
  pn = await calls('print_native');
  expect.equal(pn[0].args.job.mono, false);

  step('Lưu thành PDF với “Theo cài đặt máy in” → PDF giữ màu');
  await openPrint();
  await pick('Màu in', 'Theo cài đặt máy in');
  await pick('Máy in', 'Lưu thành PDF');
  await clear();
  await page.click('.print-page .big-print');
  await toast(/Đã lưu PDF/);
  pn = await calls('print_native');
  expect.equal(pn[0].args.job.mode, 'pdf');
  expect.equal(pn[0].args.job.mono, false);
};
