/* 26/12/2026 – Mở tệp trên Android ổn định: trình chọn tệp của hệ thống, hủy chọn, đọc lỗi phải báo, một cửa sổ (từng bật "Mỗi tệp một
   cửa sổ" thì mọi tệp mở thêm không hiện ra, khởi động lại vẫn vậy), mở lại từ Gần đây sau khi khởi động lại. */
const { readFileSync } = require('node:fs'); const { execFileSync } = require('node:child_process'); const { join } = require('node:path'); const { tmpdir } = require('node:os');
module.exports = async ({ page, baseURL, expect, step }) => {
  const f = join(tmpdir(), 'po-open.docx'); execFileSync('python3', ['-c', "import docx,sys\nfor i in (1,2):\n    d=docx.Document(); d.add_paragraph('Tệp thử số %d'%i); d.save(sys.argv[1]+str(i))", f]);
  await page.route('**/__f*', (r) => r.fulfill({ body: readFileSync(f + /__f(\d)/.exec(r.request().url())[1]) }));
  await page.addInitScript(() => {
    if (location.protocol === 'about:') return;
    localStorage.setItem('poffice.winMode', 'windows');
    window.__poMobile = true; window.__pick = []; window.__read = [];
    window.PoAndroid = { print() {}, takeIntentUri: () => null, isDesktopMode: () => true, density: () => devicePixelRatio, keepAccess() {}, pickFile: (id) => { const u = window.__pick.shift(); if (u !== 'treo') setTimeout(() => window.__poPicked(id, u), 30); } };
    const any = new Proxy({}, { get: () => async () => () => {} });
    window.__TAURI__ = { core: { invoke: async (k, a) => { if (/take_pending/.test(k)) return []; if (/read_file/.test(k)) { window.__read.push(a.path); if (/hong/.test(a.path)) throw 'permission denied'; return (await fetch('/__f' + (/%202\./.test(a.path) ? 2 : 1))).arrayBuffer(); } return null; } }, dialog: { open: async () => { throw 'File picker cancelled'; } }, event: { listen: async () => () => {} }, window: { getCurrentWindow: () => any }, webview: { getCurrentWebview: () => any } };
  });
  const U = (n) => `content://com.android.externalstorage.documents/document/primary%3ADownload%2F${n}`;
  const open = async (u) => { await page.evaluate((u) => window.__pick.push(u), u); await page.locator('.doc-tab.home').click(); await page.locator('button.launch.open:visible').click(); };
  const tabs = () => page.locator('.doc-tab:not(.home)').allInnerTexts();
  await page.goto(baseURL); await page.waitForSelector('button.launch.open');
  step('hủy chọn tệp: không mở gì, không lỗi; mở lần lượt hai tệp đều thành thẻ');
  await open(null); await page.waitForTimeout(200); expect.equal((await tabs()).length, 0);
  await open(U('Bao%20cao%201.docx')); await page.waitForFunction(() => /Tệp thử số 1/.test(document.querySelector('.doc-host:not([hidden]) .body-ed')?.textContent ?? ''));
  await open(U('Bao%20cao%202.docx')); await page.waitForFunction(() => /Tệp thử số 2/.test(document.querySelector('.doc-host:not([hidden]) .body-ed')?.textContent ?? ''));
  expect.equal((await tabs()).length, 2);
  step('đọc tệp lỗi: có báo; lần chọn trước bị treo không chặn lần sau');
  await open(U('hong.docx')); await page.locator('.toast', { hasText: 'Không mở được tệp' }).waitFor();
  await open('treo'); await page.waitForTimeout(150); await open(U('Bao%20cao%203.docx')); await page.waitForFunction(() => document.querySelectorAll('.doc-tab:not(.home)').length === 3);
  step('menu không còn lệnh cửa sổ riêng');
  await page.locator('.doc-add').click(); expect.equal(await page.locator('[role=menu] >> text=cửa sổ riêng').count(), 0); await page.keyboard.press('Escape');
  expect.equal(await page.locator('button[title="Cửa sổ mới"]').count(), 0);
  step('khởi động lại: Gần đây mở được; mất quyền thì báo dễ hiểu rồi cho chọn lại');
  await page.goto('about:blank'); await page.goto(baseURL); await page.waitForSelector('button.launch.open'); await page.evaluate(() => window.__pick.push(null));
  await page.locator('text="Bao cao 2.docx"').first().click(); await page.waitForFunction(() => /Tệp thử số 2/.test(document.querySelector('.doc-host:not([hidden]) .body-ed')?.textContent ?? ''));
  await page.evaluate(() => { const l = JSON.parse(localStorage.getItem('poffice.recent')); l[0] = { ...l[0], name: 'Tệp Zalo.docx', path: 'content://zalo/hong.docx' }; localStorage.setItem('poffice.recent', JSON.stringify(l)); });
  await page.goto('about:blank'); await page.goto(baseURL); await page.waitForSelector('button.launch.open'); await page.evaluate((u) => window.__pick.push(u), U('Bao%20cao%201.docx'));
  await page.locator('text="Tệp Zalo.docx"').first().click(); await page.locator('.toast', { hasText: 'Android không còn cho P.Office đọc Tệp Zalo.docx' }).waitFor();
  await page.waitForFunction(() => /Tệp thử số 1/.test(document.querySelector('.doc-host:not([hidden]) .body-ed')?.textContent ?? ''));
  step('Android giao địa chỉ chỉ có mã số: thẻ tệp và Gần đây hiện tên thật; mục Gần đây cũ được đổi tên');
  await page.addInitScript(() => {
    const N = { 1000012345: 'Báo cáo quý 4.docx', 77: 'Tờ trình v1.2', 88: 'Dự toán cũ' };
    if (window.PoAndroid) window.PoAndroid.fileName = (u) => N[/(\d+)$/.exec(decodeURIComponent(u))?.[1]] ?? '';
  });
  const M = (n) => `content://com.android.providers.downloads.documents/document/msf%3A${n}`;
  await page.evaluate((u) => { const l = JSON.parse(localStorage.getItem('poffice.recent')); l.unshift({ name: '88.docx', app: 'writer', when: '', path: u }); localStorage.setItem('poffice.recent', JSON.stringify(l)); }, M(88));
  await page.goto('about:blank'); await page.goto(baseURL); await page.waitForSelector('button.launch.open');
  await page.locator('text="Dự toán cũ.docx"').first().waitFor(); expect.equal(await page.locator('text="88.docx"').count(), 0);
  await open(M(1000012345)); await page.waitForFunction(() => document.querySelectorAll('.doc-tab:not(.home)').length === 1);
  await open(M(77)); await page.waitForFunction(() => document.querySelectorAll('.doc-tab:not(.home)').length === 2);
  const names = (await tabs()).join('|'); expect.ok(/Báo cáo quý 4\.docx/.test(names) && /Tờ trình v1\.2\.docx/.test(names) && !/\d{5}|msf/.test(names), names);
  await page.waitForTimeout(800);
  const rec = await page.evaluate(() => JSON.parse(localStorage.getItem('poffice.recent')).map((r) => r.name));
  expect.ok(rec.includes('Báo cáo quý 4.docx') && rec.includes('Tờ trình v1.2.docx'), rec.join());
};
