/* L9 (P2): Chèn › Ảnh › Ảnh mẫu có sẵn… như Stock Images của Office (ngoại tuyến): thẻ Biểu tượng/Hình minh họa/Nhãn dán,
   tìm không dấu, chọn màu, chọn nhiều → Chèn (n) → ảnh PNG có văn bản thay thế, Hoàn tác; bấm đúp chèn ngay; lưu DOCX (media + descr). */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden])';
  await page.goto(baseURL + '#writer:Anh_mau.docx');
  await page.waitForSelector(`${H} .body-ed`);
  await page.evaluate(() => {
    const ed = document.querySelector('.doc-host:not([hidden]) .body-ed');
    ed.innerHTML = '<p id="a1">Ảnh: </p><p id="a2">Hết.</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
    ed.focus(); const r = document.createRange(); r.selectNodeContents(ed.querySelector('#a1')); r.collapse(false);
    const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  });
  await page.waitForTimeout(300);
  const D = '.dlg[aria-label="Ảnh mẫu có sẵn"]';
  const open = async () => {
    await page.click(`${H} nav.tabs button.tab:text-is("Chèn")`);
    await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Ảnh")) .rb-caret`);
    await page.click('.pop-menu button:has-text("Ảnh mẫu có sẵn…")');
    await page.waitForSelector(D);
  };

  step('Chèn › Ảnh › Ảnh mẫu có sẵn… → ba thẻ, mặc định Biểu tượng; tìm "tai lieu" (không dấu) lọc đúng; Chèn mờ khi chưa chọn');
  await open();
  expect.deepEqual(await page.$$eval(`${D} [role=tab]`, (t) => t.map((x) => x.textContent.trim())), ['Biểu tượng', 'Hình minh họa', 'Nhãn dán']);
  expect.ok((await page.$$(`${D} .stk-tile`)).length > 100, 'hơn 100 biểu tượng');
  expect.ok(await page.$eval(`${D} button:text-is("Chèn")`, (b) => b.disabled));
  await page.fill(`${D} input[aria-label="Tìm ảnh mẫu"]`, 'tai lieu');
  const found = await page.$$eval(`${D} .stk-tile`, (t) => t.map((x) => x.getAttribute('aria-label')));
  expect.ok(found.includes('Văn bản') && found.length < 10, found.join(','));

  step('Chọn màu đỏ đô, chọn 2 biểu tượng + 1 hình minh họa + 1 nhãn dán (giữ lựa chọn khi đổi thẻ) → Chèn (4)');
  await page.fill(`${D} input[aria-label="Tìm ảnh mẫu"]`, '');
  await page.click(`${D} [role=radio][aria-label="Màu #9D174D"]`);
  expect.ok(await page.$eval(`${D} .stk-tile[aria-label="Văn bản"] svg`, (s) => s.outerHTML.includes('#9D174D')), 'xem trước đổi màu');
  await page.click(`${D} .stk-tile[aria-label="Văn bản"]`);
  await page.click(`${D} .stk-tile[aria-label="Con dấu"]`);
  await page.click(`${D} [role=tab]:has-text("Hình minh họa")`);
  await page.click(`${D} .stk-tile[aria-label="Họp nhóm"]`);
  await page.click(`${D} [role=tab]:has-text("Nhãn dán")`);
  await page.fill(`${D} input[aria-label="Tìm ảnh mẫu"]`, 'khan');
  expect.deepEqual(await page.$$eval(`${D} .stk-tile`, (t) => t.map((x) => x.getAttribute('aria-label'))), ['KHẨN', 'THƯỢNG KHẨN', 'HỎA TỐC']);
  await page.click(`${D} .stk-tile[aria-label="KHẨN"]`);
  expect.equal(await page.$eval(`${D} .dlg-foot button.primary, ${D} button.primary`, (b) => b.textContent), 'Chèn (4)');
  await page.click(`${D} button.primary`);
  await page.waitForSelector(D, { state: 'detached' });
  const imgs = await page.$$eval(`${H} #a1 img`, (els) => els.map((e) => ({ alt: e.alt, png: e.src.startsWith('data:image/png'), w: e.style.width, nat: e.naturalWidth })));
  expect.deepEqual(imgs.map((i) => i.alt), ['Văn bản', 'Con dấu', 'Họp nhóm', 'KHẨN']);
  expect.ok(imgs.every((i) => i.png), 'ảnh PNG');
  expect.equal(imgs[0].w, '96px'); expect.equal(imgs[0].nat, 192);
  expect.ok((await page.$$eval('.toast', (t) => t.map((x) => x.textContent).join('|'))).includes('Đã chèn 4 ảnh mẫu'));

  step('Ctrl+Z bỏ cả 4 ảnh; mở lại, bấm đúp "MẬT" ở Nhãn dán → chèn ngay');
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForFunction(() => !document.querySelector('.doc-host:not([hidden]) #a1 img'));
  await page.keyboard.press('ControlOrMeta+y');
  await page.waitForFunction(() => document.querySelectorAll('.doc-host:not([hidden]) #a1 img').length === 4);
  await open();
  await page.click(`${D} [role=tab]:has-text("Nhãn dán")`);
  await page.dblclick(`${D} .stk-tile[aria-label="MẬT"]`);
  await page.waitForSelector(D, { state: 'detached' });
  await page.waitForFunction(() => document.querySelectorAll('.doc-host:not([hidden]) .body-ed img').length === 5);
  expect.ok(await page.$(`${H} .body-ed img[alt="MẬT"]`));

  step('Chọn ảnh vừa chèn → tab Định dạng ảnh như ảnh thường; lưu DOCX → 5 ảnh PNG trong word/media, có descr');
  await page.click(`${H} .body-ed img[alt="Họp nhóm"]`);
  await page.waitForTimeout(300);
  await page.screenshot({ path: join(out, 'writer-stock.png') });
  await page.keyboard.press('Escape');
  await page.click(`${H} #a2`);
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const p = join(out, 'stock-e2e.docx'); await dl.saveAs(p);
  const r = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, zipfile, json, re
z = zipfile.ZipFile(sys.argv[1]); x = z.read('word/document.xml').decode()
print(json.dumps({'media': len([n for n in z.namelist() if n.startswith('word/media/') and n.endswith('.png')]), 'descr': re.findall(r'descr="([^"]*)"', x)}))`, p]).toString());
  expect.equal(r.media, 5);
  expect.deepEqual(r.descr.sort(), ['Con dấu', 'Họp nhóm', 'KHẨN', 'MẬT', 'Văn bản']);
};
