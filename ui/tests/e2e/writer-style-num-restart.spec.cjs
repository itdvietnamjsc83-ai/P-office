/* Góp ý 10:55–11:03 19/12/2026: danh sách đánh số theo kiểu tự tạo (Kiểu 3: 1., 2., …) – muốn ngắt tại số 4 để đánh số lại từ đầu.
   Chuột phải › Đánh số lại từ đầu / Tiếp tục đánh số cho đoạn đánh số theo kiểu; lưu DOCX như Word (w:num mới cùng abstractNum,
   startOverride) và mở lại vẫn giữ. 11:12: tệp này mở bằng Word báo lỗi Footnotes 1 (settings trỏ chú thích không có). Tệp mẫu: tệp thử của người dùng (Kiểu 1 –, Kiểu 2 +, Kiểu 3 số). */
const { join } = require('path');
const { execFileSync } = require('child_process');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  await W.openDocx(page, baseURL, join(fixtures, 'style-num-list.docx'), /xin chào/);
  const H = '.doc-host:not([hidden])';
  const sns = () => page.$$eval(`${H} .body-ed [data-ps="Kieu3"]`, (e) => e.filter((x) => x.textContent).map((x) => x.dataset.sn + x.textContent[0]).join(' '));
  expect.equal(await sns(), '1.a 2.b 3.c 4.d 5.e 6.f 7.g 8.h', 'ban đầu đánh số liên tục');

  step('Xuất PDF (11:08–11:10): trang in giữ biến khoảng cách đoạn (--pb…) của tài liệu → hàng mục lục cao như màn hình, các trang không lệch');
  await page.keyboard.press('ControlOrMeta+p');
  await page.waitForSelector('.print-page .big-print');
  await page.evaluate(() => { window.__poPrint = undefined; });
  await page.click('.print-page .big-print');
  await page.waitForFunction(() => !!window.__poPrint);
  const pj = await page.evaluate(() => window.__poPrint);
  await page.keyboard.press('Escape');
  await W.settle(page, 300);
  const pr = await page.evaluate((html) => {
    const d = new DOMParser().parseFromString(html, 'text/html');
    const doc = d.querySelector('.po-print-doc');
    const css = Array.from(d.querySelectorAll('style')).map((x) => x.textContent).join('\n');
    return { pb: doc.style.getPropertyValue('--pb').trim(), bfont: doc.style.getPropertyValue('--bfont').trim(), shift: /\.po-shift\s*\{\s*display:\s*inline-block/.test(css) };
  }, pj.html);
  expect.equal(pr.pb, '6pt', 'thuộc tính style của trang in không bị cắt ở dấu nháy của tên phông');
  expect.ok(/Times New Roman/.test(pr.bfont), 'phông tài liệu còn trong trang in');
  expect.ok(pr.shift, 'bản sao thân tài liệu là khối nguyên (WebKit không chia trang phần tràn)');

  step('Chuột phải đoạn số 4 › Đánh số lại từ đầu → 1., các đoạn sau chạy tiếp 2., 3. …');
  await page.click(`${H} .body-ed p:has-text("ddddddd")`, { button: 'right' });
  await page.click('.pop-menu button:has-text("Đánh số lại từ đầu")');
  await W.settle(page, 500);
  expect.equal(await sns(), '1.a 2.b 3.c 1.d 2.e 3.f 4.g 5.h');

  step('Lưu DOCX: w:num mới cùng abstractNum, startOverride 1; các đoạn từ chỗ ngắt trỏ w:num đó');
  const f = join(out, 'style-num-restart.docx');
  await W.saveDocx(page, f);
  const nx = execFileSync('unzip', ['-p', f, 'word/numbering.xml']).toString();
  const m = /<w:num w:numId="(\d+)"><w:abstractNumId w:val="3"\/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"\/><\/w:lvlOverride><\/w:num>/.exec(nx);
  expect.ok(m, 'có w:num mới');
  const dx = execFileSync('unzip', ['-p', f, 'word/document.xml']).toString();
  expect.equal((dx.match(new RegExp(`<w:numId w:val="${m[1]}"/>`, 'g')) || []).length, 6, '6 đoạn (d…h và đoạn rỗng cuối) trỏ w:num mới');

  // tệp mẫu do bản 1.0.9 lưu: settings trỏ chú thích phân cách mà không có footnotes.xml → Word báo lỗi "Footnotes 1"; lưu lại phải gỡ
  const sx = execFileSync('unzip', ['-p', f, 'word/settings.xml']).toString();
  expect.ok(!/<w:footnotePr>/.test(sx), 'settings không còn w:footnotePr khi không có footnotes.xml');
  step('Mở lại: vẫn đánh số lại tại d; Tiếp tục đánh số → liên tục như cũ');
  await W.openDocx(page, baseURL, f, /xin chào/);
  expect.equal(await sns(), '1.a 2.b 3.c 1.d 2.e 3.f 4.g 5.h');
  await page.click(`${H} .body-ed p:has-text("ddddddd")`, { button: 'right' });
  await page.click('.pop-menu button:has-text("Tiếp tục đánh số")');
  await W.settle(page, 500);
  expect.equal(await sns(), '1.a 2.b 3.c 4.d 5.e 6.f 7.g 8.h');
};
