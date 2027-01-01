/* Thiết kế đầu trang tự do (góp ý chạy thử 1.0.0): chữ đậm/màu, hai dòng, logo, dải màu, lưu thành mẫu riêng;
   lưu DOCX (bảng 3 cột + ảnh trong đầu trang) → mở lại giữ định dạng; áp mẫu riêng từ menu Đầu trang › Mẫu của tôi. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  await page.evaluate(() => {
    const ed = document.querySelector('.body-ed');
    ed.innerHTML = '<p>Trang một</p><div class="brk" data-brk="page" contenteditable="false"><span>Ngắt trang</span></div><p>Trang hai</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  step('Chèn › Đầu trang › Sửa đầu trang (thiết kế tự do)');
  await page.click('.tabs button:has-text("Chèn")');
  await page.click('.ribbon button:has-text("Đầu trang")');
  await page.click('.pop-menu .pm-item:has-text("Sửa đầu trang")');
  await page.waitForSelector('.hf.hdr.editing');
  const slot = (i) => page.locator(`.hf.hdr.editing .slot.s${i}`);
  // ô giữa: dòng 1 đậm màu đỏ, Enter, dòng 2 nghiêng
  await slot(1).click();
  await page.keyboard.press('ControlOrMeta+a');
  await page.keyboard.press('Delete');
  await page.keyboard.press('ControlOrMeta+b');
  await page.keyboard.type('CÔNG TY A & B');
  await page.keyboard.press('ControlOrMeta+b');
  await page.keyboard.press('Enter');
  await page.keyboard.press('ControlOrMeta+i');
  await page.keyboard.type('Phòng Kỹ thuật');
  await page.keyboard.press('ControlOrMeta+i');
  // ô phải: số hiệu
  await slot(2).click();
  await page.keyboard.press('ControlOrMeta+a');
  await page.keyboard.press('Delete');
  await page.keyboard.type('Số: 12/BC');
  step('Ảnh / Logo vào ô trái, Màu dải');
  await slot(0).click();
  const [fc] = await Promise.all([page.waitForEvent('filechooser'), page.click('.ribbon button:has-text("Ảnh / Logo")')]);
  await fc.setFiles(join(__dirname, '..', 'fixtures', 'dot.png'));
  await page.waitForSelector('.hf.hdr.editing .slot.s0 img');
  await page.click('.ribbon button:has-text("Màu dải")');
  await page.locator('.pop-menu .pm-sw[aria-label*="#0F766E"]').last().click();
  await page.waitForSelector('.hf.hdr.st-x');
  const html = await slot(1).innerHTML();
  expect.match(html, /<(b|strong)>|font-weight/);
  expect.match(html, /<i>|<em>|font-style/);
  expect.ok((await page.$$eval('.hf.hdr.st-x', (e) => e.length)) >= 2, 'mọi trang của section có đầu trang dải màu');
  step('Lưu thành mẫu: "Đầu trang công ty"');
  await page.click('.ribbon button:has-text("Lưu mẫu")');
  await page.waitForSelector('.dlg:has-text("Tên mẫu")');
  await page.locator('.dlg input').fill('Đầu trang công ty');
  await page.click('.dlg button:has-text("Lưu mẫu")');
  const tpl = await page.evaluate(() => JSON.parse(localStorage.getItem('poffice.writer.hfTemplates') || '[]'));
  expect.ok(tpl.length === 1 && tpl[0].name === 'Đầu trang công ty' && /img/.test(tpl[0].s[0]) && /^#/.test(tpl[0].x?.fill ?? ''), 'mẫu đã lưu: ' + JSON.stringify(tpl).slice(0, 200));
  await page.screenshot({ path: join(out, 'writer-hfdesign.png') });
  await page.keyboard.press('Escape');

  step('lưu DOCX: đầu trang là bảng 3 cột, chữ đậm, có ảnh và quan hệ ảnh riêng');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const saved = join(out, 'writer-hfdesign.docx'); await dl.saveAs(saved);
  const j = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, re, zipfile
z = zipfile.ZipFile(sys.argv[1])
res = []
for n in z.namelist():
    if re.match(r'word/header[^/]*\\.xml$', n):
        x = z.read(n).decode()
        if 'CÔNG TY' not in x: continue
        rels = z.read(n.replace('word/', 'word/_rels/') + '.rels').decode() if n.replace('word/', 'word/_rels/') + '.rels' in z.namelist() else ''
        res.append({'tbl': '<w:tbl>' in x, 'b': '<w:b/>' in x, 'blip': 'a:blip' in x, 'img': 'relationships/image' in rels, 'amp': 'A &amp; B' in x})
print(json.dumps(res))`, saved]).toString());
  expect.ok(j.length >= 1 && j.every((h) => h.tbl && h.b && h.blip && h.img && h.amp), 'phần đầu trang: ' + JSON.stringify(j));

  step('mở lại: đầu trang giữ chữ đậm, hai dòng, logo, dải màu');
  // Đăng ký chờ hộp chọn tệp rồi mới bấm phím: keyboard.press chỉ một lượt gửi nên có thể tới trang
  // trước khi Playwright kịp bật chặn hộp chọn tệp (lỗi chập chờn của bài kiểm thử, không phải của ứng dụng)
  const fcP = page.waitForEvent('filechooser');
  await page.evaluate(() => 0);
  await page.keyboard.press('ControlOrMeta+o');
  const chooser = await fcP;
  await chooser.setFiles(saved);
  const host = '.doc-host:not([hidden])';
  await page.waitForFunction((h) => /writer-hfdesign/.test(document.title) && document.querySelector(h + ' .hf.hdr .slot.s0 img'), host);
  const re = await page.$eval(host + ' .hf.hdr:has(.slot.s0 img) .slot.s1', (e) => e.innerHTML);
  expect.match(re, /font-weight:\s*bold/);
  expect.match(re, /<br>/);
  expect.match(re, /CÔNG TY A &amp; B/);
  expect.ok(await page.$(host + ' .hf.hdr.st-x'), 'dải màu giữ nguyên');

  step('Đầu trang › Xóa (section có con trỏ), rồi áp lại từ "Mẫu của tôi"');
  await page.click(host + ' .body-ed p:has-text("Trang hai")'); // trang bìa cũ thành section 1 khi mở lại → đặt con trỏ vào section có đầu trang
  await page.click(host + ' .tabs button:has-text("Chèn")');
  await page.click(host + ' .ribbon button:has-text("Đầu trang")');
  await page.click('.pop-menu .pm-item:has-text("Xóa đầu trang")');
  await page.waitForFunction((h) => !document.querySelector(h + ' .hf.hdr .slot img'), host);
  await page.click(host + ' .ribbon button:has-text("Đầu trang")');
  expect.ok(await page.$('.pop-menu :text("Mẫu của tôi")'), 'menu có mục Mẫu của tôi');
  await page.click('.pop-menu .pm-item:has-text("Đầu trang công ty")');
  await page.waitForSelector(host + ' .hf.hdr .slot.s0 img');
  expect.match(await page.$eval(host + ' .hf.hdr:has(.slot.s0 img) .slot.s1', (e) => e.textContent), /CÔNG TY A & B/);
};
