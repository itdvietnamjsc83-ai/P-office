/* Vị trí số trang tùy chỉnh (in hai mặt, đóng quyển): chân trang, bên ngoài, cách mép 25 mm / 10 mm
   → trang lẻ số bên phải, trang chẵn bên trái; lưu DOCX có khung số trang theo trang lẻ/chẵn; mở lại giữ nguyên;
   cạnh bên (trang ngang): chữ xoay 90°. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  await page.evaluate(() => {
    const ed = document.querySelector('.body-ed');
    ed.innerHTML = Array.from({ length: 3 }, (_, i) => `<p>Trang ${i + 1}</p><div class="brk" data-brk="page" contenteditable="false"><span>Ngắt trang</span></div>`).join('') + '<p>Trang 4</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await page.waitForFunction(() => document.querySelectorAll('.sheet-ov').length >= 4);
  step('Chèn › Số trang › Vị trí số trang…: chân trang, bên ngoài, cách mép bên 25 mm, mép dưới 10 mm');
  await page.click('.tabs button:has-text("Chèn")');
  await page.click('.ribbon button:has-text("Số trang")');
  await page.click('.pop-menu .pm-item:has-text("Vị trí số trang")');
  await page.waitForSelector('.dlg:has-text("Vị trí số trang")');
  await page.click('.pnpos-tiles .pn-fmt:has-text("Chân trang")');
  await page.click('.pnpos-tiles .pn-fmt:has-text("Bên ngoài")');
  await page.locator('.dlg label.field:has-text("trái/phải") input').fill('25');
  await page.locator('.dlg label.field:has-text("mép giấy dưới") input').fill('10');
  await page.screenshot({ path: join(out, 'writer-pnpos-dialog.png'), clip: await page.locator('.dlg').boundingBox() });
  await page.click('.dlg button:has-text("OK")');
  await page.waitForSelector('.sheet-ov .pn-pos');
  const MM = 96 / 25.4;
  const pos = await page.$$eval('.sheet-ov', (pp) => pp.slice(0, 4).map((p) => { const e = p.querySelector('.pn-pos'); return { t: e.textContent.replace(/​/g, ''), l: parseFloat(e.style.left || 'NaN'), r: parseFloat(e.style.right || 'NaN'), b: parseFloat(e.style.bottom) }; }));
  // trang bìa của mẫu đứng trước → trang thân đầu tiên mang số 1 (lẻ)
  const odd = pos.find((x) => +x.t % 2 === 1), even = pos.find((x) => +x.t % 2 === 0);
  expect.ok(Math.abs(odd.r - 25 * MM) < 1 && Number.isNaN(odd.l), 'trang lẻ: số ở mép phải cách 25 mm ' + JSON.stringify(odd));
  expect.ok(Math.abs(even.l - 25 * MM) < 1 && Number.isNaN(even.r), 'trang chẵn: số ở mép trái cách 25 mm ' + JSON.stringify(even));
  expect.ok(Math.abs(odd.b - 10 * MM) < 1, 'cách mép dưới 10 mm');
  expect.ok(!(await page.$$eval('.sheet-ov .hf .slot .fld[data-f="PAGE"]', (f) => f.length)), 'số trang trong ô đầu/chân trang đã chuyển sang vị trí tùy chỉnh');
  await page.screenshot({ path: join(out, 'writer-pnpos.png') });

  step('lưu DOCX: khung số trang trang lẻ (phải) và trang chẵn (trái), bật chẵn/lẻ khác');
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const saved = join(out, 'writer-pnpos.docx'); await dl.saveAs(saved);
  const j = JSON.parse(execFileSync('python3', ['-I', '-c', `
import sys, json, re, zipfile
z = zipfile.ZipFile(sys.argv[1])
frames = {}
for n in z.namelist():
    if re.match(r'word/header[^/]*\\.xml$', n):
        x = z.read(n).decode()
        for m in re.finditer(r'<w:framePr [^>]*w:x="(\\d+)"[^>]*/>.*?<w:jc w:val="(\\w+)"', x):
            frames[n] = [int(m.group(1)), m.group(2)]
st = z.read('word/settings.xml').decode()
doc = z.read('word/document.xml').decode()
print(json.dumps({'frames': frames, 'evenOdd': 'evenAndOddHeaders' in st, 'evenRef': 'w:type="even"' in doc}))`, saved]).toString());
  const fr = Object.values(j.frames);
  expect.ok(j.evenOdd && j.evenRef, 'cần đầu trang chẵn/lẻ riêng: ' + JSON.stringify(j));
  expect.ok(fr.some((f) => f[1] === 'right') && fr.some((f) => f[1] === 'left'), 'khung số trang hai bên: ' + JSON.stringify(j.frames));

  step('mở lại: vị trí tùy chỉnh đọc lại đúng (chân trang, bên ngoài, 25/10 mm)');
  // Đăng ký chờ hộp chọn tệp rồi mới bấm phím: keyboard.press chỉ một lượt gửi nên có thể tới trang
  // trước khi Playwright kịp bật chặn hộp chọn tệp (lỗi chập chờn của bài kiểm thử, không phải của ứng dụng)
  const fcP = page.waitForEvent('filechooser');
  await page.evaluate(() => 0);
  await page.keyboard.press('ControlOrMeta+o');
  const chooser = await fcP;
  await chooser.setFiles(saved);
  const host = '.doc-host:not([hidden])';
  await page.waitForFunction((h) => /writer-pnpos/.test(document.title) && document.querySelector(h + ' .sheet-ov .pn-pos'), host);
  await page.click(host + ' .tabs button:has-text("Chèn")');
  await page.click(host + ' .ribbon button:has-text("Số trang")');
  await page.click('.pop-menu .pm-item:has-text("Vị trí số trang")');
  await page.waitForSelector('.dlg:has-text("Vị trí số trang")');
  expect.ok(await page.$eval('.pnpos-tiles .pn-fmt.on >> nth=0', (e) => e.textContent.includes('Chân trang')), 'vùng: chân trang');
  expect.equal((await page.$$eval('.pnpos-tiles .pn-fmt.on', (e) => e.map((x) => x.textContent.trim())))[1], 'Bên ngoài');
  expect.equal(await page.locator('.dlg label.field:has-text("trái/phải") input').inputValue(), '25');
  expect.equal(await page.locator('.dlg label.field:has-text("mép giấy dưới") input').inputValue(), '10');

  step('cạnh bên (trang ngang đóng quyển): chữ xoay 90°, cách mép bên 12 mm');
  await page.click('.pnpos-tiles .pn-fmt:has-text("Cạnh bên")');
  await page.locator('.dlg label.field:has-text("mép giấy bên") input').fill('12');
  await page.click('.dlg button:has-text("OK")');
  const tr = await page.$eval(host + ' .sheet-ov .pn-pos.side', (e) => e.style.transform);
  expect.match(tr, /rotate\((-)?90deg\)/);
};
