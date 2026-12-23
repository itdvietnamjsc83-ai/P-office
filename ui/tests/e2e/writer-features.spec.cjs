/* Đợt 4b: chính tả tiếng Việt (F7), ngăn Kiểu, dấu trang, tham chiếu chéo, danh mục bảng, căn/bao quanh đối tượng */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  step('tài liệu mới: gõ đoạn có lỗi chính tả, mở F7, thay bằng gợi ý');
  const ed = await page.$('.body-ed');
  await page.evaluate(() => { const ed = document.querySelector('.body-ed'); ed.innerHTML = '<h1>1. Mở đầu</h1><p>Chúng tôi hoăc các bạn đi chươg trình.</p><p class="caption">Bảng 1. Nhân sự</p><table><tbody><tr><td>A</td></tr></tbody></table><p>Cuối.</p>'; ed.dispatchEvent(new Event('input', { bubbles: true })); });
  await page.click('.body-ed p');
  await page.keyboard.press('F7');
  await page.waitForSelector('.dlg:has-text("Chính tả")');
  expect.match(await page.$eval('.spell-ctx', (e) => e.textContent), /hoăc/);
  await page.click('.spell-btns button:has-text("Thay")');
  await page.waitForFunction(() => /chươg/.test(document.querySelector('.spell-ctx')?.textContent ?? ''));
  await page.click('.spell-btns button:has-text("Thay")');
  await page.waitForFunction(() => !/chươg|hoăc/.test(document.querySelector('.body-ed')?.textContent ?? ''));
  const fixed = await page.$eval('.body-ed p', (e) => e.textContent);
  expect.ok(/hoặc|hoắc|hoạc/.test(fixed) && /chương|chướng|chưng/.test(fixed), 'đã thay: ' + fixed);
  await page.keyboard.press('Escape');
  await page.waitForSelector('.dlg', { state: 'detached' });

  step('ngăn Kiểu: mở bằng launcher nhóm Kiểu, đổi đoạn cuối sang Heading 2');
  await page.click('.tabs button:text-is("Trang đầu")');
  await page.click('.ribbon .rb-group:has-text("Kiểu") .rb-launch');
  await page.waitForSelector('.styles-pane');
  await page.click('.body-ed p:has-text("Cuối.")');
  await page.click('.styles-pane .st-item2 .st-name:text-is("Heading 2")');
  await page.waitForSelector('.body-ed h2:has-text("Cuối.")');
  expect.ok(await page.$('.styles-pane .st-item2.on:has(.st-name:text-is("Heading 2"))'), 'kiểu hiện tại chưa đánh dấu');

  step('dấu trang + tham chiếu chéo tới đề mục và bảng');
  await page.click('.body-ed h2'); await page.keyboard.press('End');
  await page.click('.tabs button:text-is("Chèn")');
  await page.click('.ribbon button:has-text("Dấu trang")');
  await page.fill('.dlg input', 'ket_luan');
  await page.click('.dlg button:has-text("Thêm")');
  await page.waitForSelector('.body-ed a.bm#ket_luan', { state: 'attached' });
  await page.click('.ribbon button:has-text("Tham chiếu chéo")');
  await page.waitForSelector('.xref-list');
  await page.click('.xref-item:has-text("1. Mở đầu")');
  await page.click('.dlg button:has-text("Chèn")');
  await page.waitForSelector('.body-ed a.xref', { state: 'attached' });
  const xr = await page.$eval('.body-ed a.xref', (a) => ({ href: a.getAttribute('href'), text: a.textContent }));
  expect.equal(xr.text, '1. Mở đầu'); expect.ok(xr.href.startsWith('#'), 'href ' + xr.href);
  expect.ok(await page.$('.body-ed h1 a.bm[id]'), 'đề mục chưa được gắn neo');

  step('danh mục bảng từ chú thích');
  await page.click('.body-ed h1'); await page.keyboard.press('Home');
  await page.click('.tabs button:text-is("Tham chiếu")');
  await page.click('.ribbon button:has-text("Danh mục hình, bảng")');
  await page.click('.pop-menu >> text=Danh mục bảng');
  await page.waitForSelector('.body-ed .toc.tof .toc-row');
  expect.match(await page.$eval('.body-ed .toc.tof', (e) => e.textContent), /Bảng 1\. Nhân sự/);

  step('ảnh: Bố cục › Chữ bao quanh ảnh › Hình vuông (chữ bao quanh)');
  await page.evaluate(() => { const p = document.querySelector('.body-ed h2'); p.insertAdjacentHTML('beforebegin', '<p><img id="im1" src="data:image/gif;base64,R0lGODlhAQABAAAAACw=" style="width:40px;height:30px"> chữ bên cạnh</p>'); });
  await page.click('.body-ed img#im1');
  await page.click('.tabs button:text-is("Bố cục")');
  await page.click('.ribbon button:has-text("Chữ bao quanh ảnh")');
  await page.click('.pop-menu >> text=Chữ bao quanh ảnh (hình vuông)');
  expect.equal(await page.$eval('.body-ed img#im1', (i) => i.dataset.wrap + '/' + i.style.float), 'square/left');
  await page.screenshot({ path: join(out, 'writer-features.png') });

  step('Thước thẳng hàng với trang (Đường lưới bảng bật, cửa sổ rộng và hẹp)');
  const edges = () => page.evaluate(() => { const r = document.querySelector('.ruler-in').getBoundingClientRect(), p = document.querySelector('.body-sec .sheet, .body-sec').getBoundingClientRect(); return `${Math.round(r.left - p.left)}|${Math.round(r.width - p.width)}`; });
  expect.ok(await page.$eval('.doc', (d) => d.classList.contains('tbl-lines') && getComputedStyle(d).display === 'flex'), 'trang không bị lớp lưới bảng biến thành lưới 10 cột');
  expect.equal(await edges(), '0|0', 'thước khớp mép trang');
  const vp = page.viewportSize(); await page.setViewportSize({ width: 900, height: vp.height }); await page.waitForTimeout(200);
  expect.equal(await edges(), '0|0', 'thước khớp mép trang khi cửa sổ hẹp hơn trang');
  await page.setViewportSize(vp);
};
