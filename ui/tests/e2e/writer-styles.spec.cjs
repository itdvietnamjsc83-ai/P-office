/* Kiểu (Style) như Word: tạo kiểu từ đoạn đang chọn, áp dụng từ bộ sưu tập, sửa kiểu → mọi đoạn cập nhật,
   sửa kiểu dựng sẵn (Heading 1), kiểu cho đoạn tiếp theo khi Enter, xóa kiểu → đoạn về kiểu gốc */
module.exports = async ({ page, baseURL, expect, step }) => {
  await page.goto(baseURL + '#writer');
  await page.waitForSelector('.body-ed');
  await page.evaluate(() => {
    const ed = document.querySelector('.body-ed');
    ed.innerHTML = '<p id="a" style="margin-left: 1cm; text-align: center">Đoạn A mẫu</p><p id="b">Đoạn B</p><p id="c">Đoạn C</p><h1 id="h">Đề mục một</h1><p id="d">Đoạn D</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  const clickText = async (sel) => { await page.locator(sel).first().scrollIntoViewIfNeeded(); const b = await page.locator(sel).first().boundingBox(); await page.mouse.click(b.x + 12, b.y + b.height / 2); };
  const cs = (sel, prop) => page.$eval(sel, (e, p) => getComputedStyle(e)[p], prop);
  const near = (a, b, msg) => expect.ok(Math.abs(parseFloat(a) - b) < 1, `${msg}: ${a} ≠ ${b}`);
  const field = (label) => page.locator(`.sd label.sd-f:has-text("${label}") input`).first();
  const dlgOk = async () => { await page.click('.dlg-foot button:has-text("Đồng ý")'); await page.waitForSelector('.sd', { state: 'detached' }); };
  const tab = (t) => page.click(`.sd-tabs button:has-text("${t}")`);

  step('Kiểu mới từ đoạn đang chọn: lấy thụt lề + căn giữa của đoạn, đặt tên, cỡ chữ, giãn trước');
  await clickText('#a');
  await page.click('.ribbon button:has-text("Kiểu mới")');
  await page.waitForSelector('.sd');
  expect.equal(await field('Tên kiểu').inputValue(), 'Kiểu 1');
  await tab('Đoạn văn');
  expect.equal(await field('Thụt lề trái').inputValue(), '1');
  await field('Tên kiểu').fill('Trích yếu');
  await field('Cách đoạn trên').fill('6');
  await tab('Chữ');
  await field('Cỡ chữ').fill('14');
  expect.ok((await page.textContent('.sd-desc')).includes('14 pt'), 'mô tả kiểu chưa cập nhật');
  await dlgOk();
  expect.equal(await page.$eval('#a', (e) => e.dataset.ps), 'Trichyeu');
  expect.equal(await page.$eval('#a', (e) => e.style.marginLeft), '', 'định dạng trực tiếp phải chuyển vào kiểu');
  near(await cs('#a', 'marginLeft'), 37.8, 'thụt trái theo kiểu');
  expect.equal(await cs('#a', 'textAlign'), 'center');
  near(await cs('#a', 'fontSize'), 18.67, 'cỡ chữ theo kiểu');
  near(await cs('#a', 'marginTop'), 8, 'giãn trước 6pt');

  step('Áp dụng kiểu từ bộ sưu tập Kiểu cho đoạn khác');
  await clickText('#b');
  await page.click('.rb-gallery .gal-item:has-text("Trích yếu")');
  expect.equal(await page.$eval('#b', (e) => e.dataset.ps), 'Trichyeu');
  expect.equal(await cs('#b', 'textAlign'), 'center');

  step('Sửa kiểu (chuột phải trong bộ sưu tập) → mọi đoạn dùng kiểu được cập nhật');
  await page.click('.rb-gallery .gal-item:has-text("Trích yếu")', { button: 'right' });
  await page.click('.pop-menu .pm-item:has-text("Sửa kiểu")');
  await page.waitForSelector('.sd');
  await tab('Đoạn văn');
  await field('Thụt lề trái').fill('2');
  await page.click('.sd button[title="Căn phải"]');
  await dlgOk();
  near(await cs('#a', 'marginLeft'), 75.6, 'đoạn A thụt 2 cm');
  near(await cs('#b', 'marginLeft'), 75.6, 'đoạn B thụt 2 cm');
  expect.equal(await cs('#b', 'textAlign'), 'right');

  step('Ngăn Kiểu: liệt kê kiểu, đếm đoạn, áp dụng');
  await page.click('.ribbon button:has-text("Ngăn Kiểu")');
  await page.waitForSelector('.styles-pane .st-item2');
  const names = await page.$$eval('.styles-pane .st-name', (l) => l.map((x) => x.textContent));
  expect.ok(names.includes('Trích yếu') && names.includes('Heading 1') && names.includes('Normal'), 'thiếu kiểu trong ngăn: ' + names.join(', '));
  await clickText('#c');
  await page.click('.styles-pane .st-name:has-text("Trích yếu")');
  expect.equal(await page.$eval('#c', (e) => e.dataset.ps), 'Trichyeu');

  step('Sửa kiểu dựng sẵn Heading 1: cỡ 20, màu đỏ');
  await clickText('#h');
  await page.click('.ribbon button:has-text("Sửa kiểu")');
  await page.waitForSelector('.sd');
  expect.ok(await field('Tên kiểu').isDisabled(), 'tên kiểu dựng sẵn không sửa được');
  await field('Cỡ chữ').fill('20');
  await page.$eval('.sd .sd-color input[type=color]', (e) => { const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set; set.call(e, '#cc0000'); e.dispatchEvent(new Event('input', { bubbles: true })); });
  await dlgOk();
  near(await cs('#h', 'fontSize'), 26.67, 'Heading 1 cỡ 20pt');
  expect.equal(await cs('#h', 'color'), 'rgb(204, 0, 0)');

  step('Kiểu cho đoạn tiếp theo: Enter cuối đoạn "Trích yếu" (đặt tiếp theo = Normal) → đoạn mới là Normal');
  await page.hover('.styles-pane .st-item2:has-text("Trích yếu")');
  await page.click('.styles-pane .st-item2:has-text("Trích yếu") .st-more');
  await page.click('.st-menu button:has-text("Sửa kiểu")');
  await page.waitForSelector('.sd');
  await page.selectOption('.sd label:has-text("Đoạn tiếp theo dùng kiểu") select', 'Normal');
  await dlgOk();
  await clickText('#c');
  await page.keyboard.press('End');
  await page.keyboard.press('Enter');
  await page.keyboard.type('Đoạn sau Enter');
  await page.waitForFunction(() => { const p = Array.from(document.querySelectorAll('.body-ed p')).find((x) => x.textContent === 'Đoạn sau Enter'); return p && !p.dataset.ps; }, null, { timeout: 5000 })
    .catch(async () => { throw new Error('Enter: ' + (await page.$eval('.body-ed', (e) => e.innerHTML))); });

  step('Đề mục khác: Heading 5 và đề mục tự tạo cấp 4; đánh số đề mục 9 cấp chạy liên tục');
  await clickText('#d');
  await page.click('.ribbon button:has-text("Đề mục khác")');
  await page.click('.pop-menu .pm-item:has-text("Heading 5")');
  expect.equal(await page.$eval('#d', (e) => e.dataset.outline), '5');
  await page.click('.ribbon button:has-text("Đề mục khác")');
  await page.click('.pop-menu .pm-item:has-text("Tạo đề mục mới")');
  await page.waitForSelector('.sd');
  await tab('Đoạn văn');
  expect.equal(await page.$eval('.sd label:has-text("Cấp đề mục") select', (e) => e.value), '4');
  await field('Tên kiểu').fill('Khoản');
  await dlgOk();
  expect.equal(await page.$eval('#d', (e) => [e.dataset.ps, e.dataset.outline].join('/')), 'Khoan/4');
  await page.waitForFunction(() => Array.from(document.querySelectorAll('.nav-list button')).some((x) => x.className === 'lvl4' && x.textContent === 'Đoạn D'), null, { timeout: 5000 })
    .catch(async () => { throw new Error('ngăn Dẫn hướng chưa có đề mục cấp 4: ' + (await page.$$eval('.nav-list button', (l) => l.map((x) => x.className + ':' + x.textContent).join(' | ')))); });
  await page.click('.ribbon [aria-label^="Danh sách nhiều cấp"], .ribbon button[title^="Danh sách nhiều cấp"]');
  await page.click('.pop-menu .pm-item:has-text("I. – I.1. – I.1.1.")');
  const before = await page.$eval('#d', (e) => getComputedStyle(e, '::before').content);
  expect.ok(/counter\(hn1, upper-roman\).*counter\(hn4\)/.test(before), 'đề mục cấp 4 chưa có số 4 cấp: ' + before);

  step('Xóa kiểu → đoạn dùng kiểu trở về Normal');
  await page.click('.rb-gallery .gal-item:has-text("Trích yếu")', { button: 'right' });
  await page.click('.pop-menu .pm-item:has-text("Xóa kiểu")');
  await page.click('.dlg-foot button.btn.primary:has-text("Xóa kiểu")');
  await page.waitForFunction(() => !document.querySelector('.body-ed [data-ps="Trichyeu"]'));
  expect.ok(!(await page.$('.rb-gallery .gal-item:has-text("Trích yếu")')), 'kiểu đã xóa vẫn còn trong bộ sưu tập');

  step('Kiểu có dấu đầu dòng: bộ Kiểu và ngăn Kiểu vẽ “–” trước tên kiểu để thấy ngay kiểu có gạch');
  await clickText('#b');
  await page.click('.ribbon button:has-text("Kiểu mới")'); await page.waitForSelector('.sd');
  await field('Tên kiểu').fill('Gạch đầu dòng');
  await tab('Đánh số');
  await page.click('.sd button.sd-chip:has-text("Dấu đầu dòng")');
  await page.click('.sd button:text-is("–")');
  await dlgOk();
  expect.equal(await page.$eval('.rb-gallery .gal-item:has-text("Gạch đầu dòng") .gal-num', (e) => e.textContent), '–', 'bộ Kiểu');
  if (!(await page.$('.styles-pane'))) await page.click('.ribbon button:has-text("Ngăn Kiểu")');
  expect.equal(await page.$eval('.styles-pane .st-name:has-text("Gạch đầu dòng") .gal-num', (e) => e.textContent), '–', 'ngăn Kiểu');
};
