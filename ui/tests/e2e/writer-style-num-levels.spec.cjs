/* Góp ý 11:03–11:07 19/12/2026: như Word, đánh số theo kiểu tự tạo (không phải đề mục, không vào mục lục) phải tạo được nhiều cấp linh hoạt.
   Chuột phải đoạn đánh số theo kiểu: Giảm thụt lề / Tăng thụt lề (đổi cấp như Word), Tab ở đầu đoạn hạ cấp, Shift+Tab nâng cấp;
   Đánh số và dấu đầu dòng… mở thẻ Đánh số của kiểu ở đúng cấp (dạng số, chữ trước/sau, kèm số cấp trên, vị trí).
   Lưu DOCX như Word: numPr ilvl tại đoạn cùng danh sách của kiểu, danh sách một cấp của tệp được thêm cấp; mở lại giữ nguyên. */
const { join } = require('path');
const { execFileSync } = require('child_process');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  await W.openDocx(page, baseURL, join(fixtures, 'style-num-list.docx'), /xin chào/);
  const H = '.doc-host:not([hidden])';
  const K3 = `${H} .body-ed [data-ps="Kieu3"]`;
  const sns = () => page.$$eval(K3, (e) => e.filter((x) => x.textContent).map((x) => x.dataset.sn + x.textContent[0]).join(' '));
  expect.equal(await sns(), '1.a 2.b 3.c 4.d 5.e 6.f 7.g 8.h', 'ban đầu một cấp');
  const ctx = async (i, label, sel = K3) => {
    await page.locator(sel).nth(i).click({ button: 'right', position: { x: 60, y: 8 } });
    await page.click(`.pop-menu button:has-text("${label}")`);
    await W.settle(page, 400);
  };

  step('Chuột phải đoạn b › Tăng thụt lề → cấp 2 (a.), lùi vào; các đoạn sau cấp 1 chạy tiếp 2., 3. …');
  const ml0 = await page.locator(K3).nth(1).evaluate((e) => parseFloat(getComputedStyle(e).marginLeft));
  await ctx(1, 'Tăng thụt lề');
  expect.equal(await sns(), '1.a a.b 2.c 3.d 4.e 5.f 6.g 7.h');
  const ml1 = await page.locator(K3).nth(1).evaluate((e) => parseFloat(getComputedStyle(e).marginLeft));
  expect.ok(ml1 > ml0 + 15, `đoạn cấp 2 lùi vào (${ml0} → ${ml1})`);

  step('Tab ở đầu đoạn c → cấp 2 (b.); Shift+Tab ở đầu đoạn d (cấp 1) không đổi');
  await page.locator(K3).nth(2).click({ position: { x: 60, y: 8 } });
  await page.keyboard.press('Home');
  await page.keyboard.press('Tab');
  await W.settle(page, 400);
  expect.equal(await sns(), '1.a a.b b.c 2.d 3.e 4.f 5.g 6.h');
  expect.ok(await page.locator(K3).nth(2).evaluate((e) => !e.querySelector('.tabst')), 'Tab ở đầu đoạn đổi cấp, không chèn điểm dừng tab');
  await page.locator(K3).nth(3).click({ position: { x: 60, y: 8 } });
  await page.keyboard.press('Home');
  await page.keyboard.press('Shift+Tab');
  await W.settle(page, 300);
  expect.equal(await sns(), '1.a a.b b.c 2.d 3.e 4.f 5.g 6.h');

  step('Lưu DOCX (kiểu chưa sửa): đoạn b, c có numPr ilvl 1 trỏ danh sách của kiểu; danh sách một cấp của tệp được thêm cấp 2');
  const f1 = join(out, 'style-num-levels-1.docx');
  await W.saveDocx(page, f1);
  const dx = execFileSync('unzip', ['-p', f1, 'word/document.xml']).toString();
  expect.equal((dx.match(/<w:numPr><w:ilvl w:val="1"\/><w:numId w:val="4"\/><\/w:numPr>/g) || []).length, 2, 'hai đoạn cấp 2');
  const nx = execFileSync('unzip', ['-p', f1, 'word/numbering.xml']).toString();
  const a3 = /<w:abstractNum w:abstractNumId="3"[^>]*>([\s\S]*?)<\/w:abstractNum>/.exec(nx)[1];
  expect.ok(/<w:multiLevelType w:val="multilevel"\/>/.test(a3) && /<w:lvl w:ilvl="1"><w:start w:val="1"\/><w:numFmt w:val="lowerLetter"\/><w:lvlText w:val="%2."\/>/.test(a3), 'danh sách có cấp 2 a., b.');

  step('Mở lại tệp vừa lưu: vẫn 1. a. b. 2. …');
  await W.openDocx(page, baseURL, f1, /xin chào/);
  expect.equal(await sns(), '1.a a.b b.c 2.d 3.e 4.f 5.g 6.h');

  step('Chuột phải đoạn b › Đánh số và dấu đầu dòng… → thẻ Đánh số, Cấp 2; bật Kèm số các cấp trên (dạng số chuyển 1, 2, 3) → 1.1., 1.2.');
  await ctx(1, 'Đánh số và dấu đầu dòng…');
  await page.waitForSelector('.sd-lvls');
  expect.equal(await page.$eval('.sd-lvls [aria-selected="true"]', (e) => e.textContent.trim()), '2');
  await page.click('label.chk:has-text("Kèm số các cấp trên") input');
  await page.click('.dialog button:has-text("Đồng ý"), [role="dialog"] button:has-text("Đồng ý")');
  await W.settle(page, 500);
  expect.equal(await sns(), '1.a 1.1.b 1.2.c 2.d 3.e 4.f 5.g 6.h');

  step('Giảm thụt lề đoạn c → về cấp 1; danh sách Kiểu 1 (gạch đầu dòng): Tăng thụt lề → ký hiệu cấp 2 ◦');
  await ctx(2, 'Giảm thụt lề');
  expect.equal(await sns(), '1.a 1.1.b 2.c 3.d 4.e 5.f 6.g 7.h');
  const K1 = `${H} .body-ed [data-ps="Kieu1"]`;
  await ctx(1, 'Tăng thụt lề', K1);
  expect.equal(await page.locator(K1).nth(1).evaluate((e) => getComputedStyle(e, '::before').content), '"◦"');

  step('Lưu (kiểu đã sửa) và mở lại: giữ 1.1., cấp gạch đầu dòng giữ ◦');
  const f2 = join(out, 'style-num-levels-2.docx');
  await W.saveDocx(page, f2);
  await W.openDocx(page, baseURL, f2, /xin chào/);
  expect.equal(await sns(), '1.a 1.1.b 2.c 3.d 4.e 5.f 6.g 7.h');
  expect.equal(await page.locator(K1).nth(1).evaluate((e) => getComputedStyle(e, '::before').content), '"◦"');
};
