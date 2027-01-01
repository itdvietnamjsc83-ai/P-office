/* Góp ý 23/12/2026: bôi đen nhiều ô trong bảng phải tô TRỌN ô như Word (không chỉ phần chữ), và Tô nền đổ màu cả ô.
   Kiểm: kéo chuột, Shift+bấm, Shift+mũi tên, mép trái ô, kéo từ ngoài bảng vào; Tô nền ở Trang đầu và Thiết kế bảng; đậm, căn giữa,
   sao chép, Delete, Hoàn tác trên các ô đang chọn; lưu DOCX ghi w:shd vào w:tcPr và mở lại còn màu. */
const { join } = require('node:path');
const { readFileSync } = require('node:fs');
const JSZip = require('jszip');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = W.makeAdminDoc(out, 'cellsel.docx', 6);
  await W.openDocx(page, baseURL, f);
  page.setDefaultTimeout(6000);
  const H = '.doc-host:not([hidden])';
  await W.caretAt(page, /^Nhiệm vụ 2:/, 'end');
  await page.keyboard.press('Enter');
  await page.click(`${H} nav.tabs button.tab:text-is("Chèn")`);
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Bảng")) .rb-caret`);
  await page.click('.pop-menu button:has-text("Bảng 3 cột × 3 hàng")');
  await W.settle(page);
  // gõ chữ: ô (r,c) = "o11"… ; hàng 3 cột 3 để trống
  await page.evaluate(() => { const t = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed table')].filter((x) => !x.textContent.trim()).pop(); t.id = 'zt'; t.scrollIntoView({ block: 'center' }); });
  await page.click('#zt tr:nth-child(1) td:nth-child(1)');
  for (let i = 0; i < 8; i++) { await page.keyboard.type(`o${Math.floor(i / 3) + 1}${(i % 3) + 1}`); if (i < 7) await page.keyboard.press('Tab'); }
  await W.settle(page);
  const cell = (r, c) => page.locator('#zt > tbody > tr').nth(r - 1).locator('td').nth(c - 1);
  const mid = async (r, c, fx = 0.5) => { const b = await cell(r, c).boundingBox(); return [b.x + b.width * fx, b.y + b.height / 2]; };
  const drag = async (a, b) => { await page.mouse.move(...a); await page.mouse.down(); await page.mouse.move((a[0] + b[0]) / 2, (a[1] + b[1]) / 2, { steps: 4 }); await page.mouse.move(...b, { steps: 4 }); };
  const st = () => page.evaluate(() => [...document.querySelectorAll('#zt td')].map((c) => (c.classList.contains('tsel') ? 1 : 0)).join(''));
  const bg = () => page.evaluate(() => [...document.querySelectorAll('#zt td')].map((c) => getComputedStyle(c).backgroundColor.replace('rgba(0, 0, 0, 0)', '-').replace('rgb(255, 0, 0)', 'R').replace('rgb(255, 255, 0)', 'Y')).join(''));
  const red = '.pop-menu button[title*="#FF0000"], .pop-menu button[aria-label*="#FF0000"]';

  step('Kéo chuột từ ô 1,1 sang ô 2,2 → chọn trọn 4 ô ngay khi đang kéo, không còn bôi đen riêng phần chữ');
  await drag(await mid(1, 1, 0.1), await mid(2, 2));
  expect.equal(await st(), '110110000', 'đang kéo');
  await page.mouse.up(); await page.waitForTimeout(80);
  expect.equal(await st(), '110110000', 'sau khi thả');
  expect.ok(await page.evaluate(() => getSelection().isCollapsed), 'không còn vùng bôi đen chữ');
  await page.screenshot({ path: join(out, 'cell-select.png') });

  step('Trang đầu › Tô nền: đổ màu cả 4 ô, không tô riêng đoạn; các ô vẫn được chọn; Hoàn tác về như cũ');
  await page.click(`${H} nav.tabs button.tab:text-is("Trang đầu")`);
  const shadeBtn = page.locator(`${H} .ribbon .rb-split:has(button.rb-caret[title="Tô nền – tùy chọn"])`).first();
  await shadeBtn.locator('.rb-caret').click();
  await page.locator(red).first().click();
  await W.settle(page);
  expect.equal(await bg(), 'RR-RR----');
  expect.equal(await st(), '110110000', 'vẫn chọn');
  expect.equal(await page.evaluate(() => [...document.querySelectorAll('#zt td p')].filter((p) => p.style.backgroundColor).length), 0);
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page);
  await page.evaluate(() => { const t = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed table')].find((x) => /^o11/.test(x.textContent.trim())); t.id = 'zt'; });
  expect.equal(await bg(), '---------', 'Hoàn tác');

  step('Shift+bấm, Shift+mũi tên nối vùng ô; bấm mép trái trong ô chọn một ô; bấm vào chữ thì bỏ chọn');
  await page.mouse.click(...await mid(1, 2));
  await page.keyboard.down('Shift'); await page.mouse.click(...await mid(2, 3)); await page.keyboard.up('Shift');
  expect.equal(await st(), '011011000');
  await page.keyboard.press('Shift+ArrowDown');
  expect.equal(await st(), '011011011');
  await page.keyboard.press('Shift+ArrowLeft');
  expect.equal(await st(), '010010010');
  await page.mouse.click(...await mid(2, 1));
  expect.equal(await st(), '000000000');
  await page.keyboard.press('End'); await page.keyboard.press('Shift+ArrowDown'); await page.waitForTimeout(60);
  expect.equal(await st(), '000100100', 'Shift+↓ từ trong ô');
  const b22 = await cell(2, 2).boundingBox();
  await page.mouse.click(b22.x + 4.5, b22.y + b22.height / 2);
  expect.equal(await st(), '000010000', 'mép trái ô');

  step('Đậm và Căn giữa trên các ô đang chọn: áp cho mọi ô, bấm lại thì bỏ cả vùng');
  const look = () => page.evaluate(() => [...document.querySelectorAll('#zt td')].map((c) => { const w = document.createTreeWalker(c, 4); const e = w.nextNode()?.parentElement ?? c; const s = getComputedStyle(e); return (+s.fontWeight >= 600 ? 'b' : '-') + (s.textAlign === 'center' ? 'c' : '-'); }).join(' '));
  await drag(await mid(1, 1), await mid(1, 3)); await page.mouse.up();
  await page.keyboard.press('ControlOrMeta+b'); await page.keyboard.press('ControlOrMeta+e'); await W.settle(page);
  expect.equal(await look(), 'bc bc bc -- -- -- -- -- --');
  expect.equal(await st(), '111000000');
  await page.keyboard.press('ControlOrMeta+b'); await W.settle(page);
  expect.equal(await look(), '-c -c -c -- -- -- -- -- --');

  step('Sao chép: bộ nhớ tạm có bảng gồm đúng các ô đang chọn; Delete xóa nội dung, giữ ô');
  await drag(await mid(2, 1), await mid(3, 2)); await page.mouse.up();
  const clip = await page.evaluate(() => { const d = new DataTransfer(); const e = new ClipboardEvent('copy', { clipboardData: d, bubbles: true, cancelable: true }); document.activeElement.dispatchEvent(e); return { t: d.getData('text/plain'), n: (d.getData('text/html').match(/<td/g) || []).length, sel: /tsel/.test(d.getData('text/html')) }; });
  expect.deepEqual(clip, { t: 'o21\to22\no31\to32', n: 4, sel: false });
  const texts = () => page.evaluate(() => [...document.querySelectorAll('#zt td')].map((c) => c.textContent.trim() || '.').join(' '));
  await page.keyboard.press('ControlOrMeta+c');
  await page.mouse.click(...await mid(1, 2, 0.8)); await page.keyboard.press('ControlOrMeta+v'); await W.settle(page);
  expect.equal(await texts(), 'o11 o21 o22 o21 o31 o32 o31 o32 .', 'Ctrl+C, Ctrl+V ghi đè từng ô, không lồng bảng');
  expect.equal(await st(), '011011000', 'chọn các ô vừa dán');
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page);
  await page.evaluate(() => { const t = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed table')].find((x) => /^o11/.test(x.textContent.trim())); t.id = 'zt'; });
  expect.equal(await texts(), 'o11 o12 o13 o21 o22 o23 o31 o32 .', 'Hoàn tác một bước');
  await drag(await mid(2, 1), await mid(3, 2)); await page.mouse.up();
  await page.keyboard.press('Delete'); await W.settle(page);
  expect.equal(await page.evaluate(() => [...document.querySelectorAll('#zt td')].map((c) => c.textContent.trim() || '.').join(' ')), 'o11 o12 o13 . . o23 . . .');

  step('Thiết kế bảng › Tô nền ô: con trỏ trong một ô → tô ô đó; ô trống cũng tô được');
  await page.mouse.click(...await mid(3, 3));
  await page.click(`${H} nav.tabs button.tab:text-is("Thiết kế bảng")`);
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Tô nền ô")) .rb-caret`);
  await page.locator(red).first().click();
  await W.settle(page);
  expect.equal(await bg(), '--------R');

  step('Kéo từ đoạn phía trên vào hàng 2 → tô trọn các hàng chạm tới; Tô nền đổ màu trọn các hàng đó');
  const p = await page.evaluate(() => { const r = document.querySelector('#zt').previousElementSibling.getBoundingClientRect(); return [r.left + 200, r.top + 12]; });
  await drag(p, await mid(2, 1)); await page.mouse.up(); await page.waitForTimeout(80);
  expect.equal(await page.evaluate(() => [...document.querySelector('#zt').rows].map((r) => (r.hasAttribute('data-rsel') ? 1 : 0)).join('')), '110');
  await page.click(`${H} nav.tabs button.tab:text-is("Trang đầu")`);
  await shadeBtn.locator('.rb-caret').click();
  await page.locator(red).first().click();
  await W.settle(page);
  expect.equal(await bg(), 'RRRRRR--R');

  step('Bảng có sẵn trong tệp Word: gạch chân, dấu đầu dòng và Tô nền trên 4 ô; Hoàn tác mỗi lệnh một bước');
  const T = '.doc-host:not([hidden]) .body-ed table:has(tr:nth-child(5))';
  const at = async (r, c) => { const b = await page.locator(`${T} >> nth=0`).locator('tr').nth(r).locator('td,th').nth(c).boundingBox(); return [b.x + b.width / 2, b.y + b.height / 2]; };
  await page.locator(`${T} >> nth=0`).scrollIntoViewIfNeeded();
  await drag(await at(1, 1), await at(2, 2)); await page.mouse.up();
  const info = () => page.evaluate((T) => { const t = document.querySelector(T); return [1, 2].flatMap((r) => [1, 2].map((c) => { const x = t.rows[r].cells[c]; return (x.querySelector('ul') ? 'L' : '-') + ([...x.querySelectorAll('*')].some((e) => getComputedStyle(e).textDecorationLine.includes('underline')) ? 'u' : '-'); })).join(' '); }, T);
  await page.keyboard.press('ControlOrMeta+u'); await W.settle(page);
  expect.equal(await info(), '-u -u -u -u');
  await page.keyboard.press('ControlOrMeta+Shift+l'); await W.settle(page);
  expect.equal(await info(), 'Lu Lu Lu Lu');
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page);
  expect.equal(await info(), '-u -u -u -u', 'một lần Hoàn tác bỏ dấu đầu dòng ở cả 4 ô');
  await drag(await at(1, 1), await at(2, 2)); await page.mouse.up();
  await page.click(`${H} nav.tabs button.tab:text-is("Trang đầu")`);
  await shadeBtn.locator('.rb-caret').click();
  await page.locator(red).first().click();
  await W.settle(page);

  step('Lưu DOCX: w:shd nằm trong w:tcPr của 7 + 4 ô; mở lại vẫn còn màu ô');
  const g = join(out, 'cellsel-out.docx');
  await W.saveDocx(page, g);
  const xml = await (await JSZip.loadAsync(readFileSync(g))).file('word/document.xml').async('string');
  expect.equal((xml.match(/<w:tcPr>(?:(?!<\/w:tcPr>).)*w:fill="FF0000"/g) || []).length, 11);
  expect.ok(!/tsel|rsel/.test(xml));
  await W.openDocx(page, baseURL, g);
  expect.equal(await page.evaluate(() => [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed td, .doc-host:not([hidden]) .body-ed th')].filter((c) => getComputedStyle(c).backgroundColor === 'rgb(255, 0, 0)').length), 11, 'mở lại');
};
