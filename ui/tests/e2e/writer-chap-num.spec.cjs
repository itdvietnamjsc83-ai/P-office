/* Kèm số chương: chú thích Hình, Bảng "Hình I-1" (STYLEREF + SEQ \s) đổi theo chương, đánh lại từ 1 ở mỗi chương, danh mục và tham chiếu theo cùng;
   số trang "I-1" ở chân trang và mục lục; lưu DOCX, mở lại, bỏ kèm số chương. */
const { execFileSync } = require('node:child_process'), { join } = require('node:path');
const { pick } = require('./lib/menu.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden]) ', ED = H + '.body-ed', D = '.dlg[aria-label="Đánh số chú thích"]', P = '.dlg[aria-label="Định dạng số trang"]';
  const tab = (n) => page.locator(H + `.tabs button:text-is("${n}")`).first().click();
  const caps = () => page.$$eval(ED + ' p.caption', (l) => l.map((p) => p.textContent.replace(/\. Mô tả$/, '')));
  const until = (want) => page.waitForFunction(([s, w]) => [...document.querySelectorAll(s + ' p.caption')].map((p) => p.textContent.replace(/\. Mô tả$/, '')).join('|') === w, [ED, want.join('|')]).catch(async () => { throw new Error('chú thích: ' + (await caps()).join('|') + ' ≠ ' + want.join('|')); });
  const capMenu = async (t) => { await tab('Tham chiếu'); await page.locator(H + '.ribbon button:has(.rb-label:text-is("Chèn chú thích"))').locator('xpath=following-sibling::button | self::button').last().click(); await pick(page, t); };
  const cap = async (after, t) => { await page.click(`${ED} p:text-is("${after}")`); await page.keyboard.press('End'); await capMenu(t); };
  const text = (f, p) => execFileSync('python3', ['-I', '-c', 'import zipfile,sys; print(zipfile.ZipFile(sys.argv[1]).read(sys.argv[2]).decode())', f, p], { encoding: 'utf8', maxBuffer: 1e8 });
  await page.goto(baseURL); await page.click('button.launch.launch-writer'); await page.waitForSelector(ED); await page.waitForTimeout(400); await page.click(ED);

  step('Hai chương đánh số I., II.; ba hình, một bảng: đang đánh 1, 2, 3');
  const seq = [[1, 'Mở đầu'], [0, 'đoạn a'], [0, 'đoạn b'], [1, 'Kết quả'], [0, 'đoạn c'], [0, 'đoạn d']];
  for (const [i, [l, t]] of seq.entries()) { if (l) await page.keyboard.press(`ControlOrMeta+Alt+${l}`); await page.keyboard.type(t); if (i < seq.length - 1) await page.keyboard.press('Enter'); }
  await tab('Trang đầu'); await page.click(`${H}.ribbon button[title^="Danh sách nhiều cấp"]`); await page.click('.pop-menu button:has-text("I. – I.1. – I.1.1.")');
  await cap('đoạn a', 'Chú thích hình'); await cap('đoạn b', 'Chú thích hình'); await cap('đoạn c', 'Chú thích hình'); await cap('đoạn d', 'Chú thích bảng');
  await until(['Hình 1', 'Hình 2', 'Hình 3', 'Bảng 1']);

  step('Đánh số chú thích › Kèm số chương, dấu gạch nối: mọi chú thích đổi, đánh lại từ 1 ở mỗi chương');
  await capMenu('Đánh số chú thích'); await page.waitForSelector(D); await page.click(`${D} label:has-text("Kèm số chương")`);
  expect.ok((await page.innerText(D)).includes('Hình 2-1, Bảng 1-3')); expect.equal(await page.locator(`${D} .cap-warn`).count(), 0);
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-dlg.png' });
  await page.click(`${D} button:text-is("OK")`); await until(['Hình I-1', 'Hình I-2', 'Hình II-1', 'Bảng II-1']);

  step('Chèn thêm chú thích thì theo cách đang dùng; thêm chương ở đầu thì số chương chạy theo; Hoàn tác về như cũ');
  await cap('đoạn a', 'Chú thích hình'); await until(['Hình I-1', 'Hình I-2', 'Hình I-3', 'Hình II-1', 'Bảng II-1']);
  await page.click(`${ED} h1:has-text("Mở đầu")`); await page.keyboard.press('Home'); await page.keyboard.type('Chương mới'); await page.keyboard.press('Enter'); await until(['Hình II-1', 'Hình II-2', 'Hình II-3', 'Hình III-1', 'Bảng III-1']);
  for (let i = 0; i < 6 && !(await caps())[0].includes('Hình I-1'); i++) { await page.keyboard.press('Control+z'); await page.waitForTimeout(250); }
  await until(['Hình I-1', 'Hình I-2', 'Hình I-3', 'Hình II-1', 'Bảng II-1']);

  step('Danh mục hình lấy đúng số kèm chương');
  await page.click(`${ED} p:text-is("đoạn d")`); await page.keyboard.press('Home'); await tab('Tham chiếu'); await page.locator(H + '.ribbon button:has(.rb-label:text-is("Danh mục hình, bảng"))').click(); await pick(page, 'Danh mục hình');
  await page.waitForFunction((s) => /Hình I-3[\s\S]*Hình II-1/.test(document.querySelector(s + ' .toc[data-tof]')?.textContent ?? ''), ED);

  step('Số trang kèm số chương: chân trang và mục lục ghi I-1, II-2');
  await page.click(`${ED} h1:has-text("Kết quả")`); await page.keyboard.press('Home'); await page.keyboard.press('Control+Enter'); await page.waitForFunction(() => document.querySelectorAll('.doc-host:not([hidden]) .body-sec .sheet').length >= 2);
  await tab('Chèn'); await page.locator(H + '.ribbon button:has(.rb-label:text-is("Số trang"))').first().click(); await pick(page, 'Định dạng số trang');
  await page.waitForSelector(P); await page.click(`${P} label:has-text("Kèm số chương")`); if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '-pn.png' }); await page.click(`${P} button:text-is("OK")`);
  await page.locator(H + '.ribbon button:has(.rb-label:text-is("Số trang"))').first().click(); await pick(page, '“Trang X” – giữa');
  await page.waitForFunction(() => { const t = [...document.querySelectorAll('.doc-host:not([hidden]) .body-sec *')].filter((e) => !e.closest('.body-ed') && !e.children.length).map((e) => e.textContent).join('|'); return /Trang I-1/.test(t) && /Trang II-2/.test(t); });
  await tab('Tham chiếu'); await page.locator(H + '.ribbon button:has(.rb-label:text-is("Danh mục hình, bảng"))').click(); await pick(page, 'Cập nhật danh mục');
  await page.waitForFunction((s) => /II-2/.test(document.querySelector(s + ' .toc[data-tof]')?.textContent ?? ''), ED).catch(async () => { throw new Error(await page.textContent(ED + ' .toc[data-tof]')); });

  step('Lưu DOCX: STYLEREF 1 \\s, SEQ … \\s 1, chapStyle; mở lại còn nguyên');
  const [d] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('Control+s')]); const f = join(out, 'chap.docx'); await d.saveAs(f);
  const x = text(f, 'word/document.xml'); expect.equal((x.match(/STYLEREF 1 \\s/g) ?? []).length, 5); expect.equal((x.match(/SEQ Hình \\\* ARABIC \\s 1/g) ?? []).length, 4); expect.ok(/<w:pgNumType[^>]*w:chapStyle="1" w:chapSep="hyphen"/.test(x), /<w:pgNumType[^>]*>/.exec(x)?.[0]);
  await page.goto('about:blank'); await page.goto(baseURL); const [c] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await c.setFiles(f); await page.waitForSelector(ED + ' p.caption');
  await until(['Hình I-1', 'Hình I-2', 'Hình I-3', 'Hình II-1', 'Bảng II-1']);
  await page.click(`${ED} h1:has-text("Mở đầu")`); await page.keyboard.press('Home'); await page.keyboard.type('Chương mới'); await page.keyboard.press('Enter'); await until(['Hình II-1', 'Hình II-2', 'Hình II-3', 'Hình III-1', 'Bảng III-1']);

  step('Bỏ kèm số chương: về Hình 1, 2, 3 liên tục; đổi kiểu a, b, c');
  await capMenu('Đánh số chú thích'); expect.ok(await page.isChecked(`${D} label:has-text("Kèm số chương") input`)); await page.click(`${D} label:has-text("Kèm số chương")`); await page.click(`${D} button:text-is("OK")`);
  await until(['Hình 1', 'Hình 2', 'Hình 3', 'Hình 4', 'Bảng 1']);
  await capMenu('Đánh số chú thích'); await page.selectOption(`${D} select`, 'alphabetic'); await page.click(`${D} button:text-is("OK")`); await until(['Hình a', 'Hình b', 'Hình c', 'Hình d', 'Bảng a']);
};
