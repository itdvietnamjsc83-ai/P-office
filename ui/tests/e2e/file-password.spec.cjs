/* Mật khẩu tệp như Office (Mục 7.11): mở tệp có mật khẩu (sai → báo, Hủy → không mở), Tệp › Thông tin báo đang có mật khẩu,
   Lưu giữ mật khẩu, gỡ mật khẩu, Lưu thành › Tùy chọn chung (mật khẩu mở + mật khẩu sửa) → mở lại hỏi cả hai, Chỉ đọc;
   Sheet mở sổ VelvetSweatshop không hỏi; Slide mở .ppt có mật khẩu. */
const { join } = require('node:path');
const { readFileSync } = require('node:fs');
module.exports = async ({ page, baseURL, expect, step, fixtures, out }) => {
  const C = (n) => join(fixtures, 'crypto', n);
  const openFile = async (path) => {
    await page.click('.doc-tab.home').catch(() => {});
    const wait = page.waitForEvent('filechooser'); await page.evaluate(() => 0);
    await page.click('button.launch.open');
    await (await wait).setFiles(path);
  };
  const pwDlg = '.dlg:has(.dlg-head:has-text("Mật khẩu"))';
  const typePw = async (pw, label = 'Mật khẩu mở tệp') => { await page.fill(`input[aria-label="${label}"]`, pw); await page.click(`${pwDlg} button:has-text("OK")`); };
  const isCfb = (f) => readFileSync(f).subarray(0, 4).toString('hex') === 'd0cf11e0';
  const isZip = (f) => readFileSync(f).subarray(0, 2).toString() === 'PK';
  const save = async (name) => { const wait = page.waitForEvent('download'); await page.evaluate(() => 0); await page.keyboard.press('ControlOrMeta+s'); const f = join(out, name); await (await wait).saveAs(f); return f; };
  await page.goto(baseURL);

  step('Writer: mở .docx có mật khẩu → hộp Mật khẩu; Hủy thì không mở');
  await openFile(C('sample1-matkhau.docx'));
  await page.waitForSelector(pwDlg);
  expect.match(await page.textContent(pwDlg), /Nhập mật khẩu để mở tệp/);
  await page.click(`${pwDlg} button:has-text("Hủy")`);
  await page.waitForTimeout(300);
  expect.equal(await page.$(pwDlg), null);
  expect.equal(await page.$('.doc-tab:has-text("sample1-matkhau")'), null, 'Hủy thì không mở tab trống');

  step('sai mật khẩu → báo không đúng, hỏi lại; đúng → mở tài liệu');
  await openFile(C('sample1-matkhau.docx'));
  await page.waitForSelector(pwDlg);
  await typePw('sai');
  await page.waitForSelector(`${pwDlg} .err-text`);
  expect.match(await page.textContent(`${pwDlg} .err-text`), /không đúng/);
  await typePw('Mở@2026');
  await page.waitForSelector('.doc-tab:has-text("sample1-matkhau.docx")', { timeout: 15000 });
  await page.waitForFunction(() => /KẾ HOẠCH TRIỂN KHAI/i.test(document.body.textContent ?? ''), null, { timeout: 15000 });

  step('Tệp › Thông tin: thẻ Bảo vệ tài liệu tô vàng "Cần có mật khẩu để mở"');
  await page.click('.tabs button:visible:has-text("Tệp")');
  await page.click('.backstage:visible aside button:has-text("Thông tin")');
  expect.match(await page.textContent('.prot-card.on:visible'), /Cần có mật khẩu để mở tài liệu này/);
  await page.screenshot({ path: join(out, 'file-password-info.png') });

  step('gõ thêm chữ, Ctrl+S → tệp lưu vẫn mã hóa (tệp ghép), mở lại cần mật khẩu');
  await page.keyboard.press('Escape');
  await page.click('text=Đoạn căn phải'); await page.keyboard.press('End'); await page.keyboard.type(' thêm');
  const f1 = await save('pw-writer-1.docx');
  expect.ok(isCfb(f1), 'tệp lưu phải là tệp mã hóa');

  step('gỡ mật khẩu: Bảo vệ tài liệu › Mã hóa bằng mật khẩu, xóa trống, OK → Lưu ra tệp .docx thường');
  await page.click('.tabs button:visible:has-text("Tệp")');
  await page.click('.backstage:visible aside button:has-text("Thông tin")');
  await page.click('.prot-card:visible button:has-text("Bảo vệ tài liệu")');
  await page.click('.prot-menu button:has-text("Mã hóa bằng mật khẩu")');
  await page.fill('input[aria-label="Mật khẩu mã hóa"]', '');
  await page.click('.dlg:has-text("Mã hóa tài liệu") button:has-text("OK")');
  const f2 = await save('pw-writer-2.docx');
  expect.ok(isZip(f2), 'gỡ mật khẩu: tệp lưu là .docx thường');

  step('Lưu thành › Tùy chọn chung: mật khẩu mở + mật khẩu sửa, xác nhận từng cái → lưu');
  await page.click('.tabs button:visible:has-text("Tệp")');
  await page.click('.backstage:visible aside button:has-text("Lưu thành")');
  await page.click('.saveas-tools:visible button:has-text("Tùy chọn chung")');
  await page.fill('input[aria-label="Mật khẩu để mở"]', 'mo1');
  await page.fill('input[aria-label="Mật khẩu để sửa"]', 'sua1');
  await page.click('.dlg:has-text("Tùy chọn chung") button:has-text("OK")');
  await page.fill('input[aria-label="Nhập lại mật khẩu"]', 'khac');
  await page.click('.dlg:has-text("Xác nhận mật khẩu") button:has-text("OK")');
  expect.match(await page.textContent('.dlg .err-text'), /không giống/);
  await page.fill('input[aria-label="Nhập lại mật khẩu"]', 'mo1');
  await page.click('.dlg:has-text("Xác nhận mật khẩu") button:has-text("OK")');
  expect.match(await page.textContent('.dlg:has-text("Xác nhận mật khẩu")'), /mật khẩu để sửa/);
  await page.fill('input[aria-label="Nhập lại mật khẩu"]', 'sua1');
  const wait3 = page.waitForEvent('download'); await page.evaluate(() => 0);
  await page.click('.dlg:has-text("Xác nhận mật khẩu") button:has-text("OK")');
  const f3 = join(out, 'pw-writer-3.docx'); await (await wait3).saveAs(f3);
  expect.ok(isCfb(f3), 'có mật khẩu mở → tệp mã hóa');

  step('mở lại: hỏi mật khẩu mở rồi mật khẩu sửa; bấm Chỉ đọc → tiêu đề (Chỉ đọc)');
  await openFile(f3);
  await page.waitForSelector(pwDlg); await typePw('mo1');
  await page.waitForSelector(`${pwDlg} button:has-text("Chỉ đọc")`, { timeout: 15000 });
  expect.match(await page.textContent(pwDlg), /Nhập mật khẩu để có quyền ghi, hoặc mở chỉ đọc/);
  await typePw('sai', 'Mật khẩu sửa tệp');
  await page.waitForSelector(`${pwDlg} .err-text`);
  await page.click(`${pwDlg} button:has-text("Chỉ đọc")`);
  const titles = () => page.$$eval('.doc-title', (a) => a.filter((e) => e.offsetParent).map((e) => e.textContent).join(' | '));
  await page.waitForFunction(() => [...document.querySelectorAll('.doc-title')].some((e) => e.offsetParent && /pw-writer-3[\s\S]*\(Chỉ đọc\)/.test(e.textContent)), null, { timeout: 15000 });
  expect.match(await page.evaluate(() => document.body.textContent), /cách trên[^]*thêm/);

  step('mở lại lần nữa, nhập đúng mật khẩu sửa → không còn Chỉ đọc');
  await openFile(f3);
  await page.waitForSelector(pwDlg); await typePw('mo1');
  await page.waitForSelector(`${pwDlg} button:has-text("Chỉ đọc")`, { timeout: 15000 });
  await typePw('sua1', 'Mật khẩu sửa tệp');
  await page.waitForFunction(() => !document.querySelector('.dlg-head') && [...document.querySelectorAll('.doc-title')].some((e) => e.offsetParent && /pw-writer-3/.test(e.textContent)), null, { timeout: 15000 });
  expect.doesNotMatch(await titles(), /Chỉ đọc/);

  step('Writer: tệp Word 2007 thật (mã hóa Standard, kèm mật khẩu sửa của Word) mở được');
  await openFile(C('bug53475-password-is-solrcell.docx'));
  await page.waitForSelector(pwDlg); await typePw('solrcell');
  await page.waitForSelector(`${pwDlg} button:has-text("Chỉ đọc")`, { timeout: 15000 });
  await typePw('solrcell', 'Mật khẩu sửa tệp');
  await page.waitForSelector('.doc-tab:has-text("bug53475")', { timeout: 15000 });

  step('Sheet: sổ Excel thật có mật khẩu (Agile SHA-512) mở được, Thông tin ghi "Bảo vệ sổ làm việc"');
  await openFile(C('60320-protected.xlsx'));
  await page.waitForSelector(pwDlg); await typePw('Test001!!');
  await page.waitForSelector('.cells td', { timeout: 15000 });
  await page.click('.tabs button:visible:has-text("Tệp")');
  await page.click('.backstage:visible aside button:has-text("Thông tin")');
  expect.match(await page.textContent('.prot-card.on:visible'), /Bảo vệ sổ làm việc[\s\S]*Cần có mật khẩu để mở sổ làm việc này/);
  await page.keyboard.press('Escape');

  step('Sheet: sổ chỉ bảo vệ cấu trúc (mật khẩu mặc định VelvetSweatshop) mở thẳng, không hỏi');
  await openFile(C('protect.xlsx'));
  await page.waitForSelector('.doc-tab:has-text("protect.xlsx")', { timeout: 15000 });
  expect.equal(await page.$(pwDlg), null);

  step('Sheet: .xls 97–2003 có mật khẩu (RC4 CryptoAPI) mở được, nội dung đúng');
  await openFile(C('password.xls'));
  await page.waitForSelector(pwDlg); await typePw('password');
  await page.waitForFunction(() => [...document.querySelectorAll('.cells')].some((c) => /ZIP bomb/.test(c.textContent)), null, { timeout: 15000 });

  step('Slide: .pptx có mật khẩu và .ppt 97–2003 có mật khẩu mở được');
  await openFile(C('sample1-matkhau.pptx'));
  await page.waitForSelector(pwDlg); await typePw('Mở@2026');
  await page.waitForSelector('.doc-tab:has-text("sample1-matkhau.pptx")', { timeout: 15000 });
  await openFile(C('Password_Protected-hello.ppt'));
  await page.waitForSelector(pwDlg); await typePw('hello');
  await page.waitForFunction(() => /protected document/.test(document.body.textContent ?? ''), null, { timeout: 15000 });
  await page.click('.tabs button:visible:has-text("Tệp")');
  await page.click('.backstage:visible aside button:has-text("Thông tin")');
  expect.match(await page.textContent('.prot-card.on:visible'), /Bảo vệ bản trình bày/);
  await page.screenshot({ path: join(out, 'file-password-slide.png') });
};
