/* L9 (P2): Xem lại › Bảo vệ › Chặn tác giả như Word: chặn các đoạn đã chọn (vạch đánh dấu), người chặn vẫn sửa được,
   chuột phải Bỏ chặn vùng này, Bỏ tất cả vùng chặn của tôi, Hoàn tác; DOCX w:permStart w:ed/w:permEnd; mở tệp có vùng người khác
   chặn → không gõ/xóa/dán được (kể cả xóa lan sang), không chặn chồng, menu báo người chặn. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden])';
  await page.addInitScript(() => localStorage.setItem('poffice.userName', 'Dũng'));
  await page.goto(baseURL + '#writer:Chan_tac_gia.docx');
  await page.waitForSelector(`${H} .body-ed`);
  await page.evaluate(() => {
    const ed = document.querySelector('.doc-host:not([hidden]) .body-ed');
    ed.innerHTML = '<p id="b1">Mở đầu báo cáo.</p><p id="b2">Số liệu doanh thu quý.</p><p id="b3">Kết luận của phòng.</p><p id="b4">Phụ lục.</p>';
    ed.dispatchEvent(new Event('input', { bubbles: true }));
  });
  await page.waitForTimeout(300);
  const tab = (name) => page.click(`${H} nav.tabs button.tab:text-is("${name}")`);
  const menu = (item) => page.click(`.pop-menu button:has-text("${item}")`);
  const toast = () => page.$$eval('.toast', (t) => t.map((x) => x.textContent).join(' | '));
  const sel = (a, ao, b, bo) => page.evaluate(([a, ao, b, bo]) => {
    const q = (id) => document.querySelector('.doc-host:not([hidden]) #' + id).firstChild;
    const r = document.createRange(); r.setStart(q(a), ao); r.setEnd(q(b), bo);
    q(a).parentElement.closest('[contenteditable="true"]').focus();
    const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  }, [a, ao, b, bo]);
  const blk = () => page.$$eval(`${H} .body-ed [data-blk]`, (els) => els.map((e) => [e.id, e.dataset.blk, e.getAttribute('contenteditable')]));

  step('Chọn đoạn 2–3 → Xem lại › Chặn tác giả → hai đoạn mang dấu chặn của tôi, vẫn sửa được');
  await sel('b2', 2, 'b3', 3);
  await tab('Xem lại');
  await page.click(`${H} .ribbon button:has(.rb-label:text-is("Chặn tác giả"))`);
  expect.deepEqual(await blk(), [['b2', 'Dũng', null], ['b3', 'Dũng', null]]);
  expect.ok((await toast()).includes('Đã chặn 2 đoạn'));
  expect.ok(await page.$eval(`${H} #b2`, (e) => getComputedStyle(e).boxShadow !== 'none'), 'có vạch đánh dấu');
  await sel('b2', 0, 'b2', 0);
  await page.keyboard.type('Bảng ');
  expect.ok((await page.$eval(`${H} #b2`, (e) => e.textContent)).startsWith('Bảng Số liệu'), 'người chặn vẫn gõ được');

  step('Menu Chặn tác giả: Bỏ chặn vùng chọn / Bỏ tất cả (2 đoạn); chuột phải đoạn đã chặn → Bỏ chặn vùng này; Ctrl+Z chặn lại');
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Chặn tác giả")) .rb-caret`);
  await page.waitForSelector('.pop-menu button:has-text("Bỏ tất cả vùng chặn của tôi (2 đoạn)")');
  await page.keyboard.press('Escape');
  await page.click(`${H} #b3`, { button: 'right' });
  await page.waitForSelector('.pop-menu :text("Bạn đã chặn đoạn này")');
  await menu('Bỏ chặn vùng này');
  expect.deepEqual(await blk(), [['b2', 'Dũng', null]]);
  await page.keyboard.press('ControlOrMeta+z');
  await page.waitForFunction(() => document.querySelectorAll('.doc-host:not([hidden]) .body-ed [data-blk]').length === 2);

  step('Lưu DOCX → mỗi đoạn chặn có w:permStart w:ed="Dũng" … w:permEnd');
  await sel('b4', 0, 'b4', 0);
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('ControlOrMeta+s')]);
  const p = join(out, 'blk-e2e.docx'); await dl.saveAs(p);
  const x = execFileSync('python3', ['-I', '-c', 'import sys, zipfile; print(zipfile.ZipFile(sys.argv[1]).read("word/document.xml").decode())', p]).toString();
  expect.equal((x.match(/<w:permStart w:id="\d+" w:ed="Dũng"\/>/g) ?? []).length, 2);
  expect.equal((x.match(/<w:permEnd w:id="\d+"\/>/g) ?? []).length, 2);

  step('Tệp có đoạn do "An" chặn (đổi w:ed) → mở: đoạn khóa, không gõ/xóa lan/dán được, báo người chặn');
  const p2 = join(out, 'blk-an.docx');
  execFileSync('python3', ['-I', '-c', `
import sys, zipfile
z = zipfile.ZipFile(sys.argv[1]); files = {n: z.read(n) for n in z.namelist()}; z.close()
x = files['word/document.xml'].decode()
i = x.index('w:ed="Dũng"'); x = x[:i] + 'w:ed="An"' + x[i + len('w:ed="Dũng"'):]
files['word/document.xml'] = x.encode()
with zipfile.ZipFile(sys.argv[2], 'w', zipfile.ZIP_DEFLATED) as o:
    for n, b in files.items(): o.writestr(n, b)`, p, p2]);
  await page.click('.doc-tab.home');
  const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]);
  await ch.setFiles(p2);
  await page.waitForSelector('.doc-tab.on:has-text("blk-an.docx")', { timeout: 10000 });
  await page.waitForFunction(() => document.querySelectorAll('.doc-host:not([hidden]) .body-ed [data-blk]').length === 2, null, { timeout: 10000 });
  await page.waitForFunction(() => !document.querySelector('.doc-host:not([hidden]) .work-loading')); // đang mở tệp thì phím bị khóa
  const st = await page.$$eval(`${H} .body-ed [data-blk]`, (els) => els.map((e) => [e.textContent, e.dataset.blk, e.getAttribute('contenteditable')]));
  expect.deepEqual(st, [['Bảng Số liệu doanh thu quý.', 'An', 'false'], ['Kết luận của phòng.', 'Dũng', null]]);
  await page.waitForTimeout(1200); // chờ mở tệp xong hẳn: ngay sau khi mở, phần mềm còn đặt lại con trỏ nên vùng chọn của kịch bản bị mất
  const before = await page.$eval(`${H} .body-ed`, (e) => e.textContent);
  // xóa lan: chọn từ đoạn 1 sang đoạn bị chặn rồi Delete
  await page.evaluate(() => {
    const ps = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed p')].filter((p) => p.textContent.trim()); const tn = (el) => document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode();
    const r = document.createRange(); r.setStart(tn(ps[0]), 3); r.setEnd(tn(ps[1]), 4);
    ps[0].closest('[contenteditable="true"]').focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  });
  await page.keyboard.press('Delete');
  await page.waitForTimeout(200);
  expect.equal(await page.$eval(`${H} .body-ed`, (e) => e.textContent), before);
  await page.waitForFunction(() => [...document.querySelectorAll('.toast')].some((t) => t.textContent.includes('đang bị An chặn')), null, { timeout: 4000 }).catch(() => {});
  expect.ok((await toast()).includes('đang bị An chặn'), await toast());
  // Backspace ở đầu đoạn ngay sau đoạn bị chặn (gộp vào đoạn bị chặn)
  await page.evaluate(() => {
    const p = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed p')].filter((p) => p.textContent.trim())[2]; const tn = (el) => document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode();
    const r = document.createRange(); r.setStart(tn(p), 0); r.collapse(true);
    p.closest('[contenteditable="true"]').focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  });
  await page.keyboard.press('Backspace');
  await page.waitForTimeout(200);
  expect.equal(await page.$eval(`${H} .body-ed`, (e) => e.textContent), before);
  // gõ vào đoạn bị chặn
  await page.click(`${H} .body-ed [data-blk="An"]`);
  await page.keyboard.type('XYZ');
  expect.equal(await page.$eval(`${H} .body-ed`, (e) => e.textContent), before);

  step('Không chặn chồng lên vùng của An; menu báo "Đang bị chặn bởi: An"; chuột phải đoạn của An → chỉ có tiêu đề người chặn');
  await page.evaluate(() => {
    const ps = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed p')].filter((p) => p.textContent.trim()); const tn = (el) => document.createTreeWalker(el, NodeFilter.SHOW_TEXT).nextNode();
    const r = document.createRange(); r.setStart(tn(ps[0]), 0); r.setEnd(tn(ps[1]), 2);
    ps[0].closest('[contenteditable="true"]').focus(); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  });
  await tab('Xem lại');
  await page.click(`${H} .ribbon button:has(.rb-label:text-is("Chặn tác giả"))`);
  expect.ok((await toast()).includes('đang bị An chặn – không chặn lại được'), await toast());
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Chặn tác giả")) .rb-caret`);
  await page.waitForSelector('.pop-menu :text("Đang bị chặn bởi: An")');
  await page.keyboard.press('Escape');
  await page.click(`${H} .body-ed [data-blk="An"]`, { button: 'right' });
  await page.waitForSelector('.pop-menu :text("Đoạn bị An chặn")');
  expect.ok(!(await page.$('.pop-menu button:has-text("Bỏ chặn vùng này")')), 'chỉ người chặn mới bỏ chặn được');
  await page.keyboard.press('Escape');
  await page.hover(`${H} .body-ed [data-blk="An"]`);
  await page.screenshot({ path: join(out, 'writer-block.png') });

  step('Bỏ tất cả vùng chặn của tôi → chỉ còn vùng của An');
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Chặn tác giả")) .rb-caret`);
  await menu('Bỏ tất cả vùng chặn của tôi');
  expect.deepEqual(await page.$$eval(`${H} .body-ed [data-blk]`, (els) => els.map((e) => e.dataset.blk)), ['An']);
};
