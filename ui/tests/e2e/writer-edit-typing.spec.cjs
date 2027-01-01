/* Kịch bản soạn thảo 1 (W23): gõ chữ, Enter, Shift+Enter, Backspace/Delete, chọn vắt trang rồi xóa, Ctrl+Enter,
   gõ dài nhiều trang – trên tệp Word thể thức hành chính (NĐ 30/2020), thao tác bàn phím như người dùng.
   Sau mỗi bước: chữ không tràn lề/khe trang, không khoảng trắng lạ đầu/cuối trang, con trỏ còn trong khung nhìn,
   màn hình không nhảy; định dạng đoạn (căn đều, thụt dòng đầu 1,27 cm, giãn dòng) giữ như Word. */
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = W.makeAdminDoc(out, 'edit-typing.docx');
  await W.openDocx(page, baseURL, f);
  let r = await W.check(page, expect, 'mở tệp', { caret: false });
  const p0 = r.pages;
  const fmt = (re) => page.evaluate((src) => {
    const rx = new RegExp(src);
    const b = [...document.querySelectorAll('.body-ed > p')].find((x) => rx.test(x.textContent));
    if (!b) return null;
    const cs = getComputedStyle(b);
    return { align: cs.textAlign, indent: Math.round(parseFloat(cs.textIndent)), lh: Math.round(parseFloat(cs.lineHeight) * 10) / 10, fs: cs.fontSize, ff: cs.fontFamily.split(',')[0].replace(/"/g, ''), text: b.textContent };
  }, re.source);
  const f2 = await fmt(/^Nhiệm vụ 2:/);
  expect.deepEqual([f2.align, f2.indent, f2.ff], ['justify', 48, 'Times New Roman'], 'đoạn nội dung: căn đều, thụt 1,27 cm, TNR');

  step('Gõ câu tiếng Việt có dấu ở cuối đoạn → đoạn dài ra, các đoạn sau dồn xuống đúng trang');
  await W.caretAt(page, /^Nhiệm vụ 2:/, 'end');
  const add = ' Các đơn vị gửi báo cáo kết quả triển khai về Sở trước ngày 25 hằng tháng để tổng hợp, báo cáo Ủy ban nhân dân tỉnh.';
  await page.keyboard.type(add, { delay: 2 });
  r = await W.check(page, expect, 'gõ cuối đoạn');
  let x = await fmt(/^Nhiệm vụ 2:/);
  expect.ok(x.text.endsWith(add), 'chữ gõ nằm cuối đoạn');
  expect.deepEqual([x.align, x.indent, x.lh, x.fs], [f2.align, f2.indent, f2.lh, f2.fs], 'định dạng đoạn không đổi khi gõ');

  step('Gõ chen giữa câu');
  await W.caretAt(page, /^Nhiệm vụ 3:/, { after: 'Nhiệm vụ 3: triển khai' });
  await page.keyboard.type(' đồng bộ và');
  await W.check(page, expect, 'gõ giữa câu');
  expect.match((await fmt(/^Nhiệm vụ 3:/)).text, /^Nhiệm vụ 3: triển khai đồng bộ và thống nhất/);

  step('Enter giữa đoạn → tách hai đoạn, đoạn sau giữ căn đều + thụt dòng đầu + giãn dòng như Word, chữ không đậm theo “Nhiệm vụ”');
  await W.caretAt(page, /^Nhiệm vụ 4:/, { after: 'đơn vị trực thuộc;' });
  await page.keyboard.press('Enter');
  await W.check(page, expect, 'Enter giữa đoạn');
  const tail = await fmt(/^\s?bảo đảm văn bản mở trên P\.Office/);
  expect.ok(tail, 'có đoạn mới bắt đầu bằng phần sau con trỏ');
  expect.deepEqual([tail.align, tail.indent, tail.lh, tail.fs], [f2.align, f2.indent, f2.lh, f2.fs], 'đoạn mới giữ định dạng đoạn');
  expect.equal(await page.evaluate(() => { const b = [...document.querySelectorAll('.body-ed > p')].find((x) => /^\s?bảo đảm văn bản mở/.test(x.textContent)); const t = document.createTreeWalker(b, NodeFilter.SHOW_TEXT).nextNode(); return +getComputedStyle(t.parentElement).fontWeight >= 600; }), false, 'chữ đoạn mới không đậm');

  step('Backspace ở đầu đoạn vừa tách → gộp lại đúng như cũ');
  await W.caretAt(page, /^\s?bảo đảm văn bản mở trên P\.Office/, 'start');
  await page.keyboard.press('Backspace');
  await W.check(page, expect, 'Backspace đầu đoạn');
  expect.match((await fmt(/^Nhiệm vụ 4:/)).text, /trực thuộc;\sbảo đảm văn bản mở/);

  step('Delete ở cuối đoạn → gộp đoạn dưới vào; Ctrl+Z trả lại hai đoạn');
  await W.caretAt(page, /^Nhiệm vụ 5:/, 'end');
  await page.keyboard.press('Delete');
  await W.check(page, expect, 'Delete cuối đoạn');
  expect.match((await fmt(/^Nhiệm vụ 5:/)).text, /theo quy định\.Nhiệm vụ 6:/);
  await page.keyboard.press('ControlOrMeta+z');
  await W.check(page, expect, 'Hoàn tác Delete', { caret: false });
  expect.ok(await fmt(/^Nhiệm vụ 6:/), 'Nhiệm vụ 6 lại là đoạn riêng');

  step('Enter liên tục 14 lần ở cuối trang 1 → đoạn dồn sang trang 2, không tràn, không khoảng trắng lạ, màn hình không nhảy');
  const t1 = await W.lastTaskOnPage(page, 1);
  expect.ok(t1, 'có đoạn nội dung ở trang 1');
  await W.caretAt(page, new RegExp('^' + t1), 'end');
  r = await W.inv(page);
  let last = r.caret; let maxJump = 0; const trace = [[last.page, last.y]];
  for (let i = 0; i < 14; i++) {
    await page.keyboard.press('Enter');
    await W.settle(page, 200);
    const c = (await W.inv(page)).caret;
    expect.ok(c.visible, `Enter lần ${i + 1}: con trỏ ra ngoài khung nhìn ${JSON.stringify([last, c, await page.evaluate(() => [document.querySelector('.writer-scroll').scrollTop, document.querySelector('.writer-scroll').getBoundingClientRect().bottom])])}`);
    trace.push([c.page, c.y, await page.evaluate(() => Math.round(document.querySelector('.writer-scroll').scrollTop))]);
    if (c.page === last.page) maxJump = Math.max(maxJump, Math.abs(c.y - last.y));
    last = c;
  }
  r = await W.check(page, expect, 'Enter liên tục cuối trang');
  expect.ok(maxJump < 70, `con trỏ dời tối đa ${maxJump}px mỗi lần Enter trong cùng trang (màn hình nhảy?) ${JSON.stringify(trace)}`);
  const pEnter = r.pages;

  step('Backspace 14 lần xóa các đoạn trống vừa thêm → số trang về như cũ');
  for (let i = 0; i < 14; i++) await page.keyboard.press('Backspace');
  r = await W.check(page, expect, 'Backspace xóa đoạn trống');
  expect.equal(r.pages, p0, `số trang (sau Enter là ${pEnter})`);

  step('Shift+Enter → xuống dòng trong cùng đoạn (không tạo đoạn mới)');
  const nP = await page.$$eval('.body-ed > p', (e) => e.length);
  await W.caretAt(page, /^Nhiệm vụ 6:/, { after: 'Nhiệm vụ 6:' });
  await page.keyboard.press('Shift+Enter');
  await W.check(page, expect, 'Shift+Enter');
  expect.equal(await page.$$eval('.body-ed > p', (e) => e.length), nP, 'số đoạn không đổi');
  expect.equal(await page.evaluate(() => { const p = [...document.querySelectorAll('.body-ed > p')].find((x) => /^Nhiệm vụ 6:/.test(x.textContent)); return [...p.querySelectorAll('br')].some((br) => { const r = document.createRange(); r.setStartAfter(br); r.setEnd(p, p.childNodes.length); return /\S/.test(r.toString()); }); }), true, 'có ngắt dòng mềm giữa đoạn');
  await page.keyboard.press('Backspace');
  await W.check(page, expect, 'xóa ngắt dòng mềm');

  step('Ctrl+Enter trước “Nhiệm vụ 7” → đoạn đó sang sát lề trên trang mới; Backspace ngay sau ngắt trang bỏ ngắt như Word');
  const before7 = await W.blockPos(page, /^Nhiệm vụ 7:/);
  await W.caretAt(page, /^Nhiệm vụ 7:/, 'start');
  await page.keyboard.press('ControlOrMeta+Enter');
  r = await W.check(page, expect, 'Ctrl+Enter', { allowBottomGap: true });
  const after7 = await W.blockPos(page, /^Nhiệm vụ 7:/);
  expect.equal(after7.page, before7.page + 1, 'sang trang sau');
  expect.ok(Math.abs(after7.fromTop) <= 12, `sát lề trên (cách ${after7.fromTop}px)`);
  expect.equal(await page.$$eval('.body-ed > .brk', (e) => e.length), 1, 'có một ngắt trang');
  await page.keyboard.press('Backspace');
  r = await W.check(page, expect, 'Backspace bỏ ngắt trang');
  expect.equal(await page.$$eval('.body-ed > .brk', (e) => e.length), 0, 'ngắt trang đã bỏ');
  expect.equal((await W.blockPos(page, /^Nhiệm vụ 7:/)).page, before7.page, 'Nhiệm vụ 7 về trang cũ');

  step('Gõ một đoạn rất dài (nhập liền như bộ gõ) → tài liệu thêm trang, mọi dòng trong lề; Ctrl+Z trả lại số trang');
  await W.caretAt(page, /^Nhiệm vụ 8:/, 'end');
  const long = (' Nội dung bổ sung dài để kiểm tra chia trang theo dòng khi đoạn văn vượt qua nhiều trang giấy khổ A4.').repeat(80);
  await page.keyboard.insertText(long);
  r = await W.check(page, expect, 'đoạn dài nhiều trang', { wait: 700 });
  expect.ok(r.pages >= p0 + 2, `thêm trang (${p0} → ${r.pages})`);
  await page.keyboard.press('ControlOrMeta+z');
  r = await W.check(page, expect, 'Hoàn tác đoạn dài', { wait: 700, caret: false });
  expect.equal(r.pages, p0, 'số trang về như cũ');
  await page.screenshot({ path: require('node:path').join(out, 'writer-edit-typing.png') });
};
