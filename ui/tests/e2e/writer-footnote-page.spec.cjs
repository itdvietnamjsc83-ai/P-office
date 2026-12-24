/* Chú thích cuối trang nằm ở chân TỪNG TRANG như Word (23/12/2026, đối chiếu E-HSMT với PDF Word): trang có số tham chiếu chừa chỗ
   ở chân trang cho vạch ngăn + chú thích, chữ thân bài không đè lên; sửa chú thích ngay tại chân trang; lưu DOCX rồi mở lại vẫn giữ. */
const { join } = require('path');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = W.makeAdminDoc(out, 'fn-page.docx', 40);
  await W.openDocx(page, baseURL, f);
  const H = '.doc-host:not([hidden])';
  /** trang (từ 1) chứa từng số tham chiếu, và vùng chú thích của từng trang */
  const state = () => page.evaluate((H) => {
    const sheets = Array.from(document.querySelectorAll(`${H} .body-sec .sheet`)).map((s) => s.getBoundingClientRect());
    const pgOf = (y) => sheets.findIndex((s) => y >= s.top && y < s.bottom) + 1;
    const refs = Array.from(document.querySelectorAll(`${H} .body-ed sup.fnref`)).map((r) => pgOf(r.getBoundingClientRect().top));
    const areas = Array.from(document.querySelectorAll(`${H} .sheet-ov`)).map((ov, k) => {
      const a = ov.querySelector('.fn-area'); if (!a) return null;
      const ar = a.getBoundingClientRect();
      return { pg: k + 1, top: ar.top, bottom: ar.bottom, limit: sheets[k].bottom, notes: Array.from(a.querySelectorAll('.fn-note')).map((n) => n.textContent) };
    }).filter(Boolean);
    // đáy dòng chữ thấp nhất của thân bài trên từng trang có chú thích
    const low = {};
    const ovl = '.pg-ovl, .pg-gap'; // hàng/khoảng phủ của chia trang không phải chữ thân bài
    const tw = document.createTreeWalker(document.querySelector(`${H} .body-ed`), NodeFilter.SHOW_TEXT);
    for (let t = tw.nextNode(); t; t = tw.nextNode()) {
      if (!t.textContent.trim() || t.parentElement.closest(ovl)) continue;
      const rg = document.createRange(); rg.selectNodeContents(t);
      for (const c of rg.getClientRects()) { const p = pgOf(c.top); if (c.width > 0) low[p] = Math.max(low[p] ?? -Infinity, c.bottom); }
    }
    return { refs, areas, low, pages: sheets.length, endList: !!document.querySelector(`${H} .body-flow > .footnotes`) };
  }, H);

  await step('Chèn hai chú thích ở hai trang: mỗi chú thích nằm ở chân trang chứa số tham chiếu', async () => {
    await W.caretAt(page, /Nhiệm vụ 2:/);
    await page.keyboard.press('ControlOrMeta+Alt+f');
    await W.settle(page, 500);
    await W.caretAt(page, /Nhiệm vụ 30:/);
    await page.keyboard.press('ControlOrMeta+Alt+f');
    await W.settle(page, 700);
    const s = await state();
    expect.equal(s.refs.length, 2, 'có hai số tham chiếu');
    await page.locator(`${H} .body-ed`).click({ position: { x: 200, y: 40 } });
    expect.ok(s.refs[1] > s.refs[0], `hai số tham chiếu ở hai trang khác nhau (${s.refs})`);
    expect.equal(s.areas.map((a) => a.pg).join(), s.refs.join(), 'vùng chú thích ở đúng trang chứa số tham chiếu');
    expect.ok(/^1\s+Nội dung chú thích 1/.test(s.areas[0].notes[0]) && /^2\s+Nội dung chú thích 2/.test(s.areas[1].notes[0]), `nội dung chú thích: ${JSON.stringify(s.areas.map((a) => a.notes))}`);
    expect.ok(!s.endList, 'không còn danh sách chú thích dồn ở cuối tài liệu');
    for (const a of s.areas) {
      expect.ok(s.low[a.pg] <= a.top + 1, `trang ${a.pg}: chữ thân bài (đáy ${Math.round(s.low[a.pg])}) không đè vùng chú thích (đỉnh ${Math.round(a.top)})`);
      expect.ok(a.bottom <= a.limit - 40, `trang ${a.pg}: chú thích nằm trên lề dưới`);
    }
  });

  await step('Chèn chú thích phía TRƯỚC chú thích cũ: số theo thứ tự trong tài liệu, nội dung đi theo đúng số tham chiếu', async () => {
    await W.caretAt(page, /Nhiệm vụ 1:/);
    await page.keyboard.press('ControlOrMeta+Alt+f');
    await W.settle(page, 900);
    expect.ok(await page.evaluate(() => !!document.activeElement?.closest('.fn-note')), 'con trỏ xuống chú thích vừa chèn để gõ nội dung');
    await page.keyboard.type('Chú thích chèn sau cùng nhưng đứng đầu');
    await page.locator(`${H} .body-ed`).click({ position: { x: 200, y: 40 } });
    await W.settle(page, 700);
    const s = await state();
    expect.equal(await page.$$eval(`${H} .body-ed sup.fnref`, (r) => r.map((x) => x.textContent).join()), '1,2,3', 'số tham chiếu đánh lại theo thứ tự');
    const notes = s.areas.flatMap((a) => a.notes);
    expect.ok(/^1\s+Chú thích chèn sau cùng/.test(notes[0]) && /^2\s+Nội dung chú thích 1/.test(notes[1]) && /^3\s+Nội dung chú thích 2/.test(notes[2]), `thứ tự chú thích: ${JSON.stringify(notes)}`);
    expect.equal(s.areas[0].notes.length, 2, 'trang đầu có hai chú thích');
  });

  await step('Chú thích dài ra: trang chừa thêm chỗ, chữ thân bài vẫn không đè', async () => {
    const before = await state();
    const note = page.locator(`${H} .sheet-ov .fn-note`).nth(1);
    await note.click();
    await page.keyboard.press('End');
    await page.keyboard.type(' ' + 'giải thích thêm cho nội dung nhiệm vụ này '.repeat(12).trim());
    await page.locator(`${H} .body-ed`).click({ position: { x: 200, y: 40 } });
    await W.settle(page, 800);
    const s = await state();
    expect.ok(/giải thích thêm/.test(s.areas[0].notes[1]), 'chú thích giữ nội dung vừa sửa');
    expect.ok(s.areas[0].bottom - s.areas[0].top > before.areas[0].bottom - before.areas[0].top + 20, 'vùng chú thích cao thêm');
    for (const a of s.areas) expect.ok(s.low[a.pg] <= a.top + 1, `trang ${a.pg}: chữ thân bài không đè vùng chú thích sau khi sửa`);
  });

  await step('Lưu DOCX rồi mở lại: chú thích vẫn ở chân đúng trang với nội dung đã sửa', async () => {
    const before = await state();
    const saved = await W.saveDocx(page, join(out, 'fn-page-saved.docx'));
    await W.openDocx(page, baseURL, saved);
    await W.settle(page, 800);
    const s = await state();
    expect.equal(s.refs.join(), before.refs.join(), 'số tham chiếu ở đúng trang cũ');
    expect.equal(s.areas.map((a) => a.pg).join(), before.areas.map((a) => a.pg).join(), 'vùng chú thích ở đúng trang cũ');
    expect.ok(/Chú thích chèn sau cùng/.test(s.areas[0].notes[0]) && /giải thích thêm/.test(s.areas[0].notes[1]) && /Nội dung chú thích 2/.test(s.areas[1].notes[0]), `nội dung chú thích còn nguyên: ${JSON.stringify(s.areas.map((a) => a.notes.map((n) => n.slice(0, 30))))}`);
    expect.equal(s.pages, before.pages, 'số trang không đổi');
  });
};
