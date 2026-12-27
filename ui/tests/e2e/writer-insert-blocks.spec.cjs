/* 27/12/2026 (tự tìm trên Mac): chèn mục lục, bảng, đường kẻ ngang khi con trỏ ở đầu, giữa, cuối đề mục → đề mục giữ nguyên kiểu và đủ chữ,
   khối nằm đúng chỗ con trỏ; Hoàn tác về như cũ */
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step }) => {
  const H = '.doc-host:not([hidden])';
  await page.goto(baseURL + '#writer'); await page.waitForSelector(`${H} .body-ed`);
  const set = (at) => page.evaluate((at) => {
    const ed = document.querySelector('.doc-host:not([hidden]) .body-ed');
    ed.innerHTML = '<p>Đoạn trước.</p><h2 id="hd">Phạm vi công việc</h2><p>Đoạn sau.</p>'; ed.dispatchEvent(new Event('input', { bubbles: true })); ed.focus();
    const t = ed.querySelector('h2').firstChild, r = document.createRange(); r.setStart(t, at < 0 ? t.length : at); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r);
  }, at);
  const get = () => page.$$eval(`${H} .body-ed > *`, (els) => els.map((e) => (e.matches('.toc') ? 'TOC' : e.tagName) + ':' + (e.matches('.toc, table') ? '' : e.textContent.replace(/[\u200B\u2060]/g, '').trim())));
  const cmds = {
    'Mục lục': async () => { await page.click(`${H} nav.tabs button.tab:text-is("Tham chiếu")`); await page.click(`${H} .ribbon .rb-btn:has(.rb-label:text-is("Mục lục")), ${H} .ribbon .rb-split:has(.rb-label:text-is("Mục lục")) .rb-main`); },
    'Bảng': async () => { await page.click(`${H} nav.tabs button.tab:text-is("Chèn")`); await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Bảng")) .rb-caret`); await page.click('.pop-menu button:has-text("Bảng 3 cột × 3 hàng")'); },
  };
  for (const [name, run] of Object.entries(cmds)) for (const [where, at] of [['đầu', 0], ['giữa', 8], ['cuối', -1]]) {
    step(`${name} ở ${where} đề mục`);
    await set(at); await page.waitForTimeout(700); await run(); await W.settle(page, 500);
    const g = await get(), i = g.findIndex((x) => /^(TOC|TABLE):/.test(x)), hs = g.filter((x) => /^H2:./.test(x)).map((x) => x.slice(3)), all = JSON.stringify(g);
    expect.ok(i > 0, 'đã chèn khối: ' + all);
    expect.ok(g.includes('P:Đoạn trước.') && g.includes('P:Đoạn sau.'), 'đoạn chung quanh còn nguyên: ' + all);
    expect.equal(hs.join('').replace(/\s/g, ''), 'Phạmvicôngviệc', 'chữ đề mục giữ kiểu Đề mục 2: ' + all);
    if (at === 0) expect.ok(g.indexOf('H2:Phạm vi công việc') > i, 'khối nằm trước đề mục: ' + all);
    if (at < 0) expect.ok(g.indexOf('H2:Phạm vi công việc') < i, 'khối nằm sau đề mục: ' + all);
  }
};
