/* Theo dõi thay đổi: đổi định dạng chữ và đoạn (kiểu, danh sách), thêm/xóa hàng bảng – đánh dấu, từ chối trả lại như cũ, chấp nhận,
   Hoàn tác, lưu thành dấu của Word (rPrChange, pPrChange, trPr ins/del) và mở lại; tệp Word có sẵn các dấu này. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
const { tmpdir } = require('node:os');
const W = require('./lib/wedit.cjs');
const H = '.doc-host:not([hidden])';
const { pick } = require('./lib/menu.cjs');
module.exports = async ({ page, baseURL, expect, step }) => {
  const a = join(tmpdir(), 'po-theo-doi.docx'), out = join(tmpdir(), 'po-theo-doi-luu.docx');
  execFileSync('python3', [join(__dirname, '..', 'fixtures', 'make_track_fmt.py'), a]);
  // từng đoạn: thẻ, căn lề, chữ kèm định dạng; từng bảng: số hàng
  const look = () => page.evaluate((H) => {
    const ed = document.querySelector(H + ' .body-ed'), o = [];
    for (const p of ed.querySelectorAll('p, h1, li')) {
      const cs = getComputedStyle(p), w = document.createTreeWalker(p, NodeFilter.SHOW_TEXT); let s = '', pf = '';
      for (let n = w.nextNode(); n; n = w.nextNode()) { const t = n.data.replace(/\u200b/g, ''); if (!t || !n.parentElement.getClientRects().length) continue; const c = getComputedStyle(n.parentElement), f = `${+c.fontWeight >= 600 ? 'đ' : ''}${c.fontStyle === 'italic' ? 'n' : ''}${Math.round(parseFloat(c.fontSize) * 7.5) / 10}`; if (f !== pf) { s += `[${f}]`; pf = f; } s += t; }
      o.push(`${p.tagName}${p.parentElement.tagName === 'UL' ? '•' : ''} ${cs.textAlign[0]} ${s.replace(/\u00a0/g, ' ')}`);
    }
    return [...o, ...[...ed.querySelectorAll('table')].map((t) => 'bảng ' + t.rows.length)];
  }, H);
  const marks = () => page.evaluate((H) => { const e = document.querySelector(H + ' .body-ed'), n = (s) => e.querySelectorAll(s).length; return { fc: n('.fc'), pf: n('[data-pf]'), ins: n('tr[data-rv="ins"]'), del: n('tr[data-rv="del"]') }; }, H);
  const sel = (re, sub) => page.evaluate(([H, src, sub]) => {
    const b = [...document.querySelectorAll(H + ' .body-ed :is(p, h1, li)')].find((x) => new RegExp(src).test(x.textContent)); b.scrollIntoView({ block: 'center' }); const ed = b.closest('[contenteditable="true"]'); ed.focus();
    const ts = []; const w = document.createTreeWalker(b, NodeFilter.SHOW_TEXT); for (let n = w.nextNode(); n; n = w.nextNode()) ts.push(n);
    const i = sub ? b.textContent.indexOf(sub) : 0, j = sub ? i + sub.length : b.textContent.length; const at = (k, end) => { let p = 0; for (const t of ts) { if (end ? k <= p + t.length : k < p + t.length) return [t, k - p]; p += t.length; } };
    getSelection().setBaseAndExtent(...at(i, false), ...at(j, true));
  }, [H, re.source, sub ?? '']);
  const ctx = async (cell, item) => { await page.locator(`${H} .body-ed td:has-text("${cell}")`).first().click({ button: 'right' }); await pick(page, item); await W.settle(page, 400); };
  const open = async (f) => { await W.openDocx(page, baseURL, f, /Đoạn một/); await W.settle(page); };
  const tab = (t) => page.click(`${H} nav.tabs button.tab:text-is("${t}")`);
  const all = async (t) => { await tab('Xem lại'); await page.locator(`${H} .ribbon .rb-split:has(.rb-label:text-is("${t}")) .rb-caret`).first().click(); await page.locator('.pop-menu button', { hasText: new RegExp(`^\\s*${t} tất cả thay đổi\\s*$`) }).first().click(); await W.settle(page, 500); };

  step('Mở tệp Word có sẵn dấu đổi định dạng và hàng thêm, hàng xóa');
  await open(a);
  const base = await look();
  expect.deepEqual(await marks(), { fc: 1, pf: 1, ins: 1, del: 1 }, 'dấu có sẵn');
  await all('Từ chối');
  const orig = await look();
  expect.deepEqual(orig.slice(-6).map((x) => x.replace(/^(\S+) [ls] /, '$1 ')), ['P [13]Tệp Word: [n13]chữ đã đậm', 'P c [13]Tệp Word: đoạn căn phải.', 'P [13]Hàng giữ', 'P [13]Hàng xóa', 'bảng 3', 'bảng 2'], 'từ chối: về định dạng cũ');
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 500);
  expect.deepEqual(await look(), base, 'Hoàn tác từ chối');

  step('Bật theo dõi, đổi định dạng chữ, đoạn, kiểu, danh sách, thêm và xóa hàng');
  await page.keyboard.press('ControlOrMeta+Shift+e');
  await sel(/^Đoạn một/, 'một có chữ'); await page.keyboard.press('ControlOrMeta+b'); await W.settle(page, 400);
  expect.equal(await page.evaluate(() => getSelection().toString()), 'một có chữ', 'vùng bôi đen còn nguyên');
  await sel(/^Đoạn hai/); await page.keyboard.press('ControlOrMeta+e'); await W.settle(page, 400);
  await sel(/^Đoạn ba/); await page.keyboard.press('ControlOrMeta+Alt+1'); await W.settle(page, 400);
  await sel(/^Mục B/); await W.settle(page, 300); await tab('Danh sách'); await page.click(`${H} .ribbon .rb-btn:has(.rb-label:text-is("Bỏ danh sách"))`); await W.settle(page, 400);
  let m = await marks();
  expect.equal(m.fc >= 3 && m.pf === 4, true, 'dấu định dạng: ' + JSON.stringify(m));
  await ctx('Ô 1.1', 'Chèn hàng phía dưới'); await ctx('Ô 3.1', 'Xóa hàng');
  m = await marks(); expect.deepEqual([m.ins, m.del], [2, 2], 'dấu hàng');
  const edited = await look();
  expect.ok(edited.some((x) => /^P\S* \w \[13\]Mục B/.test(x)), 'Mục B ra khỏi danh sách: ' + JSON.stringify(edited));

  step('Bỏ đậm lại thì hết dấu; làm lại');
  await sel(/^Đoạn một/, 'một có chữ'); await page.keyboard.press('ControlOrMeta+b'); await W.settle(page, 400);
  const m2 = await marks(); expect.ok(m2.fc < m.fc, 'dấu bớt đi: ' + JSON.stringify([m, m2]));
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 400);
  expect.deepEqual([await look(), await marks()], [edited, m], 'Hoàn tác');

  step('Lưu, mở lại: hiển thị và dấu giữ nguyên');
  await W.saveDocx(page, out);
  const xml = execFileSync('unzip', ['-p', out, 'word/document.xml']).toString();
  for (const k of ['rPrChange', 'pPrChange']) expect.ok(xml.includes('<w:' + k), 'có w:' + k);
  expect.ok(/<w:trPr>(?:(?!<\/w:trPr>).)*<w:ins /.test(xml) && /<w:trPr>(?:(?!<\/w:trPr>).)*<w:del /.test(xml), 'có hàng thêm, hàng xóa');
  await open(out);
  expect.deepEqual(await look(), edited, 'mở lại');
  const m3 = await marks(); expect.deepEqual([m3.pf, m3.ins, m3.del], [m.pf, m.ins, m.del], 'dấu sau khi mở lại');

  step('Từ chối tất cả: về đúng bản gốc; Hoàn tác rồi Chấp nhận tất cả');
  await all('Từ chối');
  expect.deepEqual(await look(), orig, 'từ chối tất cả'); expect.deepEqual(await marks(), { fc: 0, pf: 0, ins: 0, del: 0 }, 'hết dấu');
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 500);
  await all('Chấp nhận');
  const fin = await look(); expect.deepEqual(await marks(), { fc: 0, pf: 0, ins: 0, del: 0 }, 'hết dấu sau khi chấp nhận');
  expect.deepEqual(fin.slice(-2), ['bảng 3', 'bảng 2'], 'số hàng sau khi chấp nhận');
  expect.ok(fin.some((x) => /^H1/.test(x)) && fin.some((x) => /^P\S* c \[13\]Đoạn hai/.test(x)), JSON.stringify(fin));
};
