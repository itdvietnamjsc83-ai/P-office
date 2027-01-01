/* 26/12/2026 – Bộ gõ đang ghép từ (bàn phím Android để trạng thái này tới dấu cách, thu nhỏ cửa sổ thì kéo dài mãi): bảng và đoạn dài vẫn
   ngắt qua trang; trước đây mọi bảng thôi ngắt, chạy liền qua khe giữa hai trang. */
const { execFileSync } = require('node:child_process'); const { join } = require('node:path'); const { tmpdir } = require('node:os');
const W = require('./lib/wedit.cjs');
const PY = `import docx,sys
from docx.shared import Pt
d=docx.Document()
d.add_paragraph('Đoạn mở đầu')
t=d.add_table(rows=0,cols=3); t.style='Table Grid'
for i in range(70):
    c=t.add_row().cells; c[0].text='Hàng %d'%(i+1); c[1].text='Tư vấn thẩm định hồ sơ mời thầu và kết quả lựa chọn nhà thầu'; c[2].text='1.000.%03d'%i
for i in range(6): d.add_paragraph('Đoạn dài %d. '%(i+1)+'Nội dung nối tiếp nhau để đoạn vắt qua hai trang liền kề. '*28)
d.save(sys.argv[1])`;
const same = (expect, a, b, m) => { const x = a.split(','), y = b.split(','); expect.equal(x.length, y.length, m); const bad = x.map((v, i) => [i, +v, +y[i]]).filter(([, p, q]) => Math.abs(p - q) > 1); expect.equal(bad.length, 0, m + ' lệch: ' + JSON.stringify(bad.slice(0, 4))); };
module.exports = async ({ page, baseURL, expect, step }) => {
  const f = join(tmpdir(), 'po-ime.docx'); execFileSync('python3', ['-c', PY, f]);
  await W.openDocx(page, baseURL, f, /Đoạn dài 6/); await page.waitForTimeout(800);
  // Chromium: bộ gõ thật qua CDP; WebKit không có CDP → sửa nút chữ và phát đúng chuỗi sự kiện compositionstart/input/compositionend
  const cdp = page.context().browser().browserType().name() === 'chromium' && !process.env.IME_EVENTS ? await page.context().newCDPSession(page) : null;
  const byEvents = (text, done) => page.evaluate(([text, done]) => {
    const s = getSelection(), ed = s.anchorNode.parentElement.closest('.body-ed'); let c = window.__ime;
    if (!c) { ed.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true })); c = window.__ime = { len: 0 }; }
    const n = s.anchorNode, at = s.anchorOffset - c.len; n.replaceData(at, c.len, text); s.collapse(n, at + text.length); c.len = text.length;
    ed.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertCompositionText', data: text, isComposing: true }));
    if (done) { window.__ime = null; ed.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: text })); }
  }, [text, done]);
  const ime = (text) => cdp ? cdp.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length }) : byEvents(text, false);
  const commit = (text) => cdp ? cdp.send('Input.insertText', { text }) : byEvents(text, true);
  // hàng bảng, dòng chữ nào nằm đè lên khe giữa hai trang
  const st = () => page.evaluate(() => {
    const ed = document.querySelector('.doc-host:not([hidden]) .body-ed') ?? document.querySelector('.body-ed'), sh = [...ed.closest('.body-sec').querySelectorAll('.sheet')].map((e) => e.getBoundingClientRect());
    const over = []; const w = document.createTreeWalker(ed, 4);
    for (let n = w.nextNode(); n; n = w.nextNode()) { if (n.parentElement.closest('.pg-gap')) continue; const r = document.createRange(); r.selectNodeContents(n); for (const q of r.getClientRects()) if (q.height && !sh.some((s) => q.top >= s.top - 1 && q.bottom <= s.bottom + 1)) over.push(n.data.slice(0, 20)); }
    return { n: sh.length, gaps: ed.querySelectorAll('.pg-gap').length, over, tops: [...ed.querySelectorAll('tr:not(.pg-gap), p')].map((e) => Math.round((e.getBoundingClientRect().top - sh[0].top) * 2) / 2).join() };
  });
  const base = await st(); expect.ok(base.gaps >= 4 && base.n >= 4); expect.equal(base.over.length, 0);
  const put = async (sel, i, off) => { await page.evaluate(([sel, i, off]) => { const p = [...document.querySelectorAll('.body-ed ' + sel)].filter((x) => !x.closest('.pg-gap'))[i]; p.scrollIntoView({ block: 'center' }); const w = document.createTreeWalker(p, 4); let n = w.nextNode(); while (off > n.data.length && w.nextNode()) { off -= n.data.length; n = w.currentNode; } p.closest('[contenteditable=true]').focus({ preventScroll: true }); getSelection().collapse(n, Math.min(off, n.data.length)); }, [sel, i, off]); await page.waitForTimeout(150); };
  for (const [ten, sel, i, off] of [['ô bảng', 'tr:not(.pg-gap)', 30, 3], ['đoạn mở đầu', 'p', 0, 3]]) {
    step(ten + ': đang ghép từ, bảng và đoạn dài vẫn ngắt trang đúng chỗ cũ');
    await put(sel, i, off); await ime('t'); await page.waitForTimeout(250); await ime('th'); await page.waitForTimeout(500);
    const b = await st(); expect.equal(b.over.length, 0, 'chữ đè khe trang: ' + b.over.slice(0, 3)); same(expect, b.tops, base.tops, 'đang ghép'); expect.equal(b.gaps, base.gaps);
    await commit('thử'); await page.waitForTimeout(400); same(expect, (await st()).tops, base.tops, 'ghép xong');
    await page.keyboard.press('ControlOrMeta+z'); await page.waitForTimeout(400);
  }
  step('đoạn vắt qua hai trang: ghép từ không làm mất chữ, gõ xong chia trang như chia lại từ đầu');
  const k = await page.evaluate(() => [...document.querySelectorAll('.body-ed p')].findIndex((p) => p.querySelector('.pg-gap') && !p.closest('table'))); expect.ok(k > 0);
  await put('p', k, 40);
  for (const t of ['n', 'ng', 'nghi', 'nghiên']) { await ime(t); await page.waitForTimeout(180); }
  expect.equal((await st()).over.length, 0);
  await commit('nghiên cứu thêm nhiều nội dung mới cho đoạn này dài ra hơn một dòng so với trước đó, '); await page.waitForTimeout(600);
  const c = await st(); expect.equal(c.over.length, 0);
  expect.ok(await page.evaluate((k) => { const c = document.querySelectorAll('.body-ed p')[k].cloneNode(true); c.querySelectorAll('.pg-gap').forEach((x) => x.remove()); return c.textContent.split('nghiên cứu thêm').length === 2; }, k));
  await page.evaluate(() => { window.__pgFull = true; }); await put('p', 0, 2); await page.keyboard.type('x'); await page.waitForTimeout(600); same(expect, (await st()).tops, c.tops, 'chia lại từ đầu');
  await page.evaluate(() => { window.__pgFull = false; });
  step('bỏ dở lúc đang ghép (không có báo gõ xong) rồi rời cửa sổ: trạng thái ghép từ được gỡ');
  await page.evaluate(() => { document.dispatchEvent(new CompositionEvent('compositionstart')); window.dispatchEvent(new Event('blur')); }); await page.waitForTimeout(400);
  expect.equal((await st()).over.length, 0);
};
