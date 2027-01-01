/* Sổ kịch bản vận hành thử của người dùng (31/12/2026), ca P0 hiệu năng Writer trên tài liệu 300 trang tự dựng (tests/fixtures/make_kb_big.py):
   KB-090 chọn tất cả đổi Arial 13; KB-092 chèn ảnh ở trang 290 rồi sửa đề mục đầu; KB-267 đo đậm, hướng giấy, chủ đề; KB-287 Mac ⌘A đổi phông; KB-292 Mac đổi cỡ rồi thụt lề. */
const kb = require('./lib/kb.cjs'), kw = require('./lib/kbw.cjs'), { join } = require('node:path');
const mk = (t) => { const f = `/tmp/kb/out/kbig-${process.pid}-${Math.random().toString(36).slice(2, 7)}.docx`; t.sh('python3', ['-I', join(__dirname, '../fixtures/make_kb_big.py'), f]); return f; };
const mac = (t) => t.page.addInitScript(() => Object.defineProperty(navigator, 'platform', { get: () => 'MacIntel' }));
const open = async (t, w) => { await t.open(mk(t), '.body-ed table'); await t.page.waitForFunction((H) => document.querySelectorAll(H + ' .body-sec .sheet').length >= 290, t.H, { timeout: 90000 }).catch(() => {}); await w.settle(800); t.note(`${await w.pages()} trang`); };
const home = (t) => t.page.locator(t.H + ' nav.tabs button').filter({ hasText: /^Trang đầu$/ }).first().click();
/** chờ tài liệu thôi bận: dàn trang xong (không còn thay đổi DOM trong 300 ms) */
const idle = (t) => t.page.evaluate((H) => new Promise((ok) => { const e = document.querySelector(H + ' .writer-scroll'); let tm = setTimeout(done, 300); const mo = new MutationObserver(() => { clearTimeout(tm); tm = setTimeout(done, 300); }); mo.observe(e, { subtree: true, childList: true, attributes: true, characterData: true }); function done() { mo.disconnect(); ok(); } }), t.H);
const timed = async (t, fn) => { const t0 = Date.now(); await fn(); await idle(t); return Date.now() - t0 - 300; };
const font = async (t, f) => { await home(t); await t.page.locator(`${t.H} .ribbon select[aria-label="Phông chữ"]`).first().selectOption(f); };
const size = async (t, z) => { await home(t); const i = t.page.locator(`${t.H} .ribbon input[aria-label="Cỡ chữ (gõ số)"]`).first(); await i.click(); await i.fill(String(z)); await i.press('Enter'); };
const css = (t, s) => t.page.evaluate(([E, s]) => { const tw = document.createTreeWalker(document.querySelector(E), 4); for (let n; (n = tw.nextNode());) if (n.data.includes(s)) { const c = getComputedStyle(n.parentElement); return { f: c.fontFamily.split(',')[0].replace(/"/g, '').trim(), z: +(parseFloat(c.fontSize) * 0.75).toFixed(1), ml: parseFloat(getComputedStyle(n.parentElement.closest('p,h1,h2,h3,li') ?? n.parentElement).marginLeft) || 0, b: +c.fontWeight >= 600 }; } return null; }, [t.H + ' .body-ed', s]);
module.exports = kb({
  KB090: async (t) => {
    const w = kw(t); await open(t, w); await w.key('Control+a'); const a = await timed(t, () => font(t, 'Arial')), b = await timed(t, () => size(t, 13)); t.note(`đổi Arial: ${a} ms; cỡ 13: ${b} ms`);
    const l = await css(t, 'Đoạn cuối tài liệu dài'), c = await css(t, 'Ô đầu bảng cuối'), m = await css(t, 'Đoạn hai của trang 150'); t.ok([l, c, m].every((x) => x?.f === 'Arial' && x.z === 13), 'đoạn cuối, ô đầu bảng cuối, giữa tài liệu đều Arial 13', [l, c, m]);
    t.ok(a < 5000 && b < 5000, 'mỗi lệnh xong dưới 5 giây', [a, b]);
  },
  KB092: async (t) => {
    const { page } = t, w = kw(t); await open(t, w); await w.sel('Sau bảng trang 290.', 'end'); await w.key('Enter');
    await t.tab('Chèn'); const [fc] = await Promise.all([page.waitForEvent('filechooser'), page.locator(`${t.H} .ribbon button`).filter({ hasText: /^Ảnh$/ }).first().click()]); await fc.setFiles(join(__dirname, '../fixtures/dot.png')); await w.settle(900);
    await w.sel('Trang 001', 'end'); await w.type(' sửa'); await w.settle(800);
    const r = await page.evaluate((E) => { const e = document.querySelector(E); return { img: e.querySelectorAll('img').length, last: e.textContent.includes('Đoạn cuối tài liệu dài.'), h: e.textContent.includes('Trang 001 sửa'), near: (() => { const i = e.querySelector('img'); const p = i?.closest('p'); return p?.previousElementSibling?.textContent ?? ''; })() }; }, t.H + ' .body-ed');
    t.ok(r.img === 1, 'đúng một ảnh', r); t.ok(/Sau bảng trang 290/.test(r.near), 'ảnh nằm sau bảng trang 290', r.near); t.ok(r.h && r.last, 'sửa được đề mục đầu, không mất đoạn cuối', r);
  },
  KB267: async (t) => {
    const { page } = t, w = kw(t); await open(t, w); await w.sel('Đoạn một của trang 100'); const b = await timed(t, () => w.key('Control+b')); t.ok((await css(t, 'Đoạn một của trang 100'))?.b, 'đậm áp xong', b);
    await t.tab('Bố cục'); await page.locator(`${t.H} .ribbon button`).filter({ hasText: /^Hướng$/ }).first().click(); const o = await timed(t, () => page.locator('.pop-menu button', { hasText: 'Ngang' }).first().click());
    const land = await page.evaluate((H) => { const s = document.querySelector(H + ' .body-sec .sheet').getBoundingClientRect(); return s.width > s.height; }, t.H); t.ok(land, 'đổi hướng ngang xong', o);
    await t.tab('Thiết kế'); await page.locator(`${t.H} .ribbon button`).filter({ hasText: /^Chủ đề$/ }).first().click(); await page.waitForTimeout(200); const th = await timed(t, () => page.locator('.pop-menu button').nth(2).click());
    t.note(`đậm: ${b} ms; hướng giấy: ${o} ms; chủ đề: ${th} ms`); t.ok(b < 2000 && o < 8000 && th < 8000, 'mỗi lệnh hoàn thành, không treo', [b, o, th]);
    await w.sel('Đoạn cuối tài liệu dài.', 'end'); await w.type('!'); await w.settle(300); t.ok((await w.text()).includes('tài liệu dài.!'), 'vẫn gõ tiếp được');
  },
  KB287: async (t) => {
    const w = kw(t); await mac(t); await open(t, w); await w.sel('Đoạn một của trang 001', 'start'); await w.key('Meta+a'); const a = await timed(t, () => font(t, 'Arial')); t.note(`⌘A rồi đổi phông: ${a} ms`);
    const l = await css(t, 'Đoạn hai của trang 300'), c = await css(t, 'Bảng cuối hàng 4'); t.ok(l?.f === 'Arial' && c?.f === 'Arial', 'thân trang cuối và bảng cuối đúng phông', [l, c]); t.ok(a < 5000, 'không treo', a);
  },
  KB292: async (t) => {
    const { page } = t, w = kw(t); await mac(t); await open(t, w); await w.key('Meta+a'); const a = await timed(t, () => size(t, 14));
    await home(t); const ml0 = (await css(t, 'Đoạn hai của trang 299')).ml; const b = await timed(t, () => page.locator(`${t.H} .ribbon [aria-label="Tăng thụt lề"], ${t.H} .ribbon button[title^="Tăng thụt lề"]`).first().click());
    const f = await css(t, 'Đoạn một của trang 002'), l = await css(t, 'Đoạn hai của trang 299'), c = await css(t, 'Bảng trang 300 ô 3.3'); t.note(`đổi cỡ: ${a} ms; thụt lề: ${b} ms`);
    t.ok([f, l, c].every((x) => x?.z === 14), 'cỡ 14 áp hết vùng chọn (đầu, cuối, trong bảng)', [f, l, c]); t.ok(l.ml > ml0 + 20, 'thụt lề áp tới trang cuối', [ml0, l.ml]); t.ok(a < 5000 && b < 5000, 'mỗi lệnh dưới 5 giây', [a, b]);
  },
});
