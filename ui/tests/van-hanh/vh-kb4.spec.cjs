/* Sổ kịch bản vận hành thử của người dùng (31/12/2026), ca P0 Writer trên tệp mẫu Dai.docx (300 trang "Đối chiếu trang NNN"):
   KB-041 con trỏ, gõ, xóa ở trang 299; KB-225 gõ liên tiếp ở trang 250; KB-263 mở In ba lần; KB-264 tìm rồi bấm vào kết quả; KB-276 thu nhỏ 30 % rồi cuộn hết. */
const kb = require('./lib/kb.cjs'), kw = require('./lib/kbw.cjs'), mau = require('./lib/kbm.cjs');
const mac = (t) => t.page.addInitScript(() => Object.defineProperty(navigator, 'platform', { get: () => 'MacIntel' }));
const open = async (t, w) => { const t0 = Date.now(); await t.open(mau('dai'), '.body-ed p'); await t.page.waitForFunction((H) => document.querySelectorAll(H + ' .body-sec .sheet').length >= 300, t.H, { timeout: 60000 }).catch(() => {}); await w.settle(600); return Date.now() - t0; };
const caret = (t) => t.page.evaluate(() => {
  const bars = [...document.querySelectorAll('.po-caret')].filter((b) => b.style.display !== 'none' && b.offsetParent), s = getSelection(); if (!s.rangeCount) return { n: bars.length };
  const r = s.getRangeAt(0).cloneRange(); let q = r.getClientRects()[0]; if (!q) { const m = document.createElement('span'); m.textContent = '\u200b'; r.insertNode(m); q = m.getBoundingClientRect(); m.remove(); }
  const b = bars[0]?.getBoundingClientRect(), c = bars[0] ? getComputedStyle(bars[0]).backgroundColor.match(/[\d.]+/g).map(Number) : [255, 255, 255];
  return { n: bars.length, dx: b ? Math.round(Math.abs(b.left + b.width / 2 - q.left)) : 99, dy: b ? Math.round(Math.abs(b.top - q.top)) : 99, w: b ? +(b.width / (b.height / q.height || 1)).toFixed(1) : 0, lum: +((0.299 * c[0] + 0.587 * c[1] + 0.114 * c[2]) / 255).toFixed(2) };
});
const has = (t, s) => t.page.evaluate(([E, s]) => document.querySelector(E).textContent.includes(s), [t.H + ' .body-ed', s]);
const codes = (t) => t.page.evaluate((E) => new Set(document.querySelector(E).textContent.match(/trang \d{3}/g)).size, t.H + ' .body-ed');
/** thời gian từ lúc nhấn phím tới khi chữ hiện trong tài liệu */
const timed = async (t, fn, cond) => { const t0 = Date.now(); await fn(); await t.page.waitForFunction(cond[0], cond[1], { timeout: 10000, polling: 16 }); return Date.now() - t0; };
const zoom = (t, v) => t.page.evaluate(([H, v]) => { const i = document.querySelector(H + ' input[aria-label="Thu phóng"]') ?? document.querySelector('input[aria-label="Thu phóng"]'); const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set; set.call(i, String(v)); i.dispatchEvent(new Event('input', { bubbles: true })); i.dispatchEvent(new Event('change', { bubbles: true })); }, [t.H, v]);
const inDoc = (E, s) => document.querySelector(E).textContent.includes(s);
module.exports = kb({
  KB041: async (t) => {
    const { page } = t, w = kw(t); await mac(t); const ms = await open(t, w); t.note(`mở 300 trang: ${ms} ms, ${await w.pages()} trang`);
    await w.sel('Đối chiếu trang 299', 'end'); await page.waitForTimeout(400); const c = await caret(t); await t.shot('kb041-caret');
    t.ok(c.n === 1 && c.dx <= 2 && c.dy <= 3 && c.lum < 0.35 && c.w >= 1.8 && c.w <= 2.6, 'sau mã 299: một nét đen dày 2 điểm ảnh tại chỗ chèn', c);
    const E = t.H + ' .body-ed', g = await timed(t, () => page.keyboard.type('X'), [([E]) => document.querySelector(E).textContent.includes('trang 299X'), [E]]);
    const d = await timed(t, () => page.keyboard.press('Backspace'), [([E]) => !document.querySelector(E).textContent.includes('trang 299X'), [E]]); await w.settle(300);
    t.note(`gõ X: ${g} ms; xóa: ${d} ms`); t.ok(g < 1000 && d < 1000, 'gõ và xóa mỗi lệnh dưới 1 giây', [g, d]);
    t.ok(await has(t, 'Đối chiếu trang 300') && (await codes(t)) === 300, 'tìm thấy mã 300, đủ 300 mã', await codes(t));
  },
  KB225: async (t) => {
    const { page } = t, w = kw(t); await open(t, w); await w.sel('Đối chiếu trang 250', 'end'); await page.waitForTimeout(300);
    const s = 'abcdefghij0123456789', E = t.H + ' .body-ed', lat = [];
    for (const ch of s) { const t0 = Date.now(); await page.keyboard.type(ch); await page.waitForFunction(([E, n]) => (document.querySelector(E).textContent.match(/trang 250([a-j0-9]*)/)?.[1].length ?? 0) >= n, [E, lat.length + 1], { polling: 8, timeout: 5000 }); lat.push(Date.now() - t0); }
    await w.settle(400); const got = await page.evaluate((E) => document.querySelector(E).textContent.match(/trang 250([a-j0-9]*)/)?.[1], E);
    lat.sort((a, b) => a - b); t.note(`độ trễ mỗi phím: trung vị ${lat[10]} ms, lớn nhất ${lat[19]} ms`);
    t.ok(got === s, 'đủ 20 ký tự đúng thứ tự', got); t.ok(lat[10] < 100, 'độ trễ gõ trung vị dưới 100 ms', lat);
  },
  KB263: async (t) => {
    const { page } = t, w = kw(t); await open(t, w); await w.sel('Đối chiếu trang 300', 'end'); await page.waitForTimeout(200);
    for (let i = 1; i <= 3; i++) {
      const t0 = Date.now(); await w.key('Control+p'); await page.waitForSelector('.print-view, .bs-print, .backstage, .dlg', { timeout: 15000 }); const ms = Date.now() - t0; await page.waitForTimeout(400); await t.shot('kb263-' + i);
      await page.keyboard.press('Escape'); await page.waitForTimeout(500); if (await page.locator('.print-view:visible, .backstage:visible').count()) { await page.keyboard.press('Escape'); await page.waitForTimeout(400); }
      t.ok((await page.locator('.print-view:visible, .backstage:visible, .dlg:visible').count()) === 0, `lần ${i}: mở In (${ms} ms) rồi hủy, thoát được`);
      await w.sel('Đối chiếu trang 300' + '123'.slice(0, i - 1), 'end'); await page.keyboard.type(String(i)); await w.settle(200); t.ok(await has(t, 'trang 300' + '123'.slice(0, i)), `lần ${i}: sửa tiếp được`);
    }
  },
  KB264: async (t) => {
    const { page } = t, w = kw(t); await open(t, w); await w.key('Control+f'); await page.waitForTimeout(300);
    const inp = page.locator(`${t.H} input[aria-label="Tìm trong tài liệu"]`).first(); await inp.fill('trang 020'); await inp.press('Enter'); await w.settle(600);
    const hit = await page.evaluate((E) => { const p = [...document.querySelectorAll(E + ' p')].find((x) => x.textContent.includes('trang 020')); const b = p.getBoundingClientRect(); return { y: b.top, vis: b.top > 0 && b.bottom < innerHeight }; }, t.H + ' .body-ed'); t.ok(hit.vis, 'tìm xong: đoạn trang 020 hiện trên màn hình', hit);
    const pt = await page.evaluate((E) => { const p = [...document.querySelectorAll(E + ' p')].find((x) => x.textContent.includes('trang 020')); const n = [...p.childNodes].flatMap((x) => (x.nodeType === 3 ? [x] : [...x.childNodes].filter((y) => y.nodeType === 3))).find((x) => x.data.includes('trang 020')); const r = document.createRange(), i = n.data.indexOf('trang 020') + 6; r.setStart(n, i); r.setEnd(n, i + 1); const q = r.getBoundingClientRect(); return [q.left + q.width / 2, q.top + q.height / 2]; }, t.H + ' .body-ed');
    const sc0 = await page.evaluate((H) => document.querySelector(H + ' .writer-scroll').scrollTop, t.H); await page.mouse.click(pt[0], pt[1]); await page.waitForTimeout(600);
    const r = await page.evaluate((H) => { const s = getSelection(); return { at: s.focusNode?.textContent?.includes('trang 020') ?? false, col: s.isCollapsed, sc: document.querySelector(H + ' .writer-scroll').scrollTop }; }, t.H);
    t.ok(r.at && r.col, 'bấm giữa kết quả: con trỏ đặt tại kết quả', r); t.ok(Math.abs(r.sc - sc0) < 30, 'không quay về đầu, không nhảy trang', [sc0, r.sc]);
    await page.keyboard.type('Z'); await w.settle(200); t.ok(await has(t, 'trang 0Z20') || await has(t, 'trang 02Z0') || await has(t, 'trang 0Z2'), 'gõ được ngay tại đó');
  },
  KB276: async (t) => {
    const { page } = t, w = kw(t); await mac(t); await open(t, w); const t0 = Date.now(); await zoom(t, 30); await w.settle(800); const zt = Date.now() - t0;
    const look = () => page.evaluate((H) => { const sc = document.querySelector(H + ' .writer-scroll'), v = sc.getBoundingClientRect(); return [...document.querySelectorAll(H + ' .body-sec .sheet')].map((s, i) => ({ i, b: s.getBoundingClientRect(), s })).filter((x) => x.b.bottom > v.top && x.b.top < v.bottom).map((x) => { const p = [...document.querySelectorAll(H + ' .body-ed p')].find((q) => { const r = q.getBoundingClientRect(); return r.height > 0 && r.top >= x.b.top && r.bottom <= x.b.bottom && r.left >= x.b.left && r.right <= x.b.right; }); return [x.i + 1, p?.textContent.match(/trang (\d{3})/)?.[1] ?? '']; }); }, t.H);
    const seen = new Map(); let bad = [], k = 0; const tStart = Date.now();
    while (k++ < 200) { for (const [i, n] of await look()) { if (!n) bad.push(i); else seen.set(i, +n); } const end = await page.evaluate((H) => { const s = document.querySelector(H + ' .writer-scroll'); const e = s.scrollTop + s.clientHeight >= s.scrollHeight - 2; s.scrollTop += s.clientHeight * 0.9; return e; }, t.H); await page.waitForTimeout(60); if (end) break; }
    const order = [...seen.entries()].sort((a, b) => a[0] - b[0]), wrong = order.filter(([i, n]) => i !== n).slice(0, 5); bad = [...new Set(bad)].filter((i) => !seen.has(i));
    t.note(`thu 30 %: ${zt} ms; cuộn hết: ${Date.now() - tStart} ms, thấy ${seen.size} trang`); t.ok(zt < 5000, 'thu tới 30 % không treo', zt);
    t.ok(seen.size === 300 && !wrong.length, 'đủ 300 trang, đúng thứ tự', { n: seen.size, wrong }); t.ok(!bad.length, 'không trang trống giả', bad.slice(0, 10)); await zoom(t, 100);
  },
});
