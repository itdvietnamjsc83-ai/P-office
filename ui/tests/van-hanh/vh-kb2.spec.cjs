/* Sổ kịch bản vận hành thử của người dùng (31/12/2026), ca P0 Writer về hình, con trỏ, chọn bảng (KB-005…012, 017, 018, 044, 045, 392, 394–396).
   Tài liệu tự dựng theo đúng ngữ cảnh ca (tests/fixtures/make_kb_writer.py); máy Mac giả bằng navigator.platform. */
const kb = require('./lib/kb.cjs'), kw = require('./lib/kbw.cjs'), { join } = require('node:path');
const mk = (t) => { const f = `/tmp/kb/out/kbw-${process.pid}-${Math.random().toString(36).slice(2, 7)}.docx`; t.sh('python3', ['-I', join(__dirname, '../fixtures/make_kb_writer.py'), f]); return f; };
const mac = (t) => t.page.addInitScript(() => Object.defineProperty(navigator, 'platform', { get: () => 'MacIntel' }));
const open = async (t, w) => { await t.open(mk(t), '.body-ed table'); await w.settle(900); };
/** hộp màn hình của hình có chữ s, và của khung chọn */
const shp = (t, s) => t.page.evaluate(([H, s]) => { const l = [...document.querySelectorAll(H + ' .body-ed .wsh')], e = l.find((x) => x.textContent.replace(/[\u200b\s]+/g, '') === s.replace(/\s/g, '')) ?? l.find((x) => x.textContent.includes(s)); if (!e) return null; e.scrollIntoView({ block: 'center' }); const b = e.getBoundingClientRect(); return { x: b.x, y: b.y, w: b.width, h: b.height, r: getComputedStyle(e).transform }; }, [t.H, s]);
const shpNow = (t, s) => t.page.evaluate(([H, s]) => { const l = [...document.querySelectorAll(H + ' .body-ed .wsh')], e = l.find((x) => x.textContent.replace(/[\u200b\s]+/g, '') === s.replace(/\s/g, '')) ?? l.find((x) => x.textContent.includes(s)); if (!e) return null; const b = e.getBoundingClientRect(); return { x: b.x, y: b.y, w: b.width, h: b.height }; }, [t.H, s]);
const box = (t) => t.page.evaluate(() => { const b = document.querySelector('.obj-layer .obj-box'); if (!b) return null; const q = b.getBoundingClientRect(), h = b.querySelector('.obj-h.br')?.getBoundingClientRect(); return { x: q.x, y: q.y, w: q.width, h: q.height, br: h && [h.x + h.width / 2, h.y + h.height / 2] }; });
const near = (a, b, d = 2.5) => !!a && !!b && Math.abs(a.x - b.x) + Math.abs(a.y - b.y) + Math.abs(a.w - b.w) + Math.abs(a.h - b.h) <= d * 4;
/** bấm vào hình (lần một: chọn cả hình) tại điểm lệch (fx, fy) trong hộp */
const pick = async (t, s, fx = 0.5, fy = 0.12) => { const b = await shp(t, s); await t.page.waitForTimeout(150); const c = await shpNow(t, s); await t.page.mouse.click(c.x + c.w * fx, c.y + c.h * fy); await t.page.waitForTimeout(200); };
/** bấm đúng viền hình (trong mép 2 px) */
const edge = async (t, s) => { await shp(t, s); await t.page.waitForTimeout(150); const c = await shpNow(t, s); await t.page.mouse.click(c.x + c.w / 2, c.y + 1.5); await t.page.waitForTimeout(200); };
const st = (t) => t.page.evaluate((H) => { const on = (l) => { const b = [...document.querySelectorAll(H + ' .ribbon [aria-label="' + l + '"]')].find((x) => x.offsetParent); return !!b && (b.classList.contains('active') || b.getAttribute('aria-pressed') === 'true'); };
  const v = (l) => { const e = [...document.querySelectorAll(H + ' .ribbon [aria-label="' + l + '"], ' + H + ' .ribbon [title^="' + l + '"]')].find((x) => x.offsetParent); return e ? String(e.value ?? e.querySelector('input,select')?.value ?? '').trim() : '?'; };
  return [[['Căn trái', 'trái'], ['Căn giữa', 'giữa'], ['Căn phải', 'phải'], ['Căn đều hai bên', 'đều']].filter(([l]) => on(l)).map((x) => x[1]).join('+'), ['Đậm', 'Nghiêng', 'Gạch chân'].filter(on).map((x) => x[0]).join(''), v('Phông chữ'), v('Cỡ chữ')].join(' | '); }, t.H);
const home = (t) => t.page.locator(t.H + ' nav.tabs button').filter({ hasText: /^Trang đầu$/ }).first().click();
const texts = (t) => t.page.evaluate((H) => [...document.querySelectorAll(H + ' .body-ed .wsh')].map((e) => e.textContent.replace(/[\u200b\s]+/g, '')).join(','), t.H);
module.exports = kb({
  KB007: async (t) => {
    const { page } = t, w = kw(t); await open(t, w);
    const a0 = await shp(t, 'Hình A'); await pick(t, 'Hình B'); const b0 = await shpNow(t, 'Hình B'); t.ok(near(await box(t), b0), 'chọn B: khung trùng B', [await box(t), b0]);
    const css = () => page.evaluate((H) => { const e = [...document.querySelectorAll(H + ' .body-ed .wsh')].find((x) => x.textContent.includes('Hình B')); return [e.getAttribute('style'), e.parentElement.tagName, e.offsetParent?.className, Object.entries(e.dataset).map((x) => x.join('=')).join(' ')].join(' ¦ '); }, t.H); t.note(await css());
    await w.key('Control+r'); await page.waitForTimeout(30); t.note(await css()); const b1 = await shpNow(t, 'Hình B'), k1 = await box(t); t.ok(b1.x > b0.x + 20 && near(k1, b1), 'căn phải: B sang phải, khung đi cùng ngay lúc đó', [b0, b1, k1]);
    await w.settle(300); const b2 = await shpNow(t, 'Hình B'), k2 = await box(t); t.ok(near(k2, b2), 'sau khi dàn trang: khung vẫn trùng B', [b2, k2]);
    const mm5 = 5 * 96 / 25.4 * (b2.w / (await page.evaluate((H) => [...document.querySelectorAll(H + ' .body-ed .wsh')].find((x) => x.textContent.includes('Hình B')).offsetWidth || 1, t.H)));
    await page.mouse.move(k2.br[0], k2.br[1]); await page.mouse.down(); await page.mouse.move(k2.br[0] + mm5 / 2, k2.br[1] + mm5 / 2, { steps: 3 }); await page.mouse.move(k2.br[0] + mm5, k2.br[1] + mm5, { steps: 3 });
    const live = await shpNow(t, 'Hình B'), kl = await box(t); await page.mouse.up(); await w.settle(400); const b3 = await shpNow(t, 'Hình B'), k3 = await box(t), a3 = await shpNow(t, 'Hình A');
    t.ok(near(kl, live, 4), 'đang kéo tay nắm: khung đi cùng B', [kl, live]); t.ok(near(k3, b3) && b3.w * b3.h > b2.w * b2.h * 1.05, 'thả ra: B to hơn, khung trùng B', [b2, b3, k3]);
    t.ok(Math.abs(a3.w - a0.w) < 1 && Math.abs(a3.h - a0.h) < 1, 'A giữ nguyên cỡ', [a0, a3]);
  },
  KB394: async (t) => {
    const { page } = t, w = kw(t); await open(t, w); await pick(t, 'Hình A');
    for (const [k, n] of [['Control+l', 'trái'], ['Control+e', 'giữa'], ['Control+r', 'phải']]) { await w.key(k); await page.waitForTimeout(20); const a = await shpNow(t, 'Hình A'), b = await box(t); t.ok(near(a, b), `căn ${n}: khung theo hình ngay`, [a, b]); await w.settle(250); const a2 = await shpNow(t, 'Hình A'), b2 = await box(t); t.ok(near(a2, b2), `căn ${n}: dàn trang xong khung vẫn trùng`, [a2, b2]); }
    const b = await box(t); t.ok(!!b?.br, 'giữ được ngay tay nắm', b);
  },
  KB008: async (t) => {
    const { page } = t, w = kw(t); await open(t, w); await page.evaluate(() => document.querySelector('.writer-scroll')?.scrollBy(0, 0)); await t.tab('Xem').catch(() => {});
    await pick(t, 'Hình trong ô'); const c0 = await shpNow(t, 'Hình C'); await page.evaluate(() => { const s = document.querySelector('.doc-host:not([hidden]) .writer-scroll'); s.scrollTop += s.clientHeight / 2; }); await page.waitForTimeout(250);
    await home(t); await w.key('Control+e'); await w.settle(350); const a = await shpNow(t, 'Hình trong ô'), b = await box(t); t.ok(near(a, b), 'cuộn nửa trang rồi căn giữa: khung trùng hình', [a, b]);
    await w.key('Control+l'); await w.settle(250); await w.key('Control+z'); await w.settle(350); const a2 = await shpNow(t, 'Hình trong ô'), b2 = await box(t), c2 = await shpNow(t, 'Hình C');
    t.ok(near(a2, b2) && Math.abs(a2.x - a.x) < 2, 'căn trái rồi hoàn tác: hình, khung về giữa', [a, a2, b2]); t.ok(page.locator('.obj-layer .obj-box').count().then((n) => n) !== 0 && Math.abs(c2.x - c0.x) < 1, 'hình C không đổi, không có khung trên C', [c0, c2]);
    t.ok((await page.locator('.obj-layer .obj-box').count()) === 1, 'chỉ một khung chọn', await page.locator('.obj-layer .obj-box').count());
  },
  KB011: async (t) => {
    const { page } = t, w = kw(t); await mac(t); await open(t, w); const n0 = await texts(t);
    await pick(t, 'ABCD'); const c = await shpNow(t, 'ABCD'); const tx = await page.evaluate(([H]) => { const e = [...document.querySelectorAll(H + ' .body-ed .wsh')].find((x) => x.textContent.includes('ABCD')), tn = document.createTreeWalker(e, 4); let n; while ((n = tn.nextNode())) if (n.data.includes('ABCD')) { const r = document.createRange(); r.setStart(n, n.data.indexOf('C') + 1); r.setEnd(n, n.data.indexOf('C') + 1); const b = r.getBoundingClientRect(); return [b.x, b.y + b.height / 2]; } return null; }, [t.H]);
    await page.mouse.click(tx[0], tx[1]); await page.waitForTimeout(200); await w.key('Backspace'); await w.key('Escape'); await w.settle(300);
    t.ok((await texts(t)).includes('ABD') && !(await texts(t)).includes('ABCD'), 'lần đầu (con trỏ sau C, phím delete của Mac): còn ABD', await texts(t));
    await edge(t, 'ABD'); await w.key('Backspace'); await w.settle(300); const n2 = await texts(t); t.ok(!n2.includes('ABD') && n2.includes('EFGH'), 'chọn viền H1 rồi xóa: mất H1, H2 còn', n2);
    await w.key('Meta+z'); await w.settle(400); const n3 = await texts(t); t.ok(n3.includes('ABD') && n3.includes('EFGH'), 'Hoàn tác một lần: H1 về với ABD, H2 nguyên', n3); void n0; void c;
  },
  KB012: async (t) => {
    const { page } = t, w = kw(t); await mac(t); await open(t, w);
    const A = await shp(t, 'Dưới A'); await page.waitForTimeout(150); const A2 = await shpNow(t, 'Dưới A'); await page.mouse.click(A2.x + 8, A2.y + 8); await page.waitForTimeout(200);
    const k = await box(t); t.ok(near(k, A2), 'bấm phần A lộ ra: chọn A', [k, A2]); await w.key('Backspace'); await w.settle(300); let n = await texts(t);
    t.ok(!n.includes('DướiA') && n.includes('TrênB'), 'xóa: chỉ B còn', n); await w.key('Meta+z'); await w.settle(400);
    const B = await shpNow(t, 'Trên B'); await page.mouse.click(B.x + B.w - 8, B.y + B.h - 8); await page.waitForTimeout(200); await w.key('Backspace'); await w.settle(300); n = await texts(t);
    t.ok(n.includes('DướiA') && !n.includes('TrênB'), 'bấm viền B rồi xóa: chỉ A còn, đủ chữ', n); t.ok((await w.text()).includes('Mốc hình chồng.'), 'không xóa đoạn neo');
  },
  KB045: async (t) => {
    const { page } = t, w = kw(t); await mac(t); await open(t, w);
    await pick(t, 'ABC'); const p = await page.evaluate(([H]) => { const e = [...document.querySelectorAll(H + ' .body-ed .wsh')].find((x) => x.textContent.replace(/\s/g, '') === 'ABC'), tn = document.createTreeWalker(e, 4); let n; while ((n = tn.nextNode())) if (n.data.includes('ABC')) { const r = document.createRange(); r.setStart(n, n.data.indexOf('A') + 1); r.collapse(true); const b = r.getBoundingClientRect(); return [b.x, b.y + b.height / 2]; } return null; }, [t.H]);
    await page.mouse.click(p[0], p[1]); await page.waitForTimeout(200); await w.key('Backspace'); await w.key('Escape'); await w.settle(300); let n = await texts(t); t.ok(n.includes(',BC,') || n.endsWith(',BC') || /(^|,)BC(,|$)/.test(n), 'bấm giữa A và B, phím xóa lùi: hình còn BC', n);
    await edge(t, 'BC');  await w.key('Backspace'); await w.settle(300); n = await texts(t); t.ok(!/(^|,)BC(,|$)/.test(n) && n.includes('XYZ'), 'chọn viền rồi xóa hình: chỉ còn XYZ', n);
    await w.key('Meta+z'); await w.settle(350); n = await texts(t); t.ok(/(^|,)BC(,|$)/.test(n), 'Hoàn tác lần 1: hình BC', n); await w.key('Meta+z'); await w.settle(350); n = await texts(t); t.ok(n.includes('ABC'), 'Hoàn tác lần 2: ABC', n);
  },
  KB396: async (t) => {
    const { page } = t, w = kw(t); await mac(t); await open(t, w); await pick(t, 'EFGH'); await w.key('Backspace'); await w.settle(300); let n = await texts(t);
    t.ok(!n.includes('EFGH'), 'Mac: bấm viền một lần rồi phím delete: xóa cả hình cùng chữ', n); await w.key('Meta+z'); await w.settle(350); n = await texts(t); t.ok(n.includes('EFGH'), 'Hoàn tác phục hồi cả hình và chữ', n);
  },
  KB395: async (t) => {
    const { page } = t, w = kw(t); await open(t, w); await home(t); await pick(t, 'Hình A'); await home(t); const s1 = await st(t);
    const c = await shpNow(t, 'Hình A'); await page.mouse.click(c.x + c.w / 2, c.y + c.h / 2); await page.waitForTimeout(250); await w.key('Control+r'); await w.settle(200); await w.key('Escape'); await w.settle(200);
    await edge(t, 'Hình A'); await home(t); const s2 = await st(t); await page.mouse.click(c.x + c.w / 2, c.y + c.h / 2); await page.waitForTimeout(250); await home(t); const s3 = await st(t);
    t.note([s1, s2, s3].join(' ¦ '));  t.ok(s2.startsWith('trái') || s2.split(' | ')[0] !== 'phải', 'bấm viền: nút theo khung hình (căn của hình), không theo chữ trong hình', s2); t.ok(s3.startsWith('phải'), 'bấm vào chữ đã căn phải: nút theo đoạn chữ', s3);
  },
});
