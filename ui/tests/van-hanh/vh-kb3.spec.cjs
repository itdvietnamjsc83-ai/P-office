/* Sổ kịch bản vận hành thử của người dùng (31/12/2026), ca P0 Writer về con trỏ gõ chữ, chọn hỗn hợp, chọn bảng (KB-005, 006, 009, 010, 017, 018, 044, 392).
   Tài liệu tự dựng theo đúng ngữ cảnh ca (tests/fixtures/make_kb_writer.py); máy Mac giả bằng navigator.platform. */
const kb = require('./lib/kb.cjs'), kw = require('./lib/kbw.cjs'), { join } = require('node:path');
const mk = (t) => { const f = `/tmp/kb/out/kbw-${process.pid}-${Math.random().toString(36).slice(2, 7)}.docx`; t.sh('python3', ['-I', join(__dirname, '../fixtures/make_kb_writer.py'), f]); return f; };
const mac = (t) => t.page.addInitScript(() => Object.defineProperty(navigator, 'platform', { get: () => 'MacIntel' }));
const open = async (t, w) => { await t.open(mk(t), '.body-ed table'); await w.settle(900); };
const home = (t) => t.page.locator(t.H + ' nav.tabs button').filter({ hasText: /^Trang đầu$/ }).first().click();
/** con trỏ tự vẽ: số nét đang hiện, độ lệch so với điểm chèn thật, bề rộng, độ sáng màu nét, màu con trỏ gốc */
const caret = (t) => t.page.evaluate(() => {
  const bars = [...document.querySelectorAll('.po-caret')].filter((b) => b.style.display !== 'none' && b.offsetParent), s = getSelection(); if (!s.rangeCount) return { n: bars.length };
  const r = s.getRangeAt(0).cloneRange(); let q = r.getClientRects()[0]; if (!q) { const m = document.createElement('span'); m.textContent = '\u200b'; r.insertNode(m); q = m.getBoundingClientRect(); m.remove(); }
  const b = bars[0]?.getBoundingClientRect(), c = bars[0] ? getComputedStyle(bars[0]).backgroundColor.match(/[\d.]+/g).map(Number) : [255, 255, 255];
  const ed = (s.focusNode.nodeType === 1 ? s.focusNode : s.focusNode.parentElement).closest('[contenteditable="true"]');
  return { n: bars.length, dx: b ? Math.round(Math.abs(b.left + b.width / 2 - q.left)) : 99, dy: b ? Math.round(Math.abs(b.top - q.top)) : 99, w: b ? +(b.width / (b.height / q.height || 1)).toFixed(1) : 0, lum: +((0.299 * c[0] + 0.587 * c[1] + 0.114 * c[2]) / 255).toFixed(2), native: ed ? getComputedStyle(ed).caretColor : '' };
});
const caretOk = (c) => c.n === 1 && c.dx <= 2 && c.dy <= 3 && c.lum < 0.35 && /rgba\(0, 0, 0, 0\)|transparent/.test(c.native);
/** điểm màn hình ở giữa chữ thứ i của chuỗi s (lần xuất hiện thứ n) */
const at = (t, s, i, n = 0) => t.page.evaluate(([E, s, i, n]) => { const tw = document.createTreeWalker(document.querySelector(E), 4); let k = 0; const ts = []; for (let x; (x = tw.nextNode());) ts.push(x);
  for (const b of new Set(ts.map((x) => x.parentElement.closest('p,td')))) { const l = ts.filter((x) => x.parentElement.closest('p,td') === b), full = l.map((x) => x.data).join(''), j = full.indexOf(s); if (j < 0 || k++ < n) continue;
    let o = j + i; for (const x of l) { if (o < x.length) { const bb = b.getBoundingClientRect(); if (bb.top < 80 || bb.bottom > innerHeight - 60) b.scrollIntoView({ block: 'center' }); const r = document.createRange(); r.setStart(x, o); r.setEnd(x, o + 1); const q = r.getBoundingClientRect(); return [q.left + q.width / 2, q.top + q.height / 2, q.left, q.right]; } o -= x.length; } }
  return null; }, [t.H + ' .body-ed', s, i, n]);
const drag = async (t, a, b) => { const { page } = t; await page.mouse.move(a[0], a[1]); await page.mouse.down(); await page.mouse.move((a[0] + b[0]) / 2, (a[1] + b[1]) / 2, { steps: 4 }); await page.mouse.move(b[0], b[1], { steps: 4 }); await page.mouse.up(); await page.waitForTimeout(250); };
/** trạng thái nút trên Ribbon: căn, cỡ chữ */
const st = (t) => t.page.evaluate((H) => { const on = (l) => { const b = [...document.querySelectorAll(H + ' .ribbon [aria-label="' + l + '"]')].find((x) => x.offsetParent); return !!b && (b.classList.contains('active') || b.getAttribute('aria-pressed') === 'true'); };
  const v = (l) => { const e = [...document.querySelectorAll(H + ' .ribbon [aria-label="' + l + '"], ' + H + ' .ribbon [title^="' + l + '"]')].find((x) => x.offsetParent); return e ? String(e.value ?? e.querySelector('input,select')?.value ?? '').trim() : '?'; };
  return { al: [['Căn trái', 'trái'], ['Căn giữa', 'giữa'], ['Căn phải', 'phải'], ['Căn đều hai bên', 'đều']].filter(([l]) => on(l)).map((x) => x[1]).join('+'), size: v('Cỡ chữ') }; }, t.H);
const zoom = (t, v) => t.page.evaluate(([H, v]) => { const i = document.querySelector(H + ' input[aria-label="Thu phóng"]') ?? document.querySelector('input[aria-label="Thu phóng"]'); const set = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value').set; set.call(i, String(v)); i.dispatchEvent(new Event('input', { bubbles: true })); i.dispatchEvent(new Event('change', { bubbles: true })); }, [t.H, v]);
/** kiểu tính được của các ô bảng có chữ bắt đầu bằng s */
const cells = (t, re) => t.page.evaluate(([E, re]) => [...document.querySelectorAll(E + ' td')].filter((d) => new RegExp(re).test(d.textContent.trim())).map((d) => { const p = d.querySelector('p') ?? d, c = getComputedStyle(p), sp = [...d.querySelectorAll('span,font')].map((x) => getComputedStyle(x).color); return { t: d.textContent.trim(), al: c.textAlign, lh: (parseFloat(c.lineHeight) / parseFloat(c.fontSize)).toFixed(2), col: sp.length ? sp[sp.length - 1] : c.color }; }), [t.H + ' .body-ed', re]);
const color = async (t, name) => { const { page, H } = t; await home(t); await page.locator(`${H} .ribbon button[title="Màu chữ – tùy chọn"]`).first().click(); await page.waitForTimeout(150); await page.locator(`.pop-menu button[title^="${name} ("]`).first().click(); await page.waitForTimeout(250); };
const tblSel = async (t, what) => { const { page, H } = t; await page.locator(`${H} nav.tabs button`).filter({ hasText: /^Bố cục bảng$/ }).first().click(); await page.waitForTimeout(150); await page.locator(`${H} .ribbon button`).filter({ hasText: /^Chọn$/ }).first().click(); await page.locator('.pop-menu button', { hasText: what }).first().click(); await page.waitForTimeout(250); };
/** khung tô vùng chọn: các ô đang chọn (lớp tsel) hoặc hộp vùng chọn chữ */
const selBox = (t) => t.page.evaluate((E) => { const l = [...document.querySelectorAll(E + ' td.tsel, ' + E + ' th.tsel')]; if (l.length) { const r = l.map((x) => x.getBoundingClientRect()); return { n: l.length, x: Math.min(...r.map((q) => q.left)), y: Math.min(...r.map((q) => q.top)), r: Math.max(...r.map((q) => q.right)), b: Math.max(...r.map((q) => q.bottom)) }; } const s = getSelection(); if (!s.rangeCount || s.isCollapsed) return { n: 0 }; const q = s.getRangeAt(0).getBoundingClientRect(); return { n: 0, text: s.toString().length, x: q.left, y: q.top, r: q.right, b: q.bottom }; }, t.H + ' .body-ed');
const tbl = (t, s) => t.page.evaluate(([E, s]) => { const tb = [...document.querySelectorAll(E + ' table')].find((x) => x.textContent.includes(s)); const q = tb.getBoundingClientRect(), c = tb.querySelector('td').getBoundingClientRect(), row = (i) => tb.rows[i].getBoundingClientRect(); return { x: q.left, y: q.top, r: q.right, b: q.bottom, c: [c.left, c.top, c.right, c.bottom], r1: [row(0).left, row(0).top, row(0).right, row(0).bottom], ml: Math.round(q.left - tb.closest('.sheet, .body-sec')?.getBoundingClientRect().left), cw: tb.closest('.sheet')?.getBoundingClientRect().width }; }, [t.H + ' .body-ed', s]);
module.exports = kb({
  KB005: async (t) => {
    const { page } = t, w = kw(t); await mac(t); await open(t, w); await zoom(t, 75); await w.settle(400);
    await w.sel('liền ', 'end'); await page.waitForTimeout(250); let c = await caret(t); t.ok(caretOk(c), '75 %: đặt giữa hai màu, một con trỏ đen rõ tại điểm chèn', c);
    await w.type('Nguyễn'); await w.settle(250); t.ok((await w.text()).includes('liền Nguyễnchữ vàng'), 'gõ Nguyễn đúng chỗ', (await w.text()).match(/liền.{0,20}/)?.[0]);
    c = await caret(t); t.ok(caretOk(c), 'sau khi gõ: con trỏ ngay sau chữ n', c);
    await zoom(t, 200); await w.settle(500); c = await caret(t); t.ok(caretOk(c), '200 %: con trỏ theo đúng điểm chèn, không để bóng ở chỗ cũ', c);
    await w.key('ArrowLeft'); await w.type('X'); await w.settle(250); t.ok((await w.text()).includes('NguyễXn'), 'bấm trái rồi thêm X: X nằm trước n cuối', (await w.text()).match(/Nguy.{0,6}/)?.[0]);
    c = await caret(t); t.ok(caretOk(c), 'con trỏ đen rõ sau X', c);
    await w.sel('chữ vàng', 'end'); await page.waitForTimeout(250); c = await caret(t); t.ok(caretOk(c), 'trong chữ vàng trên nền trắng: con trỏ vẫn đen, rõ', c); await zoom(t, 100);
  },
  KB006: async (t) => {
    const { page } = t, w = kw(t); await mac(t); await open(t, w);
    const cell = () => page.evaluate((E) => [...document.querySelectorAll(E + ' td')].map((d) => d.textContent.trim()).filter((x) => /^H2O|^Ô rộng/.test(x)).join(' ¦ '), t.H + ' .body-ed');
    const t0 = await cell(); await w.sel('H2', 'end'); await page.waitForTimeout(250); let c = await caret(t); t.ok(caretOk(c), 'đặt sau ₂: một con trỏ đúng chỗ', c);
    await w.sel('m2', 'end'); await page.waitForTimeout(250); c = await caret(t); t.ok(caretOk(c), 'đặt sau ²: một con trỏ đúng chỗ', c);
    await w.key('ArrowRight'); await page.waitForTimeout(200); c = await caret(t); t.ok(c.n <= 1, 'phím phải: không có hai con trỏ', c); await w.key('ArrowLeft'); await page.waitForTimeout(150);
    await w.type('3'); await w.settle(300); const t1 = await cell(); c = await caret(t);
    t.ok(/H2O và m(23|32)$/.test(t1.split(' ¦ ').find((x) => x.startsWith('H2O'))) && t1.replace(/H2O và m(23|32)/, '') === t0.replace('H2O và m2', ''), 'gõ 3 vào ô hẹp, không nhân đôi chữ, ô cạnh nguyên', [t0, t1]);
    t.ok(caretOk(c), 'sau khi gõ: một con trỏ tại điểm chèn', c);
  },
  KB009: async (t) => {
    const { page } = t, w = kw(t); await open(t, w); await home(t);
    const a = await at(t, 'màu đen', 4), b = await at(t, 'mười sáu', 3); await drag(t, [a[2], a[1]], [b[3], b[1]]);
    const s1 = await st(t); t.ok(s1.size === '', 'chọn từ cuối đoạn 11 tới giữa đoạn 16: ô cỡ chữ để trống', s1);
    await color(t, 'Xanh dương'); const sz = (s) => w.css(s, 'font-size', 'color');
    const r = [await sz('Đoạn nhỏ'), await sz('đen'), await sz('Đoạn lớn'), await sz('màu đỏ')]; t.note(JSON.stringify(r));
    t.ok(/14\.6|14\.7/.test(JSON.stringify(r[0])) || JSON.stringify(r[0]).includes('11'), 'đoạn đầu vẫn cỡ 11', r[0]);
    t.ok(JSON.stringify(r[0]).includes('rgb(0, 0, 0)') && JSON.stringify(r[3]).includes('192, 0, 0'), 'ngoài vùng chọn giữ màu cũ', [r[0], r[3]]);
    t.ok(JSON.stringify(r[1]).includes('0, 112, 192') && JSON.stringify(r[2]).includes('0, 112, 192'), 'trong vùng chọn thành xanh', [r[1], r[2]]);
    await w.sel('Đoạn nhỏ cỡ mười một màu đen'); await page.waitForTimeout(200); const s2 = await st(t); await w.sel('Đoạn lớn cỡ mười sáu màu đỏ'); await page.waitForTimeout(200); const s3 = await st(t);
    t.ok(s2.size === '11' && s3.size === '16', 'chọn từng đoạn: cỡ 11 và 16', [s2, s3]);
  },
  KB010: async (t) => {
    const { page } = t, w = kw(t); await open(t, w);
    const p = await at(t, 'Chữ căn phải trong ô', 3); await page.mouse.click(p[0], p[1]); await page.waitForTimeout(200); const T0 = await tbl(t, 'Bảng mười hai'); const k0 = await selBox(t); t.ok(k0.n === 0 && !k0.text, 'bấm chữ: chỉ đặt con trỏ', k0);
    await tblSel(t, 'Chọn ô'); const k1 = await selBox(t); t.ok(k1.n === 1, 'chọn ô: khung bám một ô', k1);
    await tblSel(t, 'Chọn hàng'); const k2 = await selBox(t); t.ok(k2.n === 3 && Math.abs(k2.x - T0.x) < 3 && Math.abs(k2.r - T0.r) < 3, 'chọn hàng: khung bám đủ hàng', [k2, T0]);
    await tblSel(t, 'Chọn bảng'); const k3 = await selBox(t); t.ok(k3.n === 12 && Math.abs(k3.y - T0.y) < 3 && Math.abs(k3.b - T0.b) < 3, 'chọn bảng: khung bám cả bảng', [k3, T0]);
    await home(t); await page.locator(`${t.H} .ribbon [aria-label="Căn giữa"]`).first().click(); await w.settle(400); const T1 = await tbl(t, 'Bảng mười hai'), C = await cells(t, '^(Chữ căn phải|Bảng mười hai 3)');
    t.ok(T1.x > T0.x + 40, 'cả bảng sang giữa trang', [T0.x, T1.x]); t.ok(C.every((x) => x.al === 'right'), 'chữ các ô căn phải vẫn căn phải', C);
  },
  KB017: async (t) => {
    const { page } = t, w = kw(t); await open(t, w);
    const codes = () => page.evaluate((E) => [...document.querySelectorAll(E + ' td')].map((d) => d.textContent.trim()).filter((x) => /^R\d{3}$/.test(x)), t.H + ' .body-ed');
    const heads = () => page.evaluate((E) => [...document.querySelectorAll(E + ' td')].filter((d) => d.textContent.trim() === 'Mã' && d.getClientRects().length).length, t.H + ' .body-ed');
    /** mã ở hàng đầu của trang thứ 4 trong số các trang bảng chiếm */
    const first4 = () => page.evaluate((E) => { const S = [...document.querySelectorAll('.doc-host:not([hidden]) .body-sec .sheet')].map((x) => x.getBoundingClientRect()); const pg = (y) => S.findIndex((q) => y >= q.top && y < q.bottom);
      const l = [...document.querySelectorAll(E + ' td')].filter((d) => /^R\d{3}$/.test(d.textContent.trim())).map((d) => ({ c: d.textContent.trim(), p: pg(d.getBoundingClientRect().top + 2) })); const ps = [...new Set(l.map((x) => x.p))]; const p4 = ps[3]; return { pages: ps.length, code: l.find((x) => x.p === p4)?.c }; }, t.H + ' .body-ed');
    const h0 = await heads(), f = await first4(); t.ok(f.pages >= 4 && !!f.code, 'bảng dài trải đủ 4 trang trở lên', f);
    await w.sel(f.code, 'start'); await tblSel(t, 'Chọn hàng').catch(() => {}); await page.locator(`${t.H} .ribbon button`).filter({ hasText: /^Xóa$/ }).first().click(); await page.locator('.pop-menu button', { hasText: 'Xóa hàng' }).first().click(); await w.settle(700);
    const n1 = (await codes()).length; t.ok(n1 === 149 && !(await codes()).includes(f.code), `xóa hàng đầu trang 4 (${f.code}): còn 149 mã`, n1);
    const nx = 'R' + String(+f.code.slice(1) + 1).padStart(3, '0'); await w.sel(nx, 'start'); await page.locator(`${t.H} .ribbon button`).filter({ hasText: /^Xóa$/ }).first().click(); await page.locator('.pop-menu button', { hasText: 'Xóa hàng' }).first().click(); await w.settle(700);
    t.ok((await codes()).length === 148, `xóa tiếp hàng kế (${nx}): còn 148`, (await codes()).length);
    await w.key('Control+z'); await w.settle(900); const l = await codes(); const miss = Array.from({ length: 150 }, (_, i) => 'R' + String(i + 1).padStart(3, '0')).filter((x) => !l.includes(x));
    t.ok(l.length === 149 && miss.length === 1 && miss[0] === f.code, 'hoàn tác một lần: còn 149, chỉ thiếu mã xóa lần đầu', miss); t.ok((await heads()) >= h0 && h0 >= 1, 'không mất hàng tiêu đề', [h0, await heads()]);
  },
  KB018: async (t) => {
    const { page } = t, w = kw(t); await open(t, w);
    const C0 = await cells(t, '^Cột \\d ô \\d$'); t.ok(C0.length === 12, 'bảng ba cột có 12 ô', C0.length);
    await w.sel('Cột 1 ô 1', 'start'); await tblSel(t, 'Chọn bảng'); await home(t); await page.locator(`${t.H} .ribbon .rb-launch[title="Mở hộp thoại Đoạn văn"]`).first().click();
    await page.waitForSelector('.dlg'); const al = await page.locator('.dlg label.field:has-text("Căn lề") .vsel').getAttribute('data-value'); t.ok(al === '', 'hộp Đoạn văn: Căn lề để trống vì ba cột căn khác nhau', al);
    const v = page.locator('.dlg label.field:has-text("Giá trị") input'); t.note('giãn dòng đang là ' + (await v.inputValue())); await v.fill('1.5'); await page.locator('.dlg button', { hasText: /^OK$/ }).click(); await w.settle(500);
    const C1 = await cells(t, '^Cột \\d ô \\d$'); t.ok(C1.every((x) => Math.abs(+x.lh - 1.5 * C0[0].lh / 1.15) < 0.08 || +x.lh > +C0[0].lh + 0.2), '12 ô giãn 1,5', C1.map((x) => x.lh)); t.ok(C1.every((x, i) => x.al === C0[i].al), 'mỗi cột giữ căn cũ', C1.map((x) => x.al));
    await page.locator(`${t.H} .ribbon .rb-launch[title="Mở hộp thoại Đoạn văn"]`).first().click(); await page.waitForSelector('.dlg');
    t.ok((await page.locator('.dlg label.field:has-text("Căn lề") .vsel').getAttribute('data-value')) === '', 'mở lại hộp: vẫn không tự chọn chung một kiểu căn'); await page.locator('.dlg button', { hasText: /^Hủy$/ }).click(); await w.settle(300);
    const C2 = await cells(t, '^Cột \\d ô \\d$'); t.ok(JSON.stringify(C2) === JSON.stringify(C1), 'Hủy: không đổi gì', C2);
    const f = '/tmp/kb/out/kb018-' + process.pid + '.docx'; await t.save(f); t.note('lưu: ' + f); await t.open(f, '.body-ed table'); await w.settle(900); const C3 = await cells(t, '^Cột \\d ô \\d$');
    t.ok(JSON.stringify(C3.map((x) => [x.al, x.lh])) === JSON.stringify(C1.map((x) => [x.al, x.lh])), 'mở lại bản vừa lưu: giãn dòng, căn giữ nguyên', [C1, C3]);
  },
  KB044: async (t) => {
    const { page } = t, w = kw(t); await open(t, w); await home(t);
    const r3 = await at(t, 'Bảng mười hai 3.3', 15), r2 = await at(t, 'Bảng mười hai 2.1', 0); await page.mouse.click(r3[0], r3[1]); await page.waitForTimeout(150);
    await drag(t, r3, r2); const s1 = await st(t); await page.mouse.click(r2[0], r2[1]); await page.waitForTimeout(150); await drag(t, r2, r3); const s2 = await st(t);
    t.ok(!/^(trái|phải)$/.test(s1.al) && !/^(trái|phải)$/.test(s2.al), 'chọn hai hàng căn trái, phải theo cả hai chiều: không báo một kiểu căn chung', [s1, s2]);
    await color(t, 'Đỏ'); const C = await cells(t, '^Bảng mười hai'); const red = C.filter((x) => x.col === 'rgb(255, 0, 0)').map((x) => x.t);
    t.ok(red.length === 6 && red.every((x) => /mười hai [23]\./.test(x)), 'màu mới chỉ ở hai hàng', red); t.ok(C.filter((x) => /mười hai 3\./.test(x.t)).every((x) => x.al === 'right'), 'hàng 3 còn căn phải', C.map((x) => x.al));
  },
  KB392: async (t) => {
    const { page } = t, w = kw(t); await mac(t); await open(t, w);
    await w.sel('Sau bảng ba cột.', 'end'); await w.type('ă'); await w.key('ArrowLeft'); await page.waitForTimeout(250); const c = await caret(t);
    t.ok((await w.text()).includes('Sau bảng ba cột.ă'), 'gõ ă ở cuối dòng'); t.ok(caretOk(c) && c.w >= 1.8 && c.w <= 2.6, 'lùi một ký tự: con trỏ đen rõ 2 điểm ảnh tại chỗ chèn', c);
  },
});
