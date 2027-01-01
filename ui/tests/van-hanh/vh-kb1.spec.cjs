/* Sổ kịch bản vận hành thử của người dùng (31/12/2026), ca P0 của Writer trên tệp mẫu Bảng.docx: ba bảng A, B, C dùng chung kiểu DungChung có cờ Tự động cập nhật.
   Chạy: SPEC_DIR=tests/van-hanh node tests/e2e/run.cjs vh-kb1; D=KB001+KB003 chọn ca. */
const kb = require('./lib/kb.cjs'), kw = require('./lib/kbw.cjs'), mau = require('./lib/kbm.cjs');
const LOOK = (H) => { const ed = document.querySelector(H + ' .body-ed'), o = {}; let pn = 0; const st = (e, l) => { const c = getComputedStyle(e); return l.map((k) => c[k]).join('|'); };
  ed.querySelectorAll('p, li').forEach((p) => { if (p.closest('.pg-gap')) return; const t = p.closest('table'), td = p.closest('td, th'), n = document.createTreeWalker(p, 4).nextNode()?.parentElement ?? p;
    const v = st(p, ['textAlign', 'lineHeight', 'marginLeft', 'textIndent', 'marginTop']) + '#' + st(n, ['fontFamily', 'fontSize', 'fontWeight', 'fontStyle', 'color']);
    const k = t ? `${'ABC'[[...ed.querySelectorAll('table')].filter((x) => !x.closest('td')).indexOf(t)]}-R${String(td.parentElement.rowIndex).padStart(2, '0')}.${td.cellIndex}` : 'P' + pn++;
    o[k] = (o[k] ? o[k] + ' + ' : '') + v; }); return o; };

/** bảng B, hàng B-R08 (24 dòng): thêm đoạn trống trước bảng tới khi hàng vắt hai trang */
const splitR08 = async (t, w) => {
  const { page, H } = t; await w.sel('Biên bản đối chiếu • B', 'start');
  for (let i = 0; i < 60; i++) { const v = await R08(t); if (v.a !== v.b) return v; await w.key('Enter'); if (i % 4 === 3) await w.settle(350); }
  throw new Error('không làm hàng B-R08 vắt trang được');
};
/** hàng B-R08: trang đầu a, trang cuối b, chiều cao thật (bỏ khe trang), chiều cao đặt, thứ tự 24 dòng */
const R08 = (t) => t.page.evaluate((H) => {
  const sh = [...document.querySelectorAll(H + ' .body-sec > .sheet')].map((s) => s.getBoundingClientRect()), z = sh[0].height / document.querySelector(H + ' .body-sec > .sheet').offsetHeight;
  const tr = [...document.querySelectorAll(H + ' .body-ed table tr')].find((r) => r.cells[0]?.textContent.trim() === 'B-R08'); const q = tr.getBoundingClientRect(), at = (y) => sh.findIndex((s) => y <= s.bottom);
  const push = q.height && sh.findIndex((s) => q.top + 1 <= s.bottom) !== sh.findIndex((s) => q.bottom - 1 <= s.bottom) ? Math.max(0, ...[...tr.cells].map((c) => [...c.querySelectorAll('.pg-gap')].reduce((n, g) => n + g.getBoundingClientRect().height, 0) + [...c.querySelectorAll('[data-push]')].reduce((n, b) => n + Math.max(0, (parseFloat(b.style.marginTop) || 0) - (parseFloat(b.dataset.omt ?? '') || 0)) * z, 0))) : 0;
  const lines = tr.cells[1].innerText.split('\n').map((x) => x.trim()).filter(Boolean);
  return { a: at(q.top + 1), b: at(q.bottom - 1), h: +((q.height - push) / z).toFixed(1), set: tr.style.height, ord: lines.join('|') === Array.from({ length: 24 }, (_, i) => String(i + 1).padStart(2, '0') + ' • Chi tiết').join('|'), n: lines.length, bottom: q.bottom, x: tr.cells[2].getBoundingClientRect() };
}, t.H);
/** kéo đáy hàng B-R08 (ở trang sau) dy px màn hình, giữ hold ms rồi thả; trả về độ lệch đường kẻ so với chuột lúc giữ */
const dragR08 = async (t, dy, hold = 0) => {
  const { page, H } = t; await page.evaluate((H) => { const tr = [...document.querySelectorAll(H + ' .body-ed table tr')].find((r) => r.cells[0]?.textContent.trim() === 'B-R08'), s = document.querySelector(H + ' .writer-scroll'), b = s.getBoundingClientRect(); s.scrollTop += tr.getBoundingClientRect().bottom - (b.top + b.height * 0.45); }, H); await page.waitForTimeout(250);
  const v = await R08(t), x = v.x.x + v.x.width / 2, y = v.bottom; await page.mouse.move(x, y - 8); await page.mouse.move(x, y - 1); await page.waitForTimeout(120);
  const cls = await page.evaluate(([x, y]) => document.elementFromPoint(x, y)?.className ?? '', [x, y - 0.5]); if (!/rowresize/.test(cls)) return { miss: cls };
  await page.mouse.move(x, y - 0.5); await page.mouse.down(); await page.mouse.move(x, y + dy / 2, { steps: 3 }); await page.mouse.move(x, y - 0.5 + dy, { steps: 3 }); await page.waitForTimeout(hold || 60);
  const live = await page.evaluate((H) => [...document.querySelectorAll(H + ' .body-ed table tr')].find((r) => r.cells[0]?.textContent.trim() === 'B-R08').getBoundingClientRect().bottom, H);
  await page.mouse.up(); await t.W.settle(page, 500); return { off: +(live - (y + dy)).toFixed(1) };
};
const MM = 96 / 25.4;
module.exports = kb({

  KB003: async (t) => {
    const { page } = t, w = kw(t); await t.open(mau('bang'), '.body-ed table'); await w.settle(600);
    const v0 = await splitR08(t, w); await w.settle(500);  const v1 = await R08(t); t.ok(v1.a !== v1.b && v1.ord, 'B-R08 vắt hai trang, đủ 24 dòng đúng thứ tự', v1);
    const z = await page.evaluate((H) => { const s = document.querySelector(H + ' .body-sec > .sheet'); return s.getBoundingClientRect().height / s.offsetHeight; }, t.H);
    const d1 = await dragR08(t, 10 * MM * z, 2000); t.ok(!d1.miss && Math.abs(d1.off) <= 3, 'kéo xuống 10 mm ở trang sau, giữ 2 giây: đường kẻ theo chuột', d1);
    const v2 = await R08(t); t.note(JSON.stringify([v1, v2].map(({ x, ...r }) => r))); t.ok(Math.abs(v2.h - v1.h - 10 * MM) <= 3, 'thả ra: hàng cao thêm 10 mm, không cộng khe trang', [v1.h, v2.h, +(10 * MM).toFixed(1)]);
    const d2 = await dragR08(t, -5 * MM * z); t.ok(!d2.miss && Math.abs(d2.off) <= 3, 'kéo lên 5 mm: đường kẻ theo chuột', d2);
    const v3 = await R08(t); t.ok(Math.abs(v3.h - v1.h - 5 * MM) <= 3, 'tăng ròng 5 mm', [v1.h, v3.h, +(5 * MM).toFixed(1)]); t.ok(v3.ord && v3.n === 24, 'thứ tự dòng 01–24 nguyên vẹn', v3.n);
    await w.key('Control+z'); await w.settle(500); await w.key('Control+z'); await w.settle(500); const v4 = await R08(t); t.ok(Math.abs(v4.h - v1.h) <= 2, 'Hoàn tác hai lần: về chiều cao cũ', [v1.h, v4.h]); void v0;
  },
  KB393: async (t) => {
    const { page } = t, w = kw(t); await t.open(mau('bang'), '.body-ed table'); await w.settle(600); await splitR08(t, w); await w.settle(500);
    const z = await page.evaluate((H) => { const s = document.querySelector(H + ' .body-sec > .sheet'); return s.getBoundingClientRect().height / s.offsetHeight; }, t.H);
    const v1 = await R08(t), d1 = await dragR08(t, 10 * MM * z), v2 = await R08(t); t.ok(!d1.miss && Math.abs(v2.h - v1.h - 10 * MM) <= 3, 'kéo đáy hàng vắt trang xuống 1 cm', [d1, v1.h, v2.h]);
    const d2 = await dragR08(t, -10 * MM * z), v3 = await R08(t); t.ok(!d2.miss && Math.abs(v3.h - v1.h) <= 3, 'kéo lên 1 cm: về như cũ, không cộng khe trang', [d2, v1.h, v3.h]);
  },
  KB004: async (t) => {
    const { page, H } = t, w = kw(t), M = require('../e2e/lib/menu.cjs'); await t.open(mau('bang'), '.body-ed table'); await w.settle(600); await splitR08(t, w); await w.settle(500);
    const v1 = await R08(t); const hdrs = () => page.evaluate((H) => { const B = [...document.querySelectorAll(H + ' .body-ed table')][1]; return [...document.querySelectorAll(H + ' .body-sec > .sheet')].map((s) => { const b = s.getBoundingClientRect(), inP = (e) => { const r = e.getBoundingClientRect(); return r.height > 0 && r.top >= b.top - 1 && r.bottom <= b.bottom + 1; };
      if (![...B.rows].some(inP)) return '-'; return [...document.querySelectorAll(H + ' .pg-ovl table.pg-hdr')].filter((h) => h.__t === B && inP(h)).length + (inP(B.rows[0]) ? 1 : 0); }); }, H);
    const prop = async (on) => { await w.sel('12 • Chi tiết', 'end'); await page.locator(H + ' .body-ed table').nth(1).locator('tr').nth(8).locator('td').nth(1).click({ button: 'right', position: { x: 30, y: 30 } }).catch(() => {}); await w.sel('12 • Chi tiết', 'end');
      const b = await page.evaluate(() => { const r = getSelection().getRangeAt(0).getBoundingClientRect(); return [r.x, r.y]; }); await page.mouse.click(b[0], b[1], { button: 'right' }); await M.pick(page, /^Thuộc tính bảng/); await page.waitForSelector('.dlg:has-text("Thuộc tính bảng")');
      await page.locator('.dlg .tp-tabs button', { hasText: 'Hàng' }).click(); const c = page.locator('.dlg label.chk', { hasText: 'Cho phép hàng ngắt qua' }).locator('input'); if ((await c.isChecked()) !== on) await c.click(); await page.locator('.dlg button.primary').click(); await w.settle(700); };
    await prop(false); const v2 = await R08(t); t.ok(v2.a === v2.b && v2.a === v1.b, 'tắt cho phép ngắt hàng: cả hàng sang trọn trang kế', [v1.a, v1.b, v2.a, v2.b]);
    const z = await page.evaluate((H) => { const s = document.querySelector(H + ' .body-sec > .sheet'); return s.getBoundingClientRect().height / s.offsetHeight; }, H);
    const d = await dragR08(t, 5 * MM * z), v3 = await R08(t); t.ok(!d.miss && Math.abs(v3.h - v2.h - 5 * MM) <= 3, 'đo cả hàng, kéo tăng 5 mm', [d, v2.h, v3.h]);
    await prop(true); const v4 = await R08(t); t.ok(v4.ord && v4.n === 24, 'bật ngắt lại: đủ 24 dòng đúng thứ tự', v4); t.note(`hàng B-R08 sau khi bật lại: trang ${v4.a + 1}–${v4.b + 1}, cao ${v4.h} px (cao tối thiểu đã đặt lớn hơn chỗ còn ở trang trước thì Word đưa cả hàng sang trang sau)`);
    const hh = await hdrs(); t.ok(hh.every((n) => n === '-' || n === 1), 'mỗi trang có bảng B lặp đúng một hàng tiêu đề', hh);
    const g = '/tmp/kb/out/KB004.docx'; await t.save(g); await t.open(g, '.body-ed table'); await w.settle(900); const v5 = await R08(t), h5 = await hdrs();
    t.ok(v5.a === v4.a && v5.b === v4.b && Math.abs(v5.h - v4.h) <= 1.5 && v5.ord && JSON.stringify(h5) === JSON.stringify(hh), 'lưu, mở lại: hàng, tiêu đề lặp ở đúng trang như trước khi lưu', [v4.a, v4.b, v4.h, v5.a, v5.b, v5.h, hh, h5]);
  },
  KB001: async (t) => {
    const { page, H } = t, w = kw(t); await t.open(mau('bang'), '.body-ed table'); await w.settle(600);
    const look = () => page.evaluate(LOOK, H), diff = (a, b) => Object.keys(a).filter((k) => a[k] !== b[k]);
    const s0 = await look(); t.ok(Object.keys(s0).filter((k) => /^[ABC]-/.test(k)).length === 99, 'đọc đủ ba bảng 33 hàng × 3 ô', Object.keys(s0).length);
    // chọn chữ toàn bảng B: kéo từ ô đầu tới ô cuối
    const cell = (b, r, c) => page.locator(H + ' .body-ed table').nth(b).locator('tr').nth(r).locator('td, th').nth(c);
    await cell(1, 0, 0).scrollIntoViewIfNeeded(); const p = await cell(1, 0, 0).boundingBox(); await page.mouse.move(p.x + 6, p.y + 6); await page.mouse.down();
    for (let i = 1; i <= 10; i++) { await cell(1, i, 2).scrollIntoViewIfNeeded().catch(() => {}); const q = await cell(1, i, 2).boundingBox(); await page.mouse.move(q.x + q.width - 6, q.y + q.height - 4, { steps: 2 }); }
    await page.mouse.up(); await page.waitForTimeout(200); await w.key('Control+j'); await w.settle(500);
    const s1 = await look(), ch = diff(s0, s1); t.ok(ch.length > 0 && ch.every((k) => k.startsWith('B-')), 'căn đều: chỉ ô bảng B đổi', ch.filter((k) => !k.startsWith('B-')).slice(0, 6));
    t.ok(Object.keys(s1).filter((k) => k.startsWith('B-')).every((k) => s1[k].startsWith('justify')), 'mọi ô bảng B căn đều', Object.entries(s1).filter(([k, v]) => k.startsWith('B-') && !v.startsWith('justify')).slice(0, 3));
    await t.tab('Trang đầu'); const sty = await page.locator(H + ' .ribbon .style-gal, ' + H + ' .ribbon [class*="style"]').first().isVisible().catch(() => false); t.note('vùng Kiểu hiện: ' + sty);
    await cell(0, 3, 1).click(); await page.waitForTimeout(200); await cell(2, 3, 1).click(); await page.waitForTimeout(200);
    const s2 = await look(); t.ok(diff(s1, s2).length === 0, 'quay lại bảng A, C: không bảng nào đổi theo', diff(s1, s2).slice(0, 5));
    await w.key('Control+z'); await w.settle(500); const s3 = await look(); t.ok(diff(s0, s3).length === 0, 'Hoàn tác trả B về như cũ', diff(s0, s3).slice(0, 5));
    const g = '/tmp/kb/out/KB001.docx'; await w.key('Control+y'); await w.settle(300); await t.save(g);
    t.ok(t.py('import zipfile,sys,re;s=zipfile.ZipFile(sys.argv[1]).read("word/styles.xml").decode();m=re.search(r\'<w:style [^>]*w:styleId="DungChung".*?</w:style>\',s,re.S).group(0);print("jc" not in m and "autoRedefine" in m)', g) === 'True', 'kiểu DungChung trong tệp lưu giữ nguyên (không có căn đều, còn cờ tự cập nhật)');
  },
  KB002: async (t) => {
    const { page, H } = t, w = kw(t); await t.open(mau('bang'), '.body-ed table'); await w.settle(600);
    const look = () => page.evaluate(LOOK, H), diff = (a, b) => Object.keys(a).filter((k) => a[k] !== b[k]);
    const s0 = await look(), cell = (b, r, c) => page.locator(H + ' .body-ed table').nth(b).locator('tr').nth(r).locator('td, th').nth(c);
    await cell(1, 3, 0).scrollIntoViewIfNeeded(); const p = await cell(1, 3, 0).boundingBox(), q = await cell(1, 4, 2).boundingBox();
    await page.mouse.move(p.x + 6, p.y + 6); await page.mouse.down(); await page.mouse.move(q.x + q.width - 6, q.y + q.height - 4, { steps: 4 }); await page.mouse.up(); await w.key('Control+r'); await w.settle(400);
    const s1 = await look(), c1 = diff(s0, s1); t.ok(c1.sort().join() === ['B-R03.0', 'B-R03.1', 'B-R03.2', 'B-R04.0', 'B-R04.1', 'B-R04.2'].join(), 'căn phải chỉ đổi hai hàng B-R03, B-R04', c1);
    await w.sel('C-R05'); await w.key('Control+b'); await w.settle(300); const s2 = await look(), c2 = diff(s1, s2); t.ok(c2.join() === 'C-R05.0', 'đậm một chữ ở C chỉ đổi ô đó', c2);
    await w.key('Control+z'); await w.settle(300); const s3 = await look(); t.ok(diff(s1, s3).length === 0, 'Hoàn tác lần 1: chỉ mất đậm ở C', diff(s1, s3));
    await w.key('Control+z'); await w.settle(300); const s4 = await look(); t.ok(diff(s0, s4).length === 0, 'Hoàn tác lần 2: B trả căn trái, A không đổi', diff(s0, s4));
    t.ok(Object.keys(s4).filter((k) => k.startsWith('A-')).every((k) => s4[k] === s0[k]), 'bảng A không đổi suốt ca');
  },
  KB043: async (t) => {
    const { page, H } = t, w = kw(t); const src = mau('bang'); await t.open(src, '.body-ed table'); await w.settle(600);
    const look = () => page.evaluate(LOOK, H), diff = (a, b) => Object.keys(a).filter((k) => a[k] !== b[k]); const s0 = await look();
    await w.sel('B-R01', 'end'); await w.key('Control+e'); await w.settle(300); const s1 = await look(); t.ok(diff(s0, s1).join() === 'B-R01.0', 'căn giữa chỉ ô B-R01', diff(s0, s1));
    const m1 = '/tmp/kb/out/KB043-M1.docx'; await t.save(m1); await t.open(m1, '.body-ed table'); await w.settle(600);
    const s2 = await look(); t.ok(diff(s1, s2).length === 0, 'mở lại M1: đúng như lúc lưu, chỉ B-R01 căn giữa', diff(s1, s2));
    await w.sel('B-R02'); await t.tab('Trang đầu'); await page.waitForTimeout(250);
    const st = await page.evaluate((H) => [...document.querySelectorAll(H + ' .ribbon .gal-item.on')].filter((x) => x.offsetParent).map((x) => x.textContent.trim()).join('+'), H);
    t.note('vùng Kiểu: ' + await page.evaluate((H) => [...document.querySelectorAll(H + ' .ribbon .gal-item')].filter((x) => x.offsetParent).map((x) => x.textContent.trim()).join(', '), H));
    t.ok(/DungChung/.test(st), 'bôi B-R02: vùng Kiểu báo DungChung', st.slice(0, 300)); t.ok(!/Căn giữa/.test(st) && s2['B-R02.0'].startsWith('left') || s2['B-R02.0'].startsWith('start'), 'B-R02 vẫn căn trái', s2['B-R02.0']);
    t.ok(t.py('import zipfile,sys,re;s=zipfile.ZipFile(sys.argv[1]).read("word/styles.xml").decode();print(bool(re.search(r\'w:styleId="DungChung"\',s)))', m1) === 'True', 'tên kiểu DungChung giữ nguyên trong M1');
    t.ok(t.py('import zipfile,sys;d=zipfile.ZipFile(sys.argv[1]).read("word/document.xml").decode();print(d.count("w:jc "))', src) === '0', 'bản gốc không bị ghi đè (không có căn giữa)');
  },
});
