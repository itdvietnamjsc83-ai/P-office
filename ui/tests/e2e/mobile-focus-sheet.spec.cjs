/* 30/12/2026 – Chế độ tập trung để trình bày ở Sheet (kế hoạch 3.31): chỉ nội dung trang tính đang mở và nút Thoát; kéo, chụm để phóng;
   thoát thì mức phóng, chỗ cuộn, tiêu đề hàng cột như cũ, tệp không thành đã sửa. */
const { kit, SCR } = require('./lib/focus.cjs');
module.exports = async ({ page, baseURL, expect, step }) => {
  if (page.context().browser().browserType().name() !== 'chromium') { step('Cần CDP để phát chạm thật'); return; }
  const { cx, p, errs, H, T, drag, pinch, shot, open, enter, btns } = await kit({ page, baseURL });
  const geo = () => p.evaluate(() => { const g = document.querySelector('.doc-host:not([hidden]) .sheet-scroll .grid'), at = (a) => g.querySelector(`td[data-a="${a}"]`)?.getBoundingClientRect(), o = at('A5'); return ['A', 'B', 'C', 'D', 'E'].map((c) => { const r = at(c + '5'); return r ? [Math.round(r.left - o.left), Math.round(r.width), Math.round(r.height)].join('/') : '-'; }).join(' '); });
  const cell = (a) => p.evaluate((a) => { const r = document.querySelector(`.doc-host:not([hidden]) .sheet-scroll .grid td[data-a="${a}"]`)?.getBoundingClientRect(); return r ? { l: r.left, t: r.top, r: r.right, b: r.bottom } : null; }, a);
  const g = () => p.evaluate(() => { const e = document.querySelector('.doc-host:not([hidden]) .sheet-scroll'), b = e.getBoundingClientRect(), td = [...e.querySelectorAll('.cells td[data-a="B2"]')].find((x) => x.offsetWidth); return { top: e.scrollTop, left: e.scrollLeft, view: [Math.round(b.top), Math.round(b.bottom)], cell: td ? Math.round(td.getBoundingClientRect().width * 10) / 10 : 0, head: !!e.querySelector('.grid:not(.nohead)'), focus: !!td && getComputedStyle(e.querySelector('td.focus') ?? td).outlineStyle }; });
  const dirty = () => p.evaluate(() => document.querySelector('.doc-tabs')?.textContent.includes('●') || !!document.querySelector('.doc-tabs .dirty, .doc-tab.dirty, .dirty-dot'));
  for (const [name, w, h, q] of SCR) {
    step(`Sheet ${name}: chỉ còn nội dung trang tính và nút Thoát; kéo, chụm; thoát thì như cũ`);
    await open(w, h, q, 'x02_dinh_dang.xlsx'); const a = await g(), d0 = await dirty(), w0 = await geo();
    await enter(w); expect.deepEqual(await btns(), ['Thoát'], name); let b = await g(); await shot('sheet-' + name);
    expect.deepEqual([b.view, b.head, b.focus], [[24, h], false, 'none'], name + ' ' + JSON.stringify(b)); expect.equal(await geo(), w0, name + ': bề rộng cột, chiều cao hàng giữ nguyên khi ẩn tiêu đề');
    const h1 = await cell('A1'), h2 = await cell('B2'), xb = await p.locator(H + '.focus-bar').boundingBox(); expect.ok(Math.abs(h1.t - 24) < 1.5, `${name}: hàng cố định sát dưới vùng giờ, pin ${h1.t}`); expect.ok(xb.y > h * 0.6, 'nút Thoát không che hàng tiêu đề');
    await drag(h1.l + 40, h * 0.8, h1.l + 40, h * 0.35); { const e = await g(), k = await cell('A2'); expect.ok(e.top > 40, `${name}: vuốt trên cột cố định thì bảng trượt theo ${e.top}`); expect.ok(Math.abs(k.t - (h2.t)) < 1.5, name + ': hàng cố định đứng yên'); }
    await drag(h1.l + 40, h * 0.35, h1.l + 40, h * 0.95);
    await pinch(w / 2, h / 2, 40, 110); b = await g(); expect.ok(b.cell > a.cell * 1.5, `${name}: phóng ${a.cell} → ${b.cell}`);
    await drag(w * 0.7, h * 0.7, w * 0.2, h * 0.3); const c = await g(); expect.ok(c.top > b.top + 40 || c.left > b.left + 40, `${name}: kéo di chuyển ${JSON.stringify([b, c])}`); await shot('sheet-phong-' + name);
    { let a1, v; for (let i = 0; i < 6 && !v; i++) { await drag(w * 0.7, h * 0.6, w * 0.3, h * 0.6); a1 = await cell('A2'); v = (await p.evaluate(() => [...document.querySelectorAll('.doc-host:not([hidden]) .sheet-scroll .grid td[data-a]')].filter((t) => /^[A-Z]+2$/.test(t.dataset.a) && t.dataset.a !== 'A2').map((t) => { const r = t.getBoundingClientRect(); return { l: r.left, r: r.right }; }))).find((q) => q.r > a1.r + 20 && q.l < w - 20 && a1.r <= w * 0.62); }
      expect.ok(v && a1.r > 20, `${name}: phóng to vẫn kéo ngang xem được cột bên phải, cột cố định còn ${a1.r}/${w}`); }
    await p.touchscreen.tap(w / 2, h / 2); await p.touchscreen.tap(w / 2, h / 2); await T('touchStart', [[w / 2, h / 2]]); await p.waitForTimeout(1700); await T('touchEnd', []); await p.keyboard.type('zq'); await p.keyboard.press('Enter'); await p.keyboard.press('Delete'); await p.waitForTimeout(200);
    expect.equal(await p.evaluate(() => !!document.querySelector('.pop-menu, .ctx-menu, .cell-ed, td textarea')), false, name + ': chạm không mở gì'); expect.deepEqual(await btns(), ['Thoát']);
    await p.locator(H + '.focus-bar button').tap(); await p.waitForTimeout(500); const e = await g();
    expect.deepEqual([e.cell, e.top, e.left, e.head, e.view], [a.cell, a.top, a.left, a.head, a.view], name + ': thoát phải như trước khi vào'); expect.equal(await dirty(), d0, name + ': không thành đã sửa');
  }
  expect.equal(errs.join('|'), ''); await cx.close();
};
