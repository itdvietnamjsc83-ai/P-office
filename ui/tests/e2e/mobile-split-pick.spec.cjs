/* 31/12/2026 – Bảng Chia màn hình bằng ngón tay trên màn ngoài, màn trong: bảng nằm trọn trong màn hình, chia Sheet cùng tệp theo hai chiều,
   chia với thẻ khác theo hai chiều, vuốt vùng này vùng kia cuộn cùng, chạm vùng nào làm việc ở vùng đó. */
const { kit } = require('./lib/focus.cjs');
module.exports = async (t) => {
  const { expect, step, baseURL } = t, k = await kit(t), { p, H, drag, shot, errs, cx } = k, D = '.dlg[aria-label="Chia màn hình"]';
  for (const [name, w, h] of [['doc', 384, 832], ['trong', 712, 829], ['trong-ngang', 906, 816]]) {
    const phone = w < 600; step(name);
    await p.setViewportSize({ width: w, height: h }); await p.goto('about:blank'); await p.goto(baseURL + '?ff=' + (phone ? 'phone' : 'tablet') + '#sheet'); await p.waitForSelector(H + '.cells');
    await p.waitForTimeout(400);
    const cmd = async (l) => {
      if (!(phone && await p.locator('.m-sheet:visible').count())) await p.locator(phone ? '.m-tabs button:visible' : '.t-tabs button:visible', { hasText: /^Xem$/ }).tap(); await p.waitForTimeout(250);
      const b = p.locator('.m-sheet button:visible, .t-bar button:visible', { hasText: l }).first(); await b.scrollIntoViewIfNeeded(); await b.tap(); await p.waitForTimeout(400);
    };
    const pick = async (kind, row) => {
      await cmd(/^(Xem song song|Chia màn hình)$/); await p.waitForSelector(D); await shot(`pick-${name}-${kind}`);
      const g = await p.$eval(D, (e) => { const r = e.getBoundingClientRect(), b = e.querySelector('.btn.primary').getBoundingClientRect(); return [r.left, r.top, r.right, r.bottom, b.bottom, b.right, e.scrollWidth - e.clientWidth]; });
      expect.ok(g[0] >= 0 && g[1] >= 0 && g[2] <= w && g[3] <= h && g[4] <= g[3] && g[5] <= g[2] && g[6] <= 1, 'bảng nằm trọn: ' + g);
      await p.locator(`${D} .sbs-kind`, { hasText: kind }).tap(); const l = p.locator(`${D} section[aria-label^="${row}"] .sbs-doc`).first(); if (!(await l.locator('input').isChecked())) await l.tap();
      expect.equal(await p.locator(`${D} .sbs-doc input:checked`).count(), 1); await p.locator(`${D} .btn.primary`).tap(); await p.waitForSelector(D, { state: 'detached' }); await p.waitForTimeout(500);
      if (phone && await p.locator('.m-sheet:visible').count()) { await p.touchscreen.tap(w / 2, 100); await p.waitForTimeout(300); }
    };
    const panes = () => p.$$eval(H + '.sp-cell', (e) => e.map((x) => x.dataset.pane).sort().join());
    await pick('Chia ngang', 'Cùng tệp'); expect.equal(await panes(), 'br,tr'); await shot(`pick-${name}-self`);
    const b = await p.locator(H + '.sp-cell[data-pane=br]').boundingBox(); await drag(b.x + b.width / 2, b.y + b.height - 30, b.x + b.width / 2, b.y + 30); await p.waitForTimeout(600);
    const tops = await p.$$eval(H + '.sp-cell .sheet-scroll', (e) => e.map((x) => x.scrollTop)); expect.ok(tops[1] > 60 && tops[0] < 2, 'vuốt ngăn dưới: ' + tops);
    await cmd(/^Chia$/); expect.equal(await panes(), '');
    if (phone && await p.locator('.m-sheet:visible').count()) { await p.touchscreen.tap(w / 2, 100); await p.waitForTimeout(300); }
    // thẻ thứ hai
    await p.evaluate(() => { location.hash = ''; }); const add = p.locator('.doc-add:visible, button[title="Mở thêm tài liệu"]:visible').first();
    if (!(await add.count())) { await shot(`pick-${name}-noadd`); continue; }
    await add.tap(); await p.locator('.pop-menu button:has-text("Bảng tính Sheet")').tap(); await p.waitForTimeout(700);
    for (const kind of ['Chia dọc', 'Chia ngang']) {
      await pick(kind, 'Tab khác'); await p.waitForSelector('.doc-host.vis .sheet-scroll'); await shot(`pick-${name}-tab-${kind}`);
      const R = (s) => p.locator(s + ' .sheet-scroll').boundingBox(), a = await R('.doc-host.sbs-l'), c = await R('.doc-host.sbs-r');
      if (kind === 'Chia dọc') expect.ok(c.x >= a.x + a.width - 2 && Math.abs(a.y - c.y) < 3, 'trái, phải'); else expect.ok(c.y >= a.y + a.height - 2 && Math.abs(a.x - c.x) < 3, 'trên, dưới');
      expect.ok(c.x + c.width <= w + 1 && c.y + c.height <= h + 1 && a.width > 100 && a.height > 80 && c.height > 80, 'không tràn: ' + JSON.stringify([a, c]));
      const s0 = await p.$$eval('.doc-host.sbs-l .sheet-scroll, .doc-host.sbs-r .sheet-scroll', (e) => e.map((x) => x.scrollTop));
      await drag(c.x + c.width / 2, c.y + c.height - 25, c.x + c.width / 2, c.y + 35); await p.waitForTimeout(700);
      const s1 = await p.$$eval('.doc-host.sbs-l .sheet-scroll, .doc-host.sbs-r .sheet-scroll', (e) => e.map((x) => x.scrollTop)); expect.ok(s1[0] - s0[0] > 25 && Math.abs(s1[0] - s0[0] - s1[1] + s0[1]) < 2, 'cuộn cùng: ' + s0 + ' ' + s1);
      expect.equal(await p.locator('.kb-fab:visible').count(), 1, 'một nút khóa bàn phím');
      await p.touchscreen.tap(c.x + 90, c.y + 70); await p.waitForTimeout(300); expect.equal(await p.locator('.doc-host.act.sbs-r').count(), 1); await p.touchscreen.tap(a.x + 90, a.y + 70); await p.waitForTimeout(300); expect.equal(await p.locator('.doc-host.act.sbs-l').count(), 1);
      await p.locator('.sbs-frame button[aria-label="Tắt Xem song song"]').tap(); await p.waitForSelector('.doc-host.vis', { state: 'detached' });
    }
  }
  expect.deepEqual(errs, []); await cx.close();
};
