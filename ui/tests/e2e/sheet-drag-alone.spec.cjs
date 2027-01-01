/* 31/12/2026 20:16 (S99): kéo hay sửa cái gì thì chỉ đúng cái đó đổi, như Excel. Trước đây kéo hàng 14 của tệp báo giá làm cột A phình từ 30 lên 422,
   cột B kéo rộng ra rồi không thu lại được. Đo độ rộng MỌI cột, chiều cao MỌI hàng sau từng thao tác, rồi Hoàn tác phải về đúng như cũ.
   SHEET_FILE=… chạy đúng bộ này trên tệp khác. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = process.env.SHEET_FILE || join(out, 'baogia.xlsx'); if (!process.env.SHEET_FILE) execFileSync('python3', ['-I', join(fixtures, 'make_quote_sheet.py'), f]);
  await page.setViewportSize({ width: 1500, height: 1150 }); const H = '.doc-host:not([hidden]) ', K = process.env.E2E_BROWSER === 'webkit' ? 'Meta' : 'Control';
  const open = async (x) => { await page.goto('about:blank'); await page.goto(baseURL); const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(x); await page.waitForSelector(H + 'td[data-a="B14"]'); await page.waitForTimeout(500); };
  /* đo theo cỡ đã đặt trên thẻ, quy về mức phóng 100% */
  const st = () => page.evaluate((H) => { const z = parseFloat(getComputedStyle(document.querySelector(H + '.grid')).zoom) || 1, q = (s) => [...document.querySelectorAll(H + s)]; const o = {}; q('thead tr:last-child th:not(.corner)').slice(0, 9).forEach((e, i) => { o['ABCDEFGHI'[i]] = Math.round(e.getBoundingClientRect().width / z); }); q('tbody tr[data-r]').slice(0, 26).forEach((e) => { o[+e.dataset.r + 1] = Math.round(e.getBoundingClientRect().height / z); }); return o; }, H);
  const diff = (a, b) => Object.keys(a).filter((k) => Math.abs(a[k] - b[k]) > 1), say = (a, b) => diff(a, b).map((k) => `${k}: ${a[k]} → ${b[k]}`).join(', ');
  const drag = async (x, y, dx, dy) => { await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x + dx / 2, y + dy / 2, { steps: 3 }); await page.mouse.move(x + dx, y + dy, { steps: 3 }); await page.mouse.up(); await page.waitForTimeout(120); };
  const colB = (k) => page.locator(H + 'thead tr').last().locator('th:not(.corner)').nth(k).boundingBox(), rowB = (r) => page.locator(H + `tbody tr[data-r="${r - 1}"] > th`).boundingBox();
  const col = async (k, dx, off = -2) => { const b = await colB(k); await drag(b.x + b.width + off, b.y + 10, dx, 0); }, row = async (r, dy, off = -2) => { const b = await rowB(r); await drag(b.x + 12, b.y + b.height + off, 0, dy); };
  const td = (a) => page.locator(`${H}td[data-a="${a}"]`).first(), go = async (a) => { await page.locator(`${H}.namebox`).first().fill(a); await page.keyboard.press('Enter'); await page.waitForTimeout(80); };
  /** chạy một thao tác: chỉ các cột, hàng trong only được đổi; must = bắt buộc phải đổi; rồi Hoàn tác về đúng như cũ */
  const only = async (name, fn, may, must = false, undo = 1) => {
    const a = await st(); await fn(); const b = await st(), bad = diff(a, b).filter((k) => !may.includes(k)); expect.equal(bad.join(','), '', `${name}: đổi cả chỗ khác (${say(a, b)})`);
    if (must) expect.ok(may.every((k) => diff(a, b).includes(k)), `${name}: phải đổi được ${may} (${say(a, b) || 'không đổi gì'})`);
    for (let i = 0; i < undo; i++) { await page.keyboard.press('Control+z'); await page.waitForTimeout(100); } const c = await st(); expect.equal(say(a, c), '', `${name}: Hoàn tác không về như cũ`);
  };
  await open(f); const s0 = await st();

  step('Kéo từng cột rộng ra, hẹp lại; nắm ở hai bên vạch đều được');
  for (const k of [0, 1, 2, 3, 4, 5]) { const n = 'ABCDEF'[k]; await only(`cột ${n} rộng`, () => col(k, 18), [n], true); await only(`cột ${n} hẹp`, () => col(k, -14, 1), [n], true); }
  step('Kéo từng hàng cao, thấp: không cột nào, hàng nào khác đổi');
  for (const r of [1, 5, 9, 10, 13, 14, 15, 17, 20, 24]) { await only(`hàng ${r} cao`, () => row(r, 9), [String(r)], true); await only(`hàng ${r} thấp`, () => row(r, -6, 1), [String(r)], true); }
  step('Cột B rộng ra rồi thu lại, thu hẹp hơn nữa đều được');
  await col(1, 90); await col(1, -90); expect.equal(say(s0, await st()), '', 'thu lại đúng cỡ cũ'); await only('cột B hẹp hẳn', () => col(1, -150), ['B'], true);
  { const b = await st(); await page.keyboard.press('Control+z'); await page.keyboard.press('Control+z'); await page.waitForTimeout(150); expect.equal(say(b, await st()), ''); }
  step('Chọn cột C đến E rồi kéo: ba cột bằng nhau, cột khác yên');
  { const a = await colB(2), b = await colB(4); await only('ba cột', async () => { await page.mouse.move(a.x + 20, a.y + 10); await page.mouse.down(); await page.mouse.move(b.x + 20, b.y + 10, { steps: 5 }); await page.mouse.up(); await col(3, 40); const v = await st(); expect.ok(v.C === v.D && v.D === v.E, JSON.stringify(v)); }, ['C', 'D', 'E']); }
  step('Bấm đúp vạch: chỉ cột, hàng đó vừa khít');
  await go('H30'); { const b = await colB(1); await only('bấm đúp cột B', async () => { await page.mouse.dblclick(b.x + b.width - 2, b.y + 10); await page.waitForTimeout(150); }, ['B']); const r = await rowB(13); await only('bấm đúp hàng 13', async () => { await page.mouse.dblclick(r.x + 12, r.y + r.height - 3); await page.waitForTimeout(150); }, ['13']); }
  step('Đặt cỡ bằng số, kể cả nhỏ hơn nội dung');
  const inp = async (n, v) => { await page.locator(`.ribbon input[aria-label="${n}"]:visible`).first().fill(v); await page.keyboard.press('Enter'); await page.waitForTimeout(150); };
  await go('B14'); await only('Rộng 4 cm', async () => { await inp('Rộng', '4'); await go('B14'); }, ['B'], true); await only('Cao 1 cm', async () => { await inp('Cao', '1'); await go('B14'); }, ['14'], true);
  step('Gõ, xóa, định dạng: không cột nào đổi; chỉ hàng của ô đang sửa được cao thêm');
  const type = async (a, t) => { await go(a); await page.keyboard.type(t); await page.keyboard.press('Enter'); await page.waitForTimeout(200); };
  await only('gõ đơn giá', () => type('E14', '118000000'), []); await only('gõ dài hơn cột', () => type('B14', 'Tu van lap Bao cao kinh te - ky thuat va cac dich vu lien quan khac trong pham vi goi thau nay'), ['14']);
  await only('xóa nội dung', async () => { await go('A13:F15'); await page.keyboard.press('Delete'); await page.waitForTimeout(150); }, []);
  await only('chữ đậm', async () => { await go('A14:F15'); await page.keyboard.press('Control+b'); await page.waitForTimeout(250); }, [], false, 1);
  await only('chép dán', async () => { await go('B13'); await page.keyboard.press(K + '+c'); await go('B21'); await page.keyboard.press(K + '+v'); await page.waitForTimeout(300); }, ['21']);
  step('Lưu rồi mở lại: cỡ vừa kéo và mọi cỡ khác giữ nguyên');
  await go('H30'); await col(1, -70); await row(14, 10); const s1 = await st(); expect.deepEqual(diff(s0, s1).sort(), ['14', 'B']);
  const [dl] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('Control+s')]); const g = join(out, 'baogia-luu.xlsx'); await dl.saveAs(g); await open(g); expect.equal(say(s1, await st()), '', 'mở lại');
};
