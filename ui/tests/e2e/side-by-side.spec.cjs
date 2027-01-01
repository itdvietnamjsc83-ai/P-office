/* C22 (31/12/2026): Xem › Cửa sổ › Xem song song với hai tab khác loại hoặc cùng loại trong một cửa sổ (Sheet, Slide, Writer).
   Bảng chọn, hai tài liệu cạnh nhau chung một Ribbon, bấm bên nào Ribbon theo bên đó, cuộn đồng bộ, thu phóng đúng bên, kéo đường chia,
   sang tab thứ ba rồi quay lại, đóng một tài liệu thì tự tắt, chỉ xem thì không đánh dấu chưa lưu. */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const A = '.doc-host.act', V = '.doc-host.vis', D = '.dlg[aria-label="Chia màn hình"]';
  const tab = (n) => page.click(`${A} nav.tabs button.tab:text-is("${n}")`);
  const btn = (l) => `${A} .ribbon button:has(.rb-label:text-is("${l}"))`;
  const rect = (s) => page.$eval(s, (e) => { const r = e.getBoundingClientRect(); return { x: r.left, y: r.top, w: r.width, h: r.height, r: r.right }; });
  const add = async (label, sel) => { await page.click('.doc-add'); await page.click(`.pop-menu button:has-text("${label}")`); await page.waitForSelector(`${A} ${sel}`); await page.waitForTimeout(300); };
  const names = () => page.$$eval('.doc-tab:not(.home) .dt-name', (e) => e.map((x) => x.textContent.trim()));
  const tabOf = (n) => page.click(`.doc-tab:not(.home) >> nth=${n}`);

  step('Sheet hai sổ: bảng liệt kê tab của cửa sổ này, chỉ có một sổ khác thì đánh dấu sẵn');
  await page.goto(baseURL + '#sheet'); await page.waitForSelector(`${A} .sheet-scroll`);
  await add('Bảng tính Sheet', '.sheet-scroll');
  const n0 = await names(); expect.equal(n0.length, 2);
  await tabOf(0); await tab('Xem'); await page.click(btn('Xem song song')); await page.waitForSelector(`${D} .sbs-doc input:checked`);
  expect.equal(await page.locator(`${D} section[aria-label^="Tab khác"] .sbs-doc`).count(), 1);
  await page.screenshot({ path: join(out, 'sbs-bang-chon.png') });
  await page.click(`${D} .btn.primary`); await page.waitForSelector(`${V} .sheet-scroll`);
  const a = await rect(`${A} .workspace`), v = await rect(`${V} .workspace`);
  expect.ok(Math.abs(a.w - v.w) < 3 && Math.abs(a.r - v.x) < 3 && Math.abs(a.y - v.y) < 2 && Math.abs(a.h - v.h) < 2, `hai bên bằng nhau, thẳng hàng ${JSON.stringify([a, v])}`);
  expect.equal(await page.locator('.doc-host:not([hidden]) .ribbon:visible').count(), 1, 'một Ribbon');
  expect.equal(await page.locator('.doc-host:not([hidden]) .statusbar:visible').count(), 1, 'một thanh trạng thái');
  await page.screenshot({ path: join(out, 'sbs-sheet.png') });

  step('Cuộn đồng bộ hai chiều; tắt thì cuộn riêng; bật lại cuộn cùng lượng');
  const L = '.doc-host.sbs-l .sheet-scroll:not(.idle)', R = '.doc-host.sbs-r .sheet-scroll:not(.idle)';
  const top = (s) => page.$eval(s, (e) => [e.scrollTop, e.scrollLeft]); const by = async (s, y, x = 0) => { await page.$eval(s, (e, [y, x]) => { e.scrollTop += y; e.scrollLeft += x; }, [y, x]); await page.waitForTimeout(250); };
  await page.waitForTimeout(300);
  await by(L, 300, 120); expect.deepEqual(await top(R), await top(L)); expect.ok((await top(L))[0] >= 290);
  await by(R, 200); expect.deepEqual(await top(L), await top(R));
  await page.click(btn('Cuộn đồng bộ')); const keep = await top(R); await by(L, -100); expect.deepEqual(await top(R), keep);
  await page.click(btn('Cuộn đồng bộ')); const l0 = (await top(L))[0]; await by(R, 100); expect.equal((await top(L))[0], l0 + 100);

  step('Ctrl + con lăn chỉ thu phóng tài liệu dưới con trỏ');
  const pct = () => page.$$eval('.st-pct', (e) => e.map((x) => x.textContent)); const z0 = await pct();
  const rr = await rect(R); await page.mouse.move(rr.x + 200, rr.y + 200); await page.keyboard.down('Control'); await page.mouse.wheel(0, -100); await page.keyboard.up('Control'); await page.waitForTimeout(300);
  const z1 = await pct(); expect.equal(z1[0], z0[0], 'bên trái giữ nguyên'); expect.ok(z1[1] !== z0[1], 'bên phải phóng: ' + z1);

  step('Bấm vào sổ bên phải: Ribbon theo sổ đó, vị trí hai bên đứng yên, gõ vào đúng sổ');
  const before = [await rect(L), await rect(R)];
  await page.mouse.click(rr.x + 200, rr.y + 200); await page.waitForSelector('.doc-host.act.sbs-r');
  expect.deepEqual([await rect(L), await rect(R)].map((r) => [Math.round(r.x), Math.round(r.y), Math.round(r.w)]), before.map((r) => [Math.round(r.x), Math.round(r.y), Math.round(r.w)]));
  expect.ok(!(await names()).some((n) => n.includes('•')), 'chỉ xem thì không đánh dấu chưa lưu');
  await page.keyboard.type('BÊN PHẢI'); await page.keyboard.press('Enter'); await page.waitForTimeout(300);
  expect.ok((await page.$eval(R, (e) => e.textContent)).includes('BÊN PHẢI') && !(await page.$eval(L, (e) => e.textContent)).includes('BÊN PHẢI'));
  expect.deepEqual((await names()).map((n) => n.includes('•')), [false, true]);

  step('Kéo đường chia, Đặt lại vị trí cửa sổ');
  const sp = await rect('.sbs-split'); await page.mouse.move(sp.x + 4, sp.y + 200); await page.mouse.down(); await page.mouse.move(sp.x - 250, sp.y + 200, { steps: 5 }); await page.mouse.up();
  expect.ok((await rect(L)).w < before[0].w - 200, 'trái hẹp lại'); await tab('Xem'); await page.click(btn('Đặt lại vị trí cửa sổ')); expect.ok(Math.abs((await rect(L)).w - before[0].w) < 2);

  step('Mở thêm tài liệu Writer: tab thứ ba hiện một mình; quay lại hai sổ vẫn song song');
  await add('Tài liệu Writer', '.body-ed'); expect.equal(await page.locator(V).count(), 0); expect.equal(await page.locator('.sbs-frame').count(), 0);
  const full = await rect(`${A} .workspace`); expect.ok(full.w > a.w * 1.9, 'chiếm hết bề ngang');
  await tabOf(0); await page.waitForSelector(V);
  await page.click('.sbs-frame button[aria-label="Tắt Xem song song"]'); await page.waitForSelector(V, { state: 'detached' });

  step('Writer cạnh Sheet: gõ trong Writer rồi bấm sang Sheet, kiểu chữ và số trang của Writer không đổi');
  await tabOf(2); await page.click(`${A} .body-ed`); await page.keyboard.type('Dòng một'); await page.waitForTimeout(300);
  const st = () => page.$eval('.doc-host .body-ed p', (e) => { const c = getComputedStyle(e); return [c.fontFamily, c.fontSize, c.lineHeight, e.getBoundingClientRect().height]; }); const s0 = await st();
  await tab('Xem'); await page.click(btn('Xem song song')); await page.waitForSelector(D); expect.equal(await page.locator(`${D} .sbs-doc input:checked`).count(), 0); expect.ok(await page.$eval(`${D} .btn.primary`, (b) => b.disabled));
  await page.locator(`${D} section[aria-label^="Tab khác"] .sbs-doc`).nth(0).click(); await page.locator(`${D} section[aria-label^="Tab khác"] .sbs-doc`).nth(1).click(); expect.equal(await page.locator(`${D} .sbs-doc input:checked`).count(), 1, 'trong một cửa sổ chọn một tài liệu');
  await page.click(`${D} .btn.primary`); await page.waitForSelector(`${V} .sheet-scroll`);
  await page.click('.sbs-frame .sbs-bar.r b'); await page.waitForSelector(`${V} .body-ed`); await page.waitForTimeout(300);
  expect.deepEqual(await st(), s0); await page.screenshot({ path: join(out, 'sbs-writer-sheet.png') });
  await page.click(`${V} .body-ed`); await page.waitForSelector(`${A} .body-ed`); await page.keyboard.press('End'); await page.keyboard.type(' thêm chữ'); expect.ok((await page.$eval(`${A} .body-ed`, (e) => e.textContent)).includes('thêm chữ'));

  step('Trang Tệp che cả hai tài liệu, Esc trở lại');
  await page.click(`${A} .tab.file`); await page.waitForSelector('.backstage'); expect.ok(await page.evaluate(() => !!document.elementFromPoint(innerWidth * 0.8, innerHeight / 2).closest('.backstage'))); await page.keyboard.press('Escape'); await page.waitForSelector('.backstage', { state: 'detached' });

  step('Slide cạnh Writer; đóng một tài liệu thì tự tắt');
  await add('Trình chiếu Slide', '.slide-stage'); await tab('Xem'); await page.click(btn('Xem song song')); await page.waitForSelector(D);
  await page.locator(`${D} section[aria-label^="Tab khác"] .sbs-doc`).nth(2).dblclick(); await page.waitForSelector(`${V} .body-ed`); await page.screenshot({ path: join(out, 'sbs-slide-writer.png') });
  await page.locator('.doc-tab:not(.home)').nth(3).locator('.dt-x').click();
  const no = page.locator('.dlg button:has-text("Không lưu")'); await page.waitForTimeout(300); if (await no.count()) await no.click();
  await page.waitForFunction(() => [...document.querySelectorAll('.toast')].some((t) => t.textContent.includes('Đã tắt Xem song song')));
  expect.equal(await page.locator(V).count(), 0); expect.equal(await page.locator('.sbs-frame').count(), 0);

  step('Sheet, Cùng tệp này: chia dọc rồi chia ngang từ bảng, ngăn cuộn riêng, bấm Chia để bỏ');
  await tabOf(0); await page.waitForSelector(`${A} .sheet-scroll`);
  for (const [kind, bar, gone] of [['Chia dọc', 'v', 'h'], ['Chia ngang', 'h', 'v']]) {
    await tab('Xem'); await page.click(btn('Xem song song')); await page.waitForSelector(D);
    await page.click(`${D} .sbs-kind:has-text("${kind}")`); const me = page.locator(`${D} section[aria-label="Cùng tệp này"] input`); if (!(await me.isChecked())) await me.click();
    await page.click(`${D} .btn.primary`); await page.waitForSelector(`${A} .split-bar.${bar}`); await page.waitForTimeout(300);
    expect.equal(await page.locator(`${A} .split-bar.${gone}`).count(), 0, kind); expect.equal(await page.locator(`${A} .sp-cell`).count(), 2);
    const c = await page.$$eval(`${A} .sp-cell`, (e) => e.map((x) => { const r = x.getBoundingClientRect(); return [r.width, r.height]; })), k = bar === 'v' ? 0 : 1; expect.ok(Math.abs(c[0][k] - c[1][k]) < 120, `${kind}: hai ngăn gần bằng nhau ${JSON.stringify(c)}`);
    await page.screenshot({ path: join(out, `sbs-sheet-cung-tep-${bar}.png`) });
    await page.click(btn('Chia')); await page.waitForSelector(`${A} .split-wrap`, { state: 'detached' });
  }
};
