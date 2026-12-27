/* Góp ý 11:40 18/12/2026: bấm vào ô thì khung ô hiện mờ quá – phải đậm như Excel (khung 2px đè lên đường lưới);
   chọn nhiều ô thì cả vùng có viền đậm, ô hiện hành trong vùng không có khung riêng. */
const { join } = require('node:path');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  await page.goto(baseURL + '#sheet:Vien_chon.xlsx');
  await page.waitForSelector('.cells td');
  const G = '.doc-host:not([hidden]) .sheet-scroll:not(.pane)';
  const td = (a) => page.locator(`${G} td[data-a="${a}"]`);
  const st = (a) => td(a).evaluate((e) => { const s = getComputedStyle(e); return { ow: s.outlineWidth, os: s.outlineStyle, oo: s.outlineOffset, z: s.zIndex, bs: s.boxShadow }; });
  step('Bấm C3 → khung 2px liền, đè lên đường lưới (lệch -1px), nổi trên ô bên cạnh');
  await td('C3').click();
  let s = await st('C3');
  expect.equal(s.ow, '2px'); expect.equal(s.os, 'solid'); expect.equal(s.oo, '-1px'); expect.equal(s.z, '3');
  step('Shift+bấm E6 → vùng C3:E6 viền đậm 2px ở cạnh ngoài, ô hiện hành không có khung riêng');
  await td('E6').click({ modifiers: ['Shift'] });
  s = await st('C3');
  expect.equal(s.os, 'none', 'ô hiện hành trong vùng');
  expect.match(s.bs, /2px/, 'C3 có viền trên/trái');
  expect.match((await st('E6')).bs, /-2px/, 'E6 có viền dưới/phải');
  expect.equal((await st('D4')).bs, 'none', 'ô giữa vùng không viền');
  await page.screenshot({ path: join(out, 'sheet-select-border.png'), clip: { x: 0, y: 150, width: 700, height: 300 } });
  step('Ô gộp (27/12/2026 22:20: "chọn vào nó không tô đậm như đối với ô đơn"): khung đủ bốn cạnh, nền và nút kéo như ô thường');
  await td('C8').click(); const one = await st('C8'), bg = await td('C8').evaluate((e) => getComputedStyle(e).backgroundColor);
  for (const [a, b] of [['G8', 'G9'], ['C12', 'D12'], ['C14', 'D16']]) {
    await td(a).click(); await td(b).click({ modifiers: ['Shift'] });
    await page.locator('.ribbon .rb-split:has(.rb-label:text-is("Gộp & căn giữa")) button').first().click();
    await td('A1').click(); await td(a).click(); s = await st(a);
    expect.deepEqual([s.ow, s.os, s.oo, s.z, s.bs], [one.ow, one.os, one.oo, one.z, one.bs], a);
    expect.equal(await td(a).evaluate((e) => getComputedStyle(e).backgroundColor), bg, a + ' nền');
    expect.equal(await td(a).locator('.fill-handle').count(), 1, a + ' nút kéo');
  }
  step('Vùng chọn kết thúc ở ô gộp: đủ cạnh dưới, cạnh phải và nút kéo');
  await td('B13').click(); await td('C14').click({ modifiers: ['Shift'] });
  s = await td('C14').evaluate((e) => [e.classList.contains('sb-b'), e.classList.contains('sb-r'), !!e.querySelector('.fill-handle')]);
  expect.deepEqual(s, [true, true, true]);
  step('Bấm chuột phải vào ô gộp, đi tới ô gộp bằng phím mũi tên: vẫn đủ khung và nút kéo');
  await td('A1').click(); await td('G8').click({ button: 'right' }); await page.keyboard.press('Escape');
  for (const go of [async () => {}, async () => { await td('F8').click(); await page.keyboard.press('ArrowRight'); }]) {
    await go(); s = await st('G8'); expect.deepEqual([s.ow, s.os, s.bs], [one.ow, one.os, one.bs]); expect.equal(await td('G8').locator('.fill-handle').count(), 1);
  }
};
