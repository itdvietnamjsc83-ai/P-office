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
};
