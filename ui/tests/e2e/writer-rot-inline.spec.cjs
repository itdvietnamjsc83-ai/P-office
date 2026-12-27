/* 27/12/2026 – báo cáo NCKT trang 126, 127: ảnh cùng dòng xoay 270° chừa chỗ theo khung chưa xoay nên đè chữ trên dưới và tràn đáy trang 600 px.
   Word chừa chỗ theo khung đã xoay. Kiểm cả xoay ảnh ngay trong Writer và lưu rồi mở lại. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'rot-inline.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_rot_inline.py'), f]);
  const look = () => page.evaluate(() => {
    const H = document.querySelector('.doc-host:not([hidden])'), pg = [...H.querySelectorAll('.body-sec > .sheet')].map((e) => e.getBoundingClientRect()), z = pg[0].width / 793.7;
    const txt = [...H.querySelectorAll('.body-ed > p')].filter((p) => p.textContent.trim()).map((p) => { const r = document.createRange(); r.selectNodeContents(p); return r.getBoundingClientRect(); });
    return [...H.querySelectorAll('.body-ed img')].map((i) => { const b = i.getBoundingClientRect(), k = pg.findIndex((p) => b.top < p.bottom); return { p: k + 1, w: Math.round(b.width / z), h: Math.round(b.height / z), under: Math.round((pg[k].bottom - b.bottom) / z), right: Math.round((pg[k].right - b.right) / z), hit: txt.filter((t) => t.bottom > b.top + 3 && t.top < b.bottom - 3).length }; });
  });
  const fine = async (what, size) => { const a = await look(); expect.equal(a.map((i) => `${i.w}x${i.h}`).join(), size, what + ': cỡ ảnh'); expect.ok(a.every((i) => i.under >= 70 && i.right >= 70 && i.hit === 0), `${what}: ảnh nằm trong lề, không đè chữ ${JSON.stringify(a)}`); return a; };
  step('Mở tệp: ảnh cao 230 mm sang trang 2, ảnh 100 mm vừa trang, không đè chữ, không méo');
  await W.openDocx(page, baseURL, f, /Đoạn sau ảnh 2/); await W.settle(page);
  const a = await fine('mở tệp', '454x869,189x378'); expect.equal(a[0].p, 2, 'ảnh lớn ở trang 2');
  step('Lưu rồi mở lại: giữ góc xoay và cỡ');
  const o = join(out, 'rot-inline-luu.docx'); await W.saveDocx(page, o); await page.goto('about:blank');
  await W.openDocx(page, baseURL, o, /Đoạn sau ảnh 2/); await W.settle(page); await fine('mở lại', '454x869,189x378');
};
