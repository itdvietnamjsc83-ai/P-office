/* Lệch trang so với Word (24/12/2026): Word cộng đúng số lẻ chiều cao dòng (cỡ 12 giãn đơn = 13,8 pt), trình duyệt cắt cụt mỗi dòng ~0,01 px và
   P.Office chỉ xét đáy nét chữ → trang thiếu chưa tới 1 px vẫn giữ thừa một dòng. Vùng chữ 689,4 pt chứa 49 dòng (50 dòng cần 690 pt),
   690,2 pt chứa đủ 50 dòng. Bảng ghi bề rộng 5.000 twip: hai cột cộng lại đúng 250 pt (trước đây hụt 1 px vì tính cả viền). */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  for (const [area, want] of [[689.4, 49], [690.2, 50]]) {
    step(`Vùng chữ ${area} pt: trang 1 có ${want} dòng`);
    const f = join(out, `page-fit-${want}.docx`);
    execFileSync('python3', ['-I', join(fixtures, 'make_page_fit.py'), f, String(area)]);
    await W.openDocx(page, baseURL, f, /DONG1 /);
    await W.settle(page, 800);
    const r = await page.evaluate(() => {
      const H = document.querySelector('.doc-host:not([hidden])');
      const p1 = H.querySelector('.sheet-ov').getBoundingClientRect(), ps = [...H.querySelectorAll('.body-ed p')].filter((p) => /^DONG/.test(p.textContent));
      const td = [...H.querySelectorAll('.body-ed td')], z = ps[0].getBoundingClientRect().width / parseFloat(getComputedStyle(ps[0]).width);
      return { n: ps.filter((p) => { const q = p.getBoundingClientRect(); return (q.top + q.bottom) / 2 < p1.bottom; }).length, w: td.reduce((a, c) => a + c.getBoundingClientRect().width, 0) / z };
    });
    expect.equal(r.n, want, 'số dòng ở trang 1');
    expect.ok(Math.abs(r.w - 250 * 96 / 72) < 0.35, `hai cột rộng đúng 250 pt (${(r.w * 0.75).toFixed(2)} pt)`);
  }
};
