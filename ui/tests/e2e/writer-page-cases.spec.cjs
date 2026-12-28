/* 28/12/2026 18:46 (W159) – các tệp Word "khó đếm trang": đoạn ẩn, bảng lồng dài, dấu ngắt ở cuối, chuỗi "giữ với đoạn sau", khung nổi, nhiều section…
   Mỗi tệp: đúng số trang, không chữ nào nằm ngoài vùng chữ của trang; gõ ở cuối tệp thì chữ nằm trong một đoạn, Hoàn tác và lưu rồi mở lại vẫn
   đúng số trang ban đầu. Số trang đối chiếu với PDF do LibreOffice xuất; PART=1..3 để chạy từng phần. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process'); const W = require('./lib/wedit.cjs');
/** số trang khác 5 */
const PAGES = { ngat_roi_an: 6, ngat_cuoi: 6, ngat_ba: 8, trong_cuoi: 7, bang_cuoi: 6, hang_an: 6, anh_cuoi: 6, anh_cao: 6, hang_dai: 7, hang_cam: 4, tieu_de_cao: 3, giu_dong: 7, truoc_trang: 6, doan_dai: 6, dau_cao: 8, chan_cao: 7, ngang_an: 6, xen_kho: 8, hai_cot: 6, trang_le: 9, xoa_cuoi: 6, cach_truoc: 6, chu_to: 6, dong_nho: 6, kho_a5: 9, chi_an: 1, rong: 1, chi_bang: 3, gop_doc: 3, hinh_cuoi: 6, danh_sach: 8, ngat_cot: 6 };
/** chỗ tràn đúng như Word: ảnh cao hơn trang; đoạn trống trước dấu ngắt trang; hộp chữ cao hơn dòng đặt chính xác rất nhỏ */
const OVER_OK = ['anh_cao', 'ngat_cuoi', 'ngat_roi_an', 'dong_nho'];
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const dir = join(out, 'kho-dem-trang'), all = JSON.parse(execFileSync('python3', ['-I', join(__dirname, '..', 'fixtures', 'make_page_cases.py'), dir]));
  const errors = []; page.on('pageerror', (e) => errors.push(e.message)); const H = '.doc-host:not([hidden]) ';
  await page.setViewportSize({ width: 1300, height: 850 });
  const pages = () => page.evaluate((H) => { const n = document.querySelectorAll(H + '.body-sec > .sheet').length, t = /tổng (\d+)/.exec(document.querySelector(H + '.statusbar').textContent); return t && +t[1] === n ? n : `${n} trang giấy, thanh trạng thái ghi ${t?.[1]}`; }, H);
  const settled = async () => { for (let i = 0, was = null; i < 30; i++) { const n = String(await pages()) + await page.evaluate((H) => document.querySelector(H + '.body-ed').offsetHeight, H); if (n === was) return; was = n; await page.waitForTimeout(150); } };
  const open = async (f) => { await page.goto(baseURL); const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.click('button.launch.open')]); await ch.setFiles(f); await page.waitForSelector(H + '.body-ed', { timeout: 20000 }); await page.waitForTimeout(350); await settled(); };
  const bad = [];
  const part = +(process.env.PART ?? 0);
  for (const [i, c] of all.entries()) {
    if (part && i % 3 !== part - 1) continue; if (process.env.ONLY && !process.env.ONLY.split(',').includes(c.id)) continue;
    step(c.name); const want = PAGES[c.id] ?? 5, no = (m) => bad.push(`${c.id} (${c.name}): ${m}`);
    await open(join(dir, c.id + '.docx')); const n = await pages(); if (n !== want) no(`mở ra ${n} trang, đúng là ${want}`);
    const over = async (when) => { if (OVER_OK.includes(c.id)) return; const r = await W.inv(page); if (r.overflow.length) no(`${when}: ${r.overflow[0]}`); if (r.badPush.length) no(`${when}: khoảng đẩy sai ${r.badPush[0]}`); };
    await over('mở');
    await page.locator(H + '.body-ed').click({ position: { x: 100, y: 100 } }); await page.keyboard.press('ControlOrMeta+End'); await page.keyboard.type('Gõ cuối'); await settled();
    const t = await page.evaluate((H) => { const b = document.querySelector(H + '.body-ed'), s = getSelection().anchorNode, p = s?.parentElement?.closest('p, li, h1, h2, h3'); return { bare: [...b.childNodes].some((x) => x.nodeType === 3 && x.data.trim()), at: !!p && p.textContent.includes('Gõ cuối') && p.getClientRects().length > 0 }; }, H);
    if (t.bare) no('gõ ở cuối: chữ rơi ra ngoài mọi đoạn'); if (!t.at) no('gõ ở cuối: chữ không nằm trong đoạn đang thấy'); await over('gõ');
    await page.keyboard.press('ControlOrMeta+z'); await settled(); const u = await pages(); if (u !== n) no(`hoàn tác còn ${u} trang, trước ${n}`);
    const f = join(out, `luu-${c.id}.docx`); await W.saveDocx(page, f); await open(f); const r = await pages(); if (r !== n) no(`lưu rồi mở lại còn ${r} trang, trước ${n}`);
  }
  expect.deepEqual(bad, []); expect.deepEqual(errors, []);
};
