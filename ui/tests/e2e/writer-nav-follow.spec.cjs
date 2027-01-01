/* 28/12/2026 18:30 (W155, W156) – ngăn Dẫn hướng chạy theo trang như Word: cuộn tới Điều nào thì dòng của Điều đó được tô và danh sách tự trượt theo;
   chữ trong ngăn không đậm, giữ nguyên in hoa, chữ thường. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process'); const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'nav-follow.docx');
  execFileSync('python3', ['-c', `import docx,sys
d=docx.Document(); n=0
for c in range(1,5):
    d.add_heading('CHƯƠNG %d. QUY ĐỊNH CHUNG'%c,1)
    for i in range(15):
        n+=1; d.add_heading('Điều %d. Nội dung quản lý'%n,2)
        for k in range(5): d.add_paragraph('Khoản %d của điều %d quy định chi tiết việc tổ chức thực hiện. '%(k+1,n)*4)
d.save(sys.argv[1])`, f]);
  await page.setViewportSize({ width: 1300, height: 760 }); await W.openDocx(page, baseURL, f, /Điều 60\./); await W.settle(page, 1500);
  const H = '.doc-host:not([hidden]) ';
  if (!(await page.$(H + '.nav-list'))) { await page.click(`${H}nav.tabs button.tab:text-is("Xem")`); await page.locator(`${H}.ribbon .rb-btn:has(.rb-label:text-is("Ngăn dẫn hướng")), ${H}.ribbon .rb-btn:has(.rb-label:text-is("Dẫn hướng"))`).first().click(); }
  await page.waitForSelector(H + '.nav-list button');
  const cur = () => page.evaluate((H) => { const l = document.querySelectorAll(H + '.nav-list button.cur'), b = l[0]?.getBoundingClientRect(), p = document.querySelector(H + '.nav-pane').getBoundingClientRect(); return l.length === 1 ? { t: l[0].querySelector('.nav-t').textContent, seen: b.top >= p.top && b.bottom <= p.bottom } : { n: l.length }; }, H);
  const wheel = async (dy) => { const b = await page.locator(H + '.writer-scroll').boundingBox(); await page.mouse.move(b.x + b.width / 2, b.y + 300); await page.mouse.wheel(0, dy); await page.waitForTimeout(160); };
  /** đề mục đúng ra phải tô: đề mục cuối cùng đã tới đầu vùng xem */
  const want = () => page.evaluate((H) => { const v = document.querySelector(H + '.writer-scroll').getBoundingClientRect().top; return [...document.querySelectorAll(H + '.body-ed :is(h1,h2)')].filter((h) => h.getBoundingClientRect().top <= v + 64).pop()?.textContent; }, H);

  step('Lăn chuột xuống rồi lên: dòng được tô nhảy theo từng Điều, luôn nằm trong tầm nhìn của ngăn');
  await page.locator(H + '.body-ed p').first().click(); await page.waitForTimeout(200); expect.match((await cur()).t, /^Điều 1\./, 'bấm chuột thì theo con trỏ');
  const seen = new Set();
  for (let i = 0; i < 26; i++) { await wheel(i < 20 ? 700 : -900); let c = await cur(), w = await want(); for (let t = 0; t < 10 && c.t !== w; t++) { await page.waitForTimeout(80); c = await cur(); w = await want(); } expect.equal(c.t, w, `lượt cuộn ${i}`); expect.ok(c.seen, 'dòng được tô nằm trong ngăn: ' + c.t); seen.add(c.t); }
  expect.ok(seen.size >= 12, 'dòng được tô có chạy: ' + seen.size);

  step('Bấm một Điều trong ngăn: đúng dòng đó được tô; cuộn hết tài liệu: tô Điều cuối');
  const far = page.locator(H + '.nav-list button:has-text("Điều 41.")'); await far.click(); await page.waitForTimeout(1200); expect.match((await cur()).t, /^Điều 41\./);
  for (let i = 0; i < 4; i++) await wheel(400); expect.equal((await cur()).t, await want());
  // lăn một phát thật xa: chờ khung cuộn đứng yên ở cuối rồi mới xét
  const end = async () => { for (let i = 0, was = -1; i < 20; i++) { const y = await page.evaluate((H) => document.querySelector(H + '.writer-scroll').scrollTop, H); if (y === was) return; was = y; await wheel(200000); } };
  await end(); expect.match((await cur()).t, /^Điều 60\./);
  expect.ok(await page.evaluate((H) => { const a = document.querySelector(H + '.nav-search').getBoundingClientRect(), p = document.querySelector(H + '.nav-pane').getBoundingClientRect(); return a.top >= p.top && a.bottom <= p.bottom; }, H), 'ô tìm trong ngăn không trôi theo danh sách');

  step('Thu gọn Chương 4: đang xem trong chương thì tô dòng Chương 4');
  await page.locator(H + '.nav-list button:has-text("CHƯƠNG 4") .nav-tw').click(); await page.waitForTimeout(150); expect.match((await cur()).t, /^CHƯƠNG 4/);
  await page.locator(H + '.nav-list button:has-text("CHƯƠNG 4") .nav-tw').click();

  step('Chữ trong ngăn không đậm; in hoa vẫn in hoa, chữ thường vẫn chữ thường');
  const st = await page.$$eval(H + '.nav-list button', (l) => l.map((b) => [getComputedStyle(b.querySelector('.nav-t')).fontWeight, b.querySelector('.nav-t').textContent]));
  expect.ok(st.every(([w]) => +w <= 400), 'độ đậm: ' + [...new Set(st.map((x) => x[0]))]); expect.equal(st[0][1], 'CHƯƠNG 1. QUY ĐỊNH CHUNG'); expect.equal(st[1][1], 'Điều 1. Nội dung quản lý');

  step('Thẻ Trang: khung chọn cũng chạy theo trang đang xem');
  await page.locator(H + '.nav-tabs button:text-is("Trang"), ' + H + '.nav-pane button:text-is("Trang")').first().click(); await page.waitForTimeout(300);
  for (const y of [-200000, 3000, 4000]) { await wheel(y); const at = () => page.evaluate((H) => { const v = document.querySelector(H + '.writer-scroll').getBoundingClientRect(), on = document.querySelector(H + '.np-page.on'), q = on.getBoundingClientRect(), l = document.querySelector(H + '.nav-pages').getBoundingClientRect(); const a = [...document.querySelectorAll(H + '.body-sec > .sheet')].map((s) => { const r = s.getBoundingClientRect(); return Math.min(r.bottom, v.bottom) - Math.max(r.top, v.top); }); return { on: +on.dataset.k, want: a.indexOf(Math.max(...a)), vis: q.bottom > l.top && q.top < l.bottom }; }, H); let r = await at(); for (let t = 0; t < 10 && r.on !== r.want; t++) { await page.waitForTimeout(80); r = await at(); } expect.equal(r.on, r.want); expect.ok(r.vis); }

  step('Xem nhiều trang cạnh nhau: tô Điều đầu tiên nhìn thấy');
  await page.locator(H + '.nav-pane button:text-is("Đề mục")').first().click(); await page.click(`${H}nav.tabs button.tab:text-is("Xem")`); await page.locator(H + '.ribbon button:has(.rb-label:text-is("Nhiều trang"))').first().click(); await page.waitForTimeout(1200);
  await wheel(700); await wheel(300);
  // bản Mac bày trang bằng bản sao: tìm đề mục trong đúng thứ đang hiện trên màn hình
  const m = await page.evaluate((H) => { const v = document.querySelector(H + '.writer-scroll').getBoundingClientRect(), mir = document.querySelector(H + '.mp-cell'); const vis = (h) => { const r = h.getBoundingClientRect(), c = h.closest('.mp-cell')?.getBoundingClientRect(); return r.height && r.bottom > v.top && r.top < v.bottom - 4 && (!c || (r.top >= c.top && r.bottom <= c.bottom)); }; return [...(mir ? document.querySelectorAll(H + '.mp-cell :is(h1,h2)') : document.querySelectorAll(H + '.body-ed :is(h1,h2)'))].find(vis)?.textContent; }, H);
  let c1 = await cur(); for (let t = 0; t < 10 && c1.t !== m; t++) { await page.waitForTimeout(80); c1 = await cur(); }
  expect.equal(c1.t, m);
};
