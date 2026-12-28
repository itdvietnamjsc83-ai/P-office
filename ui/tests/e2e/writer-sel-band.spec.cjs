/* 28/12/2026 (W130) – Vùng bôi đen như Word: mỗi dòng một dải cao đều, đúng phần nội dung, không tràn lề, không tô khoảng trống giữa các đoạn;
   giống nhau trên bản Windows và bản Mac; theo đúng chỗ khi thu phóng, cuộn, đổi cỡ chữ; còn thấy khi đang gõ vào ô Cỡ chữ. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process'); const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'sel-band.docx');
  execFileSync('python3', ['-c', `import docx,sys
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH as A
d=docx.Document()
p=d.add_paragraph(); p.alignment=A.CENTER; p.add_run('Tiêu đề giữa trang').font.size=Pt(24)
p=d.add_paragraph(); p.alignment=A.JUSTIFY
for s,z in (('Dòng có chữ nhỏ ',9),('và chữ TO ',26),('xen kẽ nhau rồi lại chữ thường kéo dài tới hết dòng để xuống dòng thứ hai, tiếp tục nội dung bình thường cho đủ ba dòng văn bản trong đoạn này của tài liệu thử, thêm vài chữ nữa cho chắc.',12)): p.add_run(s).font.size=Pt(z)
d.add_paragraph('')
d.add_paragraph('Đoạn ngắn.')
t=d.add_table(2,2,style='Table Grid')
for c in t._cells: c.text='Ô bảng'
for i in range(120): d.add_paragraph('Đoạn số %d nội dung thử.'%i)
d.save(sys.argv[1])`, f]);
  await W.openDocx(page, baseURL, f, /Đoạn số 119/); await W.settle(page, 1000);
  const H = '.doc-host:not([hidden]) ';
  /** các dải đang vẽ và khung chữ của từng đoạn (tọa độ màn hình) */
  const read = () => page.evaluate((H) => {
    const q = (e) => { const r = e.getBoundingClientRect(); return { l: r.left, r: r.right, t: r.top, b: r.bottom }; };
    const ed = document.querySelector(H + '.body-ed'), g = document.createRange();
    return { ed: q(ed), bands: [...document.querySelectorAll(H + '.sel-bands > i')].map(q), text: [...ed.querySelectorAll(':scope > p')].slice(0, 5).map((p) => { g.selectNodeContents(p); return { box: q(p), rs: [...g.getClientRects()].filter((r) => r.width > 0).map((r) => ({ l: r.left, r: r.right, t: r.top, b: r.bottom })) }; }) };
  }, H);
  const inside = (bands, box) => bands.filter((b) => (b.t + b.b) / 2 > box.t - 2 && (b.t + b.b) / 2 < box.b + 2);
  const check = (s, zoom, what) => {
    const [title, para, empty, short] = s.text;
    for (const b of s.bands) expect.ok(b.l >= s.ed.l - 1.5 && b.r <= s.ed.r + 1.5, `${what}: dải tràn lề ${JSON.stringify(b)}`);
    const tb = inside(s.bands, title.box), tl = Math.min(...title.rs.map((r) => r.l)), tr = Math.max(...title.rs.map((r) => r.r));
    expect.equal(tb.length, 1, what + ': tiêu đề một dải'); expect.ok(Math.abs(tb[0].l - tl) < 2 && tb[0].r - tr < 20 * zoom, what + ': tiêu đề chỉ tô phần chữ');
    const pb = inside(s.bands, para.box); expect.ok(pb.length >= 2 && pb.length <= 4, `${what}: đoạn nhiều dòng, mỗi dòng một dải (${pb.length})`);
    for (let i = 1; i < pb.length; i++) { expect.ok(Math.abs(pb[i].t - pb[i - 1].b) < 1, what + ': các dòng nối khít'); expect.ok(Math.abs(pb[i].l - pb[0].l) < 1.5, what + ': thẳng mép trái'); }
    for (let i = 1; i < pb.length - 1; i++) expect.ok(Math.abs(pb[i].r - pb[0].r) < 1.5, what + ': dòng căn đều thẳng mép phải');
    const big = para.rs.reduce((a, r) => (r.b - r.t > a.b - a.t ? r : a)); expect.ok(pb[0].t <= big.t + 1 && pb[0].b >= big.b - 2, what + ': dòng có chữ to cao đều theo chữ to nhất');
    const eb = inside(s.bands, empty.box); expect.equal(eb.length, 1); expect.ok(eb[0].r - eb[0].l < 14 * zoom, what + ': đoạn trống chỉ một mẩu nhỏ');
    const sb = inside(s.bands, short.box); expect.equal(sb.length, 1); expect.ok(sb[0].t - eb[0].b > 2, what + ': khoảng trống giữa hai đoạn không tô');
  };
  const top = () => page.evaluate((H) => { document.querySelector(H + '.writer-scroll').scrollTop = 0; }, H);
  step('Chọn cả tài liệu: mỗi dòng một dải đều, không tràn lề, đoạn trống một mẩu nhỏ, vùng chọn của trình duyệt không hiện');
  await page.evaluate((H) => document.querySelector(H + '.body-ed').focus({ preventScroll: true }), H);
  await page.keyboard.press('ControlOrMeta+a'); await page.waitForTimeout(400); check(await read(), 1, '100%');
  expect.equal(await page.evaluate((H) => getComputedStyle(document.querySelector(H + '.body-ed p'), '::selection').backgroundColor, H), 'rgba(0, 0, 0, 0)');
  expect.equal(await page.locator(H + '.body-ed table[data-rsel]').count(), 1, 'bảng tô trọn ô');
  step('Cuộn xuống: vùng đang xem vẫn được tô, số dải không tăng theo độ dài tài liệu');
  await page.evaluate((H) => { const s = document.querySelector(H + '.writer-scroll'); s.scrollTop = s.scrollHeight * 0.6; }, H); await page.waitForTimeout(400);
  const vis = await page.evaluate((H) => { const v = document.querySelector(H + '.writer-scroll').getBoundingClientRect(), on = (r) => r.top > v.top + 5 && r.bottom < v.bottom - 5, B = [...document.querySelectorAll(H + '.sel-bands > i')].map((x) => x.getBoundingClientRect()); return { n: B.filter(on).length, p: [...document.querySelectorAll(H + '.body-ed > p')].filter((p) => on(p.getBoundingClientRect())).length, all: B.length }; }, H);
  expect.ok(vis.p > 5 && Math.abs(vis.n - vis.p) <= 1, 'mỗi đoạn đang thấy một dải ' + JSON.stringify(vis)); expect.ok(vis.all < 110, 'chỉ vẽ quanh vùng đang xem ' + vis.all);
  step('Đổi cỡ chữ: đang gõ trong ô Cỡ chữ vẫn thấy vùng chọn, dải theo cỡ mới');
  await top(); await page.waitForTimeout(300);
  await page.locator(H + '[aria-label="Cỡ chữ"]').first().focus(); await page.waitForTimeout(200); expect.ok((await read()).bands.length > 3, 'còn vùng chọn khi ở ô Cỡ chữ');
  await page.evaluate((H) => document.querySelector(H + '.body-ed').focus({ preventScroll: true }), H);
  await page.keyboard.press('ControlOrMeta+Shift+>'); await W.settle(page, 700); await top(); await page.waitForTimeout(300); check(await read(), 1.1, 'cỡ lớn hơn');
  step('Thu phóng 150% rồi 70%: dải theo đúng chữ');
  for (const [d, z] of [[10, 1.5], [-10, 0.7]]) {
    await page.evaluate(() => window.dispatchEvent(new CustomEvent('po-zoom', { detail: 'reset' })));
    for (let i = 0; i < Math.round(Math.abs(z - 1) * 10); i++) await page.evaluate((x) => window.dispatchEvent(new CustomEvent('po-zoom', { detail: x })), d);
    await W.settle(page, 500); await top(); await page.waitForTimeout(400);
    if (!(await page.locator(H + '.mp-wrap.mirrored').count())) check(await read(), z * 1.1, z * 100 + '%');
    else expect.ok(await page.evaluate((H) => { const c = document.querySelector(H + '.mp-cell').getBoundingClientRect(), B = [...document.querySelectorAll(H + '.sel-bands > i')].map((x) => x.getBoundingClientRect()).filter((x) => x.top >= c.top && x.bottom <= c.bottom && x.left >= c.left && x.right <= c.right); return B.length; }, H) > 8, 'lưới nhiều trang của bản Mac: có tô vùng chọn');
  }
  await page.evaluate(() => window.dispatchEvent(new CustomEvent('po-zoom', { detail: 'reset' }))); await W.settle(page, 500);
  step('Chọn một phần dòng: chỉ tô phần đã chọn, cao cả dòng; bấm chỗ khác thì hết');
  await page.evaluate((H) => { const p = document.querySelectorAll(H + '.body-ed > p')[1], w = document.createTreeWalker(p, 4), a = w.nextNode(); getSelection().setBaseAndExtent(a, 0, a, 4); }, H); await page.waitForTimeout(300);
  const one = await read(), big = one.text[1].rs.reduce((a, r) => (r.b - r.t > a.b - a.t ? r : a));
  expect.equal(one.bands.length, 1); expect.ok(one.bands[0].r - one.bands[0].l < 45 && one.bands[0].b - one.bands[0].t >= big.b - big.t - 2, 'chữ nhỏ trong dòng có chữ to: dải cao cả dòng');
  await page.evaluate((H) => { const t = document.createTreeWalker(document.querySelector(H + '.body-ed > p'), 4).nextNode(); getSelection().collapse(t, 2); }, H); await page.waitForTimeout(300); expect.equal((await read()).bands.length, 0);
};
