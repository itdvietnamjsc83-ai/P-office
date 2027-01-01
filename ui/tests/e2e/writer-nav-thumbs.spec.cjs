/* 28/12/2026 (W131) – Dẫn hướng › Trang: ảnh thu nhỏ giống trang chính. Trước đây bảng dài vắt qua nhiều trang vẽ liền một mạch, đè cả lề
   trên, lề dưới, không có hàng tiêu đề lặp lại. So vị trí từng hàng bảng, từng đoạn trong ảnh với trang chính. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process'); const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'nav-thumbs.docx');
  execFileSync('python3', ['-c', `import docx,sys
from docx.oxml import OxmlElement
from docx.enum.section import WD_ORIENT, WD_SECTION
d=docx.Document()
d.sections[0].header.paragraphs[0].text='Đầu trang thử'
def table(n):
    t=d.add_table(n+1,3,style='Table Grid')
    for c,s in zip(t.rows[0].cells,('STT','Nội dung','Ghi chú')): c.text=s
    t.rows[0]._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
    for i in range(1,n+1):
        c=t.rows[i].cells; c[0].text=str(i); c[1].text='Hàng %d nội dung dài để xuống dòng trong ô bảng này '%i*(1+i%3); c[2].text='Ghi chú'
for i in range(6): d.add_paragraph('Đoạn đầu %d '%i*12)
table(110)
s=d.add_section(WD_SECTION.NEW_PAGE); s.orientation=WD_ORIENT.LANDSCAPE; s.page_width,s.page_height=s.page_height,s.page_width
d.add_paragraph('Trang ngang'); table(60)
d.save(sys.argv[1])`, f]);
  await W.openDocx(page, baseURL, f, /Trang ngang/); await W.settle(page, 1500);
  const H = '.doc-host:not([hidden]) ', n = await page.$$eval(H + '.body-sec > .sheet', (s) => s.length); expect.ok(n >= 8, 'đủ trang ' + n);
  await page.locator(H + 'button:text-is("Trang")').first().click();
  /** phần nhìn thấy trên trang k: chữ + mép trên của từng hàng bảng, đoạn; tọa độ theo trang */
  const cmp = async (k) => {
    await page.evaluate(([H, k]) => { const x = document.querySelector(`${H}.np-page[data-k="${k}"]`); x.parentElement.scrollTop = x.offsetTop - 10; }, [H, k]);
    await page.waitForFunction(([H, k]) => !!document.querySelector(`${H}.np-page[data-k="${k}"] .np-clone`), [H, k]); await page.waitForTimeout(150);
    return page.evaluate(([H, k]) => {
      const sh = document.querySelectorAll(H + '.body-sec > .sheet')[k].getBoundingClientRect(), box = document.querySelector(`${H}.np-page[data-k="${k}"] .np-box`).getBoundingClientRect();
      const W = parseFloat(document.querySelectorAll(H + '.body-sec > .sheet')[k].style.width), zr = sh.width / W, zt = box.width / W;
      const read = (root, o, z) => [...root.querySelectorAll('.ed > p, .ed tr:not(.pg-gap):not([data-pogap])')].map((e) => { const r = e.getBoundingClientRect(); return { s: e.textContent.trim().slice(0, 24), t: (r.top - o.top) / z, b: (r.bottom - o.top) / z, l: (r.left - o.left) / z, w: r.width / z }; }).filter((x) => x.s && x.b > 5 && x.t < sh.height / zr - 5 && x.b - x.t > 1);
      return { real: read(document.querySelector(H + '.body-sec'), sh, zr), thumb: read(document.querySelector(`${H}.np-page[data-k="${k}"] .mpm-sec`), box, zt), h: sh.height / zr, bh: box.height / zt };
    }, [H, k]);
  };
  const check = async (k) => {
    const { real, thumb, h, bh } = await cmp(k); expect.ok(Math.abs(h - bh) < 6, `trang ${k + 1}: đúng khổ giấy ${h} ${bh}`);
    const key = (x) => x.s + '|' + Math.round(x.l / 20), T = new Map(thumb.map((x) => [key(x), x])); let rows = 0;
    for (const r of real) { const t = T.get(key(r)); expect.ok(t, `trang ${k + 1}: ảnh thiếu "${r.s}"`); expect.ok(Math.abs(t.t - r.t) < 4 && Math.abs(t.b - r.b) < 4 && Math.abs(t.w - r.w) < 6, `trang ${k + 1} "${r.s}": lệch ${JSON.stringify([r, t])}`); rows++; }
    return { rows, head: thumb.filter((x) => x.s.startsWith('STT')).length };
  };
  step('Bảng dài, trang dọc và trang ngang: mỗi hàng trong ảnh thu nhỏ nằm đúng chỗ như trang chính, có hàng tiêu đề lặp lại');
  let heads = 0; for (let k = 0; k < n; k++) { const r = await check(k); expect.ok(r.rows > 2); heads += r.head > 0; } expect.ok(heads >= n - 2, `hàng tiêu đề lặp lại ở ${heads}/${n} trang`);
  step('Chọn cả tài liệu: ảnh thu nhỏ không bị tô màu chọn; sửa tài liệu thì ảnh vẽ lại');
  await page.evaluate((H) => document.querySelector(H + '.body-ed').focus({ preventScroll: true }), H); await page.keyboard.press('ControlOrMeta+a'); await page.waitForTimeout(300);
  await page.keyboard.press('ControlOrMeta+b'); await W.settle(page, 2500);
  expect.equal(await page.locator(H + '.np-clone [data-rsel]').count(), 0); await check(2);
  await W.caretAt(page, /^Đoạn đầu 0/, 'start'); await page.keyboard.type('MỚI '); await W.settle(page, 2000);
  await cmp(0); expect.match(await page.locator(H + '.np-page[data-k="0"] .np-ed > p').first().textContent(), /^MỚI /);
};
