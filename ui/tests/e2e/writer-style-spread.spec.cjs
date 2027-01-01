/* 28/12/2026 18:48 (W157) – cửa sổ rộng thì thư viện Kiểu trên Ribbon tự giãn ngang hết chỗ trống, bày thêm kiểu dựng sẵn; chỉ khi hết chỗ mới xuống hàng rồi cuộn. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process'); const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const mk = (n) => { const f = join(out, `kieu-${n}.docx`); execFileSync('python3', ['-c', `import docx,sys
from docx.enum.style import WD_STYLE_TYPE
d=docx.Document(); d.add_paragraph('Văn bản thử kiểu')
names=['Đề mục La Mã','Đề mục A','Đề mục a','Gạch đầu dòng','Dấu cộng','Dấu chấm','Căn cứ','Kính gửi','Tên bảng','Tên hình','Chữ trong bảng','Đầu cột','Ghi chú','Nơi nhận','Chữ ký','Quốc hiệu','Tiêu ngữ','Trích yếu','Số ký hiệu','Thân văn bản','Trích dẫn luật','Điều','Khoản','Điểm','Phụ lục','Mục con','Chú thích','Công thức','Mã nguồn','Nhấn mạnh']
for i,s in enumerate(names[:int(sys.argv[2])]):
    x=d.styles.add_style(s,WD_STYLE_TYPE.PARAGRAPH); x.base_style=d.styles['Normal']; x.quick_style=True; x.hidden=False; x.font.bold=i%3==0; x.font.italic=i%5==1
    d.add_paragraph('Dòng '+s,style=s)
d.save(sys.argv[1])`, f, String(n)]); return f; };
  const G = '.doc-host:not([hidden]) .rb-gal-wrap .rb-gallery';
  const at = async (w) => { await page.setViewportSize({ width: w, height: 620 }); await page.waitForTimeout(350); if (process.env.SHOT) await page.screenshot({ path: `${process.env.SHOT}-${w}.png`, clip: { x: 0, y: 0, width: w, height: 190 } });
    return page.locator(G).first().evaluate((g) => { const rb = g.closest('.ribbon'), k = [...g.children], rows = new Set(k.map((b) => b.offsetTop)).size; return { w: g.offsetWidth, n: k.length, rows, scroll: g.scrollHeight > g.clientHeight + 1, over: rb.scrollWidth > rb.clientWidth + 1, spare: rb.clientWidth - 8 - [...rb.children].reduce((s, e) => s + e.offsetWidth, 0) }; }); };
  let env = process.env.SHOT; const shot = (s) => { if (env) process.env.SHOT = env + s; };

  step('Tài liệu mới: màn hình càng rộng càng bày nhiều kiểu, luôn gọn một hàng, không phải cuộn');
  shot('-it'); await page.setViewportSize({ width: 1280, height: 620 }); await page.goto(baseURL); await page.click('.launch-writer'); await page.waitForSelector('.body-ed'); await page.waitForTimeout(500);
  const a = await at(1280), b = await at(1600), c = await at(1920), d = await at(2560); const all = JSON.stringify([a, b, c, d]);
  expect.equal(a.w, 330, 'cửa sổ hẹp giữ bề rộng cũ ' + all); expect.ok(b.w > a.w && c.n > b.n - 1 && d.n > c.n, all); for (const x of [b, c, d]) expect.ok(x.rows === 1 && !x.scroll && !x.over, all);
  expect.ok(await page.locator(`${G} button:has-text("Heading 6")`).count(), 'bày Heading 6 trên màn hình rộng');
  await page.click('.doc-host:not([hidden]) .body-ed'); await page.keyboard.type('Đề mục sáu'); await page.click(`${G} button:has-text("Heading 6")`); await page.waitForTimeout(200);
  expect.equal(await page.locator(`${G} button.on`).textContent(), 'Heading 6', 'bấm kiểu bày thêm thì áp được: ' + await page.$eval('.doc-host:not([hidden]) .body-ed', (e) => e.innerHTML.slice(0, 300)));
  const back = await at(1280); expect.deepEqual([back.w, back.n], [a.w, a.n], 'thu cửa sổ lại như cũ');

  step('Tệp có rất nhiều kiểu: thư viện lấp hết chỗ trống, còn thiếu mới xuống hàng và cuộn');
  shot('-nhieu'); await W.openDocx(page, baseURL, mk(30), /Nhấn mạnh/); await W.settle(page, 500);
  const r = []; for (const w of [1280, 1600, 1920, 2560]) r.push(await at(w)); const t = JSON.stringify(r);
  expect.ok(r[1].w > r[0].w && r[2].w > r[1].w && r[3].w > r[2].w, t); for (const x of r.slice(1)) expect.ok(!x.over && Math.abs(x.spare) <= 12, 'không còn trống bên phải: ' + t); expect.ok(r[0].scroll && r[3].rows < r[0].rows, t);
};
