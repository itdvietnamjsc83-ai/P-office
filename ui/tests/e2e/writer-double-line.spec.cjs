/* 28/12/2026 18:53 (W158) – viền đôi mảnh (0,25 pt, 0,5 pt) của bảng và khung đoạn phải thấy rõ HAI nét, không dính thành một nét đậm;
   lưu tệp vẫn ghi đúng nét đôi và độ dày đã chọn. */
const { join } = require('node:path'); const { execFileSync } = require('node:child_process'); const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'net-doi.docx'), g = join(out, 'net-doi-luu.docx');
  execFileSync('python3', ['-c', `import docx,sys
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
d=docx.Document()
def b(par,sides,sz):
    for s in sides:
        e=OxmlElement('w:'+s); e.set(qn('w:val'),'double'); e.set(qn('w:sz'),str(sz)); e.set(qn('w:space'),'1'); e.set(qn('w:color'),'000000'); par.append(e)
for sz in (2,4,6):
    t=d.add_table(3,4); q=OxmlElement('w:tblBorders'); b(q,('top','left','bottom','right','insideH','insideV'),sz); t._tbl.tblPr.append(q)
    d.add_paragraph(); p=d.add_paragraph('Đoạn có khung đôi'); q=OxmlElement('w:pBdr'); b(q,('top','left','bottom','right'),sz); p._p.get_or_add_pPr().append(q)
    d.add_paragraph()
d.save(sys.argv[1])`, f]);
  const H = '.doc-host:not([hidden]) ';
  // WebKit vẽ viền ở vị trí lẻ điểm ảnh nên chỉ rõ từ màn hình 2x trở lên (máy Mac đều là 2x): đo ở 2x
  if (process.env.PW_BROWSER === 'webkit') page = await page.context().browser().newPage({ deviceScaleFactor: 2 });
  await page.setViewportSize({ width: 1100, height: 1300 }); await W.openDocx(page, baseURL, f, /khung đôi/); await W.settle(page, 800);
  /** số nét tối cắt ngang qua một cạnh: ảnh chụp dải hẹp vuông góc với cạnh */
  const lines = async (x, y, v, k = 7) => {
    const png = await page.screenshot({ clip: v ? { x: x - 7, y, width: 7 + k, height: 2 } : { x, y: y - 7, width: 2, height: 14 } });
    return +execFileSync('python3', ['-c', `import sys,io
from PIL import Image
m=Image.open(io.BytesIO(sys.stdin.buffer.read())).convert('L'); m=m if sys.argv[1]=='1' else m.rotate(90,expand=True)
p=[max(m.getpixel((x,y)) for y in range(m.height))<110 for x in range(m.width)] # vạch chấm ranh giới đoạn không phải nét viền: phải tối cả bề ngang mới tính
print(sum(1 for i,v in enumerate(p) if v and not (i and p[i-1])))`, String(v)], { input: png }).toString();
  };
  const boxes = () => page.evaluate((H) => { const q = (e) => { const r = e.getBoundingClientRect(); return { l: r.left, t: r.top, r: r.right, b: r.bottom }; }; const b = document.querySelector(H + '.body-ed'); return { cell: [...b.querySelectorAll('table')].map((t) => q(t.rows[1].cells[1])), para: [...b.querySelectorAll('p')].filter((p) => /khung đôi/.test(p.textContent)).map(q) }; }, H);
  const check = async (name) => {
    const q = await boxes(); expect.equal(q.cell.length, 3); expect.equal(q.para.length, 3);
    for (const [i, c] of q.cell.entries()) for (const [s, x, y, v] of [['trên', (c.l + c.r) / 2, c.t, 0], ['dưới', (c.l + c.r) / 2, c.b, 0], ['trái', c.l, (c.t + c.b) / 2, 1], ['phải', c.r, (c.t + c.b) / 2, 1]]) expect.equal(await lines(Math.round(x), Math.round(y), v), 2, `${name}: bảng ${i + 1} cạnh ${s} phải là hai nét`);
    for (const [i, c] of q.para.entries()) for (const [s, x, y, v, k] of [['trên', c.r - 40, c.t, 0], ['dưới', c.r - 40, c.b, 0], ['trái', c.l, (c.t + c.b) / 2, 1, 3], ['phải', c.r, (c.t + c.b) / 2, 1]]) expect.equal(await lines(Math.round(x), Math.round(y), v, k), 2, `${name}: khung đoạn ${i + 1} cạnh ${s} phải là hai nét`);
  };
  step('Mở tệp có nét đôi 0,25 pt, 0,5 pt, 0,75 pt: cạnh nào cũng thấy hai nét'); await check('mở');
  step('Lưu rồi mở lại: vẫn là nét đôi, đúng độ dày trong tệp');
  await W.saveDocx(page, g);
  const xml = (p) => execFileSync('python3', ['-c', `import zipfile,re,sys
x=zipfile.ZipFile(sys.argv[1]).read('word/document.xml').decode(); print(sorted(set(re.findall(r'<w:(?:top|left|bottom|right|insideH|insideV) [^>]*w:val="double"[^>]*w:sz="(\\d+)"',x))), len(re.findall('w:val="double"',x))>=30)`, p]).toString().trim();
  expect.equal(xml(g), xml(f)); await W.openDocx(page, baseURL, g, /khung đôi/); await W.settle(page, 800); await check('mở lại');
};
