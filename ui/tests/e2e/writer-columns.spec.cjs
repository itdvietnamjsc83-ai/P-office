/* Vùng chia cột đọc và ghi như Word: w:type của section là cách BẮT ĐẦU của chính section đó; w:cols w:num nằm ở sectPr của section
   nhiều cột. Kèm: đoạn trống sau bảng lồng cuối ô không chiếm chỗ, hàng tên nhóm "giữ với đoạn sau" không nằm một mình cuối trang. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');
const H = '.doc-host:not([hidden])';
const sects = (f) => JSON.parse(execFileSync('python3', ['-I', '-c', `
import zipfile,re,sys,json
x=zipfile.ZipFile(sys.argv[1]).read('word/document.xml').decode()
o=[]
for m in re.finditer(r'<w:sectPr.*?</w:sectPr>',x,re.S):
    t=re.search(r'<w:type [^>]*w:val="(\\w+)"',m[0]); n=re.search(r'<w:cols[^>]*w:num="(\\d+)"',m[0]); p=re.search(r'<w:cols[^>]*w:sep="1"',m[0])
    o.append([t[1] if t else 'nextPage', int(n[1]) if n else 1, bool(p)])
print(json.dumps(o))`, f]).toString());
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const f = join(out, 'columns.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_columns.py'), f]);
  const geo = () => page.evaluate((H) => {
    const ed = document.querySelector(H + ' .body-ed'), S = [...document.querySelectorAll(H + ' .sheet-ov')].map((p) => p.getBoundingClientRect());
    const pg = (y) => S.findIndex((p) => y >= p.top - 1 && y <= p.bottom + 1);
    const at = (t) => { const e = [...ed.querySelectorAll('p')].find((p) => p.textContent.startsWith(t)); if (!e) return null; const r = e.getClientRects()[0]; return { pg: pg(r.top), x: r.left, w: r.width, y: r.top }; };
    const rows = [...ed.querySelectorAll('table')].pop().rows;
    let alone = 0; for (let i = 0; i + 1 < rows.length; i++) { const a = rows[i], b = rows[i + 1]; if (a.textContent.startsWith('Nhóm:') && (b.classList.contains('pg-gap') || pg(a.getBoundingClientRect().top) !== pg(b.getBoundingClientRect().top))) alone++; }
    return { n: S.length, w: ed.getBoundingClientRect().width, a: at('Phần mở đầu'), c1: at('Cột đoạn 1'), c4: at('Cột đoạn 4'), s: at('Phần sau'), alone, cols: ed.querySelectorAll('.cols').length,
      hid: [...ed.querySelectorAll('td > table + p')].map((p) => p.getBoundingClientRect().height) };
  }, H);

  step('Mở tệp: hai cột nằm cùng trang với phần trước và phần sau');
  await W.openDocx(page, baseURL, f, /Cột đoạn 4/);
  const g = await geo();
  expect.equal(g.cols, 1, 'một vùng nhiều cột');
  expect.deepEqual([g.a.pg, g.c1.pg, g.c4.pg, g.s.pg], [0, 0, 0, 0], 'section Liên tục không sang trang');
  expect.ok(g.c4.x > g.c1.x + g.a.w / 2 && g.c1.w < g.a.w * 0.5, 'đoạn 4 ở cột phải');
  expect.ok(g.s.y > g.c1.y + 100, 'phần sau ở dưới vùng cột');
  step('Đoạn trống sau bảng lồng không chiếm chỗ; không hàng tên nhóm nào đứng một mình cuối trang');
  expect.ok(g.hid.every((h) => h < 1), `đoạn trống cao ${g.hid}`);
  expect.ok(g.n >= 3, 'bảng dài qua nhiều trang'); expect.equal(g.alone, 0, 'hàng tên nhóm bị bỏ lại');

  step('Sửa chữ trong cột rồi lưu: số cột và loại ngắt section giữ nguyên');
  await W.caretAt(page, /^Cột đoạn 1/); await page.keyboard.type(' Bổ sung.'); await W.settle(page, 500);
  const f1 = await W.saveDocx(page, join(out, 'columns-1.docx'));
  expect.deepEqual(sects(f1), sects(f)); 

  step('Bỏ chia cột, hoàn tác, làm lại rồi chia ba cột đoạn mở đầu');
  const cols = async (item) => { await page.click(`${H} nav.tabs button.tab:text-is("Bố cục")`); await page.click(`${H} .ribbon .rb-btn:has(.rb-label:text-is("Cột"))`); await page.click(`.pop-menu button:has-text("${item}") >> nth=0`); await W.settle(page, 600); };
  await cols('Một'); expect.equal((await geo()).cols, 0, 'đã bỏ cột');
  const f2 = await W.saveDocx(page, join(out, 'columns-2.docx'));
  expect.deepEqual(sects(f2).map((s) => s[1]), [1, 1, 1, 1], 'w:cols về một cột');
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 500); expect.equal((await geo()).cols, 1, 'hoàn tác trả lại cột');
  await W.caretAt(page, /^Phần sau/); await cols('Ba cột, có đường phân cách');
  const f3 = await W.saveDocx(page, join(out, 'columns-3.docx'));
  expect.deepEqual(sects(f3), [['nextPage', 1, false], ['continuous', 2, true], ['continuous', 3, true], ['continuous', 1, false], ['nextPage', 1, false]]);

  step('Mở lại tệp vừa lưu: vùng cột còn nguyên, cùng số trang');
  const b = await geo();
  await W.openDocx(page, baseURL, f3, /Cột đoạn 4/);
  const c = await geo();
  expect.equal(c.cols, 2); expect.equal(c.n, b.n, 'số trang');
  for (const k of ['a', 'c1', 'c4', 's']) expect.ok(Math.abs(c[k].x - b[k].x) < 1 && c[k].pg === b[k].pg, k);
};
