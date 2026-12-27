/* W127 (27/12/2026 21:48, tệp VTV_BCKS_ERP: "file gốc chữ là time như trên P.o là chữ Calibri"): phông nằm ở KIỂU BẢNG phải thắng phông mặc
   định của tệp, kể cả sau khi lưu và mở lại nhiều lần. W128 (22:12): tắt Lặp lại hàng tiêu đề phải ghi vào tệp, mở lại vẫn tắt. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const W = require('./lib/wedit.cjs');
const headers = (f) => +execFileSync('python3', ['-I', '-c', "import zipfile,re,sys;print(len(re.findall('<w:tblHeader',zipfile.ZipFile(sys.argv[1]).read('word/document.xml').decode())))", f]).toString();
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const H = '.doc-host:not([hidden])', f = join(out, 'kieu-bang.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_table_style_font.py'), f]);
  const fonts = () => page.evaluate((H) => { const of = (sel) => [...new Set([...document.querySelectorAll(H + ' .body-ed ' + sel)].flatMap((p) => { const w = document.createTreeWalker(p, 4), a = []; for (let t; (t = w.nextNode());) if (t.data.trim() && !t.parentElement.closest('.pg-gap')) a.push(getComputedStyle(t.parentElement).fontFamily.split(',')[0].replace(/"/g, '')); return a; }))]; return { cell: of('td p'), out: of('> p') }; }, H);
  const want = { cell: ['Times New Roman'], out: ['Calibri'] };
  step('Mở tệp: chữ trong bảng theo kiểu bảng (Times New Roman), ngoài bảng theo phông mặc định (Calibri)');
  await W.openDocx(page, baseURL, f, /./); await W.settle(page, 800); expect.deepEqual(await fonts(), want);
  const hdr = () => page.locator(`${H} .pg-ovl table.pg-hdr`).count(); expect.ok((await hdr()) > 0, 'có hàng tiêu đề lặp');
  let g = f;
  for (let i = 1; i <= 3; i++) {
    step(`Lưu, mở lại lần ${i}: phông không đổi`);
    g = await W.saveDocx(page, join(out, `kieu-bang-${i}.docx`)); expect.equal(headers(g), 1);
    await W.openDocx(page, baseURL, g, /./); await W.settle(page, 800); expect.deepEqual(await fonts(), want);
  }
  step('Tắt Lặp lại hàng tiêu đề, lưu, mở lại: tệp không còn đánh dấu lặp, trang sau không có hàng tiêu đề');
  await page.locator(`${H} .body-ed table td p`).first().click();
  await page.locator(`${H} .tabs button:text-is("Bố cục bảng"):visible`).first().click();
  await page.locator(`${H} .ribbon button:has-text("Lặp lại hàng tiêu đề")`).first().click(); await W.settle(page, 500); expect.equal(await hdr(), 0);
  g = await W.saveDocx(page, join(out, 'kieu-bang-tat.docx')); expect.equal(headers(g), 0);
  await W.openDocx(page, baseURL, g, /./); await W.settle(page, 800); expect.equal(await hdr(), 0); expect.deepEqual(await fonts(), want);
  step('Tệp ghi tắt tường minh (w:tblHeader w:val="0"): không lặp');
  const z = join(out, 'kieu-bang-val0.docx');
  execFileSync('python3', ['-I', '-c', "import zipfile,sys\na=zipfile.ZipFile(sys.argv[1]);b=zipfile.ZipFile(sys.argv[2],'w',8)\nfor n in a.namelist():\n  x=a.read(n)\n  if n=='word/document.xml': x=x.replace(b'<w:tblHeader/>',b'<w:tblHeader w:val=\"0\"/>')\n  b.writestr(n,x)\nb.close()", f, z]);
  await W.openDocx(page, baseURL, z, /./); await W.settle(page, 800); expect.equal(await hdr(), 0);
};
