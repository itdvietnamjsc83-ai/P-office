/* W147 (28/12/2026): bìa hồ sơ dùng ký tự của Wingdings, Wingdings 2, Wingdings 3, Webdings, Symbol không được hiện ô vuông – phông ký hiệu đi kèm ứng dụng nên máy nào cũng đủ;
   hộp Ký hiệu có nhóm theo từng phông và nhóm hoa văn trang bìa; lưu mở lại giữ đúng phông + mã. */
const { join } = require('path'); const { execFileSync } = require('child_process'); const W = require('./lib/wedit.cjs');
const PY = `
import sys, zipfile
R=lambda f,t,h=None: '<w:r><w:rPr><w:rFonts w:ascii="%s" w:hAnsi="%s"/><w:sz w:val="40"/></w:rPr>%s</w:r>'%(f,h or f,t)
S=lambda f,c: '<w:sym w:font="%s" w:char="F0%02X"/>'%(f,c)
P=lambda x: '<w:p><w:pPr><w:jc w:val="center"/></w:pPr>%s</w:p>'%x
b=P(R('Times New Roman','<w:t>BÁO CÁO</w:t>'))
b+=P(''.join(R('Times New Roman',S('Wingdings',c)) for c in (0x96,0x97,0x98,0x99,0x9a,0x9b,0x26,0xfe)))
for f,cs in (('Wingdings 2',(0x61,0x62,0xf3,0xf8)),('Wingdings 3',(0x7d,0x22,0x9d)),('Webdings',(0x48,0x59,0xfc)),('Symbol',(0x61,0x53,0xa8))): b+=P(''.join(R('Times New Roman',S(f,c)) for c in cs))
b+=P(R('Wingdings','<w:t>'+chr(0x99)[:0]+'\\uf096\\uf097ü</w:t>'))+P(R('Times New Roman','<w:t>\\uf098</w:t>','Wingdings'))+P(R('Times New Roman','<w:t>A \\U0001F65E\\U0001F65C B</w:t>'))
x='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'+b+'<w:sectPr><w:pgSz w:w="11907" w:h="16840"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>'
z=zipfile.ZipFile(sys.argv[1],'w')
z.writestr('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
z.writestr('_rels/.rels','<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
z.writestr('word/document.xml',x); z.close()
`;
const FONTS = ['Wingdings', 'Wingdings 2', 'Wingdings 3', 'Webdings', 'Symbol'];
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'kyhieu.docx'); execFileSync('python3', ['-c', PY, f]); await page.setViewportSize({ width: 1200, height: 900 });
  await W.openDocx(page, baseURL, f, /BÁO CÁO/); await W.settle(page, 300);
  const H = '.doc-host:not([hidden]) ';
  /** ký tự vẽ ra không phải ô vuông / không trống: so với hình của mã chắc chắn không phông nào có */
  const bad = (sel) => page.evaluate((q) => { const cv = document.createElement('canvas'); cv.width = cv.height = 60; const g = cv.getContext('2d', { willReadFrequently: true });
    const pic = (ff, t) => { g.clearRect(0, 0, 60, 60); g.font = `32px ${ff}`; g.fillText(t, 8, 42); return Array.from(g.getImageData(0, 0, 60, 60).data).filter((_, i) => i % 4 === 3).map((v) => (v > 99 ? 1 : 0)).join(''); };
    return Array.from(document.querySelectorAll(q)).filter((e) => { const ff = getComputedStyle(e).fontFamily, a = pic(ff, e.textContent); return !a.includes('1') || a === pic(ff, '\u{10FFFE}') || a === pic(ff, '\uf8f0'); }).map((e) => e.dataset.symf + ':' + (e.dataset.symc || e.dataset.symu || e.title)); }, sel);

  step('Mở tệp: năm phông ký hiệu đi kèm đã nạp, mọi ký hiệu có hình');
  expect.deepEqual(await page.evaluate((fs) => fs.filter((x) => !Array.from(document.fonts).some((k) => k.family.replace(/"/g, '') === x && k.status === 'loaded')), FONTS.slice(0, 4)), []);
  expect.ok((await page.locator(H + '.body-ed .sym').count()) >= 26, 'số ký hiệu: ' + await page.locator(H + '.body-ed .sym').count()); expect.deepEqual(await bad(H + '.body-ed .sym'), []);
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT + '1.png' });
  step('Hộp Ký hiệu: đủ nhóm, không ô nào trống hay ô vuông');
  await page.locator(H + '.body-ed p').first().click(); await page.keyboard.press('End'); await page.click(`nav.tabs button.tab:text-is("Chèn")`); await page.locator('.ribbon button').filter({ hasText: /^Ký hiệu$/ }).last().click();
  const box = page.locator('.dlg select').first();
  for (const n of ['Hoa văn trang bìa', 'Ngôi sao', 'Mũi tên đậm', 'Văn phòng, liên hệ', ...FONTS]) { await box.selectOption(n); expect.ok((await page.locator('.sym-grid button').count()) > 25, n); expect.deepEqual(await bad('.sym-grid button'), [], n); if (process.env.SHOT && (n === 'Hoa văn trang bìa' || n === 'Wingdings')) await page.screenshot({ path: process.env.SHOT + n[0] + '.png' }); }
  await box.selectOption('Wingdings'); await page.locator('.sym-grid button[title="Wingdings: 150"]').dblclick(); await box.selectOption('Hoa văn trang bìa'); await page.locator('.sym-grid button').first().dblclick(); await page.locator('.dlg button', { hasText: 'Đóng' }).last().click();
  if (process.env.SHOT) { await page.screenshot({ path: process.env.SHOT + '9.png' }); console.log(await page.locator(H + '.body-ed').evaluate((e) => e.innerHTML.slice(0, 700))); }
  expect.equal(await page.locator(H + '.body-ed p').first().locator('.sym').count(), 2);
  step('Lưu DOCX rồi mở lại: đúng phông và mã');
  const g = await W.saveDocx(page, join(out, 'kyhieu2.docx')), xml = execFileSync('python3', ['-c', 'import sys,zipfile;print(zipfile.ZipFile(sys.argv[1]).read("word/document.xml").decode())', g], { maxBuffer: 1e8 }).toString();
  for (const x of ['w:font="Wingdings" w:char="F096"', 'w:font="Wingdings" w:char="F0FE"', 'w:font="Wingdings 2" w:char="F0F3"', 'w:font="Wingdings 3" w:char="F07D"', 'w:font="Webdings" w:char="F048"', 'w:font="Symbol" w:char="F061"']) expect.ok(xml.includes(x), x);
  expect.equal((xml.match(/w:char="F096"/g) || []).length, 2, 'ký hiệu vừa chèn'); expect.ok(xml.includes('\uf096') && xml.includes('ü') && xml.includes('\uf098') && (xml.match(/\u{1F65E}/gu) || []).length === 2, 'chữ gốc giữ nguyên');
};
