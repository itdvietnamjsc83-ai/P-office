/* W146 (28/12/2026): bìa hồ sơ đóng khung bằng viền đoạn – các đoạn liền nhau cùng viền nằm chung MỘT khung như Word (không phải mỗi dòng một khung), nét đậm ngoài mảnh
   trong đúng bề dày, cạnh bên liền mạch qua khoảng cách đoạn; đoạn khác viền tách khung riêng; lưu mở lại giữ nguyên w:pBdr. */
const { join } = require('path'); const { execFileSync } = require('child_process'); const W = require('./lib/wedit.cjs');
const PY = `
import sys, zipfile
B=lambda v='thinThickSmallGap',u='thickThinSmallGap',s=24,x='': '<w:pBdr><w:top w:val="%s" w:sz="%d" w:space="1" w:color="auto"/><w:left w:val="%s" w:sz="%d" w:space="4" w:color="auto"/><w:bottom w:val="%s" w:sz="%d" w:space="1" w:color="auto"/><w:right w:val="%s" w:sz="%d" w:space="4" w:color="auto"/>%s</w:pBdr>'%(v,s,v,s,u,s,u,s,x)
P=lambda t,b='',sp=120: '<w:p><w:pPr>%s<w:spacing w:before="0" w:after="%d" w:line="240" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="26"/></w:rPr><w:t>%s</w:t></w:r></w:p>'%(b,sp,t)
body=''.join(P('Bìa %d'%i,B()) for i in range(1,27))+P('Giữa')+P('Hộp A',B('single','single',8))+P('Hộp B',B('single','single',8))+P('Kẻ 1',B('single','single',4,'<w:between w:val="single" w:sz="4" w:space="1" w:color="auto"/>'))+P('Kẻ 2',B('single','single',4,'<w:between w:val="single" w:sz="4" w:space="1" w:color="auto"/>'))+P('Cuối')
x='<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'+body+'<w:sectPr><w:pgSz w:w="11907" w:h="16840"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>'
z=zipfile.ZipFile(sys.argv[1],'w')
z.writestr('[Content_Types].xml','<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
z.writestr('_rels/.rels','<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
z.writestr('word/document.xml',x); z.close()
`;
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'bia.docx'); execFileSync('python3', ['-c', PY, f]);
  await page.setViewportSize({ width: 1200, height: 1250 }); await W.openDocx(page, baseURL, f, /Bìa 1/); await W.settle(page, 400);
  const H = '.doc-host:not([hidden]) ', p = (t) => page.locator(H + '.body-ed > p').filter({ hasText: new RegExp('^' + t + '$') });
  const info = (t) => p(t).evaluate((e) => { const r = e.getBoundingClientRect(), s = getComputedStyle(e); return { x: r.left, y: r.top, r: r.right, b: r.bottom, w: ['Top', 'Right', 'Bottom', 'Left'].map((k) => +parseFloat(s['border' + k + 'Width']).toFixed(1)), g: e.dataset.bxi || '' }; });
  /** hàng/cột điểm ảnh: độ dài từng khúc tối dọc theo một đường cắt */
  const cut = async (x, y, len, dir) => { const clip = dir === 'x' ? { x, y, width: len, height: 1 } : { x, y, width: 1, height: len }; const b64 = (await page.screenshot({ clip })).toString('base64'); return page.evaluate(async (b) => { const im = await createImageBitmap(await (await fetch('data:image/png;base64,' + b)).blob()), c = new OffscreenCanvas(im.width, im.height).getContext('2d'); c.drawImage(im, 0, 0); const d = c.getImageData(0, 0, im.width, im.height).data, o = []; let n = 0; for (let i = 0; i < d.length; i += 4) { if (d[i] < 110) n++; else if (n) { o.push(n); n = 0; } } if (n) o.push(n); return o; }, b64); };
  const noGuide = async () => { await page.addStyleTag({ content: '.grid-lines{display:none!important}' }); };
  await noGuide();

  step('26 đoạn bìa: một khung – chỉ đoạn đầu có viền trên, đoạn cuối có viền dưới; đủ trên một trang');
  const a = await info('Bìa 1'), m = await info('Bìa 9'), z = await info('Bìa 26');
  expect.deepEqual([a.w[0] > 5, a.w[2], m.w[0], m.w[2], z.w[0], z.w[2] > 5], [true, 0, 0, 0, 0, true], JSON.stringify([a, m, z])); const sheet = await page.$eval(H + '.sheet', (e) => e.getBoundingClientRect().bottom); expect.ok(z.b < sheet - 40, 'bìa vừa một trang');
  step('Nét: đậm 4 điểm ở ngoài, hở, mảnh 1 điểm ở trong; cạnh bên liền từ trên xuống dưới, không đứt ở khoảng cách đoạn');
  const wk = page.context().browser().browserType().name() === 'webkit'; // WebKit ở màn hình 1x làm mờ nét rơi vào điểm ảnh lẻ: chỉ đo cạnh liền mạch
  if (!wk) { for (const y of [a.y + 14, (m.b + (await info('Bìa 10')).y) / 2]) expect.deepEqual(await cut(Math.floor(a.x) - 2, Math.round(y), 12, 'x'), [4, 1], 'cạnh trái'); expect.deepEqual(await cut(Math.ceil(a.r) - 8, Math.round(a.y + 14), 12, 'x'), [1, 4], 'cạnh phải');
  expect.deepEqual(await cut(Math.round(a.x + 60), Math.floor(a.y) - 2, 12, 'y'), [4, 1], 'cạnh trên'); expect.deepEqual(await cut(Math.round(a.x + 60), Math.ceil(z.b) - 8, 12, 'y'), [1, 4], 'cạnh dưới'); }
  const top = Math.floor(a.y), hh = Math.ceil(z.b) - top; { const v = await cut(Math.floor(a.x) + 2, top, hh, 'y'); expect.ok(v.length === 1 && v[0] >= hh - 3, 'cạnh trái liền một mạch: ' + v + '/' + hh); } // hai đầu có thể rơi vào điểm ảnh lẻ
  if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT });
  step('Đoạn khác viền: khung riêng; viền trong (between) chỉ kẻ giữa hai đoạn');
  await p('Kẻ 2').scrollIntoViewIfNeeded(); await W.settle(page, 250);
  const ha = await info('Hộp A'), hb = await info('Hộp B'), k1 = await info('Kẻ 1'), k2 = await info('Kẻ 2');
  expect.ok(ha.w[0] > 0 && !ha.w[2] && !hb.w[0] && hb.w[2] > 0, 'Hộp A–B chung khung'); expect.ok(k1.w[0] > 0 && !k1.w[2] && k2.w[0] > 0 && k2.w[2] > 0, 'Kẻ 1–2: có đường giữa');
  step('Gõ Enter trong bìa: đoạn mới vẫn trong khung; Hoàn tác');
  await p('Bìa 5').click(); await page.keyboard.press('End'); await page.keyboard.press('Enter'); await page.keyboard.type('Bìa thêm'); await W.settle(page, 400); const nw = await info('Bìa thêm'); expect.deepEqual([nw.w[0], nw.w[2], nw.w[1] > 5], [0, 0, true]);
  await page.keyboard.press('ControlOrMeta+z'); await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 400);
  step('Lưu DOCX: w:pBdr như tệp gốc');
  const g = await W.saveDocx(page, join(out, 'bia2.docx')), xml = execFileSync('python3', ['-c', 'import sys,zipfile;print(zipfile.ZipFile(sys.argv[1]).read("word/document.xml").decode())', g], { maxBuffer: 1e8 }).toString();
  const one = /<w:pBdr>.*?<\/w:pBdr>/.exec(xml)[0]; expect.ok(/<w:top w:val="thinThickSmallGap" w:sz="24" w:space="1"/.test(one) && /<w:bottom w:val="thickThinSmallGap" w:sz="24" w:space="1"/.test(one) && /<w:right w:val="thickThinSmallGap" w:sz="24" w:space="4"/.test(one), one); expect.equal((xml.match(/<w:between /g) || []).length, 2); expect.ok(!/data-bxi/.test(xml));
};
