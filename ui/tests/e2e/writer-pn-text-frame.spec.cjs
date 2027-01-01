/* W150, W151 (28/12/2026, Biên bản thanh lý): (1) đoạn chỉ có đường kẻ VML bị thêm một dòng trống nên trang 1 đẩy một dòng sang trang 2, tài liệu 3 trang thành 4;
   (2) số trang kiểu Word 97–2003 (khung framePr neo theo chữ, xAlign phải/giữa/trái) không hiện. */
const { join } = require('path'); const { execFileSync } = require('child_process'); const W = require('./lib/wedit.cjs');
const PY = `
import sys, zipfile
N='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml"'
out,al,extra=sys.argv[1:4]
styles='<w:styles '+N+'><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:sz w:val="28"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/></w:style></w:styles>'
F=lambda t: '<w:r><w:fldChar w:fldCharType="%s"/></w:r>'%t
ftr='<w:ftr '+N+'><w:p><w:pPr><w:pStyle w:val="Footer"/><w:framePr w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:xAlign="'+al+'" w:y="1"/></w:pPr>'+F('begin')+'<w:r><w:instrText xml:space="preserve">PAGE  </w:instrText></w:r>'+F('separate')+'<w:r><w:t>1</w:t></w:r>'+F('end')+'</w:p><w:p><w:pPr><w:pStyle w:val="Footer"/></w:pPr>'+('<w:r><w:t>'+extra+'</w:t></w:r>' if extra else '')+'</w:p></w:ftr>'
SP='<w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>'
P=lambda t: '<w:p>'+SP+'<w:r><w:t>'+t+'</w:t></w:r></w:p>'
line='<w:p>'+SP+'<w:r><w:pict><v:line id="l1" style="position:absolute;z-index:1" from="141.3pt,2.7pt" to="312.3pt,2.7pt"/></w:pict></w:r></w:p>'
soft='<w:p>'+SP+'<w:r><w:t>co xuong dong mem</w:t><w:br/></w:r></w:p>'
doc='<w:document '+N+'><w:body>'+P('dau trang')+line+soft+''.join(P('dong %d'%i) for i in range(40))+'<w:sectPr><w:footerReference w:type="default" r:id="rId2"/><w:pgSz w:w="11907" w:h="16840"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>'
T='application/vnd.openxmlformats-officedocument.wordprocessingml.'; O=lambda p,t: '<Override PartName="/word/%s.xml" ContentType="%s%s+xml"/>'%(p,T,t)
z=zipfile.ZipFile(out,'w')
z.writestr('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'+O('document','document.main')+O('styles','styles')+O('footer1','footer')+'</Types>')
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships/'; H='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
z.writestr('_rels/.rels',H+'<Relationship Id="rId1" Type="'+R+'officeDocument" Target="word/document.xml"/></Relationships>')
z.writestr('word/_rels/document.xml.rels',H+'<Relationship Id="rId1" Type="'+R+'styles" Target="styles.xml"/><Relationship Id="rId2" Type="'+R+'footer" Target="footer1.xml"/></Relationships>')
z.writestr('word/styles.xml',styles); z.writestr('word/footer1.xml',ftr); z.writestr('word/document.xml',doc); z.close()
`;
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const H = '.doc-host:not([hidden]) ';
  // số trang của từng trang: chữ, và vị trí so với hai lề chữ của trang
  const see = () => page.evaluate((h) => {
    const b = document.querySelector(h + '.body-ed').getBoundingClientRect();
    return [...document.querySelectorAll(h + '.hf.f, ' + h + '.hf.ftr, ' + h + '.footer, ' + h + '.hf')].filter((e) => /\d/.test(e.textContent) && e.getBoundingClientRect().height).map((e) => {
      const w = document.createTreeWalker(e, 4); let n; while ((n = w.nextNode())) { if (/^\s*\d+\s*$/.test(n.data)) break; } if (!n) return null;
      const r = document.createRange(); r.selectNodeContents(n); const q = r.getBoundingClientRect();
      return { t: n.data.trim(), l: Math.round(q.left - b.left), r: Math.round(b.right - q.right), all: e.textContent.replace(/\s+/g, ' ').trim(), y: q.top };
    }).filter(Boolean);
  }, H);
  const mk = (n, al, ex = '') => { const f = join(out, n + '.docx'); execFileSync('python3', ['-c', PY, f, al, ex]); return f; };
  step('Đoạn chỉ có đường kẻ cao đúng một dòng; xuống dòng mềm cuối đoạn vẫn thêm một dòng');
  await W.openDocx(page, baseURL, mk('phai', 'right'), /dau trang/); await W.settle(page, 400);
  const hs = () => page.$$eval(H + '.body-ed > p', (a) => a.slice(0, 3).map((e) => e.getBoundingClientRect().height)), h = await hs();
  expect.ok(Math.abs(h[1] - h[0]) < 1, 'đường kẻ ' + h); expect.ok(Math.abs(h[2] - 2 * h[0]) < 1.5, 'xuống dòng mềm ' + h);
  step('Số trang trong khung neo theo chữ: hiện ở mọi trang, sát lề phải');
  const a = await see(); expect.deepEqual(a.map((x) => x.t), ['1', '2']); for (const x of a) expect.ok(Math.abs(x.r) <= 2, JSON.stringify(x));
  step('Lưu rồi mở lại: vẫn còn, đúng chỗ'); const g = await W.saveDocx(page, join(out, 'phai2.docx'));
  await W.openDocx(page, baseURL, g, /dau trang/); await W.settle(page, 400); expect.deepEqual((await see()).map((x) => [x.t, x.r]), a.map((x) => [x.t, x.r])); expect.ok(Math.abs((await hs())[1] - h[1]) < 1);
  step('Canh giữa; đoạn kế sau có chữ thì số trang cùng dòng với chữ');
  await W.openDocx(page, baseURL, mk('giua', 'center'), /dau trang/); await W.settle(page, 400); for (const x of await see()) expect.ok(Math.abs(x.l - x.r) <= 3, JSON.stringify(x));
  await W.openDocx(page, baseURL, mk('chu', 'right', 'Bien ban'), /dau trang/); await W.settle(page, 400); const c = await see(); expect.deepEqual(c.map((x) => x.t), ['1', '2']); for (const x of c) { expect.ok(/Bien ban/.test(x.all)); expect.ok(Math.abs(x.r) <= 2, JSON.stringify(x)); }
};
