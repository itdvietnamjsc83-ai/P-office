/* W152–W153 (28/12/2026): đầu/chân trang và chữ giữ đúng kiểu của TỆP, không lấy màu của phần mềm: màu, đậm, nghiêng ghi ở kiểu Header/Footer và kiểu ký tự;
   dải nền, đường kẻ đúng màu và bề dày của tệp; Strong trong đề mục đậm thì không đậm như Word. */
const { join } = require('path'); const { execFileSync } = require('child_process'); const W = require('./lib/wedit.cjs');
const PY = `
import sys, zipfile
N='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
st=lambda t,i,n,b,ppr,rpr,x='': '<w:style w:type="%s" w:styleId="%s"%s><w:name w:val="%s"/>%s<w:pPr>%s</w:pPr><w:rPr>%s</w:rPr></w:style>'%(t,i,x,n,'<w:basedOn w:val="%s"/>'%b if b else '',ppr,rpr)
styles='<w:styles '+N+'>'+st('paragraph','Normal','Normal','','','<w:sz w:val="26"/>',' w:default="1"')+st('paragraph','Header','header','Normal','<w:pBdr><w:bottom w:val="double" w:sz="6" w:space="1" w:color="C00000"/></w:pBdr>','<w:i/><w:color w:val="7030A0"/>')+st('paragraph','Footer','footer','Normal','','<w:b/>')+st('paragraph','Heading1','heading 1','Normal','<w:outlineLvl w:val="0"/>','<w:b/><w:color w:val="C00000"/>')+st('character','Strong','Strong','','','<w:b/>')+st('character','PageNumber','page number','','','<w:color w:val="00B050"/>')+'</w:styles>'
R=lambda t,rp='': '<w:r><w:rPr>'+rp+'</w:rPr><w:t xml:space="preserve">'+t+'</w:t></w:r>'
P=lambda s,x,p='': '<w:p><w:pPr><w:pStyle w:val="'+s+'"/>'+p+'</w:pPr>'+x+'</w:p>'
hdr='<w:hdr '+N+'>'+P('Header',R('tim nghieng')+R('den rieng','<w:color w:val="auto"/>'))+'</w:hdr>'
ftr='<w:ftr '+N+'>'+P('Footer',R('chan dam')+R('so','<w:rStyle w:val="PageNumber"/>'),'<w:shd w:val="clear" w:color="auto" w:fill="FFE699"/>')+'</w:ftr>'
doc='<w:document '+N+'><w:body>'+P('Heading1',R('de muc')+R('khong dam','<w:rStyle w:val="Strong"/>'))+P('Normal',R('than')+R('dam','<w:rStyle w:val="Strong"/>'))+'<w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:footerReference w:type="default" r:id="rId3"/></w:sectPr></w:body></w:document>'
T='application/vnd.openxmlformats-officedocument.wordprocessingml.'; O=lambda p,t: '<Override PartName="/word/%s.xml" ContentType="%s%s+xml"/>'%(p,T,t)
z=zipfile.ZipFile(sys.argv[1],'w')
z.writestr('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'+O('document','document.main')+O('styles','styles')+O('header1','header')+O('footer1','footer')+'</Types>')
B='http://schemas.openxmlformats.org/officeDocument/2006/relationships/'; H='<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'; L=lambda i,t,g: '<Relationship Id="rId%d" Type="%s%s" Target="%s"/>'%(i,B,t,g)
z.writestr('_rels/.rels',H+L(1,'officeDocument','word/document.xml')+'</Relationships>')
z.writestr('word/_rels/document.xml.rels',H+L(1,'styles','styles.xml')+L(2,'header','header1.xml')+L(3,'footer','footer1.xml')+'</Relationships>')
for n,x in(('styles',styles),('header1',hdr),('footer1',ftr),('document',doc)): z.writestr('word/'+n+'.xml',x)
z.close()
`;
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'hf.docx'), H = '.doc-host:not([hidden]) '; execFileSync('python3', ['-c', PY, f]);
  const see = () => page.evaluate((h) => {
    const root = document.querySelector(h), o = {}, w = document.createTreeWalker(root, 4);
    const hex = (c) => '#' + c.match(/\d+/g).slice(0, 3).map((x) => (+x).toString(16).padStart(2, '0')).join('');
    while (w.nextNode()) { const e = w.currentNode.parentElement; if (!e.closest('.body-ed, .hf') || !w.currentNode.data.replace(/\u200b/g, '').trim()) continue; const c = getComputedStyle(e); o[w.currentNode.data.trim()] = [hex(c.color), +c.fontWeight >= 600 ? 'b' : '', c.fontStyle === 'italic' ? 'i' : ''].join(' ').trim(); }
    const a = getComputedStyle(root.querySelector('.hf.hdr')), b = getComputedStyle(root.querySelector('.hf.ftr'));
    return { o, line: [a.borderBottomStyle, a.borderBottomWidth, hex(a.borderBottomColor)], band: hex(b.backgroundColor) };
  }, H);
  const want = { o: { 'de muc': '#c00000 b', 'khong dam': '#c00000', than: '#000000', dam: '#000000 b', 'tim nghieng': '#7030a0  i', 'den rieng': '#000000  i', 'chan dam': '#000000 b', so: '#00b050 b' }, line: ['double', '3px', '#c00000'], band: '#ffe699' };
  step('Mở tệp: đầu/chân trang, đề mục đúng màu, kiểu chữ, đường kẻ, nền của tệp');
  await W.openDocx(page, baseURL, f, /de muc/); await W.settle(page, 300); expect.deepEqual(await see(), want);
  step('Sửa đầu trang và chân trang rồi lưu: đường kẻ, nền vẫn đúng màu của tệp, kể cả khi mở lại');
  for (const p of ['hdr', 'ftr']) { await page.locator(H + '.hf.' + p).first().dblclick(); await page.waitForTimeout(150); await page.keyboard.press('End'); await page.keyboard.type(' x'); await page.keyboard.press('Escape'); await page.waitForTimeout(150); }
  const g = await W.saveDocx(page, join(out, 'hf2.docx')); await W.openDocx(page, baseURL, g, /de muc/); await W.settle(page, 300);
  const r = await see(); expect.deepEqual([r.line, r.band], [want.line, want.band]); expect.ok(Object.entries(r.o).some(([k, v]) => k.startsWith('tim nghieng') && v === '#7030a0  i'), JSON.stringify(r.o));
};
