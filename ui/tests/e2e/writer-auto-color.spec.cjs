/* W149 (28/12/2026, Biên bản bàn giao): chữ trong Word màu đen (màu Tự động ghi ở kiểu con hoặc ở đoạn chữ) nhưng phần mềm hiện màu của kiểu cha (Heading 1 xanh). */
const { join } = require('path'); const { execFileSync } = require('child_process'); const W = require('./lib/wedit.cjs');
const PY = `
import sys, zipfile
N='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
S=lambda i,n,b,c: '<w:style w:type="paragraph" w:styleId="%s"><w:name w:val="%s"/>%s<w:rPr>%s</w:rPr></w:style>'%(i,n,'<w:basedOn w:val="%s"/>'%b if b else '','<w:color w:val="%s"/>'%c if c else '<w:b/>')
styles='<w:styles '+N+'>'+S('Normal','Normal','','').replace('w:type="paragraph"','w:type="paragraph" w:default="1"')+S('H1','heading 1','Normal','365F91')+S('Con','Kieu con','H1','auto')+S('Chau','Kieu chau','Con','')+S('Do','Kieu do','Normal','FF0000')+'</w:styles>'
P=lambda s,t,c='': '<w:p><w:pPr><w:pStyle w:val="%s"/></w:pPr><w:r><w:rPr>%s</w:rPr><w:t>%s</w:t></w:r></w:p>'%(s,'<w:color w:val="%s"/>'%c if c else '',t)
doc='<w:document '+N+'><w:body>'+P('H1','xanh cha')+P('Con','den con')+P('Chau','den chau')+P('Do','do kieu')+P('Do','den tu dong','auto')+P('Con','xanh rieng','0000FF')+P('Normal','den thuong','auto')+'<w:sectPr/></w:body></w:document>'
T='application/vnd.openxmlformats-officedocument.wordprocessingml.'
z=zipfile.ZipFile(sys.argv[1],'w')
z.writestr('[Content_Types].xml','<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="'+T+'document.main+xml"/><Override PartName="/word/styles.xml" ContentType="'+T+'styles+xml"/></Types>')
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
z.writestr('_rels/.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="'+R+'officeDocument" Target="word/document.xml"/></Relationships>')
z.writestr('word/_rels/document.xml.rels','<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="'+R+'styles" Target="styles.xml"/></Relationships>')
z.writestr('word/styles.xml',styles); z.writestr('word/document.xml',doc); z.close()
`;
module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = join(out, 'mau.docx'), H = '.doc-host:not([hidden]) .body-ed '; execFileSync('python3', ['-c', PY, f]);
  const want = { 'xanh cha': 'rgb(54, 95, 145)', 'den con': 'rgb(0, 0, 0)', 'den chau': 'rgb(0, 0, 0)', 'do kieu': 'rgb(255, 0, 0)', 'den tu dong': 'rgb(0, 0, 0)', 'xanh rieng': 'rgb(0, 0, 255)', 'den thuong': 'rgb(0, 0, 0)' };
  const see = () => page.$eval(H, (e) => { const o = {}, w = document.createTreeWalker(e, 4); while (w.nextNode()) { const t = w.currentNode.data.trim(); if (t) o[t] = getComputedStyle(w.currentNode.parentElement).color; } return o; });
  step('Mở tệp: kiểu con ghi màu Tự động thì chữ đen, không lấy màu kiểu cha; màu đặt riêng vẫn giữ');
  await W.openDocx(page, baseURL, f, /xanh cha/); await W.settle(page, 300); expect.deepEqual(await see(), want); expect.ok(!/-ac:/.test(await page.$eval(H, (e) => e.innerHTML)));
  step('Lưu rồi mở lại: màu không đổi'); const g = await W.saveDocx(page, join(out, 'mau2.docx')); await W.openDocx(page, baseURL, g, /xanh cha/); await W.settle(page, 300); expect.deepEqual(await see(), want);
};
