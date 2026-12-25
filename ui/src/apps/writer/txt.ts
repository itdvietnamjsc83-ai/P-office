/* Tệp văn bản thuần (.txt): mở thành tài liệu DOCX mỗi dòng một đoạn, xuất tài liệu ra chữ thuần */
import JSZip from 'jszip';
import { decodeText } from './mailmerge';

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '');
export async function txtToDocx(buf: ArrayBuffer): Promise<ArrayBuffer> {
  const u8 = new Uint8Array(buf);
  const text = (u8[0] === 0xff && u8[1] === 0xfe ? new TextDecoder('utf-16le').decode(buf) : u8[0] === 0xfe && u8[1] === 0xff ? new TextDecoder('utf-16be').decode(buf) : decodeText(buf)).replace(/^\uFEFF/, '').replace(/\r?\n$/, '');
  const run = (t: string) => t.split('\t').map((x) => (x ? `<w:t xml:space="preserve">${esc(x)}</w:t>` : '')).join('<w:tab/>');
  const body = text.split(/\r\n|\r|\n/).map((l) => (l ? `<w:p><w:r>${run(l)}</w:r></w:p>` : '<w:p/>')).join('');
  const z = new JSZip(), H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  z.file('[Content_Types].xml', H + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
  z.file('_rels/.rels', H + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  z.file('word/_rels/document.xml.rels', H + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  z.file('word/styles.xml', H + '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman" w:eastAsia="Times New Roman"/><w:sz w:val="26"/><w:szCs w:val="26"/><w:lang w:val="vi-VN"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style></w:styles>');
  z.file('word/document.xml', H + `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr></w:body></w:document>`);
  return z.generateAsync({ type: 'arraybuffer' });
}
/** DOCX vừa dựng → chữ thuần: mỗi đoạn một dòng, ô bảng cách nhau bằng Tab */
export async function docxToTxt(bytes: Uint8Array): Promise<Uint8Array> {
  const z = await JSZip.loadAsync(bytes), xml = await z.file('word/document.xml')!.async('string');
  const doc = new DOMParser().parseFromString(xml, 'application/xml');
  const para = (p: Element): string => {
    let t = '';
    const walk = (e: Element) => { for (const k of Array.from(e.children)) {
      const n = k.localName;
      if (n === 't') t += k.textContent ?? ''; else if (n === 'tab' && e.localName === 'r') t += '\t'; else if (n === 'br' || n === 'cr') t += k.getAttribute('w:type') === 'page' ? '' : '\r\n';
      else if (n === 'noBreakHyphen') t += '-'; else if (n === 'pPr' || n === 'rPr' || n === 'del' || n === 'moveFrom' || n === 'instrText' || n === 'Fallback' || n === 'pict' || n === 'drawing') continue; else walk(k);
    } };
    walk(p); return t;
  };
  const blocks = (e: Element): string[] => Array.from(e.children).flatMap((k) => {
    if (k.localName === 'p') return [para(k)];
    if (k.localName === 'tbl') return Array.from(k.children).filter((r) => r.localName === 'tr').map((r) => Array.from(r.children).filter((c) => c.localName === 'tc').map((c) => blocks(c).join(' ')).join('\t'));
    if (k.localName === 'sdt' || k.localName === 'sdtContent' || k.localName === 'ins') return blocks(k);
    return [];
  });
  const body = doc.getElementsByTagName('w:body')[0];
  return new TextEncoder().encode('\uFEFF' + blocks(body).join('\r\n') + '\r\n');
}
