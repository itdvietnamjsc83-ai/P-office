/* Đọc văn bản Word 97–2003 (.doc) → dựng gói DOCX tương đương rồi đọc bằng readDocx.
   Giữ: chữ (bảng mảnh – piece table), định dạng ký tự/đoạn (sprm), kiểu (STSH), danh sách đánh số (LST/LFO), bảng,
   ảnh cùng dòng (PICF + BLIP trong luồng Data), ảnh nổi (OfficeArt của hình vẽ), section (khổ giấy, lề, hướng, cột),
   đầu/chân trang, chú thích cuối trang, trường (mục lục, số trang…), tab, viền, tô bóng. */
import JSZip from 'jszip';
import { readCfb } from '../ooxml/cfb';

const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
  .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '');
const ICO = ['auto', '000000', '0000FF', '00FFFF', '00FF00', 'FF00FF', 'FF0000', 'FFFF00', 'FFFFFF', '000080', '008080', '008000', '800080', '800000', '808000', '808080', 'C0C0C0'];
const HL = ['', 'black', 'blue', 'cyan', 'green', 'magenta', 'red', 'yellow', 'white', 'darkBlue', 'darkCyan', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray', 'lightGray'];
const UL: Record<number, string> = { 1: 'single', 2: 'words', 3: 'double', 4: 'dotted', 6: 'thick', 7: 'dash', 9: 'dotDash', 10: 'dotDotDash', 11: 'wave', 20: 'dottedHeavy', 23: 'dashedHeavy', 25: 'dashDotHeavy', 26: 'dashDotDotHeavy', 27: 'wavyHeavy', 39: 'dashLong', 43: 'wavyDouble', 55: 'dashLongHeavy' };
const BRC: Record<number, string> = { 1: 'single', 2: 'thick', 3: 'double', 5: 'single', 6: 'dotted', 7: 'dashed', 8: 'dotDash', 9: 'dotDotDash', 10: 'triple', 11: 'thinThickSmallGap', 12: 'thickThinSmallGap', 13: 'thinThickThinSmallGap', 14: 'thinThickMediumGap', 15: 'thickThinMediumGap', 16: 'thinThickThinMediumGap', 17: 'thinThickLargeGap', 18: 'thickThinLargeGap', 19: 'thinThickThinLargeGap', 20: 'wave', 21: 'doubleWave', 22: 'dashSmallGap', 23: 'dashDotStroked', 24: 'threeDEmboss', 25: 'threeDEngrave', 26: 'outset', 27: 'inset' };
const NFC: Record<number, string> = { 0: 'decimal', 1: 'upperRoman', 2: 'lowerRoman', 3: 'upperLetter', 4: 'lowerLetter', 5: 'ordinal', 6: 'cardinalText', 7: 'ordinalText', 22: 'decimalZero', 23: 'bullet', 255: 'none', 57: 'none' };
const JC = ['left', 'center', 'right', 'both', 'distribute', 'distribute', 'distribute', 'distribute', 'distribute', 'distribute'];

/** Một sprm đã tách: mã + toán hạng */
type Sprm = { op: number; d: Uint8Array; dv: DataView };
export function parseGrpprl(b: Uint8Array): Sprm[] {
  const out: Sprm[] = []; let p = 0;
  while (p + 2 <= b.length) {
    const op = b[p] | (b[p + 1] << 8); p += 2;
    const spra = op >> 13; let n: number;
    switch (spra) {
      case 0: case 1: n = 1; break;
      case 2: case 4: case 5: n = 2; break;
      case 3: n = 4; break;
      case 7: n = 3; break;
      default:
        if (op === 0xd608 || op === 0xd606) { n = (b[p] | (b[p + 1] << 8)) - 1; p += 2; }  // sprmTDefTable: cb 2 byte = cỡ phần sau + 1
        else if (op === 0xc615 && b[p] === 255) { const del = b[p + 1]; n = 1 + 1 + del * 4 + 1; const add = b[p + n - 0]; n += add * 3; }
        else { n = b[p]; p += 1; }
    }
    if (p + n > b.length) break;
    const d = b.subarray(p, p + n);
    out.push({ op, d, dv: new DataView(d.buffer, d.byteOffset, d.byteLength) }); p += n;
  }
  return out;
}
const s16 = (s: Sprm, o = 0) => (s.d.length >= o + 2 ? s.dv.getInt16(o, true) : 0);
const u16s = (s: Sprm, o = 0) => (s.d.length >= o + 2 ? s.dv.getUint16(o, true) : 0);
const cref = (v: number) => ((v >>> 24) & 0xff ? '' : [v & 0xff, (v >> 8) & 0xff, (v >> 16) & 0xff].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase());

/** Viền: Brc80 (4 byte) hoặc Brc (8 byte) → thuộc tính w:val/w:sz/w:color/w:space */
function brcXml(tag: string, d: Uint8Array, o: number, long: boolean): string {
  let w: number, t: number, col: string, sp: number;
  if (long) { const dv = new DataView(d.buffer, d.byteOffset + o, 8); col = cref(dv.getUint32(0, true)); w = d[o + 4]; t = d[o + 5]; sp = d[o + 6] & 31; }
  else { w = d[o]; t = d[o + 1]; const ic = d[o + 2]; col = ic && ic < ICO.length ? ICO[ic] : 'auto'; sp = d[o + 3] & 31; }
  if ((t === 0xff && w === 0xff) || (!t && !w)) return ''; // không đặt → theo viền bảng/kiểu
  if (!t || t === 0xff) return `<w:${tag} w:val="nil"/>`;
  return `<w:${tag} w:val="${BRC[t] ?? 'single'}" w:sz="${Math.max(2, w)}" w:space="${sp}" w:color="${col === 'auto' || !col ? 'auto' : col}"/>`;
}
function shdXml(fore: string, back: string, ipat: number): string {
  const PAT: Record<number, string> = { 0: 'clear', 1: 'solid', 2: 'pct5', 3: 'pct10', 4: 'pct20', 5: 'pct25', 6: 'pct30', 7: 'pct40', 8: 'pct50', 9: 'pct60', 10: 'pct70', 11: 'pct75', 12: 'pct80', 13: 'pct90', 14: 'horzStripe', 15: 'vertStripe', 16: 'reverseDiagStripe', 17: 'diagStripe', 18: 'horzCross', 19: 'diagCross' };
  if (ipat === 0xffff) return '';
  // tô đặc: màu là màu chữ (fore)
  if (ipat === 1) return `<w:shd w:val="clear" w:color="auto" w:fill="${fore || 'auto'}"/>`;
  return `<w:shd w:val="${PAT[ipat] ?? 'clear'}" w:color="${fore || 'auto'}" w:fill="${back || 'auto'}"/>`;
}
const shd80 = (v: number) => { const f = v & 31, b = (v >> 5) & 31, p = (v >> 10) & 63; return shdXml(f && f < ICO.length ? ICO[f] : '', b && b < ICO.length ? ICO[b] : '', p); };
const shd10 = (d: Uint8Array, o: number) => { const dv = new DataView(d.buffer, d.byteOffset + o, 10); return shdXml(cref(dv.getUint32(0, true)), cref(dv.getUint32(4, true)), dv.getUint16(8, true)); };

/* ---------- thuộc tính ký tự / đoạn → XML ---------- */
/** Các thuộc tính bật/tắt: mã sprm → tên. 0x81 = NGƯỢC với kiểu (kiểu đang nghiêng thì thành không nghiêng), không phải luôn bật */
const TOGS: Record<number, string> = { 0x0835: 'b', 0x0836: 'i', 0x0837: 'strike', 0x0838: 'outline', 0x0839: 'shadow', 0x083a: 'smallCaps', 0x083b: 'caps', 0x083c: 'vanish', 0x0854: 'emboss', 0x0858: 'imprint' };
/** onIn(k, istdChar): thuộc tính k có đang bật theo kiểu đoạn (và kiểu ký tự istdChar của khúc chữ) không */
function rPrXml(sp: Sprm[], fonts: string[], st?: Map<number, string>, onIn?: (k: string, istdChar: number) => boolean): string {
  const o: Record<string, string> = {};
  const tog = (k: string, v: number) => { if (v === 0) o[k] = `<w:${k} w:val="0"/>`; else if (v === 1 || (v === 0x81 && !onIn?.(k, cIstd))) o[k] = `<w:${k}/>`; else if (v === 0x81) o[k] = `<w:${k} w:val="0"/>`; else if (v === 0x80) delete o[k]; };
  let cIstd = -1; for (const s of sp) if (s.op === 0x4a30) cIstd = u16s(s);
  let fA = '', fE = '', fO = '';
  for (const s of sp) {
    switch (s.op) {
      case 0x4a30: if (st?.has(u16s(s))) o.rStyle = `<w:rStyle w:val="${st.get(u16s(s))}"/>`; break;
      case 0x0835: tog('b', s.d[0]); break;
      case 0x0836: tog('i', s.d[0]); break;
      case 0x0837: tog('strike', s.d[0]); break;
      case 0x2a53: tog('dstrike', s.d[0]); break;
      case 0x0838: tog('outline', s.d[0]); break;
      case 0x0839: tog('shadow', s.d[0]); break;
      case 0x083a: tog('smallCaps', s.d[0]); break;
      case 0x083b: tog('caps', s.d[0]); break;
      case 0x083c: tog('vanish', s.d[0]); break;
      case 0x2a3e: o.u = s.d[0] ? `<w:u w:val="${UL[s.d[0]] ?? 'single'}"/>` : '<w:u w:val="none"/>'; break;
      case 0x4a43: o.sz = `<w:sz w:val="${u16s(s)}"/>`; break;
      case 0x4a61: o.szCs = `<w:szCs w:val="${u16s(s)}"/>`; break;
      case 0x2a48: o.vertAlign = s.d[0] === 1 ? '<w:vertAlign w:val="superscript"/>' : s.d[0] === 2 ? '<w:vertAlign w:val="subscript"/>' : '<w:vertAlign w:val="baseline"/>'; break;
      case 0x2a42: if (!o.colorCv) o.color = `<w:color w:val="${s.d[0] && s.d[0] < ICO.length ? ICO[s.d[0]] : 'auto'}"/>`; break;
      case 0x6870: { const c = cref(s.dv.getUint32(0, true)); o.color = `<w:color w:val="${c || 'auto'}"/>`; o.colorCv = '1'; break; }
      case 0x2a0c: o.highlight = s.d[0] && s.d[0] < HL.length ? `<w:highlight w:val="${HL[s.d[0]]}"/>` : '<w:highlight w:val="none"/>'; break;
      case 0x4a4f: fA = fonts[u16s(s)] ?? ''; break;
      case 0x4a50: fE = fonts[u16s(s)] ?? ''; break;
      case 0x4a51: fO = fonts[u16s(s)] ?? ''; break;
      case 0x4a5e: if (!fO) fO = fonts[u16s(s)] ?? ''; break;
      case 0x8840: o.spacing = `<w:spacing w:val="${s16(s)}"/>`; break;
      case 0x4852: o.w = `<w:w w:val="${u16s(s)}"/>`; break;
      case 0x4866: o.shd = shd80(u16s(s)); break;
      case 0xca71: o.shd = shd10(s.d, 0); break;
      case 0x6865: o.bdr = brcXml('bdr', s.d, 0, false); break;
      case 0xca72: o.bdr = brcXml('bdr', s.d, 0, true); break;
      case 0x0800: o.vanish = '<w:vanish/>'; break; // chữ đã xóa khi theo dõi thay đổi: ẩn như Word khi không hiện bản sửa
      case 0x085a: tog('rtl', s.d[0]); break;
      case 0x0854: tog('emboss', s.d[0]); break;
      case 0x0858: tog('imprint', s.d[0]); break;
      case 0x486d: case 0x4873: o.lang = `<w:lang w:val="${LANG[u16s(s)] ?? 'vi-VN'}"/>`; break;
    }
  }
  delete o.colorCv;
  const ff = fA || fO || fE ? `<w:rFonts${fA ? ` w:ascii="${esc(fA)}" w:hAnsi="${esc(fA)}"` : ''}${fE ? ` w:eastAsia="${esc(fE)}"` : ''}${fO ? ` w:cs="${esc(fO)}"` : ''}/>` : '';
  const order = ['rStyle', 'b', 'i', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'vanish', 'color', 'spacing', 'w', 'sz', 'szCs', 'highlight', 'u', 'bdr', 'shd', 'vertAlign', 'rtl', 'lang'];
  const xs = order.map((k) => o[k] ?? '');
  return xs[0] + ff + xs.slice(1).join('');
}
const LANG: Record<number, string> = { 0x042a: 'vi-VN', 0x0409: 'en-US', 0x0809: 'en-GB', 0x0804: 'zh-CN', 0x0411: 'ja-JP', 0x040c: 'fr-FR' };

type Story = 'main' | 'note' | 'hdr' | 'box';
type Pap = { istd: number; inTable: boolean; ttp: boolean; itap: number; ilfo: number; ilvl: number; xml: string; sp: Sprm[] };
function papOf(istd: number, sp: Sprm[], styles: Map<number, string>): Pap {
  const p: Pap = { istd, inTable: false, ttp: false, itap: 0, ilfo: 0, ilvl: 0, xml: '', sp };
  const o: Record<string, string> = {};
  let left: number | undefined, right: number | undefined, first: number | undefined, before: number | undefined, after: number | undefined, line: string | undefined;
  let beforeAuto: boolean | undefined, afterAuto: boolean | undefined; // undefined = không đặt (theo kiểu); false = tắt khoảng cách Tự động của kiểu
  const fr: Record<string, number> = {};
  const tabs: string[] = []; const bdr: Record<string, string> = {};
  for (const s of sp) {
    switch (s.op) {
      case 0x4600: p.istd = u16s(s); break;
      case 0x2403: if (!o.jcL) o.jc = `<w:jc w:val="${JC[s.d[0]] ?? 'left'}"/>`; break;
      case 0x2461: o.jc = `<w:jc w:val="${JC[s.d[0]] ?? 'left'}"/>`; o.jcL = '1'; break;
      case 0x2405: o.keepLines = s.d[0] ? '<w:keepLines/>' : '<w:keepLines w:val="0"/>'; break;
      case 0x2406: o.keepNext = s.d[0] ? '<w:keepNext/>' : '<w:keepNext w:val="0"/>'; break;
      case 0x2407: o.pageBreakBefore = s.d[0] ? '<w:pageBreakBefore/>' : '<w:pageBreakBefore w:val="0"/>'; break;
      case 0x2431: o.widowControl = s.d[0] ? '<w:widowControl/>' : '<w:widowControl w:val="0"/>'; break;
      case 0x260a: p.ilvl = s.d[0]; break;
      case 0x460b: p.ilfo = s16(s); break;
      case 0x2416: p.inTable = !!s.d[0]; if (s.d[0] && !p.itap) p.itap = 1; break;
      case 0x2417: p.ttp = !!s.d[0]; break;
      case 0x6649: p.itap = s.dv.getInt32(0, true); break;
      case 0x840f: if (left === undefined || !o.lN) left = s16(s); break;
      case 0x845e: left = s16(s); o.lN = '1'; break;
      case 0x840e: if (right === undefined || !o.rN) right = s16(s); break;
      case 0x845d: right = s16(s); o.rN = '1'; break;
      case 0x8411: if (first === undefined || !o.fN) first = s16(s); break;
      case 0x8460: first = s16(s); o.fN = '1'; break;
      case 0x6412: { const dya = s16(s, 0), mult = s16(s, 2); line = mult ? `w:line="${dya}" w:lineRule="auto"` : dya < 0 ? `w:line="${-dya}" w:lineRule="exact"` : `w:line="${dya}" w:lineRule="atLeast"`; break; }
      case 0xa413: before = u16s(s); break;
      case 0xa414: after = u16s(s); break;
      case 0x245b: beforeAuto = !!s.d[0]; break;
      case 0x245c: afterAuto = !!s.d[0]; break;
      case 0x246d: o.contextualSpacing = s.d[0] ? '<w:contextualSpacing/>' : '<w:contextualSpacing w:val="0"/>'; break;
      case 0x2640: if (s.d[0] <= 9) o.outlineLvl = `<w:outlineLvl w:val="${s.d[0]}"/>`; break;
      case 0x8418: fr.x = s16(s); break; // khung (số trang, chữ hoa đầu đoạn)
      case 0x8419: fr.y = s16(s); break;
      case 0x841a: fr.w = s16(s); break;
      case 0x261b: fr.pc = s.d[0]; break;
      case 0x2423: fr.wr = s.d[0]; break;
      case 0x442b: fr.h = u16s(s); break;
      case 0x442c: fr.dcs = u16s(s); break;
      case 0x842e: fr.vs = s16(s); break;
      case 0x842f: fr.hs = s16(s); break;
      case 0x442d: o.shd = shd80(u16s(s)); break;
      case 0xc64d: o.shd = shd10(s.d, 0); break;
      case 0x6424: bdr.top = brcXml('top', s.d, 0, false) || '<w:top w:val="nil"/>'; break;
      case 0x6425: bdr.left = brcXml('left', s.d, 0, false) || '<w:left w:val="nil"/>'; break;
      case 0x6426: bdr.bottom = brcXml('bottom', s.d, 0, false) || '<w:bottom w:val="nil"/>'; break;
      case 0x6427: bdr.right = brcXml('right', s.d, 0, false) || '<w:right w:val="nil"/>'; break;
      case 0x6428: bdr.between = brcXml('between', s.d, 0, false) || '<w:between w:val="nil"/>'; break;
      case 0xc64e: bdr.top = brcXml('top', s.d, 0, true) || '<w:top w:val="nil"/>'; break;
      case 0xc64f: bdr.left = brcXml('left', s.d, 0, true) || '<w:left w:val="nil"/>'; break;
      case 0xc650: bdr.bottom = brcXml('bottom', s.d, 0, true) || '<w:bottom w:val="nil"/>'; break;
      case 0xc651: bdr.right = brcXml('right', s.d, 0, true) || '<w:right w:val="nil"/>'; break;
      case 0xc652: bdr.between = brcXml('between', s.d, 0, true) || '<w:between w:val="nil"/>'; break;
      case 0xc60d: case 0xc615: {
        const d = s.d; let q = 0;
        const nDel = d[q++]; for (let i = 0; i < nDel; i++) { const x = new DataView(d.buffer, d.byteOffset + q + i * 2, 2).getInt16(0, true); tabs.push(`<w:tab w:val="clear" w:pos="${x}"/>`); }
        q += nDel * 2; if (s.op === 0xc615) q += nDel * 2;
        const nAdd = d[q++]; const pos: number[] = []; for (let i = 0; i < nAdd; i++) pos.push(new DataView(d.buffer, d.byteOffset + q + i * 2, 2).getInt16(0, true));
        q += nAdd * 2;
        for (let i = 0; i < nAdd; i++) { const t = d[q + i] ?? 0; const jc = ['left', 'center', 'right', 'decimal', 'bar', 'left', 'num'][t & 7] ?? 'left'; const ld = ['', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot'][(t >> 3) & 7] ?? ''; tabs.push(`<w:tab w:val="${jc}"${ld ? ` w:leader="${ld}"` : ''} w:pos="${pos[i]}"/>`); }
        break;
      }
    }
  }
  if (styles.has(p.istd)) o.pStyle = `<w:pStyle w:val="${styles.get(p.istd)}"/>`;
  const ind = left !== undefined || right !== undefined || first !== undefined ? `<w:ind${left !== undefined ? ` w:left="${left}"` : ''}${right !== undefined ? ` w:right="${right}"` : ''}${first !== undefined ? (first < 0 ? ` w:hanging="${-first}"` : ` w:firstLine="${first}"`) : ''}/>` : '';
  const spc = before !== undefined || after !== undefined || line || beforeAuto !== undefined || afterAuto !== undefined ? `<w:spacing${before !== undefined ? ` w:before="${before}"` : ''}${beforeAuto !== undefined ? ` w:beforeAutospacing="${beforeAuto ? 1 : 0}"` : ''}${after !== undefined ? ` w:after="${after}"` : ''}${afterAuto !== undefined ? ` w:afterAutospacing="${afterAuto ? 1 : 0}"` : ''}${line ? ' ' + line : ''}/>` : '';
  const pb = Object.keys(bdr).length ? `<w:pBdr>${['top', 'left', 'bottom', 'right', 'between'].map((k) => bdr[k] ?? '').join('')}</w:pBdr>` : '';
  let frame = '';
  if (fr.x || fr.y || (fr.w ?? 0) > 0 || fr.wr || fr.dcs) {
    const pc = fr.pc ?? 0, dc = (fr.dcs ?? 0) & 7, ax = (v: string, val: number | undefined, al: Record<number, string>) => (val === undefined ? '' : al[val] ? ` w:${v}Align="${al[val]}"` : ` w:${v}="${val}"`);
    frame = `<w:framePr${dc ? ` w:dropCap="${dc === 2 ? 'margin' : 'drop'}" w:lines="${((fr.dcs ?? 0) >> 3) & 31 || 1}"` : ''}${fr.w ? ` w:w="${fr.w}"` : ''}${fr.h ? ` w:h="${fr.h & 0x7fff}" w:hRule="${fr.h & 0x8000 ? 'atLeast' : 'exact'}"` : ''}${fr.vs ? ` w:vSpace="${fr.vs}"` : ''}${fr.hs ? ` w:hSpace="${fr.hs}"` : ''} w:wrap="${['auto', 'notBeside', 'around', 'none', 'tight', 'through'][fr.wr ?? 0] ?? 'auto'}" w:vAnchor="${['margin', 'page', 'text'][(pc >> 4) & 3] ?? 'text'}" w:hAnchor="${['text', 'margin', 'page'][(pc >> 6) & 3] ?? 'text'}"${ax('x', fr.x, { [-4]: 'center', [-8]: 'right', [-12]: 'inside', [-16]: 'outside' })}${ax('y', fr.y, { [-4]: 'top', [-8]: 'center', [-12]: 'bottom', [-16]: 'inside', [-20]: 'outside' })}/>`;
  }
  p.xml = (o.pStyle ?? '') + (o.keepNext ?? '') + (o.keepLines ?? '') + (o.pageBreakBefore ?? '') + frame + (o.widowControl ?? '') + '%NUM%' + pb + (o.shd ?? '') + (tabs.length ? `<w:tabs>${tabs.join('')}</w:tabs>` : '') + spc + ind + (o.contextualSpacing ?? '') + (o.jc ?? '') + (o.outlineLvl ?? '');
  return p;
}

/* ---------- bảng ---------- */
type Tap = { cols: number[]; tc: { merge: number; vmerge: number; valign: number; w: number; brc: string[] }[]; shd: string[]; borders: string; jc: string; left: number; height: number; header: boolean; cantSplit: boolean; width: string; gap: number; pad: (number | undefined)[]; cpad: Map<number, (number | undefined)[]> };
function tapOf(sp: Sprm[]): Tap {
  const t: Tap = { cols: [], tc: [], shd: [], borders: '', jc: '', left: 0, height: 0, header: false, cantSplit: false, width: '', gap: -1, pad: [], cpad: new Map() };
  for (const s of sp) {
    switch (s.op) {
      case 0xd608: {
        const d = s.d; const n = d[0]; const dv = s.dv; t.cols = []; t.tc = [];
        for (let i = 0; i <= n; i++) t.cols.push(dv.getInt16(1 + i * 2, true));
        let q = 1 + (n + 1) * 2;
        for (let i = 0; i < n; i++) {
          if (q + 20 <= d.length) {
            const g = dv.getUint16(q, true);
            t.tc.push({ merge: g & 3, vmerge: (g >> 5) & 3, valign: (g >> 7) & 3, w: dv.getUint16(q + 2, true), brc: [brcXml('top', d, q + 4, false), brcXml('left', d, q + 8, false), brcXml('bottom', d, q + 12, false), brcXml('right', d, q + 16, false)] });
          } else t.tc.push({ merge: 0, vmerge: 0, valign: 0, w: 0, brc: [] });
          q += 20;
        }
        break;
      }
      case 0xd605: { const k = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']; t.borders = `<w:tblBorders>${k.map((x, i) => brcXml(x, s.d, i * 4, false)).join('')}</w:tblBorders>`; break; }
      case 0xd613: { const k = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']; t.borders = `<w:tblBorders>${k.map((x, i) => brcXml(x, s.d, i * 8, true)).join('')}</w:tblBorders>`; break; }
      case 0xd609: for (let i = 0; i + 2 <= s.d.length; i += 2) t.shd.push(shd80(s.dv.getUint16(i, true))); break;
      case 0xd612: for (let i = 0; i + 10 <= s.d.length; i += 10) t.shd[i / 10] = shd10(s.d, i); break;
      case 0x5400: case 0x548a: t.jc = ['left', 'center', 'right'][u16s(s)] ?? ''; break;
      case 0x9601: t.left = s16(s); break;
      case 0x9602: t.gap = s16(s); break;
      case 0x9407: t.height = s16(s); break;
      case 0x3404: t.header = !!s.d[0]; break;
      case 0x3403: case 0x3644: t.cantSplit = !!s.d[0]; break;
      // lề ô: chung của bảng (d634), riêng từng ô (d632): ô đầu, ô cuối+1, cạnh (1 trên, 2 trái, 4 dưới, 8 phải), đơn vị, độ rộng
      case 0xd634: case 0xd632: {
        const a = s.d[0], b = s.d[1], m = s.d[2], w = s.d[3] === 3 ? u16s(s, 4) : s.d[3] === 0 ? undefined : 0;
        for (let i = a; i < (s.op === 0xd634 ? a + 1 : b); i++) { const x = s.op === 0xd634 ? t.pad : t.cpad.get(i) ?? t.cpad.set(i, []).get(i)!; for (let k = 0; k < 4; k++) if (m & (1 << k)) x[k] = w; }
        break;
      }
      case 0xf614: { const fts = s.d[0], w = s.dv.getInt16(1, true); if (fts === 3) t.width = `<w:tblW w:w="${w}" w:type="dxa"/>`; else if (fts === 2) t.width = `<w:tblW w:w="${w}" w:type="pct"/>`; break; }
      case 0xd620: { // sprmTSetBrc80: itcFirst, itcLim, bordersToApply, brc80
        const a = s.d[0], b = s.d[1], m = s.d[2];
        for (let i = a; i < b && i < t.tc.length; i++) { const x = t.tc[i]; const names = ['top', 'left', 'bottom', 'right']; names.forEach((nm, k) => { if (m & (1 << k)) x.brc[k] = brcXml(nm, s.d, 3, false); }); }
        break;
      }
      case 0xd62f: {
        const a = s.d[0], b = s.d[1], m = s.d[2];
        for (let i = a; i < b && i < t.tc.length; i++) { const x = t.tc[i]; const names = ['top', 'left', 'bottom', 'right']; names.forEach((nm, k) => { if (m & (1 << k)) x.brc[k] = brcXml(nm, s.d, 3, true); }); }
        break;
      }
    }
  }
  return t;
}

/* ---------- OfficeArt: tìm ảnh (BLIP) ---------- */
type Blip = { ext: string; data: Uint8Array };
function blipOf(b: Uint8Array, o: number, end: number): Blip | undefined {
  const dv = new DataView(b.buffer, b.byteOffset, b.byteLength);
  while (o + 8 <= end) {
    const vi = dv.getUint16(o, true), type = dv.getUint16(o + 2, true), len = dv.getUint32(o + 4, true);
    const ver = vi & 15, inst = vi >> 4;
    const body = o + 8, lim = Math.min(end, body + len);
    if (ver === 15) { const r = blipOf(b, body, lim); if (r) return r; }
    else if (type === 0xf007) { // FBSE: 36 byte đầu + tên, rồi BLIP
      const cbName = b[body + 33];
      const r = blipOf(b, body + 36 + cbName, lim); if (r) return r;
    } else if (type >= 0xf018 && type <= 0xf117) {
      const two = (k: number) => inst === k;
      let hdr = 16; let ext = '';
      if (type === 0xf01d || type === 0xf02a) { ext = 'jpeg'; if (two(0x46b) || two(0x6e3)) hdr += 16; hdr += 1; }
      else if (type === 0xf01e) { ext = 'png'; if (two(0x6e1)) hdr += 16; hdr += 1; }
      else if (type === 0xf01f) { ext = 'bmp'; if (two(0x7a9)) hdr += 16; hdr += 1; }
      else if (type === 0xf029) { ext = 'tiff'; if (two(0x6e5)) hdr += 16; hdr += 1; }
      else if (type === 0xf01a || type === 0xf01b || type === 0xf01c) { ext = type === 0xf01a ? 'emf' : type === 0xf01b ? 'wmf' : 'pict'; if ((type === 0xf01a && two(0x3d5)) || (type === 0xf01b && two(0x217)) || (type === 0xf01c && two(0x543))) hdr += 16; hdr += 34; }
      if (ext) {
        let data = b.slice(body + hdr, lim);
        if (ext === 'bmp') { // DIB → BMP: thêm đầu tệp 14 byte
          const h = new Uint8Array(14 + data.length); const hv = new DataView(h.buffer); h[0] = 0x42; h[1] = 0x4d; hv.setUint32(2, h.length, true);
          const dib = new DataView(data.buffer, data.byteOffset, data.byteLength); const hs = dib.getUint32(0, true), bpp = dib.getUint16(14, true), clr = dib.getUint32(32, true);
          hv.setUint32(10, 14 + hs + (bpp <= 8 ? (clr || 1 << bpp) * 4 : 0), true); h.set(data, 14); data = h;
        }
        return { ext, data };
      }
    }
    o = body + len;
  }
  return undefined;
}

export async function docToDocx(buf: ArrayBuffer): Promise<{ docx: ArrayBuffer; notes: string[] }> {
  const cfb = readCfb(buf);
  const wd = cfb.read('WordDocument');
  if (!wd) throw new Error('Tệp .doc không có luồng WordDocument.');
  const notes = new Set<string>();
  const dv = new DataView(wd.buffer, wd.byteOffset, wd.byteLength);
  if (dv.getUint16(0, true) !== 0xa5ec) throw new Error('Tệp .doc hỏng (sai mã nhận dạng).');
  const nFib = dv.getUint16(2, true);
  if (nFib < 0xc1 && nFib !== 0x00c0) throw new Error('Tệp Word 6.0/95 quá cũ – hãy mở bằng Word và lưu lại.');
  const flags = dv.getUint16(10, true);
  if (flags & 0x0100) throw new Error('Tệp .doc được đặt mật khẩu mở – hãy bỏ mật khẩu trong Word rồi mở lại.');
  const tbl = cfb.read(flags & 0x0200 ? '1Table' : '0Table');
  if (!tbl) throw new Error('Tệp .doc thiếu luồng bảng (Table).');
  const data = cfb.read('Data');
  const tdv = new DataView(tbl.buffer, tbl.byteOffset, tbl.byteLength);
  const lw = (i: number) => dv.getInt32(64 + i * 4, true);
  const ccpText = lw(3), ccpFtn = lw(4), ccpHdd = lw(5), ccpAtn = lw(7), ccpEdn = lw(8);
  const fcl = (i: number): [number, number] => { const o = 154 + i * 8; return o + 8 <= wd.length && i < dv.getUint16(152, true) ? [dv.getUint32(o, true), dv.getUint32(o + 4, true)] : [0, 0]; };
  const tslice = ([fc, lcb]: [number, number]) => (lcb && fc + lcb <= tbl.length ? tbl.subarray(fc, fc + lcb) : undefined);
  /** PLC: n+1 CP rồi n phần tử cỡ cb */
  const plc = (b: Uint8Array | undefined, cb: number) => {
    if (!b) return { cps: [] as number[], items: [] as Uint8Array[] };
    const n = Math.floor((b.length - 4) / (4 + cb)); const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
    const cps: number[] = []; for (let i = 0; i <= n; i++) cps.push(v.getInt32(i * 4, true));
    const items: Uint8Array[] = []; for (let i = 0; i < n; i++) items.push(b.subarray((n + 1) * 4 + i * cb, (n + 1) * 4 + (i + 1) * cb));
    return { cps, items };
  };

  // ---------- bảng mảnh (piece table) ----------
  const clx = tslice(fcl(33));
  const prcs: Uint8Array[] = [];
  type Piece = { cp0: number; cp1: number; fc: number; w: number; prm: number };
  const pieces: Piece[] = [];
  if (clx) {
    let p = 0;
    while (p < clx.length && clx[p] === 1) { const cb = clx[p + 1] | (clx[p + 2] << 8); prcs.push(clx.subarray(p + 3, p + 3 + cb)); p += 3 + cb; }
    if (clx[p] === 2) {
      const lcb = new DataView(clx.buffer, clx.byteOffset + p + 1, 4).getUint32(0, true);
      const { cps, items } = plc(clx.subarray(p + 5, p + 5 + lcb), 8);
      items.forEach((it, i) => { const v = new DataView(it.buffer, it.byteOffset, 8); const fcRaw = v.getUint32(2, true); const comp = !!(fcRaw & 0x40000000); pieces.push({ cp0: cps[i], cp1: cps[i + 1], fc: comp ? (fcRaw & 0x3fffffff) / 2 : fcRaw, w: comp ? 1 : 2, prm: v.getUint16(6, true) }); });
    }
  }
  if (!pieces.length) { const fcMin = dv.getUint32(24, true); pieces.push({ cp0: 0, cp1: ccpText + ccpFtn + ccpHdd + 64, fc: fcMin, w: 1, prm: 0 }); }
  const CP1252: Record<number, number> = { 0x80: 0x20ac, 0x82: 0x201a, 0x83: 0x192, 0x84: 0x201e, 0x85: 0x2026, 0x86: 0x2020, 0x87: 0x2021, 0x88: 0x2c6, 0x89: 0x2030, 0x8a: 0x160, 0x8b: 0x2039, 0x8c: 0x152, 0x8e: 0x17d, 0x91: 0x2018, 0x92: 0x2019, 0x93: 0x201c, 0x94: 0x201d, 0x95: 0x2022, 0x96: 0x2013, 0x97: 0x2014, 0x98: 0x2dc, 0x99: 0x2122, 0x9a: 0x161, 0x9b: 0x203a, 0x9c: 0x153, 0x9e: 0x17e, 0x9f: 0x178 };
  const totalCp = pieces[pieces.length - 1].cp1;
  const text: string[] = new Array(totalCp);
  const fcOfCp = new Float64Array(totalCp);
  const pieceOf = new Int32Array(totalCp);
  pieces.forEach((pc, k) => {
    for (let cp = pc.cp0; cp < pc.cp1 && cp < totalCp; cp++) {
      const fc = pc.fc + (cp - pc.cp0) * pc.w; fcOfCp[cp] = fc; pieceOf[cp] = k;
      const c = pc.w === 2 ? (wd[fc] | (wd[fc + 1] << 8)) : (CP1252[wd[fc]] ?? wd[fc]);
      text[cp] = String.fromCharCode(c ?? 32);
    }
  });
  const pieceSprms = (k: number): Sprm[] => {
    const prm = pieces[k]?.prm ?? 0; if (!prm) return [];
    if (prm & 1) { const g = prcs[prm >> 1]; return g ? parseGrpprl(g) : []; }
    const isprm = (prm >> 1) & 0x7f, val = prm >> 8; if (!isprm) return [];
    // Prm0: bảng ánh xạ isprm → sprm (các sprm hay dùng)
    const MAP: Record<number, number> = { 0x04: 0x2403, 0x0d: 0x2416, 0x0e: 0x2417, 0x55: 0x0835, 0x56: 0x0836, 0x57: 0x0837, 0x5a: 0x083a, 0x5b: 0x083b, 0x5c: 0x083c, 0x5e: 0x2a3e, 0x64: 0x2a42, 0x69: 0x2a48 };
    const op = MAP[isprm]; if (!op) return [];
    const d = new Uint8Array([val]); return [{ op, d, dv: new DataView(d.buffer) }];
  };

  // ---------- CHPX / PAPX (FKP) ----------
  type Run = { fc0: number; fc1: number; g: Uint8Array; istd?: number };
  const fkpRuns = (bte: Uint8Array | undefined, para: boolean): Run[] => {
    const out: Run[] = []; const { items } = plc(bte, 4);
    for (const it of items) {
      const pn = new DataView(it.buffer, it.byteOffset, 4).getUint32(0, true) & 0x3fffff;
      const o = pn * 512; if (o + 512 > wd.length) continue;
      const pg = wd.subarray(o, o + 512); const pv = new DataView(pg.buffer, pg.byteOffset, 512);
      const n = pg[511];
      for (let i = 0; i < n; i++) {
        const fc0 = pv.getUint32(i * 4, true), fc1 = pv.getUint32((i + 1) * 4, true);
        if (para) {
          const bo = pg[(n + 1) * 4 + i * 13] * 2; if (!bo) { out.push({ fc0, fc1, g: new Uint8Array(0), istd: 0 }); continue; }
          let cb = pg[bo], q = bo + 1; let len: number;
          if (cb === 0) { cb = pg[q++]; len = cb * 2; } else len = cb * 2 - 1;
          const istd = pg[q] | (pg[q + 1] << 8);
          out.push({ fc0, fc1, istd, g: pg.slice(q + 2, q + len) });
        } else {
          const bo = pg[(n + 1) * 4 + i] * 2;
          if (!bo) { out.push({ fc0, fc1, g: new Uint8Array(0) }); continue; }
          const cb = pg[bo]; out.push({ fc0, fc1, g: pg.slice(bo + 1, bo + 1 + cb) });
        }
      }
    }
    return out.sort((a, b) => a.fc0 - b.fc0);
  };
  const chpx = fkpRuns(tslice(fcl(12)), false);
  const papx = fkpRuns(tslice(fcl(13)), true);
  const findRun = (runs: Run[], fc: number): Run | undefined => { let lo = 0, hi = runs.length - 1; while (lo <= hi) { const m = (lo + hi) >> 1; if (runs[m].fc1 <= fc) lo = m + 1; else if (runs[m].fc0 > fc) hi = m - 1; else return runs[m]; } return undefined; };

  // ---------- phông ----------
  const fonts: string[] = [];
  { const b = tslice(fcl(15)); if (b) { const v = new DataView(b.buffer, b.byteOffset, b.byteLength); let n = v.getUint16(0, true), p = 4; if (n === 0xffff) { n = v.getUint16(2, true); p = 6; } for (let i = 0; i < n && p < b.length; i++) { const cb = b[p] + 1; let nm = ''; for (let q = p + 40; q + 1 < p + cb; q += 2) { const c = v.getUint16(q, true); if (!c) break; nm += String.fromCharCode(c); } fonts.push(nm); p += cb; } } }

  // ---------- kiểu (STSH) ----------
  const styleIds = new Map<number, string>(), charStyleIds = new Map<number, string>();
  /** đánh số của kiểu đoạn (theo chuỗi kiểu gốc): istd → [ilfo, ilvl] */
  const styleNumRaw = new Map<number, { base: number; ilfo?: number; ilvl?: number }>();
  const styleNum = (istd: number, depth = 0): { ilfo: number; ilvl: number } => {
    const r = styleNumRaw.get(istd); if (!r || depth > 20) return { ilfo: 0, ilvl: 0 };
    const b = r.base !== 0xfff && r.base !== istd ? styleNum(r.base, depth + 1) : { ilfo: 0, ilvl: 0 };
    return { ilfo: r.ilfo ?? b.ilfo, ilvl: r.ilvl ?? b.ilvl };
  };
  const stylesXml: string[] = [];
  /** thuộc tính bật/tắt của từng kiểu (theo chuỗi kiểu gốc): istd → tên → bật; cần cho giá trị 0x81 "ngược với kiểu" */
  const styleTogRaw = new Map<number, { base: number; g: Map<string, number> }>();
  const styleTog = (istd: number, k: string, depth = 0): boolean => {
    const r = styleTogRaw.get(istd); if (!r || depth > 20) return false;
    const v = r.g.get(k), b = () => r.base !== 0xfff && r.base !== istd && styleTog(r.base, k, depth + 1);
    return v === undefined || v === 0x80 ? b() : v === 0x81 ? !b() : v === 1;
  };
  /** khúc chữ trong đoạn kiểu istd: kiểu đoạn và kiểu ký tự cùng bật thì Word triệt tiêu */
  const togIn = (istd: number) => (k: string, istdChar: number) => styleTog(istd, k) !== (istdChar >= 0 && styleTog(istdChar, k));
  let defFonts: number[] = [0, 0, 0];
  {
    const b = tslice(fcl(1));
    if (b) {
      const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
      const cbStshi = v.getUint16(0, true); const cstd = v.getUint16(2, true), cbBase = v.getUint16(4, true);
      if (cbStshi >= 20) defFonts = [v.getUint16(14, true), v.getUint16(16, true), v.getUint16(18, true)];
      let p = 2 + cbStshi;
      type Std = { istd: number; sti: number; stk: number; base: number; next: number; name: string; papx?: Uint8Array; chpx?: Uint8Array; tapx?: Uint8Array };
      const stds: Std[] = [];
      for (let istd = 0; istd < cstd && p + 2 <= b.length; istd++) {
        const cb = v.getUint16(p, true); const s0 = p + 2; p = s0 + cb; if (!cb) continue;
        const sti = v.getUint16(s0, true) & 0xfff, stk = v.getUint16(s0 + 2, true) & 15, base = v.getUint16(s0 + 2, true) >> 4, cupx = v.getUint16(s0 + 4, true) & 15, next = v.getUint16(s0 + 4, true) >> 4;
        let q = s0 + cbBase; const cch = v.getUint16(q, true); q += 2; let name = ''; for (let i = 0; i < cch; i++) name += String.fromCharCode(v.getUint16(q + i * 2, true)); q += cch * 2 + 2;
        const upx: Uint8Array[] = [];
        for (let k = 0; k < cupx && q + 2 <= p; k++) { if ((q - s0) & 1) q++; const n = v.getUint16(q, true); upx.push(b.subarray(q + 2, q + 2 + n)); q += 2 + n; }
        const st: Std = { istd, sti, stk, base, next, name };
        if (stk === 1) { st.papx = upx[0]?.subarray(2); st.chpx = upx[1]; }
        else if (stk === 2) st.chpx = upx[0];
        else if (stk === 3) { st.tapx = upx[0]; st.papx = upx[1]?.subarray(2); st.chpx = upx[2]; }
        stds.push(st);
        if (st.chpx && (stk === 1 || stk === 2)) styleTogRaw.set(istd, { base, g: new Map(parseGrpprl(st.chpx).filter((x) => TOGS[x.op]).map((x) => [TOGS[x.op], x.d[0]])) });
        else if (stk === 1 || stk === 2) styleTogRaw.set(istd, { base, g: new Map() });
        if (stk === 1) { const g = st.papx ? parseGrpprl(st.papx) : []; const f = g.find((x) => x.op === 0x460b), l = g.find((x) => x.op === 0x260a); styleNumRaw.set(istd, { base, ilfo: f ? s16(f) : undefined, ilvl: l ? l.d[0] : undefined }); }
      }
      const BUILTIN: Record<number, [string, string]> = { 0: ['Normal', 'Normal'], 65: ['DefaultParagraphFont', 'Default Paragraph Font'], 105: ['TableNormal', 'Normal Table'], 107: ['NoList', 'No List'], 15: ['Caption', 'caption'], 62: ['Title', 'Title'], 74: ['Subtitle', 'Subtitle'], 29: ['FootnoteText', 'footnote text'], 38: ['FootnoteReference', 'footnote reference'], 31: ['Header', 'header'], 32: ['Footer', 'footer'], 47: ['ListBullet', 'List Bullet'], 49: ['ListNumber', 'List Number'], 85: ['Hyperlink', 'Hyperlink'], 153: ['TableGrid', 'Table Grid'], 179: ['ListParagraph', 'List Paragraph'] };
      const used = new Set<string>();
      for (const s of stds) {
        let id: string, nm: string;
        if (s.sti >= 1 && s.sti <= 9) { id = 'Heading' + s.sti; nm = 'heading ' + s.sti; }
        else if (s.sti >= 19 && s.sti <= 27) { id = 'TOC' + (s.sti - 18); nm = 'toc ' + (s.sti - 18); }
        else if (BUILTIN[s.sti]) [id, nm] = BUILTIN[s.sti];
        else { nm = s.name.split(',')[0] || 'Style' + s.istd; id = nm.replace(/[^A-Za-z0-9]/g, '') || 'S' + s.istd; }
        while (used.has(id)) id += '_' + s.istd; used.add(id);
        (s.stk === 2 ? charStyleIds : styleIds).set(s.istd, id);
        if (s.stk === 3) styleIds.set(s.istd, id);
      }
      for (const s of stds) {
        const id = (s.stk === 2 ? charStyleIds : styleIds).get(s.istd)!;
        const type = s.stk === 1 ? 'paragraph' : s.stk === 2 ? 'character' : s.stk === 3 ? 'table' : 'numbering';
        const nm = s.sti >= 1 && s.sti <= 9 ? 'heading ' + s.sti : s.sti >= 19 && s.sti <= 27 ? 'toc ' + (s.sti - 18) : BUILTIN[s.sti]?.[1] ?? (s.name.split(',')[0] || id);
        const baseId = s.base !== 0xfff ? (s.stk === 2 ? charStyleIds : styleIds).get(s.base) : undefined;
        const nextId = s.next !== 0xfff && s.stk === 1 ? styleIds.get(s.next) : undefined;
        const pp = s.papx ? papOf(s.istd, parseGrpprl(s.papx), new Map()) : undefined;
        let numXml = '';
        if (pp) { const hasL = pp.sp.some((x) => x.op === 0x260a), hasF = pp.sp.some((x) => x.op === 0x460b); if (hasL || hasF) { const r = styleNum(s.istd); numXml = `<w:numPr><w:ilvl w:val="${r.ilvl}"/><w:numId w:val="${Math.max(0, r.ilfo)}"/></w:numPr>`; } }
        const pPr = pp ? pp.xml.replace('%NUM%', numXml) : '';
        const rPr = s.chpx ? rPrXml(parseGrpprl(s.chpx), fonts, charStyleIds, s.base !== 0xfff && s.base !== s.istd ? (k) => styleTog(s.base, k) : undefined) : '';
        stylesXml.push(`<w:style w:type="${type}"${s.istd === 0 || (s.sti === 65 && s.stk === 2) || (s.sti === 105 && s.stk === 3) ? ' w:default="1"' : ''}${s.sti === 0xffe ? ' w:customStyle="1"' : ''} w:styleId="${esc(id)}"><w:name w:val="${esc(nm)}"/>${baseId ? `<w:basedOn w:val="${esc(baseId)}"/>` : ''}${nextId ? `<w:next w:val="${esc(nextId)}"/>` : ''}<w:qFormat/>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}</w:style>`);
      }
    }
  }

  // ---------- danh sách (LST/LFO) ----------
  const absXml: string[] = [], numXml: string[] = [];
  /** Một cấp (LVL) ở vị trí p của luồng b → w:lvl và vị trí kết thúc */
  const lvlXml = (b: Uint8Array, v: DataView, p: number, k: number, styIdx?: number): { end: number; xml: string } => {
      const start = v.getInt32(p, true), nfc = b[p + 4], fl = b[p + 5], follow = b[p + 15];
      const cbC = b[p + 24], cbP = b[p + 25];
      const lvlNoRestart = !!(fl & 8), legal = !!(fl & 4), jc = fl & 3;
      let q = p + 28;
      const gp = parseGrpprl(b.subarray(q, q + cbP)); q += cbP;
      const gc = parseGrpprl(b.subarray(q, q + cbC)); q += cbC;
      const cch = v.getUint16(q, true); q += 2; let t = ''; for (let i = 0; i < cch; i++) { const c = v.getUint16(q + i * 2, true); t += c < 9 ? '%' + (c + 1) : String.fromCharCode(c); } q += cch * 2;
      const pp = papOf(0, gp, new Map()).xml.replace('%NUM%', '').replace(/<w:pStyle[^>]*\/>/, '');
      const rp = rPrXml(gc, fonts);
      const fmt = NFC[nfc] ?? 'decimal';
      const pst = styIdx !== undefined && styIdx !== 0xfff ? styleIds.get(styIdx) : undefined;
      return { end: q, xml: `<w:lvl w:ilvl="${k}"><w:start w:val="${start}"/><w:numFmt w:val="${fmt}"/>${lvlNoRestart ? '<w:lvlRestart w:val="0"/>' : ''}${pst ? `<w:pStyle w:val="${esc(pst)}"/>` : ''}${legal ? '<w:isLgl/>' : ''}<w:suff w:val="${['tab', 'space', 'nothing'][follow] ?? 'tab'}"/><w:lvlText w:val="${esc(t)}"/><w:lvlJc w:val="${['left', 'center', 'right'][jc] ?? 'left'}"/>${pp ? `<w:pPr>${pp}</w:pPr>` : ''}${rp ? `<w:rPr>${rp}</w:rPr>` : ''}</w:lvl>` };
  };
  {
    // các LVL nằm ngay sau mảng LSTF trong luồng bảng (ngoài lcb của PlfLst)
    const [fcLst, lcbLst] = fcl(73);
    const b = lcbLst && fcLst < tbl.length ? tbl.subarray(fcLst) : undefined;
    const lsids = new Map<number, number>();
    if (b && b.length > 2) {
      const v = new DataView(b.buffer, b.byteOffset, b.byteLength);
      const n = v.getInt16(0, true); let p = 2;
      const lst: { lsid: number; simple: boolean; styles: number[] }[] = [];
      for (let i = 0; i < n; i++) { const styles: number[] = []; for (let k = 0; k < 9; k++) styles.push(v.getUint16(p + 8 + k * 2, true)); lst.push({ lsid: v.getInt32(p, true), simple: !!(b[p + 26] & 1), styles }); p += 28; }
      lst.forEach((L, li) => {
        const lv: string[] = [];
        for (let k = 0; k < (L.simple ? 1 : 9) && p + 28 <= b.length; k++) {
          const l = lvlXml(b, v, p, k, L.styles[k]); lv.push(l.xml); p = l.end;
        }
        absXml.push(`<w:abstractNum w:abstractNumId="${li}"><w:multiLevelType w:val="${L.simple ? 'singleLevel' : 'multilevel'}"/>${lv.join('')}</w:abstractNum>`);
        lsids.set(L.lsid, li);
      });
    }
    const f = tslice(fcl(74));
    if (f && f.length >= 4) {
      const v = new DataView(f.buffer, f.byteOffset, f.byteLength);
      const n = v.getUint32(0, true);
      // sau mảng LFO là phần ghi đè của từng LFO (Đánh số lại từ đầu, đổi định dạng một cấp): cp (4 byte) rồi các LFOLVL
      let q = 4 + n * 16;
      for (let i = 0; i < n && 4 + i * 16 + 16 <= f.length; i++) {
        const lsid = v.getInt32(4 + i * 16, true), a = lsids.get(lsid), nOv = f[4 + i * 16 + 12]; let ov = '';
        q += 4;
        for (let j = 0; j < nOv && q + 8 <= f.length; j++) {
          const st = v.getInt32(q, true), fl = v.getUint32(q + 4, true), k = fl & 15; q += 8; let x = fl & 16 ? `<w:startOverride w:val="${st}"/>` : '';
          if (fl & 32) { if (q + 28 > f.length) break; const l = lvlXml(f, v, q, k); q = l.end; x += l.xml; }
          if (x) ov += `<w:lvlOverride w:ilvl="${k}">${x}</w:lvlOverride>`;
        }
        // giữ chỗ cho LFO hỏng để số thứ tự (numId = vị trí LFO) không trượt
        numXml.push(a === undefined ? '' : `<w:num w:numId="${i + 1}"><w:abstractNumId w:val="${a}"/>${ov}</w:num>`);
      }
    }
  }

  // ---------- ảnh, quan hệ ----------
  const zip = new JSZip();
  const rels: string[] = [];
  let relN = 0, imgN = 0;
  const addRel = (type: string, target: string) => { const id = 'rIdX' + ++relN; rels.push(`<Relationship Id="${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}" Target="${target}"/>`); return id; };
  const imgXml = (blip: Blip, cx: number, cy: number, anchor?: string) => {
    if (blip.ext === 'emf' || blip.ext === 'wmf' || blip.ext === 'pict') notes.add('ảnh dạng EMF/WMF (hiện khung trống)');
    const name = `media/image${++imgN}.${blip.ext === 'jpeg' ? 'jpeg' : blip.ext}`;
    zip.file('word/' + name, blip.data);
    const rid = addRel('image', name);
    const g = `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${imgN}" name="Ảnh ${imgN}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic>`;
    if (anchor) return `<w:r><w:drawing>${anchor.replace('%EXT%', `<wp:extent cx="${cx}" cy="${cy}"/>`).replace('%DOC%', `<wp:docPr id="${imgN}" name="Ảnh ${imgN}"/>`).replace('%G%', g)}</w:drawing></w:r>`;
    return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${imgN}" name="Ảnh ${imgN}"/>${g}</wp:inline></w:drawing></w:r>`;
  };
  /** ảnh cùng dòng: PICF ở luồng Data */
  const inlinePic = (fc: number): string => {
    if (!data || fc + 68 > data.length) { notes.add('ảnh'); return ''; }
    const v = new DataView(data.buffer, data.byteOffset, data.byteLength);
    const lcb = v.getInt32(fc, true), cbh = v.getUint16(fc + 4, true), mm = v.getInt16(fc + 6, true);
    const dxa = v.getInt16(fc + 28, true), dya = v.getInt16(fc + 30, true), mx = v.getUint16(fc + 32, true) || 1000, my = v.getUint16(fc + 34, true) || 1000;
    const cl = v.getInt16(fc + 36, true), ct = v.getInt16(fc + 38, true), cr = v.getInt16(fc + 40, true), cbt = v.getInt16(fc + 42, true);
    let o = fc + cbh; if (mm === 0x66) o += 1 + data[o];
    const blip = blipOf(data, o, Math.min(data.length, fc + lcb));
    if (!blip) { notes.add('đối tượng nhúng (OLE)'); return ''; }
    const cx = Math.round(((dxa - cl - cr) * mx) / 1000 * 635), cy = Math.round(((dya - ct - cbt) * my) / 1000 * 635);
    return imgXml(blip, Math.max(cx, 6350), Math.max(cy, 6350));
  };
  // hình nổi: PlcSpaMom (thân), PlcSpaHdr (đầu/chân trang): CP → FSPA (chỗ đặt) + OfficeArt trong luồng bảng (ảnh, nét, hộp chữ, nhóm)
  const spa = plc(tslice(fcl(40)), 26), spaHdr = plc(tslice(fcl(41)), 26);
  const txbxTxt = plc(tslice(fcl(56)), 22);
  const dgg = tslice(fcl(50));
  type Art = { type: number; id: number; fl: number; props: Map<number, number>; box?: number[]; grp?: number[]; kids?: Art[] };
  const blipStore: Blip[] = []; const arts = new Map<number, Art>();
  if (dgg) {
    const v = new DataView(dgg.buffer, dgg.byteOffset, dgg.byteLength);
    const readSp = (o: number, end: number): Art => {
      const a: Art = { type: 0, id: 0, fl: 0, props: new Map() };
      for (let q = o; q + 8 <= end;) {
        const vi = v.getUint16(q, true), t2 = v.getUint16(q + 2, true), l2 = v.getUint32(q + 4, true), d = q + 8;
        if (t2 === 0xf00a && l2 >= 8) { a.type = vi >> 4; a.id = v.getUint32(d, true); a.fl = v.getUint32(d + 4, true); }
        else if ((t2 === 0xf00b || t2 === 0xf121 || t2 === 0xf122) && d + (vi >> 4) * 6 <= end) for (let i = 0; i < vi >> 4; i++) a.props.set(v.getUint16(d + i * 6, true) & 0x3fff, v.getUint32(d + i * 6 + 2, true));
        else if (t2 === 0xf009 && l2 >= 16) a.grp = [0, 4, 8, 12].map((k) => v.getInt32(d + k, true));
        else if (t2 === 0xf00f && l2 >= 16) a.box = [0, 4, 8, 12].map((k) => v.getInt32(d + k, true));
        q = d + l2;
      }
      return a;
    };
    /** đọc các hình trong một khung chứa; nhóm: hình đầu là chính nhóm, còn lại là hình con */
    const walk = (o: number, end: number, into?: Art[]) => {
      while (o + 8 <= end) {
        const vi = v.getUint16(o, true), type = v.getUint16(o + 2, true), len = v.getUint32(o + 4, true); const body = o + 8, lim = Math.min(end, body + len);
        if (type === 0xf001) { // BStore: các FBSE
          let q = body; while (q + 8 <= lim) { const l2 = v.getUint32(q + 4, true); const fb = v.getUint16(q + 2, true) === 0xf007 ? q : -1;
            if (fb >= 0) { const cbName = dgg[q + 8 + 33]; const size = v.getUint32(q + 8 + 20, true), foDelay = v.getUint32(q + 8 + 28, true);
              let bl: Blip | undefined = l2 > 36 + cbName ? blipOf(dgg, q + 8 + 36 + cbName, q + 8 + l2) : undefined;
              if (!bl && wd && foDelay < wd.length) bl = blipOf(wd, foDelay, Math.min(wd.length, foDelay + size));
              blipStore.push(bl ?? { ext: '', data: new Uint8Array(0) }); }
            q += 8 + l2; }
        } else if (type === 0xf003) { // SpgrContainer
          const list: Art[] = []; walk(body, lim, list);
          const g = list.shift();
          if (g) { g.kids = list; if (into && !(g.fl & 4)) into.push(g); else if (g.fl & 4) list.forEach((k) => arts.set(k.id, k)); if (!(g.fl & 4)) arts.set(g.id, g); }
        } else if (type === 0xf004) { const a = readSp(body, lim); if (into) into.push(a); else arts.set(a.id, a); }
        else if ((vi & 15) === 15) walk(body, lim, into);
        o = body + len;
      }
    };
    // khung chung (BStore) rồi từng bản vẽ (thân, đầu trang), mỗi bản vẽ có 1 byte đánh dấu đứng trước
    if (dgg.length >= 8) { let o = 8 + v.getUint32(4, true); walk(0, Math.min(o, dgg.length)); while (o + 9 <= dgg.length) { const e = o + 9 + v.getUint32(o + 5, true); walk(o + 1, Math.min(e, dgg.length)); o = e; } }
  }
  const pt = (tw: number) => `${Math.round(tw * 5) / 100}pt`;
  /** một hình → VML (bộ đọc .docx vẽ và cho sửa như hình của tệp .docx cũ); '' = chưa đọc được */
  const vml = (a: Art, pos: string, xy: number[] | null, top: boolean): string => {
    const P = a.props, bool = (id: number, bit: number, def: boolean) => { const x = P.get(id); return x !== undefined && x & (bit << 16) ? !!(x & bit) : def; };
    const col = (x: number | undefined) => (x === undefined || x >>> 24 ? '' : '#' + cref(x));
    const flip = (a.fl & 0x40 ? 'x' : '') + (a.fl & 0x80 ? 'y' : ''), rot = (P.get(4) ?? 0) | 0;
    const st = pos + (rot ? `;rotation:${Math.round((rot / 65536) * 100) / 100}` : '');
    const isLine = a.type === 20 || a.type === 32;
    if (a.kids) {
      const g = a.grp ?? [0, 0, 1, 1];
      const inner = a.kids.map((k) => { const b = k.box ?? [0, 0, 0, 0]; return vml(k, `position:absolute;left:${b[0]};top:${b[1]};width:${b[2] - b[0]};height:${b[3] - b[1]}`, b, false); }).join('');
      return inner ? `<v:group style="${st}${flip ? `;flip:${flip}` : ''}" coordorigin="${g[0]},${g[1]}" coordsize="${g[2] - g[0]},${g[3] - g[1]}">${inner}%WRAP%</v:group>` : '';
    }
    const pib = P.get(0x0104), bl = pib ? blipStore[pib - 1] : undefined;
    if (bl?.ext) { const name = `media/image${++imgN}.${bl.ext}`; zip.file('word/' + name, bl.data); return `<v:rect style="${st}" stroked="f" filled="f"><v:imagedata r:id="${addRel('image', name)}"/>${top ? '%WRAP%' : ''}</v:rect>`; }
    const TAG: Record<number, string> = { 1: 'rect', 2: 'roundrect', 3: 'oval', 20: 'line', 32: 'line', 202: 'rect', 0: 'rect' };
    const tag = TAG[a.type], txId = P.get(0x80);
    if (!tag && !txId) return '';
    const stroked = bool(0x1ff, 8, true), w = P.get(0x1cb) ?? 9525, dash = ['', 'shortdash', 'shortdot', 'shortdashdot', 'shortdashdotdot', 'dot', 'dash', 'longdash', 'dashdot', 'longdashdot', 'longdashdotdot'][P.get(0x1ce) ?? 0] ?? '', cp = ['', 'thinthin', 'thickthin', 'thinthick', 'thickbetweenthin'][P.get(0x1cd) ?? 0] ?? '';
    const AR = ['', 'block', 'classic', 'diamond', 'oval', 'open'], a0 = AR[P.get(0x1d0) ?? 0] ?? '', a1 = AR[P.get(0x1d1) ?? 0] ?? '';
    const line = stroked ? ` strokecolor="${col(P.get(0x1c0)) || '#000000'}" strokeweight="${Math.round((w / 12700) * 100) / 100}pt"` : ' stroked="f"';
    const strk = stroked && (dash || cp || a0 || a1) ? `<v:stroke${dash ? ` dashstyle="${dash}"` : ''}${cp ? ` linestyle="${cp}"` : ''}${a0 ? ` startarrow="${a0}"` : ''}${a1 ? ` endarrow="${a1}"` : ''}/>` : '';
    if (isLine && xy) {
      const u = top ? pt : String, [x0, x1] = a.fl & 0x40 ? [xy[2], xy[0]] : [xy[0], xy[2]], [y0, y1] = a.fl & 0x80 ? [xy[3], xy[1]] : [xy[1], xy[3]];
      return `<v:line style="${st}" from="${u(x0)},${u(y0)}" to="${u(x1)},${u(y1)}"${line}>${strk}${top ? '%WRAP%' : ''}</v:line>`;
    }
    const fill = bool(0x1bf, 0x10, true) ? ` fillcolor="${col(P.get(0x181)) || '#FFFFFF'}"` : ' filled="f"';
    let tx = '';
    if (txId) {
      const i = (txId >>> 16) - 1, c0 = txbxTxt.cps[i], c1 = txbxTxt.cps[i + 1];
      if (c0 !== undefined && c1 > c0) {
        const keep: [boolean[], string, number] = [fieldStack, fsStory, fsEnd]; // trường của mạch chữ ngoài còn dang dở
        const base = ccpText + ccpFtn + ccpHdd + ccpAtn + ccpEdn, ps = parasOf(base + c0, base + c1);
        const ins = [0x81, 0x82, 0x83, 0x84].map((k, j) => `${Math.round(((P.get(k) ?? (j & 1 ? 45720 : 91440)) / 12700) * 100) / 100}pt`).join(',');
        const va = ['', 'middle', 'bottom', '', 'middle', 'bottom'][P.get(0x87) ?? 0] ?? '';
        // dấu đoạn cuối cùng là của Word thêm để ngăn các hộp
        tx = `<v:textbox inset="${ins}"${va ? ` style="v-text-anchor:${va}"` : ''}><w:txbxContent>${bodyXml(ps.length > 1 && ps[ps.length - 1].cp1 === ps[ps.length - 1].cp0 ? ps.slice(0, -1) : ps, 'box') || '<w:p/>'}</w:txbxContent></v:textbox>`;
        [fieldStack, fsStory, fsEnd] = keep;
      }
    }
    if (!tag) notes.add('dáng hình vẽ (hiện khung chữ nhật)');
    return `<v:${tag ?? 'rect'} style="${st}${flip ? `;flip:${flip}` : ''}"${fill}${line}>${strk}${tx}${top ? '%WRAP%' : ''}</v:${tag ?? 'rect'}>`;
  };
  const floatPic = (cp: number, hdr = false): string => {
    const S = hdr ? spaHdr : spa, i = S.cps.indexOf(cp); if (i < 0 || !S.items[i]) { notes.add('hình vẽ'); return ''; }
    const it = S.items[i]; const v = new DataView(it.buffer, it.byteOffset, 26);
    const spid = v.getUint32(0, true), l = v.getInt32(4, true), t = v.getInt32(8, true), r = v.getInt32(12, true), b = v.getInt32(16, true), fl = v.getUint16(20, true);
    const art = arts.get(spid), pib = art?.props.get(0x0104); const bl = pib ? blipStore[pib - 1] : undefined;
    const relH = ['margin', 'page', 'column'][(fl >> 1) & 3] ?? 'column', relV = ['margin', 'page', 'paragraph'][(fl >> 3) & 3] ?? 'paragraph';
    const wr = (fl >> 5) & 15, behind = !!(fl & 0x4000);
    // căn theo lề/trang (Căn giữa, Căn phải…) ghi riêng trong thuộc tính hình
    const aH = ['', 'left', 'center', 'right', 'inside', 'outside'][art?.props.get(0x38f) ?? 0] ?? '', aV = ['', 'top', 'center', 'bottom', 'inside', 'outside'][art?.props.get(0x391) ?? 0] ?? '';
    const rH = ['margin', 'page', 'column', 'character'][art?.props.get(0x390) ?? -1] ?? relH, rV = ['margin', 'page', 'paragraph', 'line'][art?.props.get(0x392) ?? -1] ?? relV;
    if (bl?.ext) {
      const wrap = wr === 3 ? '<wp:wrapNone/>' : wr === 1 ? '<wp:wrapTopAndBottom/>' : '<wp:wrapSquare wrapText="bothSides"/>';
      const anchor = `<wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="${spid}" behindDoc="${behind ? 1 : 0}" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="${rH}">${aH ? `<wp:align>${aH}</wp:align>` : `<wp:posOffset>${l * 635}</wp:posOffset>`}</wp:positionH><wp:positionV relativeFrom="${rV}">${aV ? `<wp:align>${aV}</wp:align>` : `<wp:posOffset>${t * 635}</wp:posOffset>`}</wp:positionV>%EXT%${wrap}%DOC%<wp:cNvGraphicFramePr/>%G%</wp:anchor>`;
      return imgXml(bl, Math.max(6350, (r - l) * 635), Math.max(6350, (b - t) * 635), anchor);
    }
    const rel = (x: string) => (x === 'column' || x === 'paragraph' ? 'text' : x === 'character' ? 'char' : x);
    const line = art && !art.kids && (art.type === 20 || art.type === 32);
    const pos = `position:absolute;${line ? '' : `margin-left:${pt(l)};margin-top:${pt(t)};width:${pt(r - l)};height:${pt(b - t)};`}z-index:${behind ? -1 : 1}${aH ? `;mso-position-horizontal:${aH}` : ''};mso-position-horizontal-relative:${rel(rH)}${aV ? `;mso-position-vertical:${aV}` : ''};mso-position-vertical-relative:${rel(rV)}`;
    const x = art ? vml(art, pos, [l, t, r, b], true) : '';
    if (!x) { notes.add('hình vẽ'); return ''; }
    const wt = ['square', 'topAndBottom', 'square', '', 'tight', 'through'][wr] ?? 'square';
    return `<w:r><w:pict>${x.replace('%WRAP%', wt ? `<w10:wrap type="${wt}"/>` : '')}</w:pict></w:r>`;
  };

  // ---------- chú thích cuối trang ----------
  const fnRef = plc(tslice(fcl(2)), 2), fnTxt = plc(tslice(fcl(3)), 0);
  const fnIdx = new Map<number, number>(); fnRef.cps.slice(0, fnRef.items.length).forEach((cp, i) => fnIdx.set(cp, i));
  const enRef = plc(tslice(fcl(46)), 2), enTxt = plc(tslice(fcl(47)), 0);
  const enIdx = new Map<number, number>(); enRef.cps.slice(0, enRef.items.length).forEach((cp, i) => enIdx.set(cp, i));

  // ---------- dấu trang (bookmark) ----------
  const bmAt = new Map<number, string>();
  {
    const st = tslice(fcl(21)); const names: string[] = [];
    if (st && st.length > 6) { const v = new DataView(st.buffer, st.byteOffset, st.byteLength); const ext = v.getUint16(0, true) === 0xffff; let p = ext ? 2 : 0; const n = v.getUint16(p, true); const cbExtra = v.getUint16(p + 2, true); p += 4;
      for (let i = 0; i < n && p + 2 <= st.length; i++) { const cch = v.getUint16(p, true); p += 2; let t = ''; for (let k = 0; k < cch; k++) t += String.fromCharCode(v.getUint16(p + k * 2, true)); p += cch * 2 + cbExtra; names.push(t); } }
    const bkf = plc(tslice(fcl(22)), 4), bkl = plc(tslice(fcl(23)), 0);
    const add = (cp: number, x: string) => bmAt.set(cp, (bmAt.get(cp) ?? '') + x);
    bkf.items.forEach((it, i) => { const ibkl = new DataView(it.buffer, it.byteOffset, 4).getUint16(0, true); const nm = names[i]; if (!nm) return; add(bkf.cps[i], `<w:bookmarkStart w:id="${i}" w:name="${esc(nm)}"/>`); const e = bkl.cps[ibkl]; if (e !== undefined) add(e, `<w:bookmarkEnd w:id="${i}"/>`); });
  }

  // ---------- dựng XML một đoạn văn bản (khoảng CP) ----------
  // trường (TOC, HYPERLINK…) có thể trải qua nhiều đoạn: ngăn xếp giữ qua các đoạn liền nhau của cùng mạch văn bản
  let fieldStack: boolean[] = [], fsStory = '', fsEnd = -1;
  const runsXml = (cp0: number, cp1: number, story: Story, istd = 0): string => {
    let out = '', buf = '', cur = '', instr = '';
    if (story !== fsStory || cp0 !== fsEnd + 1) fieldStack = [];
    fsStory = story; fsEnd = cp1;
    const flushI = () => { if (instr) { out += `<w:r><w:instrText xml:space="preserve">${esc(instr)}</w:instrText></w:r>`; instr = ''; } };
    const flush = () => { if (buf) { out += `<w:r>${cur ? `<w:rPr>${cur}</w:rPr>` : ''}<w:t xml:space="preserve">${esc(buf)}</w:t></w:r>`; buf = ''; } };
    let lastRun: Run | undefined, lastPiece = -1, rpr = '', special = false, picFc = -1;
    for (let cp = cp0; cp < cp1; cp++) {
      const ch = text[cp]; if (ch === undefined) break;
      if (story === 'main' && bmAt.has(cp)) { flushI(); flush(); out += bmAt.get(cp); }
      const fc = fcOfCp[cp];
      const run = findRun(chpx, fc);
      if (run !== lastRun || pieceOf[cp] !== lastPiece) {
        lastRun = run; lastPiece = pieceOf[cp];
        const sp = [...(run ? parseGrpprl(run.g) : []), ...pieceSprms(pieceOf[cp])];
        rpr = rPrXml(sp, fonts, charStyleIds, togIn(istd));
        special = sp.some((s) => s.op === 0x0855 && s.d[0]);
        const pl = sp.find((s) => s.op === 0x6a03); picFc = pl ? pl.dv.getUint32(0, true) : -1;
        if (sp.some((s) => s.op === 0x080a && s.d[0])) special = true;
      }
      const code = ch.charCodeAt(0);
      const inInstr = fieldStack.length > 0 && fieldStack[fieldStack.length - 1];
      const emit = (x: string) => { flushI(); flush(); out += x; };
      if (code === 0x13) { emit(`<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}<w:fldChar w:fldCharType="begin"/></w:r>`); fieldStack.push(true); continue; }
      if (code === 0x14 && fieldStack.length) { emit(`<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}<w:fldChar w:fldCharType="separate"/></w:r>`); fieldStack[fieldStack.length - 1] = false; continue; }
      if (code === 0x15 && fieldStack.length) { emit(`<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}<w:fldChar w:fldCharType="end"/></w:r>`); fieldStack.pop(); continue; }
      if (inInstr) {
        if (code === 1 || code === 8) continue;
        if (!instr) flush();
        instr += ch; continue;
      }
      if (special || code < 32) {
        if (code === 1 && picFc >= 0) { emit(inlinePic(picFc)); continue; }
        if (code === 8 && story !== 'note' && story !== 'box') { emit(story === 'hdr' ? floatPic(cp - hdrBase, true) : floatPic(cp)); continue; }
        if (code === 2 && story === 'main') { if (fnIdx.has(cp)) { emit(`<w:r><w:rPr>${rpr}<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${fnIdx.get(cp)! + 1}"/></w:r>`); continue; } if (enIdx.has(cp)) { emit(`<w:r><w:rPr>${rpr}<w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="${enIdx.get(cp)! + 1}"/></w:r>`); continue; } }
        if (code === 2 && story === 'note') { emit(`<w:r><w:rPr>${rpr}<w:vertAlign w:val="superscript"/></w:rPr><w:footnoteRef/></w:r>`); continue; }
        if (code === 9) { emit(`<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}<w:tab/></w:r>`); continue; }
        if (code === 11) { emit(`<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}<w:br/></w:r>`); continue; }
        if (code === 12) { emit('<w:r><w:br w:type="page"/></w:r>'); continue; }
        if (code === 14) { emit('<w:r><w:br w:type="column"/></w:r>'); continue; }
        if (code === 30) { emit(`<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}<w:noBreakHyphen/></w:r>`); continue; }
        if (code === 31) { emit(`<w:r>${rpr ? `<w:rPr>${rpr}</w:rPr>` : ''}<w:softHyphen/></w:r>`); continue; }
        if (code < 32) continue;
        if (special && code === 0x28) { continue; }
      }
      if (rpr !== cur) { flush(); cur = rpr; }
      buf += ch === '\u00a0' ? '\u00a0' : ch;
    }
    flushI(); flush();
    return out;
  };

  /** Danh sách đoạn trong một khoảng CP (dấu kết thúc đoạn: \r, \x07, \x0c cuối section) */
  /** Thuộc tính quá dài (bảng nhiều cột, nhiều điểm dừng tab) nằm ở luồng Data, PAPX chỉ giữ vị trí */
  const hugePap = (sp: Sprm[]): Sprm[] => (sp.some((s) => s.op === 0x6645 || s.op === 0x6646 || s.op === 0x646b) ? sp.flatMap((s) => {
    if (s.op !== 0x6645 && s.op !== 0x6646 && s.op !== 0x646b) return [s];
    const o = s.dv.getUint32(0, true); if (!data || o + 2 > data.length) return [];
    return parseGrpprl(data.subarray(o + 2, Math.min(data.length, o + 2 + (data[o] | (data[o + 1] << 8)))));
  }) : sp);
  type Para = { cp0: number; cp1: number; mark: string; pap: Pap };
  const parasOf = (cp0: number, cp1: number): Para[] => {
    const out: Para[] = []; let s = cp0;
    for (let cp = cp0; cp < cp1; cp++) {
      const c = text[cp];
      if (c === '\r' || c === '\x07' || (c === '\x0c' && secEnds.has(cp + 1))) {
        const run = findRun(papx, fcOfCp[cp]);
        const sp = [...(run ? hugePap(parseGrpprl(run.g)) : []), ...pieceSprms(pieceOf[cp])];
        out.push({ cp0: s, cp1: cp, mark: c, pap: papOf(run?.istd ?? 0, sp, styleIds) });
        s = cp + 1;
      }
    }
    if (s < cp1) out.push({ cp0: s, cp1, mark: '', pap: papOf(0, [], styleIds) });
    return out;
  };
  const paraXml = (p: Para, story: Story, sectPr = '') => {
    const hasL = p.pap.sp.some((s) => s.op === 0x260a), hasF = p.pap.sp.some((s) => s.op === 0x460b);
    // đánh số hiệu lực = trực tiếp, thiếu phần nào lấy theo kiểu – ghi đủ ilvl + numId (không dựa vào kế thừa)
    let num = '';
    if (hasF || hasL) { const st = styleNum(p.pap.istd); const f = hasF ? p.pap.ilfo : st.ilfo, l = hasL ? p.pap.ilvl : st.ilvl; num = `<w:numPr><w:ilvl w:val="${l}"/><w:numId w:val="${f > 0 && numXml[f - 1] ? f : 0}"/></w:numPr>`; }

    // dấu đoạn mang định dạng ký tự (cỡ chữ dòng trống)
    const mr = findRun(chpx, fcOfCp[p.cp1] ?? 0); const markR = mr ? rPrXml(parseGrpprl(mr.g), fonts, charStyleIds, togIn(p.pap.istd)) : '';
    const ppr = p.pap.xml.replace('%NUM%', num) + (markR ? `<w:rPr>${markR}</w:rPr>` : '') + sectPr;
    return `<w:p>${ppr ? `<w:pPr>${ppr}</w:pPr>` : ''}${runsXml(p.cp0, p.cp1, story, p.pap.istd)}</w:p>`;
  };
  /** Dựng thân (đoạn + bảng) */
  const bodyXml = (paras: Para[], story: Story, sectAt?: Map<number, string>, inCell = false) => {
    let out = ''; let i = 0;
    while (i < paras.length) {
      const p = paras[i];
      if (!p.pap.inTable || inCell) { out += paraXml(p, story, sectAt?.get(p.cp1 + 1) ?? ''); i++; continue; }
      // gom các hàng của bảng
      const rows: { cells: Para[][]; tap: Tap }[] = [];
      let cells: Para[][] = [], cell: Para[] = [];
      while (i < paras.length && paras[i].pap.inTable) {
        const q = paras[i];
        if (q.pap.ttp) { rows.push({ cells, tap: tapOf(q.pap.sp) }); cells = []; cell = []; i++; continue; }
        cell.push(q);
        if (q.mark === '\x07') { cells.push(cell); cell = []; }
        i++;
      }
      if (cell.length) cells.push(cell);
      if (cells.length) rows.push({ cells, tap: tapOf([]) });
      out += tableXml(rows, story);
    }
    return out;
  };
  const tableXml = (rows: { cells: Para[][]; tap: Tap }[], story: Story) => {
    const t0 = rows.find((r) => r.tap.cols.length)?.tap ?? rows[0].tap;
    // lưới cột: hợp mọi mốc cột của các hàng
    const edges = Array.from(new Set(rows.flatMap((r) => r.tap.cols))).sort((a, b) => a - b);
    const grid = edges.slice(1).map((e, k) => Math.max(1, e - edges[k]));
    // mép trái viền bảng = mốc cột đầu; w:tblInd (chế độ tương thích cũ) đo tới chữ ô đầu nên cộng lề trái của ô
    const gap = Math.max(0, t0.gap), mL = t0.pad[1] ?? gap, mR = t0.pad[3] ?? gap, x00 = t0.cols[0] ?? 0;
    const mar = (p: (number | undefined)[]) => ['top', 'left', 'bottom', 'right'].map((k, i) => (p[i] === undefined ? '' : `<w:${k} w:w="${p[i]}" w:type="dxa"/>`)).join('');
    const tblPr = `<w:tblPr>${t0.width || '<w:tblW w:w="0" w:type="auto"/>'}${t0.jc ? `<w:jc w:val="${t0.jc}"/>` : ''}${t0.cols.length ? `<w:tblInd w:w="${x00 + mL}" w:type="dxa"/>` : ''}${t0.borders}<w:tblLayout w:type="fixed"/><w:tblCellMar>${mar([t0.pad[0], mL, t0.pad[2], mR])}</w:tblCellMar><w:tblLook w:val="04A0"/></w:tblPr>`;
    let out = `<w:tbl>${tblPr}<w:tblGrid>${grid.map((g) => `<w:gridCol w:w="${g}"/>`).join('')}</w:tblGrid>`;
    for (const r of rows) {
      const tp = r.tap;
      out += `<w:tr><w:trPr>${tp.cantSplit ? '<w:cantSplit/>' : ''}${tp.header ? '<w:tblHeader/>' : ''}${tp.height ? `<w:trHeight w:val="${Math.abs(tp.height)}" w:hRule="${tp.height < 0 ? 'exact' : 'atLeast'}"/>` : ''}</w:trPr>`;
      for (let c = 0; c < r.cells.length; c++) {
        const tc = tp.tc[c];
        if (tc && tc.merge === 2) continue; // ô bị gộp ngang (cũ)
        const x0 = tp.cols[c] ?? 0; let c1 = c + 1; while (tp.tc[c1]?.merge === 2) c1++;
        const x1 = tp.cols[c1] ?? x0; const span = Math.max(1, edges.indexOf(x1) - edges.indexOf(x0));
        const vm = tc ? (tc.vmerge === 3 ? '<w:vMerge w:val="restart"/>' : tc.vmerge === 1 ? '<w:vMerge/>' : '') : '';
        const brc = tc && tc.brc.some((x) => x) ? `<w:tcBorders>${tc.brc.join('')}</w:tcBorders>` : '';
        const shd = tp.shd[c] ?? '';
        const va = tc ? ['', '<w:vAlign w:val="center"/>', '<w:vAlign w:val="bottom"/>'][tc.valign] ?? '' : '';
        out += `<w:tc><w:tcPr><w:tcW w:w="${Math.max(0, x1 - x0)}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}${vm}${brc}${shd}${tp.cpad.get(c)?.some((x) => x !== undefined) ? `<w:tcMar>${mar(tp.cpad.get(c)!)}</w:tcMar>` : ''}${va}</w:tcPr>${bodyXml(r.cells[c], story, undefined, true) || '<w:p/>'}</w:tc>`;
      }
      out += '</w:tr>';
    }
    return out + '</w:tbl>';
  };

  // ---------- section ----------
  const sed = plc(tslice(fcl(6)), 12);
  const secEnds = new Set<number>(sed.cps.slice(1));
  const hdd = plc(tslice(fcl(11)), 0);
  const hdrBase = ccpText + ccpFtn;
  const hdrParts: string[] = [];
  const hfRef = (secI: number, k: number): string | undefined => {
    // mỗi section 6 mục (đầu chẵn, đầu lẻ, chân chẵn, chân lẻ, đầu trang đầu, chân trang đầu); 6 mục đầu là dấu phân cách chú thích
    const i = 6 + secI * 6 + k; const a = hdd.cps[i], b = hdd.cps[i + 1];
    if (a === undefined || b === undefined || b <= a) return undefined;
    const ps = parasOf(hdrBase + a, hdrBase + b);
    // phần cuối là dấu đoạn thừa do Word thêm
    const xml = bodyXml(ps.length > 1 && ps[ps.length - 1].cp1 - ps[ps.length - 1].cp0 === 0 ? ps.slice(0, -1) : ps, 'hdr');
    const isH = k === 0 || k === 1 || k === 4;
    const n = hdrParts.length + 1; const name = `${isH ? 'header' : 'footer'}${n}.xml`;
    hdrParts.push(name);
    zip.file('word/' + name, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${isH ? 'hdr' : 'ftr'} ${NS}>${xml || '<w:p/>'}</w:${isH ? 'hdr' : 'ftr'}>`);
    return addRel(isH ? 'header' : 'footer', name);
  };
  const sectAt = new Map<number, string>();
  let lastSect = '';
  const prevHF: (string | undefined)[] = new Array(6);
  sed.items.forEach((it, si) => {
    const fcSepx = new DataView(it.buffer, it.byteOffset, 12).getInt32(2, true);
    let sp: Sprm[] = [];
    if (fcSepx >= 0 && fcSepx + 2 <= wd.length) { const cb = dv.getUint16(fcSepx, true); sp = parseGrpprl(wd.subarray(fcSepx + 2, fcSepx + 2 + cb)); }
    let w = 12240, h = 15840, l = 1800, r = 1800, t = 1440, b = 1440, hd = 720, ft = 720, orient = '', bkc = 2, title = false, cols = 1, colSp = 720, pgStart = 0, restart = false, gutter = 0, pgFmt = 0, vjc = 0, clm = 0, pitch = 0, bprop = 0;
    const pgB: Record<string, string> = {};
    for (const s of sp) {
      switch (s.op) {
        case 0xb01f: w = u16s(s); break; case 0xb020: h = u16s(s); break;
        case 0xb021: l = u16s(s); break; case 0xb022: r = u16s(s); break;
        case 0x9023: t = s16(s); break; case 0x9024: b = s16(s); break;
        case 0xb017: hd = u16s(s); break; case 0xb018: ft = u16s(s); break;
        case 0x301d: orient = s.d[0] === 2 ? 'landscape' : ''; break;
        case 0x3009: bkc = s.d[0]; break;
        case 0x300a: title = !!s.d[0]; break;
        case 0x500b: cols = u16s(s) + 1; break;
        case 0x900c: colSp = u16s(s); break;
        case 0x501c: pgStart = u16s(s); break;
        case 0x3011: restart = !!s.d[0]; break;
        case 0xb025: gutter = u16s(s); break;
        case 0x7044: pgStart = s.dv.getUint32(0, true); break;
        case 0x300e: pgFmt = s.d[0]; break;
        case 0x301a: vjc = s.d[0]; break;
        case 0x5032: clm = u16s(s); break;
        case 0x9031: pitch = u16s(s); break;
        case 0x522f: bprop = u16s(s); break; // viền trang: trang áp dụng, tính từ chữ hay mép trang
        case 0x702b: pgB.top = brcXml('top', s.d, 0, false); break; case 0x702c: pgB.left = brcXml('left', s.d, 0, false); break;
        case 0x702d: pgB.bottom = brcXml('bottom', s.d, 0, false); break; case 0x702e: pgB.right = brcXml('right', s.d, 0, false); break;
        case 0xd234: pgB.top = brcXml('top', s.d, 0, true); break; case 0xd235: pgB.left = brcXml('left', s.d, 0, true); break;
        case 0xd236: pgB.bottom = brcXml('bottom', s.d, 0, true); break; case 0xd237: pgB.right = brcXml('right', s.d, 0, true); break;
      }
    }
    const refs: string[] = [];
    for (const [k, tag, type] of [[1, 'headerReference', 'default'], [0, 'headerReference', 'even'], [4, 'headerReference', 'first'], [3, 'footerReference', 'default'], [2, 'footerReference', 'even'], [5, 'footerReference', 'first']] as [number, string, string][]) {
      const id = hfRef(si, k) ?? prevHF[k]; prevHF[k] = id;
      if (id) refs.push(`<w:${tag} w:type="${type}" r:id="${id}"/>`);
    }
    const sides = ['top', 'left', 'bottom', 'right'].map((k) => (pgB[k] && !pgB[k].includes('"nil"') ? pgB[k] : '')).join('');
    const pgBdr = sides ? `<w:pgBorders${['', ' w:display="firstPage"', ' w:display="notFirstPage"'][bprop & 7] ?? ''}${(bprop >> 3) & 3 ? ' w:zOrder="back"' : ''}${(bprop >> 5) & 7 ? ' w:offsetFrom="page"' : ''}>${sides}</w:pgBorders>` : '';
    const typ = ['continuous', 'nextColumn', 'nextPage', 'evenPage', 'oddPage'][bkc] ?? 'nextPage';
    const x = `<w:sectPr>${refs.join('')}<w:type w:val="${typ}"/><w:pgSz w:w="${w}" w:h="${h}"${orient ? ` w:orient="${orient}"` : ''}/><w:pgMar w:top="${t}" w:right="${r}" w:bottom="${b}" w:left="${l}" w:header="${hd}" w:footer="${ft}" w:gutter="${gutter}"/>${pgBdr}${restart || pgFmt ? `<w:pgNumType${pgFmt ? ` w:fmt="${NFC[pgFmt] ?? 'decimal'}"` : ''}${restart ? ` w:start="${pgStart}"` : ''}/>` : ''}<w:cols w:space="${colSp}"${cols > 1 ? ` w:num="${cols}"` : ''}/>${vjc ? `<w:vAlign w:val="${['top', 'center', 'both', 'bottom'][vjc] ?? 'top'}"/>` : ''}${title ? '<w:titlePg/>' : ''}${clm ? `<w:docGrid w:type="${['', 'linesAndChars', 'lines', 'snapToChars'][clm] ?? 'lines'}" w:linePitch="${pitch}"/>` : ''}</w:sectPr>`;
    if (si === sed.items.length - 1) lastSect = x; else sectAt.set(sed.cps[si + 1], x);
  });
  if (!lastSect) lastSect = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>';

  // ---------- thân văn bản ----------
  let mainParas = parasOf(0, ccpText);
  // đoạn cuối cùng của tài liệu (dấu đoạn cuối) giữ nguyên
  const body = bodyXml(mainParas, 'main', sectAt);
  mainParas = [];
  // chú thích cuối trang
  const notesXml = (txt: typeof fnTxt, base: number, kind: 'footnote' | 'endnote') => {
    const out: string[] = [];
    for (let i = 0; i + 1 < txt.cps.length; i++) { const a = txt.cps[i], b = txt.cps[i + 1]; if (b <= a) continue; const ps = parasOf(base + a, base + b); out.push(`<w:${kind} w:id="${i + 1}">${bodyXml(ps.filter((p) => p.cp1 > p.cp0 || p.mark === '\r'), 'note')}</w:${kind}>`); }
    return out;
  };
  const fns = notesXml(fnTxt, ccpText, 'footnote');
  const ens = notesXml(enTxt, ccpText + ccpFtn + ccpHdd + ccpAtn, 'endnote');
  if (ccpAtn) notes.add('nhận xét');

  // ---------- gói DOCX ----------
  const fA = fonts[defFonts[0]] || 'Times New Roman', fE = fonts[defFonts[1]] || fA, fO = fonts[defFonts[2]] || fA;
  zip.file('word/styles.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${esc(fA)}" w:hAnsi="${esc(fA)}" w:eastAsia="${esc(fE)}" w:cs="${esc(fO)}"/><w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="vi-VN"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr/></w:pPrDefault></w:docDefaults>${stylesXml.join('')}</w:styles>`);
  if (absXml.length) { zip.file('word/numbering.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering ${NS}>${absXml.join('')}${numXml.join('')}</w:numbering>`); addRel('numbering', 'numbering.xml'); }
  addRel('styles', 'styles.xml');
  if (fns.length) { zip.file('word/footnotes.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes ${NS}><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>${fns.join('')}</w:footnotes>`); addRel('footnotes', 'footnotes.xml'); }
  if (ens.length) { zip.file('word/endnotes.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:endnotes ${NS}><w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote><w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote>${ens.join('')}</w:endnotes>`); addRel('endnotes', 'endnotes.xml'); }
  // DOP: điểm dừng tab mặc định, đầu/chân trang chẵn lẻ khác nhau, lề đối xứng
  const dop = tslice(fcl(31)); const dTab = dop && dop.length > 12 ? dop[10] | (dop[11] << 8) : 720;
  const dopXml = `${dop && dop.length > 12 && dop[6] & 0x20 ? '<w:mirrorMargins/>' : ''}<w:defaultTabStop w:val="${dTab || 720}"/>${dop && dop[0] & 1 ? '<w:evenAndOddHeaders/>' : ''}`;
  zip.file('word/settings.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings ${NS}>${dopXml}<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="11"/></w:compat></w:settings>`);
  addRel('settings', 'settings.xml');
  // ảnh trong đầu/chân trang và chú thích: mỗi phần của .docx có bảng liên kết riêng
  for (const f of Object.keys(zip.files).filter((n) => /^word\/(header|footer|footnotes|endnotes)\d*\.xml$/.test(n))) {
    const ids = new Set(((await zip.file(f)!.async('string')).match(/r:(?:id|embed|link)="rIdX\d+"/g) ?? []).map((m) => /rIdX\d+/.exec(m)![0]));
    if (ids.size) zip.file(f.replace('word/', 'word/_rels/') + '.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.filter((r) => ids.has(/Id="(\w+)"/.exec(r)![1])).join('')}</Relationships>`);
  }
  zip.file('word/document.xml', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${NS}><w:body>${body}${lastSect}</w:body></w:document>`);
  zip.file('word/_rels/document.xml.rels', `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join('')}</Relationships>`);
  const ct = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="bmp" ContentType="image/bmp"/><Default Extension="tiff" ContentType="image/tiff"/><Default Extension="emf" ContentType="image/x-emf"/><Default Extension="wmf" ContentType="image/x-wmf"/><Default Extension="pict" ContentType="image/pict"/>`
    + `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>`
    + (absXml.length ? '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>' : '')
    + (fns.length ? '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>' : '')
    + (ens.length ? '<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>' : '')
    + hdrParts.map((n) => `<Override PartName="/word/${n}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${n.startsWith('header') ? 'header' : 'footer'}+xml"/>`).join('') + '</Types>';
  zip.file('[Content_Types].xml', ct);
  zip.file('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  const out = await zip.generateAsync({ type: 'arraybuffer', compression: 'STORE' });
  return { docx: out, notes: Array.from(notes) };
}
const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w10="urn:schemas-microsoft-com:office:word" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
