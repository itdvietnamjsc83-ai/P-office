/* Đọc phần Markdown dùng trong docs/HUONG_DAN_SU_DUNG.md: đề mục, đoạn, trích dẫn, danh sách, bảng, khối lệnh */
export type Block =
  | { t: 'h'; level: number; text: string }
  | { t: 'p' | 'quote'; text: string }
  | { t: 'code'; text: string }
  | { t: 'list'; ordered: boolean; items: Block[][] }
  | { t: 'table'; head: string[]; rows: string[][] };

const ITEM = /^(-|\d+\.)\s+/;
const cells = (l: string) => l.trim().replace(/^\||\|$/g, '').split('|').map((c) => c.trim());

export function parseGuide(md: string): Block[] {
  const lines = md.replace(/\r/g, '').split('\n');
  const out: Block[] = [];
  let i = 0;
  while (i < lines.length) {
    const l = lines[i];
    if (!l.trim()) { i++; continue; }
    const h = /^(#{1,6})\s+(.*)$/.exec(l);
    if (h) { out.push({ t: 'h', level: h[1].length, text: h[2] }); i++; continue; }
    if (l.startsWith('```')) {
      const body: string[] = [];
      for (i++; i < lines.length && !lines[i].startsWith('```'); i++) body.push(lines[i]);
      i++;
      out.push({ t: 'code', text: body.join('\n') });
      continue;
    }
    if (l.startsWith('|')) {
      const rows: string[][] = [];
      for (; i < lines.length && lines[i].startsWith('|'); i++) rows.push(cells(lines[i]));
      out.push({ t: 'table', head: rows[0], rows: rows.slice(2) });
      continue;
    }
    if (l.startsWith('>')) {
      const body: string[] = [];
      for (; i < lines.length && lines[i].startsWith('>'); i++) body.push(lines[i].replace(/^>\s?/, ''));
      out.push({ t: 'quote', text: body.join(' ') });
      continue;
    }
    const m = ITEM.exec(l);
    if (m) {
      const ordered = m[1] !== '-', items: Block[][] = [];
      while (i < lines.length) {
        const k = ITEM.exec(lines[i]);
        if (!k || (k[1] !== '-') !== ordered) break;
        const body = [lines[i].slice(k[0].length)];
        // các dòng thụt vào sau dấu đầu dòng (kể cả sau dòng trống) thuộc cùng một mục
        for (i++; i < lines.length && (/^ {2,}\S/.test(lines[i]) || (!lines[i].trim() && /^ {2,}\S/.test(lines[i + 1] ?? ''))); i++) body.push(lines[i].replace(/^ {2,3}/, ''));
        items.push(parseGuide(body.join('\n')));
        // danh sách thưa: dòng trống rồi tới mục kế tiếp
        if (!lines[i]?.trim() && ITEM.test(lines[i + 1] ?? '')) i++;
      }
      out.push({ t: 'list', ordered, items });
      continue;
    }
    const body: string[] = [];
    for (; i < lines.length && lines[i].trim() && !/^(#|>|\||```)/.test(lines[i]) && !ITEM.test(lines[i]); i++) body.push(lines[i].trim());
    if (!body.length) body.push(lines[i++]);
    out.push({ t: 'p', text: body.join(' ') });
  }
  return out;
}

export type Span = { k: 'text' | 'b' | 'i' | 'code'; text: string };
/** Chữ đậm, nghiêng, mã lệnh trong một dòng */
export function spans(s: string): Span[] {
  const out: Span[] = [];
  let at = 0;
  for (const m of s.matchAll(/`([^`]+|`)`|\*\*(.+?)\*\*|\*([^*]+)\*/g)) {
    if (m.index > at) out.push({ k: 'text', text: s.slice(at, m.index) });
    out.push(m[1] !== undefined ? { k: 'code', text: m[1] } : m[2] !== undefined ? { k: 'b', text: m[2] } : { k: 'i', text: m[3] });
    at = m.index + m[0].length;
  }
  if (at < s.length) out.push({ k: 'text', text: s.slice(at) });
  return out;
}
