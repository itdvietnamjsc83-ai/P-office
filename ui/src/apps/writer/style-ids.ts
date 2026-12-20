/** Mã kiểu dựng sẵn của Word theo TÊN GỐC (w:name luôn là tên tiếng Anh). Word bản địa hóa (vd. tiếng Việt) đặt mã kiểu khác
 *  ("Binhthng" = Normal, "u1" = heading 1, "Mucluc1" = toc 1…) – Word nhận kiểu dựng sẵn theo tên, không theo mã.
 *  P.Office dùng mã tiếng Anh bên trong: đọc thì đổi mã của tệp sang mã chuẩn, ghi thì đổi ngược về mã của tệp. */
const FIXED: Record<string, string> = {
  'normal': 'Normal', 'title': 'Title', 'subtitle': 'Subtitle', 'caption': 'Caption', 'quote': 'Quote', 'intense quote': 'IntenseQuote',
  'list paragraph': 'ListParagraph', 'toc heading': 'TOCHeading', 'header': 'Header', 'footer': 'Footer',
  'footnote text': 'FootnoteText', 'footnote reference': 'FootnoteReference', 'endnote text': 'EndnoteText', 'endnote reference': 'EndnoteReference',
  'annotation text': 'CommentText', 'annotation reference': 'CommentReference', 'annotation subject': 'CommentSubject',
  'hyperlink': 'Hyperlink', 'followedhyperlink': 'FollowedHyperlink', 'table grid': 'TableGrid', 'normal table': 'TableNormal',
  'table of figures': 'TableofFigures', 'body text': 'BodyText', 'default paragraph font': 'DefaultParagraphFont', 'no list': 'NoList',
  'strong': 'Strong', 'emphasis': 'Emphasis', 'balloon text': 'BalloonText', 'normal (web)': 'NormalWeb', 'no spacing': 'NoSpacing',
  'bibliography': 'Bibliography', 'revision': 'Revision', 'list bullet': 'ListBullet', 'list number': 'ListNumber',
};
export function canonicalStyleId(name: string | undefined): string | undefined {
  if (!name) return undefined;
  const n = name.trim().toLowerCase();
  if (FIXED[n]) return FIXED[n];
  let m = n.match(/^heading ([1-9])$/); if (m) return 'Heading' + m[1];
  m = n.match(/^toc ([1-9])$/); if (m) return 'TOC' + m[1];
  return undefined;
}
/** mã của tệp → mã chuẩn, chỉ với kiểu dựng sẵn có mã khác mã chuẩn và mã chuẩn chưa bị kiểu khác chiếm */
export function styleAliases(styles: { id: string; name?: string }[]): Map<string, string> {
  const ids = new Set(styles.map((s) => s.id));
  const out = new Map<string, string>();
  for (const s of styles) {
    const cid = canonicalStyleId(s.name);
    if (cid && cid !== s.id && !ids.has(cid) && ![...out.values()].includes(cid)) out.set(s.id, cid);
  }
  return out;
}
/** đọc w:style (id, tên) từ styles.xml dạng chữ */
export function stylesOfXml(xml: string): { id: string; name?: string }[] {
  return Array.from(xml.matchAll(/<w:style\b[^>]*?w:styleId="([^"]+)"[^>]*>([\s\S]*?)<\/w:style>/g)).map((m) => ({ id: m[1], name: m[2].match(/<w:name w:val="([^"]*)"/)?.[1] }));
}
/** ghi: thay mã chuẩn bằng mã của tệp trong các thuộc tính tham chiếu kiểu */
export function localizeStyleRefs(xml: string, toFile: Map<string, string>): string {
  if (!toFile.size) return xml;
  return canonStyleRefs(xml, toFile);
}
/** đọc: thay mã kiểu của tệp bằng mã chuẩn (cả w:styleId trong styles.xml) */
export function canonStyleRefs(xml: string, toCanon: Map<string, string>): string {
  if (!toCanon.size) return xml;
  return xml.replace(/<w:(pStyle|rStyle|tblStyle|basedOn|next|link) w:val="([^"]+)"/g, (s, tag, v) => (toCanon.has(v) ? `<w:${tag} w:val="${toCanon.get(v)}"` : s))
    .replace(/(<w:style\b[^>]*?w:styleId=")([^"]+)"/g, (s, a, v) => (toCanon.has(v) ? `${a}${toCanon.get(v)}"` : s));
}
