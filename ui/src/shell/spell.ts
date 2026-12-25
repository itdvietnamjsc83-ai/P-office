/* Kiểm tra chính tả tiếng Việt theo luật cấu tạo âm tiết (không cần từ điển ngoài, không vướng giấy phép).
   Một "từ" sai là âm tiết không thể có trong tiếng Việt (vd: "nhửng" hợp lệ về âm tiết nên không bắt; "nhũng" cũng vậy;
   "ngià", "chươg", "hoạc" bị bắt). Kèm từ điển riêng của người dùng (localStorage). */

const TONES = ['', '́', '̀', '̉', '̃', '̣'] as const; // không, sắc, huyền, hỏi, ngã, nặng
export const TONE_NAMES = ['không dấu', 'sắc', 'huyền', 'hỏi', 'ngã', 'nặng'];
const ONSETS = ['ngh', 'nghi', 'ch', 'gh', 'gi', 'kh', 'ng', 'nh', 'ph', 'qu', 'th', 'tr', 'b', 'c', 'd', 'đ', 'g', 'h', 'k', 'l', 'm', 'n', 'p', 'r', 's', 't', 'v', 'x', ''];
const RHYMES = new Set(`a ac ach ai am an ang anh ao ap at au ay
ă ăc ăm ăn ăng ăp ăt
â âc âm ân âng âp ât âu ây
e ec em en eng eo ep et
ê êch êm ên ênh êp êt êu
i ich im in inh ip it iu ia iêc iêm iên iêng iêp iêt iêu
o oc oi om on ong op ot ooc oong
oa oac oach oai oam oan oang oanh oao oap oat oay oăc oăm oăn oăng oăt oe oen oeo oet
ô ôc ôi ôm ôn ông ôp ôt
ơ ơi ơm ơn ơp ơt
u uc ui um un ung up ut ua uân uâng uât uây uê uêch uênh uy uya uych uyên uyêt uyn uynh uyp uyt uyu uôc uôi uôm uôn uông uôt uơ
ư ưc ưi ưm ưn ưng ưt ưu ưa ươc ươi ươm ươn ương ươp ươt ươu
y yêm yên yêng yêt yêu`.split(/\s+/));
const STOP_CODA = /(c|ch|p|t)$/;
const VOWELS = 'aăâeêioôơuưy';

/** Tách dấu thanh: trả về [âm tiết không dấu thanh (vẫn giữ ă â ê ô ơ ư đ), chỉ số thanh 0–5] */
export function splitTone(w: string): [string, number] {
  const d = w.normalize('NFD');
  let tone = 0;
  const base = d.replace(/[̣́̀̉̃]/g, (m) => { tone = TONES.indexOf(m as typeof TONES[number]); return ''; });
  return [base.normalize('NFC'), tone];
}
/** Đặt dấu thanh vào nguyên âm chính của âm tiết không dấu thanh */
export function placeTone(base: string, tone: number): string {
  if (!tone) return base;
  const chars = Array.from(base);
  const idx = chars.map((c, i) => (VOWELS.includes(c) ? i : -1)).filter((i) => i >= 0);
  if (!idx.length) return base;
  // bỏ 'u' của 'qu' và 'i' của 'gi' khỏi nhóm nguyên âm
  const vs = idx.filter((i) => !((chars[i] === 'u' && i > 0 && chars[i - 1] === 'q') || (chars[i] === 'i' && i > 0 && chars[i - 1] === 'g' && idx.length > 1 && idx.includes(i + 1))));
  const vv = vs.length ? vs : idx;
  let pos = vv[0];
  const pri = vv.find((i) => 'êơâăô'.includes(chars[i])) ?? vv.find((i) => chars[i] === 'ư');
  const hasCoda = vv[vv.length - 1] < chars.length - 1;
  if (pri !== undefined) pos = pri;
  else if (vv.length === 1) pos = vv[0];
  else if (vv.length === 3) pos = vv[1];
  else pos = hasCoda ? vv[1] : vv[0];
  // ươ, iê, yê, uô: ưu tiên nguyên âm thứ hai có dấu phụ đã xử lý ở pri; "ưa"/"ia"/"ua" không coda → đầu
  chars[pos] = (chars[pos] + TONES[tone]).normalize('NFC');
  return chars.join('');
}
/** Âm tiết (đã viết thường) có hợp lệ không */
export function isSyllable(w: string): boolean {
  if (!w) return false;
  if ((w.normalize('NFD').match(/[\u0301\u0300\u0309\u0303\u0323]/g) ?? []).length > 1) return false; // hai dấu thanh
  const [base, tone] = splitTone(w);
  if (!/^[a-zăâêôơưđ]+$/.test(base)) return false;
  for (const on of ONSETS) {
    if (!base.startsWith(on)) continue;
    const rh = base.slice(on.length);
    if (!RHYMES.has(rh)) { if (on === 'gi' && RHYMES.has('i' + rh) && /^[mnt]|^$|^nh|^ng|^p|^c/.test(rh) && RHYMES.has('i' + rh)) { /* gì, gìn */ } else continue; }
    const first = rh[0] ?? 'i';
    const front = 'eêiy'.includes(first);
    if (on === 'k' && !front) continue;
    if (on === 'c' && front) continue;
    if (on === 'gh' && !front) continue;
    if (on === 'g' && front && first !== 'i') continue;
    if (on === 'ngh' && !front) continue;
    if (on === 'ng' && front) continue;
    if (on === 'qu' && 'uưo'.includes(first)) continue;
    if (STOP_CODA.test(rh) && tone !== 1 && tone !== 5) continue;
    if (on === 'nghi') continue;
    return true;
  }
  return false;
}
const DICT_KEY = 'poffice.dict';
export const userDict = {
  get: (): Set<string> => { try { return new Set(JSON.parse(localStorage.getItem(DICT_KEY) ?? '[]')); } catch { return new Set(); } },
  add: (w: string) => { const s = userDict.get(); s.add(w.toLowerCase()); localStorage.setItem(DICT_KEY, JSON.stringify(Array.from(s))); },
};
/** Từ cần kiểm tra? Bỏ qua: số, 1 ký tự, viết hoa toàn bộ, chứa f/j/w/z (tiếng nước ngoài), từ hoa không dấu (tên riêng nước ngoài), từ điển riêng. */
export function shouldCheck(w: string, dict: Set<string>): boolean {
  if (w.length < 2 || /\d/.test(w)) return false;
  if (w === w.toUpperCase()) return false;
  if (/[fjwzFJWZ]/.test(w)) return false;
  const hasDia = /[ăâêôơưđàáảãạằắẳẵặầấẩẫậèéẻẽẹềếểễệìíỉĩịòóỏõọồốổỗộờớởỡợùúủũụừứửữựỳýỷỹỵ]/i.test(w);
  if (/^[A-ZĐ]/.test(w) && !hasDia) return false;
  if (dict.has(w.toLowerCase())) return false;
  return true;
}
export const isWordOk = (w: string, dict: Set<string>) => !shouldCheck(w, dict) || isSyllable(w.toLowerCase());
export type Miss = { word: string; start: number; end: number };
/** Tìm các từ sai trong một đoạn văn bản */
export function findMisspellings(text: string, dict: Set<string>): Miss[] {
  const out: Miss[] = [];
  const re = /[\p{L}\p{M}]+/gu;
  let m: RegExpExecArray | null;
  while ((m = re.exec(text))) { const w = m[0].normalize('NFC'); if (!isWordOk(w, dict)) out.push({ word: w, start: m.index, end: m.index + m[0].length }); }
  return out;
}
const SWAP: Record<string, string[]> = { a: ['ă', 'â'], ă: ['a', 'â'], â: ['a', 'ă'], e: ['ê'], ê: ['e'], o: ['ô', 'ơ'], ô: ['o', 'ơ'], ơ: ['o', 'ô'], u: ['ư'], ư: ['u'], i: ['y'], y: ['i'], d: ['đ', 'gi', 'r'], đ: ['d'], s: ['x'], x: ['s'], l: ['n'], n: ['l'] };
/** Gợi ý sửa: đổi dấu thanh, đổi dấu phụ nguyên âm, đổi phụ âm hay lẫn, bỏ/đảo ký tự */
/** ~300 âm tiết thông dụng nhất để xếp gợi ý */
const COMMON = new Set(('và của là có được trong cho không với những các này một người để đã khi về như từ đến tại theo trên sau ra vào thì mà hay hoặc nếu vì nên cũng đều rất còn đang sẽ phải bị do bởi cùng giữa ngoài trước dưới nơi lúc ngày tháng năm giờ phút tuần quý ' +
 'công ty đơn vị cơ quan nhà nước dự án kế hoạch báo cáo tài liệu hồ sơ văn bản quyết định thông báo đề nghị kiến nghị ý kiến nội dung mục tiêu nhiệm vụ giải pháp kết quả hiệu quả chất lượng số lượng giá trị chi phí kinh phí ngân sách thanh toán hợp đồng gói thầu nhà thầu chủ đầu tư ' +
 'thực hiện triển khai xây dựng phát triển quản lý tổ chức điều hành kiểm tra giám sát đánh giá nghiệm thu bàn giao sử dụng vận hành bảo trì nâng cấp cập nhật sửa đổi bổ sung thay thế hủy bỏ hoàn thành hoàn thiện bắt đầu kết thúc tiếp tục dừng ' +
 'hệ thống phần mềm ứng dụng dữ liệu thông tin máy chủ mạng thiết bị người dùng tài khoản mật khẩu đăng nhập chức năng giao diện màn hình bảng biểu đồ hình ảnh trang chiếu tệp thư mục lưu mở đóng in xuất nhập tìm kiếm thay thế sao chép dán cắt xóa chèn chọn ' +
 'tôi bạn anh chị em ông bà chúng họ nó mình ai gì đâu nào sao bao nhiêu mấy đây đó kia ấy thế vậy này rồi chưa đã xong đúng sai tốt xấu lớn nhỏ cao thấp dài ngắn rộng hẹp nhiều ít mới cũ nhanh chậm sớm muộn dễ khó ' +
 'đi đến về lên xuống ra vào qua lại làm nói viết đọc nghe nhìn xem biết hiểu nghĩ muốn cần thích yêu ghét cho nhận mua bán trả gửi học dạy hỏi đáp trả lời giúp chờ gặp mời cảm ơn xin chào ' +
 'việt nam hà nội thành phố tỉnh huyện xã phường quận đường phố nhà trường lớp bệnh viện chợ cửa hàng ngân hàng bưu điện sân bay bến xe chương trình hội nghị cuộc họp buổi lễ hoạt động sự kiện').split(/\s+/));
export function suggest(word: string, max = 6, near?: Map<string, number>): string[] {
  const lower = word.toLowerCase();
  const [base, tone] = splitTone(lower);
  const cands: string[] = [];
  const push = (w: string) => { if (w !== lower && isSyllable(w) && !cands.includes(w)) cands.push(w); };
  for (let t = 0; t < 6; t++) if (t !== tone) push(placeTone(base, t));
  const chars = Array.from(base);
  for (let i = 0; i < chars.length; i++) {
    for (const r of SWAP[chars[i]] ?? []) { const b2 = chars.slice(); b2.splice(i, 1, r); for (let t = 0; t < 6; t++) push(placeTone(b2.join(''), t)); }
    const del = chars.slice(); del.splice(i, 1); push(placeTone(del.join(''), tone));
    for (const ins of 'nhgctmpiuoa') { const b3 = chars.slice(); b3.splice(i + 1, 0, ins); push(placeTone(b3.join(''), tone)); }
    if (i < chars.length - 1) { const sw = chars.slice(); [sw[i], sw[i + 1]] = [sw[i + 1], sw[i]]; push(placeTone(sw.join(''), tone)); }
  }
  for (const [a, b] of [['ch', 'tr'], ['tr', 'ch'], ['ng', 'n'], ['n', 'ng'], ['c', 't'], ['t', 'c'], ['n', 'nh'], ['nh', 'n'], ['c', 'ch'], ['ch', 'c'], ['nh', 'ng'], ['ng', 'nh']]) { if (base.startsWith(a)) push(placeTone(b + base.slice(a.length), tone)); if (base.endsWith(a)) push(placeTone(base.slice(0, -a.length) + b, tone)); }
  // từ đang dùng trong chính tài liệu xếp trước, rồi tới từ thông dụng (hoặc > hoắc; ngày > ngài)
  const rank = (w: string) => (near?.get(w) ? 2 + Math.min(1, near.get(w)! / 50) : 0) + (COMMON.has(w) ? 1 : 0);
  cands.sort((a, b) => rank(b) - rank(a));
  const cased = /^[A-ZĐ]/.test(word) ? cands.map((c) => c[0].toUpperCase() + c.slice(1)) : cands;
  return cased.slice(0, max);
}
