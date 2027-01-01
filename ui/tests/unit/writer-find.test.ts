import { describe, it, expect } from 'vitest';
import { buildIndex, findAll, findRegex, gotoTarget, hitRange, replacement } from '../../src/apps/writer/find';
import { nextFontSize } from '../../src/apps/writer/charfmt';

const opts = (text: string, o: Partial<{ matchCase: boolean; wholeWord: boolean; wildcards: boolean; prefix: boolean; suffix: boolean }> = {}) => ({ text, matchCase: false, wholeWord: false, wildcards: false, ...o });

describe('Writer – Tìm và Thay thế như Word', () => {
  const doc = () => {
    const d = document.createElement('div');
    d.innerHTML = '<p>Hà Nội và <b>hà</b> nội</p><p></p><p>Đoạn ba, chữ <i>hanoi</i> cuối.</p><p>a<br>b</p>';
    return d;
  };
  it('chỉ mục: dấu đoạn ^p (cả đoạn trống), ngắt dòng ^l, chữ nhiều nút liền nhau', () => {
    const idx = buildIndex(doc());
    expect(idx.text).toBe('Hà Nội và hà nội  Đoạn ba, chữ hanoi cuối. a\u000bb');
    expect(findAll(idx, opts('hà nội')).length).toBe(2);
    expect(findAll(idx, opts('hà nội', { matchCase: true })).length).toBe(1);
    expect(findAll(idx, opts('nội^p^p')).length).toBe(1);
    expect(findAll(idx, opts('a^lb')).length).toBe(1);
  });
  it('chỉ tìm cả từ, khớp tiền tố/hậu tố (chữ tiếng Việt có dấu)', () => {
    const idx = buildIndex(doc());
    expect(findAll(idx, opts('nộ')).length).toBe(2);
    expect(findAll(idx, opts('nộ', { wholeWord: true })).length).toBe(0);
    expect(findAll(idx, opts('Đo', { prefix: true })).length).toBe(1);
    expect(findAll(idx, opts('ạn', { suffix: true })).length).toBe(1);
    expect(findAll(idx, opts('ạn', { prefix: true })).length).toBe(0);
  });
  it('ký tự đại diện kiểu Word: ? * [ ] [!] {n,m} @ < > và nhóm \\1', () => {
    const idx = buildIndex(doc());
    expect(findAll(idx, opts('h?noi', { wildcards: true })).length).toBe(1);
    expect(findAll(idx, opts('<[Hh]à>', { wildcards: true })).length).toBe(2);
    expect(findAll(idx, opts('[!Hv]à', { wildcards: true })).length).toBe(1);
    expect(findAll(idx, opts('Đ*,', { wildcards: true }))[0]).toMatchObject({ s: 18, e: 26 });
    expect(findRegex(opts('a{2,3}', { wildcards: true }))!.source).toContain('{2,3}');
    expect(findRegex(opts('lo@', { wildcards: true }))!.test('looo')).toBe(true);
    const h = findAll(idx, opts('(Hà) (Nội)', { wildcards: true }))[0];
    expect(replacement('\\2 \\1', 'Hà Nội', h.groups, true)).toBe('Nội Hà');
    expect(replacement('[^&]', 'Hà Nội', [], false)).toBe('[Hà Nội]');
    expect(replacement('a^pb^tc^^', '', [], false)).toBe('a b\tc^');
  });
  it('vị trí kết quả trên DOM (qua nhiều nút chữ)', () => {
    const d = doc(); document.body.appendChild(d);
    const idx = buildIndex(d);
    const [, h2] = findAll(idx, opts('hà nội'));
    expect(hitRange(idx, h2)!.toString()).toBe('hà nội');
    d.remove();
  });
  it('Đi tới: số tuyệt đối, +n/-n tương đối, Trước/Tiếp', () => {
    expect(gotoTarget('3', 5, 0, 0)).toBe(2);
    expect(gotoTarget('+2', 5, 1, 0)).toBe(3);
    expect(gotoTarget('-1', 5, 1, 0)).toBe(0);
    expect(gotoTarget('9', 5, 1, 0)).toBe(4);
    expect(gotoTarget('', 5, 1, 1)).toBe(2);
    expect(gotoTarget('', 5, 0, -1)).toBe(-1);
    expect(gotoTarget('x', 5, 0, 0)).toBe(-1);
  });
  it('Tăng/Giảm cỡ chữ theo dãy của Word', () => {
    expect(nextFontSize(11, 1)).toBe(12);
    expect(nextFontSize(12, 1)).toBe(14);
    expect(nextFontSize(13, 1)).toBe(14);
    expect(nextFontSize(13, -1)).toBe(12);
    expect(nextFontSize(72, 1)).toBe(80);
    expect(nextFontSize(80, -1)).toBe(72);
    expect(nextFontSize(8, -1)).toBe(7);
    expect(nextFontSize(10.5, 1)).toBe(11);
  });
});
