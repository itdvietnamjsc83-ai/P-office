#!/usr/bin/env python3
"""Dựng phông ký hiệu của P.OFFICE (ui/src/assets/fonts/*.woff2) – phông tự ghép từ Noto (SIL OFL 1.1), KHÔNG chứa nét vẽ của Microsoft.

Mỗi phông Wingdings, Wingdings 2, Wingdings 3, Webdings, Symbol trong tài liệu Office đánh số ký tự theo mã byte riêng; máy không có phông
đó (hoặc trình duyệt không đọc được bảng mã của nó) thì hiện ô vuông. Ở đây mỗi mã byte được gán nét vẽ Noto của ký tự Unicode tương ứng,
đặt ở cả ba chỗ: mã byte, vùng riêng U+F0xx và mã Unicode.

Dùng: make-symbol-fonts.py <thư mục có symbols2, symbols, math, serif, serifgreek .woff2> <dingbats.js của dingbat-to-unicode 1.0.2> <thư mục ra>
Cần: fonttools, brotli.
"""
import re, sys
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.recordingPen import DecomposingRecordingPen
from fontTools.pens.ttGlyphPen import TTGlyphPen
from fontTools.pens.transformPen import TransformPen
from fontTools.ttLib import TTFont

src, js, out = sys.argv[1:4]
F = {k: TTFont(f'{src}/{k}.woff2') for k in ('symbols2', 'symbols', 'math', 'serif', 'serifgreek')}
T = {m[1]: {int(a): int(b) for a, b in re.findall(r'(\d+): (\d+)', m[2])} for m in re.finditer(r'"([^"]+)": \{(.*?)\}', open(js).read(), re.S)}
T['SYMBOL'].update({0xE1: 0x27E8, 0xF1: 0x27E9})
T['SYMBOL'].pop(0xF0, None)  # biểu tượng quả táo


def pick(u, order):
    for k in order:
        n = F[k].getBestCmap().get(u)
        if n: return k, n
    return None


PARTS = {0x2042: (900, ('*', .8, 250, 230), ('*', .8, 20, -130), ('*', .8, 480, -130)), 0x203B: (900, ('×', 1.35, 65, -70), ('.', 1, 325, 560), ('.', 1, 325, 20), ('.', 1, 55, 290), ('.', 1, 595, 290)),
         0x203D: (520, ('?', 1, 20, 0), ('!', .8, 100, 60)), 0x2E3F: (680, ('¶', 1, 10, 0)), 0x0192: (420, ('f', 1, 20, -80)), 0x203E: (500, ('¯', 1, 0, 0))}

# khung chữ của Wingdings trong Word (rộng, [trái, dưới, phải, trên], đơn vị 1/1000 cỡ chữ) – chỉ SỐ ĐO, lấy từ tệp PDF Word xuất ra: hình Noto được co cho vừa đúng khung đó
SQ, BUD, DIA = (891, (84, 0, 807, 723)), (1000, (36, 0, 964, 530)), (986, (84, -47, 902, 771))
FIT = {'PO Wingdings': {**{c: SQ for c in (0x6E, 0x6F, 0x71, 0x72, 0xA8, 0xFD, 0xFE)}, **{c: BUD for c in range(0x96, 0x9C)}, 0x75: DIA, 0x76: DIA}}
# ký tự quen thuộc thay cho ký tự ít phông có (bảng SYM_WING ở docx-read.ts): cùng một hình
ALIAS = {'PO Wingdings': {0x6D: '❍', 0x6F: '□', 0x70: '◼', 0x71: '❑', 0xA7: '▪', 0xA8: '◻', 0xD8: '➢', 0xE0: '→', 0xE8: '➔', 0xF0: '⇒', 0xFB: '✗', 0xFC: '✓', 0xFD: '☒', 0xFE: '☑', 0xA1: '○', 0x6C: '●'}}


def build(family, table, order, extra=(), pua=None):
    glyphs, adv, cmap = {}, {}, {}

    def add(u):
        name = f'u{u:04X}'
        if name in glyphs: return name
        if u in PARTS:  # Noto không có: ghép từ các chữ có sẵn (chữ, tỉ lệ, lệch ngang, lệch dọc)
            pen = TTGlyphPen(None); f = F['serif']
            for ch, k, dx, dy in PARTS[u][1:]:
                rec = DecomposingRecordingPen(f.getGlyphSet()); f.getGlyphSet()[f.getBestCmap()[ord(ch)]].draw(rec)
                rec.replay(TransformPen(pen, (k, 0, 0, k, dx, dy)))
            glyphs[name], adv[name] = pen.glyph(), PARTS[u][0]; cmap[u] = name
            return name
        p = pick(u, order)
        if not p: return None
        f, n = F[p[0]], p[1]
        rec = DecomposingRecordingPen(f.getGlyphSet()); f.getGlyphSet()[n].draw(rec)
        pen = TTGlyphPen(None); s = 1000 / f['head'].unitsPerEm
        rec.replay(TransformPen(pen, (s, 0, 0, s, 0, 0)))
        glyphs[name], adv[name] = pen.glyph(), round(f['hmtx'][n][0] * s)
        cmap[u] = name
        return name

    miss = []
    for u in extra: add(u)
    for u in sorted(set(table.values())):
        if not add(u): miss.append(hex(u))
    for c, u in table.items():
        n = add(u); a = ALIAS.get(family, {}).get(c)
        if n and c in FIT.get(family, {}):
            w, (x0, y0, x1, y1) = FIT[family][c]; g = glyphs[n]; g.recalcBounds(None)
            sx, sy = (x1 - x0) / (g.xMax - g.xMin), (y1 - y0) / (g.yMax - g.yMin); pen = TTGlyphPen(None)
            g.draw(TransformPen(pen, (sx, 0, 0, sy, x0 - g.xMin * sx, y0 - g.yMin * sy)), None); n = f'c{c:02X}'
            glyphs[n], adv[n] = pen.glyph(), w; cmap[u] = n
        if n:
            cmap[c] = n; cmap[0xF000 + c] = n
            if a: cmap[ord(a)] = n
    for c, u in (pua or {}).items():
        n = add(u)
        if n: cmap[0xF000 + c] = n
    empty = TTGlyphPen(None).glyph()
    glyphs = {'.notdef': empty, 'space': empty, **glyphs}; adv = {'.notdef': 500, 'space': 1000 if family.startswith('W') else 250, **adv}
    for c in (0x20, 0xA0, 0xF020): cmap[c] = 'space'
    fb = FontBuilder(1000, isTTF=True); fb.setupGlyphOrder(list(glyphs)); fb.setupCharacterMap(cmap); fb.setupGlyf(glyphs)
    g = fb.font['glyf']; fb.setupHorizontalMetrics({n: (adv[n], getattr(g[n], 'xMin', 0) or 0) for n in glyphs})
    fb.setupHorizontalHeader(ascent=899, descent=-211)
    fb.setupNameTable({'familyName': family, 'styleName': 'Regular', 'copyright': 'Glyphs: Copyright 2022 The Noto Project Authors', 'licenseDescription': 'SIL Open Font License 1.1', 'licenseInfoURL': 'https://openfontlicense.org'})
    fb.setupOS2(sTypoAscender=899, sTypoDescender=-211, sTypoLineGap=0, usWinAscent=899, usWinDescent=211); fb.setupPost(keepGlyphNames=False)
    fb.font.flavor = 'woff2'; fb.save(f"{out}/{family.lower().replace(' ', '-')}.woff2")
    print(family, len(glyphs), 'thiếu', miss)


DING = ('symbols2', 'symbols', 'math', 'serif')
for n in ('Webdings', 'Wingdings', 'Wingdings 2', 'Wingdings 3'): build('PO ' + n, T[n.upper()], DING)
build('PO Symbol', T['SYMBOL'], ('serifgreek', 'serif', 'math', 'symbols2', 'symbols'))
# phông bù cho mọi ký tự hình (dán từ nơi khác, chèn từ hộp Ký hiệu): mũi tên, hình khối, hoa văn, biểu tượng – KHÔNG có chữ, số (đứng cuối dãy phông,
# có chữ là chữ của phông thiếu hiện thành hình); biểu tượng cảm xúc màu để hệ điều hành vẽ. U+F0xx không rõ phông: như Wingdings
EMOJI = {0x231A, 0x231B, *range(0x23E9, 0x23ED), 0x23F0, 0x23F3, 0x25FD, 0x25FE, 0x2614, 0x2615, *range(0x2648, 0x2654), 0x267F, 0x2693, 0x26A1, 0x26AA, 0x26AB, 0x26BD, 0x26BE, 0x26C4, 0x26C5, 0x26CE, 0x26D4, 0x26EA, 0x26F2, 0x26F3, 0x26F5, 0x26FA, 0x26FD, 0x2705, 0x270A, 0x270B, 0x2728, 0x274C, 0x274E, 0x2753, 0x2754, 0x2755, 0x2757, 0x2795, 0x2796, 0x2797, 0x27B0, 0x27BF, 0x2B1B, 0x2B1C, 0x2B50, 0x2B55, *range(0x1F54B, 0x1F54F), 0x1F57A, 0x1F595, 0x1F596, 0x1F5A4, 0x1F6CC, 0x1F6EB, 0x1F6EC, 0x1F3F4}
ART = [(0x2190, 0x2BFF), (0x1F000, 0x1F0FF), (0x1F322, 0x1F32C), (0x1F394, 0x1F39F), (0x1F3F1, 0x1F3F7), (0x1F53E, 0x1F54F), (0x1F568, 0x1F5FA), (0x1F650, 0x1F67F), (0x1F6C6, 0x1F6CB), (0x1F6E0, 0x1F6F3), (0x1F780, 0x1F8FF)]
allu = [u for k in ('symbols2', 'symbols', 'math') for u in F[k].getBestCmap() if u not in EMOJI and any(a <= u <= b for a, b in ART)]
build('PO Symbols', {}, ('symbols2', 'symbols', 'math'), sorted(set(allu)), T['WINGDINGS'])
