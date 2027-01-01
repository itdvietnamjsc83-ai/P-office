/* Phông ký hiệu của Office (Wingdings, Wingdings 2, Wingdings 3, Webdings, Symbol): mã byte của phông → ký tự Unicode cùng hình.
   Bảng mã lấy từ dingbat-to-unicode 1.0.2 (Michael Williamson, giấy phép BSD-2-Clause). Mỗi chuỗi bắt đầu từ mã 0x21; "\u0000" = phông không có mã đó.
   Hình vẽ: phông tự dựng từ Noto (assets/fonts, scripts/make-symbol-fonts.py) mang đúng các tên phông trên, nên máy nào cũng hiện như nhau, không ra ô vuông. */
const RAW: Record<string, string> = {
  'wingdings': "🖉✂✁👓🕭🕮🕯🕿✆🖂🖃📪📫📬📭🗀🗁🗎🗏🗐🗄⌛🖮🖰🖲🖳🖴🖫🖬✇✍🖎✌🖏👍👎☜☞☝☟🖐☺😐☹💣🕱🏳🏱✈☼🌢❄🕆✞🕈✠✡☪☯🕉☸♈♉♊♋♌♍♎♏♐♑♒♓🙰🙵⚫🔾◼🞏🞐❑❒🞟⧫◆❖⬩⌧⮹⌘🏵🏶🙶🙷▯🄋➀➁➂➃➄➅➆➇➈➉🄌➊➋➌➍➎➏➐➑➒➓🙢🙠🙡🙣🙞🙜🙝🙟∙•\u0000⭘🞆🞈🞊🞋🔿▪🞎🟁🟅★🟋🟏🟓🟑⯐⌖⯎⯏⯑✪✰🕐🕑🕒🕓🕔🕕🕖🕗🕘🕙🕚🕛⮰⮱⮲⮳⮴⮵⮶⮷🙪🙫🙕🙔🙗🙖🙐🙑🙒🙓⌫⌦⮘⮚⮙⮛⮈⮊⮉⮋🡨🡪🡩🡫🡬🡭🡯🡮🡸🡺🡹🡻🡼🡽🡿🡾⇦⇨⇧⇩⬄⇳⬁⬀⬃⬂🢬🢭🗶✓🗷🗹\u0000",
  'wingdings 2': "🖊🖋🖌🖍✄✀🕾🕽🗅🗆🗇🗈🗉🗊🗋🗌🗍📋🗑🗔🖵🖶🖷🖸🖭🖯🖱🖒🖓🖘🖙🖚🖛👈👉🖜🖝🖞🖟🖠🖡👆👇🖢🖣🖑🗴🗸🗵☑⮽☒⮾⮿🛇⦸🙱🙴🙲🙳‽🙹🙺🙻🙦🙤🙥🙧🙚🙘🙙🙛⓪①②③④⑤⑥⑦⑧⑨⑩⓿❶❷❸❹❺❻❼❽❾❿\u0000☉🌕☽☾⸿✝🕇🕜🕝🕞🕟🕠🕡🕢🕣🕤🕥🕦🕧🙨🙩⋅🞄⦁●○🞅🞇🞉⊙⦿🞌\u0000◾■□🞑🞒🞓🞔▣🞕🞖🞗🞘⬩⬥◇🞚◈🞛🞜🞝🞞⬪⬧◊🞠◖◗⯊⯋⯀⯁⬟⯂⬣⬢⯃⯄🞡🞢🞣🞤🞥🞦🞧🞨🞩🞪🞫🞬🞭🞮🞯🞰🞱🞲🞳🞴🞵🞶🞷🞸🞹🞺🞻🞼🞽🞾🞿🟀🟂🟄🟆🟉🟊✶🟌🟎🟐🟒✹🟃🟇✯🟍🟔⯌⯍※⁂\u0000\u0000\u0000\u0000\u0000\u0000",
  'wingdings 3': "⭠⭢⭡⭣⭦⭧⭩⭨⭰⭲⭱⭳⭶⭸⭻⭽⭤⭥⭪⭬⭫⭭⭍⮠⮡⮢⮣⮤⮥⮦⮧⮐⮑⮒⮓⮀⮃⭾⭿⮄⮆⮅⮇⮏⮍⮎⮌⭮⭯⎋⌤⌃⌥␣⍽⇪⮸🢠🢡🢢🢣🢤🢥🢦🢧🢨🢩🢪🢫🡐🡒🡑🡓🡔🡕🡗🡖🡘🡙▲▼△▽◀▶◁▷◣◢◤◥🞀🞂🞁\u0000🞃⯅⯆⯇⯈⮜⮞⮝⮟🠐🠒🠑🠓🠔🠖🠕🠗🠘🠚🠙🠛🠜🠞🠝🠟🠀🠂🠁🠃🠄🠆🠅\u0000🠈🠊🠉🠋🠠🠢🠤🠦🠨🠪🠬🢜🢝🢞🢟🠮🠰🠲🠴🠶🠸🠺🠹🠻🢘🢚🢙🢛🠼🠾🠽🠿🡀🡂🡁🡃🡄🡆🡅🡇⮨⮩⮪⮫⮬⮭⮮⮯🡠🡢🡡🡣🡤🡥🡧🡦🡰🡲🡱🡳🡴🡵🡷🡶🢀🢂🢁🢃🢄🢅🢇🢆🢐🢒🢑🢓🢔🢖🢕🢗\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000",
  'webdings': "🕷🕸🕲🕶🏆🎖🖇🗨🗩🗰🗱🌶🎗🙾🙼🗕🗖🗗⏴⏵⏶⏷⏪⏩⏮⏭⏸⏹⏺🗚🗳🛠🏗🏘🏙🏚🏜🏭🏛🏠🏖🏝🛣🔍🏔👁👂🏞🏕🛤🏟🛳🕬🕫🕨🔈🎔🎕🗬🙽🗭🗪🗫⮔✔🚲⬜🛡📦🛱⬛🚑🛈🛩🛰🟈🕴⬤🛥🚔🗘🗙❓🛲🚇🚍⛳⦸⊖🚭🗮⏐🗯🗲\u0000🚹🚺🛉🛊🚼👽🏋⛷🏂🏌🏊🏄🏍🏎🚘🗠🛢💰🏷💳👪🗡🗢🗣✯🖄🖅🖃🖆🖹🖺🖻\u0000🕰🖽🖾📋🗒🗓🕮📚🗞🗟🗃🗂🖼🎭🎜🎘🎙🎧💿🎞📷🎟🎬📽📹📾📻🎚🎛📺💻🖥🖦🖧🕹🎮🕻🕼📟🖁🖀🖨🖩🖿🖪🗜🔒🔓🗝📥📤🕳🌣🌤🌥🌦☁🌨🌧🌩🌪🌬🌫🌜🌡🛋🛏🍽🍸🛎🛍Ⓟ♿🛆🖈🎓🗤🗥🗦🗧🛪🐿🐦🐟🐕🐈🙬🙮🙭🙯🗺🌍🌏🌎🕊",
  'symbol': "!∀#∃%&∍()*+,−./0123456789:;<=>?≅ΑΒΧΔΕΦΓΗΙϑΚΛΜΝΟΠΘΡΣΤΥςΩΞΨΖ[∴]⊥_‾αβχδεφγηιϕκλμνοπθρστυϖωξψζ{|}~\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000\u0000ϒ′≤⁄∞ƒ♣♦♥♠↔←↑→↓°±″≥×∝∂•÷≠≡≈…⏐⎯↵ℵℑℜ℘⊗⊕∅∩∪⊃⊇⊄⊂⊆∈∉∠∇®©™∏√⋅¬∧∨⇔⇐⇑⇒⇓◊⟨®©™∑⎛⎜⎝⎡⎢⎣⎧⎨⎩⎪\u0000⟩∫⌠⎮⌡⎞⎟⎠⎤⎥⎦⎫⎬⎭\u0000",
};
export const SYM_FONTS = ['Wingdings', 'Wingdings 2', 'Wingdings 3', 'Webdings', 'Symbol'] as const;
const MAPS = new Map<string, Map<number, string>>();
/** bảng mã của phông ký hiệu (mã byte → Unicode); null: phông chữ thường */
export function symMap(font: string | undefined): Map<number, string> | null {
  const k = (font ?? '').replace(/["']/g, '').split(',')[0].trim().toLowerCase(), raw = RAW[k];
  if (!raw) return null;
  let m = MAPS.get(k);
  if (!m) { m = new Map(Array.from(raw).map((ch, i) => [0x21 + i, ch] as [number, string]).filter(([, ch]) => ch !== '\0')); MAPS.set(k, m); }
  return m;
}
/** mã byte của một ký tự trong phông ký hiệu (Word ghi cả dạng byte lẫn dạng U+F0xx) */
export const symCode = (cp: number) => (cp >= 0xf020 && cp <= 0xf0ff ? cp & 0xff : cp);
/** ký tự của phông ký hiệu → Unicode; không phải phông ký hiệu hoặc không có mã: giữ nguyên */
export const symToUnicode = (font: string | undefined, text: string) => { const m = symMap(font); return m ? Array.from(text).map((ch) => m.get(symCode(ch.codePointAt(0)!)) ?? ch).join('') : text; };
/** ký tự hình ít máy có sẵn phông: hoa văn, mũi tên và hình khối bổ sung, biểu tượng văn phòng… → hiện bằng phông kèm theo (POF_SYM) */
export const RARE = /[\u23cf-\u23fe\u2b04-\u2bff\u{1f322}-\u{1f32c}\u{1f394}-\u{1f39f}\u{1f3f1}-\u{1f3f7}\u{1f53e}-\u{1f54f}\u{1f568}-\u{1f5fa}\u{1f650}-\u{1f67f}\u{1f6c6}-\u{1f6f3}\u{1f780}-\u{1f8ff}\uf020-\uf0ff]/u;
export const POF_SYM = '"PO Symbols"';
/** phông của ô bảng tính: tên phông có dấu nháy (Wingdings 2 có số đầu từ, không nháy thì trình duyệt bỏ qua), kèm phông ký hiệu */
export const symFf = (f: string | undefined) => (!f || f.includes(',') ? f : `"${f.replace(/"/g, '')}", ${POF_SYM}`);
/** nạp sẵn phông ký hiệu: tài liệu dàn trang sau khi phông đã có, chữ không nhảy */
let ready: Promise<unknown> | null = null;
export const symFontsReady = () => (ready ??= typeof document === 'undefined' || !document.fonts ? Promise.resolve() : Promise.race([Promise.all(SYM_FONTS.map((f) => document.fonts.load(`12px "${f}"`, '\uf0a7'))), new Promise((r) => setTimeout(r, 1500))]).catch(() => 0));
/** ký tự chèn vào Writer: của phông ký hiệu → span.sym giữ phông + mã (lưu ra w:sym); ký tự hình ít máy có → hiện bằng phông kèm theo; '' = chữ thường */
export const symSpan = (ch: string, sym?: { font: string; code: number }) => (sym
  ? `<span class="sym" contenteditable="false" data-symf="${sym.font}" data-symc="${(0xf000 + sym.code).toString(16).toUpperCase()}" style="font-family:'${sym.font}'">${String.fromCharCode(0xf000 + sym.code)}</span>`
  : RARE.test(ch) ? `<span class="sym" contenteditable="false" data-symu="${ch.codePointAt(0)!.toString(16)}" style="font-family:'PO Symbols'">${ch}</span>` : '');
