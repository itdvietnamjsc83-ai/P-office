/* L8 (P2): Phương trình như Word – dạng tuyến tính (UnicodeMath rút gọn) ↔ cây công thức ↔ MathML (hiển thị) ↔ OMML (DOCX).
   Hỗ trợ: phân số a/b (và (n¦k) không gạch), chỉ số ^ _, căn √ (√(n&x) có bậc), toán tử lớn ∑ ∏ ∫ ∬ ∭ ∮ ⋃ ⋂ có cận,
   ngoặc ( ) [ ] { } | |, ma trận ■(a&b@c&d), hàm sin cos tan cot log ln exp lim max min, dấu phụ (\hat \bar \vec \dot \tilde),
   lệnh \alpha… tự đổi ký hiệu, ô giữ chỗ ⬚. */

export type M =
  | { t: 'row'; k: M[] }
  | { t: 'n' | 'i' | 'o' | 'tx'; v: string }
  | { t: 'frac'; a: M; b: M; nobar?: boolean }
  | { t: 'scr'; base: M; sub?: M; sup?: M }
  | { t: 'rad'; e: M; deg?: M }
  | { t: 'nary'; op: string; sub?: M; sup?: M; e: M }
  | { t: 'delim'; o: string; c: string; e: M }
  | { t: 'mat'; rows: M[][] }
  | { t: 'func'; name: string; sub?: M; e: M }
  | { t: 'acc'; ch: string; e: M };

export const PH = '⬚';
const NARY = '∑∏∐∫∬∭∮∯∰⋃⋂⋁⋀';
const INTEG = '∫∬∭∮∯∰';
const FUNCS = ['arcsin', 'arccos', 'arctan', 'sinh', 'cosh', 'tanh', 'sin', 'cos', 'tan', 'cot', 'sec', 'csc', 'log', 'ln', 'lg', 'exp', 'lim', 'max', 'min', 'det', 'gcd', 'deg'];
const OPEN: Record<string, string> = { '(': ')', '[': ']', '{': '}', '|': '|', '⟨': '⟩', '⌊': '⌋', '⌈': '⌉', '‖': '‖' };
const ACC: Record<string, string> = { hat: '̂', bar: '̅', vec: '⃗', dot: '̇', ddot: '̈', tilde: '̃' };
/** lệnh gõ tắt như Word (Tự sửa toán học) */
export const MATH_AC: Record<string, string> = {
  alpha: 'α', beta: 'β', gamma: 'γ', delta: 'δ', epsilon: 'ε', varepsilon: 'ε', zeta: 'ζ', eta: 'η', theta: 'θ', iota: 'ι', kappa: 'κ', lambda: 'λ', mu: 'μ', nu: 'ν', xi: 'ξ', pi: 'π', rho: 'ρ', sigma: 'σ', tau: 'τ', upsilon: 'υ', phi: 'φ', varphi: 'φ', chi: 'χ', psi: 'ψ', omega: 'ω',
  Gamma: 'Γ', Delta: 'Δ', Theta: 'Θ', Lambda: 'Λ', Xi: 'Ξ', Pi: 'Π', Sigma: 'Σ', Phi: 'Φ', Psi: 'Ψ', Omega: 'Ω',
  sum: '∑', prod: '∏', int: '∫', iint: '∬', iiint: '∭', oint: '∮', bigcup: '⋃', bigcap: '⋂', sqrt: '√', cbrt: '∛', infty: '∞', inf: '∞', partial: '∂', nabla: '∇',
  pm: '±', mp: '∓', times: '×', div: '÷', cdot: '·', le: '≤', leq: '≤', ge: '≥', geq: '≥', ne: '≠', neq: '≠', approx: '≈', equiv: '≡', sim: '∼', propto: '∝',
  to: '→', rightarrow: '→', leftarrow: '←', Rightarrow: '⇒', Leftrightarrow: '⇔', in: '∈', notin: '∉', subset: '⊂', supset: '⊃', subseteq: '⊆', cup: '∪', cap: '∩', emptyset: '∅', forall: '∀', exists: '∃', neg: '¬', wedge: '∧', vee: '∨',
  degree: '°', angle: '∠', perp: '⊥', parallel: '∥', cdots: '⋯', ldots: '…', matrix: '■', atop: '¦',
};

/** thay \lệnh bằng ký hiệu (gõ xong lệnh + dấu cách/ký tự khác như Word) */
export function autoCorrect(s: string): string {
  return s.replace(/\\([A-Za-z]+)(?![A-Za-z])/g, (m, k: string) => (k in ACC ? m : MATH_AC[k] ?? m));
}

// ---------------- phân tích dạng tuyến tính ----------------
/** ký hiệu đứng làm toán hạng (dính liền được: ∂y/∂x, 2∞) – ô giữ chỗ ⬚ cũng vậy */
const OPERAND_SYM = PH + '∂∞∅∇ℏ';
type Tok = { k: 'n' | 'i' | 'o' | 'f' | 'acc' | 'tx'; v: string };
function lex(src: string): Tok[] {
  const s = autoCorrect(src);
  const out: Tok[] = [];
  let i = 0;
  while (i < s.length) {
    const ch = s[i];
    if (ch === ' ' || ch === '\u00a0') { out.push({ k: 'o', v: ' ' }); i++; continue; }
    if (ch === '"') { const j = s.indexOf('"', i + 1); const e = j < 0 ? s.length : j; out.push({ k: 'tx', v: s.slice(i + 1, e) }); i = e + 1; continue; }
    if (ch === '\\') { const m = /^\\([A-Za-z]+)/.exec(s.slice(i)); if (m && m[1] in ACC) { out.push({ k: 'acc', v: ACC[m[1]] }); i += m[0].length; continue; } }
    if (/[0-9]/.test(ch)) { const m = /^[0-9]+(?:[.,][0-9]+)?/.exec(s.slice(i))!; out.push({ k: 'n', v: m[0] }); i += m[0].length; continue; }
    if (/[A-Za-z]/.test(ch)) {
      const m = /^[A-Za-z]+/.exec(s.slice(i))![0];
      const f = FUNCS.find((x) => m.startsWith(x));
      if (f && (m === f || !FUNCS.includes(m))) { out.push({ k: 'f', v: f }); i += f.length; continue; }
      out.push({ k: 'i', v: ch }); i++; continue;
    }
    if (/\p{L}/u.test(ch) || OPERAND_SYM.includes(ch)) { out.push({ k: 'i', v: ch }); i++; continue; }
    out.push({ k: 'o', v: ch }); i++;
  }
  return out;
}

export function parseLinear(src: string): M {
  const T = lex(src); let p = 0;
  const peek = () => T[p];
  const isO = (v: string) => T[p]?.k === 'o' && T[p].v === v;
  const skipSp = () => { while (isO(' ')) p++; };
  const row = (k: M[]): M => (k.length === 1 ? k[0] : { t: 'row', k });
  /** bỏ một lớp ngoặc tròn quanh toán hạng (như UnicodeMath) */
  const unwrap = (m: M): M => (m.t === 'delim' && m.o === '(' && m.c === ')' ? m.e : m);
  const stop = (ends: string[]) => !peek() || (T[p].k === 'o' && ends.includes(T[p].v));
  /** toán hạng "dính liền" (không cách, không phải toán tử): 2a, nx, x^2, (…), 1! – như UnicodeMath */
  const glue = (m: M) => m.t !== 'o' && m.t !== 'nary' && m.t !== 'func' || (m.t === 'o' && m.v === '!');
  const startsOperand = () => { const t = peek(); if (!t) return false; if (t.k === 'n' || t.k === 'i' || t.k === 'acc' || t.k === 'tx') return true; return t.k === 'o' && (t.v === '!' || t.v === '√' || t.v === '∛' || t.v === '∜' || (t.v in OPEN && t.v !== '|')); };
  function operand(ends: string[]): M {
    const k: M[] = [];
    const first = factor(ends); if (!first) return { t: 'i', v: PH };
    k.push(first);
    while (startsOperand() && !stop(ends)) { const f = factor(ends); if (!f) break; k.push(f); }
    return row(k);
  }
  function expr(ends: string[]): M {
    const k: M[] = []; let glued = 0;
    while (!stop(ends)) {
      if (isO(' ')) { p++; glued = 0; continue; }
      if (isO('/') || isO('¦')) {
        const nobar = T[p].v === '¦'; p++;
        const num = glued ? k.splice(k.length - glued, glued) : [];
        const a: M = num.length ? row(num) : { t: 'i', v: PH };
        skipSp();
        const b = stop(ends) ? ({ t: 'i', v: PH } as M) : operand(ends);
        k.push({ t: 'frac', a: unwrap(a), b: unwrap(b), ...(nobar ? { nobar: true } : {}) });
        glued = 1; continue;
      }
      const f = factor(ends);
      if (!f) { p++; glued = 0; continue; }
      glued = glue(f) ? glued + 1 : 0;
      k.push(f);
    }
    return row(k);
  }
  function scripts(base: M, ends: string[]): M {
    let sub: M | undefined, sup: M | undefined;
    while (isO('_') || isO('^')) {
      const which = T[p].v; p++;
      const x = primary(ends) ?? { t: 'i', v: PH } as M;
      if (which === '_') sub = unwrap(x); else sup = unwrap(x);
    }
    return sub || sup ? { t: 'scr', base, ...(sub ? { sub } : {}), ...(sup ? { sup } : {}) } : base;
  }
  function factor(ends: string[]): M | null {
    const t = peek(); if (!t) return null;
    if (t.k === 'o' && NARY.includes(t.v)) {
      p++;
      let sub: M | undefined, sup: M | undefined;
      while (isO('_') || isO('^')) { const w = T[p].v; p++; const x = primary(ends) ?? { t: 'i', v: PH } as M; if (w === '_') sub = unwrap(x); else sup = unwrap(x); }
      if (isO('▒')) p++;
      skipSp();
      const e = stop(ends) ? ({ t: 'i', v: PH } as M) : (factor(ends) ?? ({ t: 'i', v: PH } as M));
      return { t: 'nary', op: t.v, ...(sub ? { sub } : {}), ...(sup ? { sup } : {}), e: unwrap(e) };
    }
    if (t.k === 'f') {
      p++;
      let sub: M | undefined;
      if (isO('_')) { p++; sub = unwrap(primary(ends) ?? ({ t: 'i', v: PH } as M)); }
      if (isO('▒')) p++;
      skipSp();
      const e = stop(ends) ? ({ t: 'i', v: PH } as M) : (factor(ends) ?? ({ t: 'i', v: PH } as M));
      return { t: 'func', name: t.v, ...(sub ? { sub } : {}), e };
    }
    const b = primary(ends); if (!b) return null;
    return scripts(b, ends);
  }
  function primary(ends: string[]): M | null {
    const t = peek(); if (!t) return null;
    if (t.k === 'n' || t.k === 'i' || t.k === 'tx') { p++; return { t: t.k, v: t.v }; }
    if (t.k === 'acc') { p++; skipSp(); const e = primary(ends) ?? ({ t: 'i', v: PH } as M); return { t: 'acc', ch: t.v, e: unwrap(e) }; }
    if (t.k === 'f') return factor(ends);
    const v = t.v;
    if (v === '√' || v === '∛' || v === '∜') {
      p++;
      if (v === '√' && isO('(')) {
        // √(n&x) căn bậc n
        const save = p; p++;
        const a = expr([')', '&']);
        if (isO('&')) { p++; const e = expr([')']); if (isO(')')) p++; return { t: 'rad', deg: a, e }; }
        p = save;
      }
      const e = primary(ends) ?? ({ t: 'i', v: PH } as M);
      return { t: 'rad', e: unwrap(e), ...(v !== '√' ? { deg: { t: 'n', v: v === '∛' ? '3' : '4' } as M } : {}) };
    }
    if (v === '■') {
      p++;
      if (!isO('(')) return { t: 'mat', rows: [[{ t: 'i', v: PH }]] };
      p++;
      const rows: M[][] = [[]];
      while (!stop([')'])) {
        const e = expr([')', '&', '@']);
        rows[rows.length - 1].push(e);
        if (isO('&')) { p++; continue; }
        if (isO('@')) { p++; rows.push([]); continue; }
      }
      if (isO(')')) p++;
      return { t: 'mat', rows };
    }
    if (v in OPEN && !(v === '|' && ends.includes('|'))) {
      p++;
      const close = OPEN[v];
      const e = expr([close, ...(close === ')' ? [] : [])]);
      if (isO(close)) p++;
      return { t: 'delim', o: v, c: close, e };
    }
    if (ends.includes(v)) return null;
    if (v === '/' || v === '^' || v === '_' || v === '¦' || v === '&' || v === '@' || v === ')' || v === ']' || v === '}') { p++; return { t: 'o', v: v === '&' || v === '@' ? '' : v }; }
    p++;
    return { t: 'o', v: v === '-' ? '−' : v === '*' ? '∗' : v };
  }
  const m = expr([]);
  return m;
}

// ---------------- dạng tuyến tính từ cây (khi đọc OMML) ----------------
const simple = (m: M) => m.t === 'n' || m.t === 'i' || (m.t === 'scr') || m.t === 'delim' || m.t === 'rad' || m.t === 'acc' || (m.t === 'row' && m.k.length === 1);
const wrapL = (m: M) => (simple(m) ? toLinear(m) : `(${toLinear(m)})`);
/** toán hạng mà parseLinear bỏ một lớp ngoặc tròn (tử, mẫu, chỉ số, căn, tích phân, dấu mũ): ngoặc thật của công thức phải ghi hai lớp, nếu không mở lại mất ngoặc */
const roundOf = (m: M): boolean => (m.t === 'delim' ? m.o === '(' && m.c === ')' : m.t === 'row' && m.k.length === 1 && roundOf(m.k[0]));
const wrapU = (m: M) => (roundOf(m) ? `(${toLinear(m)})` : wrapL(m));
/** phần tử "dính liền" được thành toán hạng (2a, x^2, (…)) */
const glueable = (m: M) => m.t !== 'o' && m.t !== 'nary' && m.t !== 'func' && m.t !== 'frac' && m.t !== 'row';
/** tử/mẫu số: "2a" không cần ngoặc như UnicodeMath */
const wrapF = (m: M) => (m.t === 'row' && m.k.length > 1 && m.k.every(glueable) && m.k.every((x, i) => i === 0 || !(x.t === 'n' && m.k[i - 1].t === 'n')) ? toLinear(m) : wrapU(m));
export function toLinear(m: M): string {
  switch (m.t) {
    case 'row': {
      // dấu cách giữ ranh giới phân số: "1/2 (α±β)" khác "1/2(α±β)"; "3 a/b" khác "3a/b" (toán hạng dính liền)
      let out = '';
      m.k.forEach((x, i) => {
        const prev = m.k[i - 1];
        if (prev && ((prev.t === 'frac' && x.t !== 'o') || (x.t === 'frac' && glueable(prev)) || ((prev.t === 'nary' || prev.t === 'func') && x.t !== 'o'))) out += ' ';
        out += toLinear(x);
      });
      return out;
    }
    case 'n': case 'i': return m.v;
    case 'o': return m.v === '−' ? '-' : m.v;
    case 'tx': return `"${m.v}"`;
    case 'frac': return `${wrapF(m.a)}${m.nobar ? '¦' : '/'}${wrapF(m.b)}`;
    case 'scr': return `${m.base.t === 'scr' || m.base.t === 'frac' ? `(${toLinear(m.base)})` : toLinear(m.base)}${m.sub ? '_' + wrapU(m.sub) : ''}${m.sup ? '^' + wrapU(m.sup) : ''}`;
    case 'rad': return m.deg ? (m.deg.t === 'n' && m.deg.v === '3' ? '∛' + wrapU(m.e) : `√(${toLinear(m.deg)}&${toLinear(m.e)})`) : '√' + wrapU(m.e);
    case 'nary': return `${m.op}${m.sub ? '_' + wrapU(m.sub) : ''}${m.sup ? '^' + wrapU(m.sup) : ''} ${wrapU(m.e)}`;
    case 'delim': return `${m.o}${toLinear(m.e)}${m.c}`;
    case 'mat': return `■(${m.rows.map((r) => r.map(toLinear).join('&')).join('@')})`;
    case 'func': return `${m.name}${m.sub ? '_' + wrapU(m.sub) : ''} ${m.e.t === 'delim' ? toLinear(m.e) : wrapL(m.e)}`.replace(/ \(/, '(');
    case 'acc': { const k = Object.entries(ACC).find(([, v]) => v === m.ch)?.[0] ?? 'hat'; return `\\${k} ${wrapU(m.e)}`; }
  }
}

// ---------------- MathML (hiển thị) ----------------
const ex = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export function toMathML(m: M): string {
  const r = (x: M): string => {
    switch (x.t) {
      case 'row': return `<mrow>${x.k.map(r).join('')}</mrow>`;
      case 'n': return `<mn>${ex(x.v)}</mn>`;
      case 'i': return x.v === PH ? `<mi class="ph" mathvariant="normal">${PH}</mi>` : `<mi>${ex(x.v)}</mi>`;
      case 'o': return x.v === ' ' ? '<mspace width="0.25em"/>' : x.v ? `<mo>${ex(x.v)}</mo>` : '';
      case 'tx': return `<mtext>${ex(x.v.replace(/^ | $/g, '\u00a0'))}</mtext>`;
      case 'frac': return `<mfrac${x.nobar ? ' linethickness="0"' : ''}>${r(x.a)}${r(x.b)}</mfrac>`;
      case 'scr': return x.sub && x.sup ? `<msubsup>${r(x.base)}${r(x.sub)}${r(x.sup)}</msubsup>` : x.sub ? `<msub>${r(x.base)}${r(x.sub)}</msub>` : `<msup>${r(x.base)}${r(x.sup!)}</msup>`;
      case 'rad': return x.deg ? `<mroot>${r(x.e)}${r(x.deg)}</mroot>` : `<msqrt>${r(x.e)}</msqrt>`;
      case 'nary': {
        const op = `<mo largeop="true" movablelimits="false">${ex(x.op)}</mo>`;
        const under = !INTEG.includes(x.op);
        const lim = x.sub && x.sup ? (under ? `<munderover>${op}${r(x.sub)}${r(x.sup)}</munderover>` : `<msubsup>${op}${r(x.sub)}${r(x.sup)}</msubsup>`) : x.sub ? (under ? `<munder>${op}${r(x.sub)}</munder>` : `<msub>${op}${r(x.sub)}</msub>`) : x.sup ? (under ? `<mover>${op}${r(x.sup)}</mover>` : `<msup>${op}${r(x.sup)}</msup>`) : op;
        return `<mrow>${lim}${r(x.e)}</mrow>`;
      }
      case 'delim': return `<mrow><mo fence="true">${ex(x.o)}</mo>${r(x.e)}<mo fence="true">${ex(x.c)}</mo></mrow>`;
      case 'mat': return `<mtable>${x.rows.map((row) => `<mtr>${row.map((c) => `<mtd>${r(c)}</mtd>`).join('')}</mtr>`).join('')}</mtable>`;
      case 'func': { const nm = `<mi mathvariant="normal">${ex(x.name)}</mi>`; return `<mrow>${x.sub ? `<munder>${nm}${r(x.sub)}</munder>` : nm}<mo>&#x2061;</mo>${r(x.e)}</mrow>`; }
      case 'acc': return `<mover accent="true">${r(x.e)}<mo>${ex(x.ch === '̅' ? '‾' : x.ch === '⃗' ? '→' : x.ch === '̂' ? '^' : x.ch === '̃' ? '~' : x.ch === '̇' ? '˙' : '¨')}</mo></mover>`;
    }
  };
  return r(m);
}
/** MathML để hiển thị; dạng Hiển thị dùng displaystyle (khung ngoài tự căn lề như Word), không dùng display="block" để căn trái/phải được */
export const mathHtml = (lin: string, display = false) => { const b = toMathML(parseLinear(lin.trim() || PH)); return `<math xmlns="http://www.w3.org/1998/Math/MathML"${display ? ' displaystyle="true"><mstyle displaystyle="true">' + b + '</mstyle>' : '>' + b}</math>`; };

// ---------------- OMML (DOCX) ----------------
const isFn = (v: string) => FUNCS.includes(v);
export function toOmml(m: M): string {
  const run = (t: string, plain = false) => `<m:r>${plain ? '<m:rPr><m:sty m:val="p"/></m:rPr>' : ''}<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t${/^\s|\s$/.test(t) ? ' xml:space="preserve"' : ''}>${ex(t)}</m:t></m:r>`;
  const e = (x: M) => `<m:e>${o(x)}</m:e>`;
  const o = (x: M): string => {
    switch (x.t) {
      case 'row': return x.k.map(o).join('');
      case 'n': case 'i': case 'o': return x.v ? run(x.v === PH ? PH : x.v) : '';
      case 'tx': return `<m:r><m:rPr><m:nor/></m:rPr><m:t xml:space="preserve">${ex(x.v)}</m:t></m:r>`;
      case 'frac': return `<m:f>${x.nobar ? '<m:fPr><m:type m:val="noBar"/></m:fPr>' : ''}<m:num>${o(x.a)}</m:num><m:den>${o(x.b)}</m:den></m:f>`;
      case 'scr': return x.sub && x.sup ? `<m:sSubSup>${e(x.base)}<m:sub>${o(x.sub)}</m:sub><m:sup>${o(x.sup)}</m:sup></m:sSubSup>` : x.sub ? `<m:sSub>${e(x.base)}<m:sub>${o(x.sub)}</m:sub></m:sSub>` : `<m:sSup>${e(x.base)}<m:sup>${o(x.sup!)}</m:sup></m:sSup>`;
      case 'rad': return x.deg ? `<m:rad><m:deg>${o(x.deg)}</m:deg>${e(x.e)}</m:rad>` : `<m:rad><m:radPr><m:degHide m:val="1"/></m:radPr><m:deg/>${e(x.e)}</m:rad>`;
      case 'nary': {
        const pr = `<m:naryPr>${x.op !== '∫' ? `<m:chr m:val="${ex(x.op)}"/>` : ''}<m:limLoc m:val="${INTEG.includes(x.op) ? 'subSup' : 'undOvr'}"/>${x.sub ? '' : '<m:subHide m:val="1"/>'}${x.sup ? '' : '<m:supHide m:val="1"/>'}</m:naryPr>`;
        return `<m:nary>${pr}<m:sub>${x.sub ? o(x.sub) : ''}</m:sub><m:sup>${x.sup ? o(x.sup) : ''}</m:sup>${e(x.e)}</m:nary>`;
      }
      case 'delim': return `<m:d>${x.o === '(' && x.c === ')' ? '' : `<m:dPr><m:begChr m:val="${ex(x.o)}"/><m:endChr m:val="${ex(x.c)}"/></m:dPr>`}${e(x.e)}</m:d>`;
      case 'mat': return `<m:m>${x.rows.map((row) => `<m:mr>${row.map((c) => e(c)).join('')}</m:mr>`).join('')}</m:m>`;
      case 'func': { const nm = run(x.name, true); return `<m:func><m:fName>${x.sub ? `<m:limLow><m:e>${nm}</m:e><m:lim>${o(x.sub)}</m:lim></m:limLow>` : nm}</m:fName>${e(x.e)}</m:func>`; }
      case 'acc': return x.ch === '̅' ? `<m:bar><m:barPr><m:pos m:val="top"/></m:barPr>${e(x.e)}</m:bar>` : `<m:acc><m:accPr><m:chr m:val="${ex(x.ch)}"/></m:accPr>${e(x.e)}</m:acc>`;
    }
  };
  return `<m:oMath>${o(m)}</m:oMath>`;
}
/** jc: căn lề phương trình Hiển thị (centerGroup | center | left | right) như m:oMathParaPr/m:jc */
export const ommlOf = (lin: string, display = false, jc = '') => { const x = toOmml(parseLinear(lin.trim() || PH)); return display ? `<m:oMathPara>${jc && jc !== 'centerGroup' ? `<m:oMathParaPr><m:jc m:val="${jc}"/></m:oMathParaPr>` : ''}${x}</m:oMathPara>` : x; };

/** OMML (phần tử m:oMath / m:oMathPara) → cây */
export function fromOmml(el: Element): M {
  const ln = (n: Element) => n.localName;
  const kid = (n: Element | null | undefined, name: string) => (n ? Array.from(n.children).find((k) => ln(k) === name) ?? null : null);
  const val = (n: Element | null) => n?.getAttribute('m:val') ?? n?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/math', 'val') ?? null;
  /** Chỉ số dưới/trên của run (w:rPr/w:vertAlign) */
  const vert = (n: Element) => { const v = Array.from(n.children).filter((k) => ln(k) === 'rPr').map((r) => kid(r, 'vertAlign')).find(Boolean)?.getAttribute('w:val') ?? ''; return v === 'subscript' ? 'sub' : v === 'superscript' ? 'sup' : ''; };
  const list = (n: Element | null): M => {
    if (!n) return { t: 'row', k: [] };
    const k: M[] = [];
    for (const c of Array.from(n.children)) {
      const va = ln(c) === 'r' && kid(kid(c, 'rPr'), 'nor') ? vert(c) : '', x = one(c), prev = k[k.length - 1];
      // chữ thường (m:nor) đặt Chỉ số dưới/trên bằng định dạng chữ: gắn vào phần chữ đứng trước như chỉ số của công thức
      if (va && x.length && prev) { k.pop(); k.push({ t: 'scr', base: prev, [va]: x.length === 1 ? x[0] : { t: 'row', k: x } } as M); } else k.push(...x);
    }
    return k.length === 1 ? k[0] : { t: 'row', k };
  };
  const toks = (s: string, plain: boolean): M[] => {
    if (plain && /^[A-Za-z]{2,}$/.test(s)) return [{ t: isFn(s) ? 'i' : 'tx', v: s }];
    const out: M[] = [];
    for (const m of s.matchAll(/[0-9]+(?:[.,][0-9]+)?|\p{L}|[^\p{L}0-9]/gu)) {
      const v = m[0];
      out.push(/^[0-9]/.test(v) ? { t: 'n', v } : /\p{L}/u.test(v) || OPERAND_SYM.includes(v) ? { t: 'i', v } : { t: 'o', v: v === '-' ? '−' : v });
    }
    return out;
  };
  const one = (n: Element): M[] => {
    switch (ln(n)) {
      case 'oMathPara': case 'oMath': case 'e': case 'num': case 'den': case 'sub': case 'sup': case 'deg': case 'lim': case 'fName': return [list(n)];
      case 'r': { const t = Array.from(n.children).filter((c) => ln(c) === 't').map((c) => c.textContent ?? '').join(''); // m:nor = chữ thường nằm trong công thức ("Tỷ lệ sở hữu vốn = "): giữ nguyên cả câu với dấu cách, chữ đứng, phông của tài liệu
        if (t && kid(kid(n, 'rPr'), 'nor') && !isFn(t) && !t.includes('"')) return [{ t: 'tx', v: t }];
        const plain = val(kid(kid(n, 'rPr'), 'sty')) === 'p' || !!kid(kid(n, 'rPr'), 'nor'); return toks(t, plain); }
      case 'f': return [{ t: 'frac', a: list(kid(n, 'num')), b: list(kid(n, 'den')), ...(val(kid(kid(n, 'fPr'), 'type')) === 'noBar' ? { nobar: true } : {}) }];
      case 'sSup': return [{ t: 'scr', base: list(kid(n, 'e')), sup: list(kid(n, 'sup')) }];
      case 'sSub': return [{ t: 'scr', base: list(kid(n, 'e')), sub: list(kid(n, 'sub')) }];
      case 'sSubSup': return [{ t: 'scr', base: list(kid(n, 'e')), sub: list(kid(n, 'sub')), sup: list(kid(n, 'sup')) }];
      case 'sPre': return [{ t: 'scr', base: list(kid(n, 'e')), sub: list(kid(n, 'sub')), sup: list(kid(n, 'sup')) }];
      case 'rad': { const hide = val(kid(kid(n, 'radPr'), 'degHide')); const d = kid(n, 'deg'); return [{ t: 'rad', e: list(kid(n, 'e')), ...(hide === '1' || hide === 'on' || !d || !d.children.length ? {} : { deg: list(d) }) }]; }
      case 'nary': {
        const pr = kid(n, 'naryPr'); const op = val(kid(pr, 'chr')) ?? '∫';
        const sh = val(kid(pr, 'subHide')), su = val(kid(pr, 'supHide'));
        const sub = kid(n, 'sub'), sup = kid(n, 'sup');
        return [{ t: 'nary', op, ...(sh === '1' || sh === 'on' || !sub?.children.length ? {} : { sub: list(sub) }), ...(su === '1' || su === 'on' || !sup?.children.length ? {} : { sup: list(sup) }), e: list(kid(n, 'e')) }];
      }
      case 'd': {
        const pr = kid(n, 'dPr'); const b = kid(pr, 'begChr'), c = kid(pr, 'endChr');
        const es = Array.from(n.children).filter((k) => ln(k) === 'e');
        const sep = val(kid(pr, 'sepChr')) ?? '|';
        const inner: M = es.length === 1 ? list(es[0]) : { t: 'row', k: es.flatMap((x, i) => (i ? [{ t: 'o', v: sep } as M, list(x)] : [list(x)])) };
        return [{ t: 'delim', o: b ? val(b) ?? '' : '(', c: c ? val(c) ?? '' : ')', e: inner }];
      }
      case 'm': return [{ t: 'mat', rows: Array.from(n.children).filter((k) => ln(k) === 'mr').map((mr) => Array.from(mr.children).filter((k) => ln(k) === 'e').map((x) => list(x))) }];
      case 'func': {
        const fn = kid(n, 'fName'); const ll = kid(fn, 'limLow');
        const nameOf = (x: Element | null) => (x?.textContent ?? '').trim();
        return [{ t: 'func', name: ll ? nameOf(kid(ll, 'e')) : nameOf(fn), ...(ll ? { sub: list(kid(ll, 'lim')) } : {}), e: list(kid(n, 'e')) }];
      }
      case 'limLow': return [{ t: 'func', name: (kid(n, 'e')?.textContent ?? '').trim(), sub: list(kid(n, 'lim')), e: { t: 'row', k: [] } }];
      case 'acc': return [{ t: 'acc', ch: val(kid(kid(n, 'accPr'), 'chr')) ?? '̂', e: list(kid(n, 'e')) }];
      case 'bar': return [{ t: 'acc', ch: '̅', e: list(kid(n, 'e')) }];
      case 'box': case 'borderBox': case 'groupChr': case 'phant': return [list(kid(n, 'e'))];
      case 'eqArr': return Array.from(n.children).filter((k) => ln(k) === 'e').flatMap((x, i) => (i ? [{ t: 'o', v: ' ' } as M, list(x)] : [list(x)]));
      default: return [];
    }
  };
  const r = one(el);
  return r.length === 1 ? r[0] : { t: 'row', k: r };
}

/** Phương trình có sẵn (Chèn › Phương trình ▾) như Word */
export const BUILTIN_EQ: { name: string; lin: string }[] = [
  { name: 'Diện tích hình tròn', lin: 'A=πr^2' },
  { name: 'Định lý nhị thức', lin: '(x+a)^n=∑_(k=0)^n (n¦k) x^k a^(n-k)' },
  { name: 'Khai triển của tổng', lin: '(1+x)^n=1+nx/1!+(n(n-1)x^2)/2!+⋯' },
  { name: 'Khai triển Taylor', lin: 'e^x=1+x/1!+x^2/2!+x^3/3!+⋯' },
  { name: 'Định lý Pythagore', lin: 'a^2+b^2=c^2' },
  { name: 'Công thức nghiệm bậc hai', lin: 'x=(-b±√(b^2-4ac))/2a' },
  { name: 'Tổng dãy số tự nhiên', lin: '∑_(i=1)^n i=(n(n+1))/2' },
  { name: 'Đồng nhất thức lượng giác 1', lin: 'sin α ± sin β=2 sin(1/2 (α±β)) cos(1/2 (α∓β))' },
  { name: 'Tích phân xác định', lin: '∫_a^b f(x) dx=F(b)-F(a)' },
  { name: 'Giới hạn', lin: 'lim_(n→∞) (1+1/n)^n=e' },
];

// ---------------- khung phương trình trong tài liệu (dùng chung Writer + đọc DOCX) ----------------
export const EQ_PH_TEXT = 'Nhập phương trình tại đây.';
/** nội dung hiển thị của khung phương trình: Chuyên nghiệp (MathML) hoặc Tuyến tính (chữ) */
export function eqInner(lin: string, disp: boolean, view?: string): string {
  if (!lin.trim()) return `<span class="eq-ph">${EQ_PH_TEXT}</span>`;
  if (view === 'lin') return `<span class="eq-lin">${ex(lin)}</span>`;
  try { return mathHtml(lin, disp); } catch { return `<span class="eq-lin">${ex(lin)}</span>`; }
}
/** khung phương trình; extra = thuộc tính thêm (data-kobj, data-orig, data-jc… khi đọc DOCX) */
export const eqHtml = (lin: string, disp = false, extra = '') =>
  `<span class="eq${disp ? ' disp' : ''}" contenteditable="false" data-lin="${ex(lin)}"${extra}>${eqInner(lin, disp)}</span>`;
/** dấu vân tay để biết phương trình đọc từ DOCX đã đổi chưa (chưa đổi → ghi lại XML gốc) */
export const eqSig = (lin: string, disp: boolean, jc: string) => `${lin}|${disp ? 'd' : 'i'}|${jc}`;
