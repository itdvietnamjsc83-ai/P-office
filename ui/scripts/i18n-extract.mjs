/* Gom mọi câu chữ tiếng Việt trên giao diện (JSX, chuỗi, mẫu chuỗi) thành khóa cho từ điển src/i18n/en.
   Khóa giống hệt cách src/i18n/jsx-runtime.ts ghép lại lúc chạy: chữ xen biến → {0}, {1}… */
import ts from 'typescript';
import { readFileSync, readdirSync, statSync } from 'node:fs';
import { join, relative } from 'node:path';

export const VI = /[àáảãạăằắẳẵặâầấẩẫậđèéẻẽẹêềếểễệìíỉĩịòóỏõọôồốổỗộơờớởỡợùúủũụưừứửữựỳýỷỹỵ]/i;
const walk = (d) => readdirSync(d).flatMap((f) => { const p = join(d, f); return statSync(p).isDirectory() ? (f === 'i18n' ? [] : walk(p)) : /\.tsx?$/.test(f) ? [p] : []; });
/** cắt khoảng trắng trong chữ JSX như trình biên dịch */
export const jsxText = (s) => {
  const L = s.split(/\r\n|\n|\r/); let last = 0; L.forEach((l, i) => { if (/[^ \t]/.test(l)) last = i; });
  return L.map((l, i) => { let t = l.replace(/\t/g, ' '); if (i) t = t.replace(/^ +/, ''); if (i !== L.length - 1) t = t.replace(/ +$/, ''); return t && i !== last ? t + ' ' : t; }).join('');
};
export function extract(root) {
  const out = new Map();
  for (const f of walk(join(root, 'src'))) {
    const src = ts.createSourceFile(f, readFileSync(f, 'utf8'), ts.ScriptTarget.Latest, true, f.endsWith('x') ? ts.ScriptKind.TSX : ts.ScriptKind.TS), rel = relative(join(root, 'src'), f);
    // chữ không dấu (In, Trang, Xoay…) chỉ lấy khi chắc là nhãn: chữ JSX, hoặc thuộc tính label/title/tip…
    const UI = /^(label|title|tip|desc|hint|placeholder|header|text|name|aria-label|okLabel|sub|group|l|t)$/;
    const named = (n) => { let q = n.parent; while (q && (ts.isConditionalExpression(q) || ts.isParenthesizedExpression(q) || ts.isJsxExpression(q) || ts.isBinaryExpression(q))) q = q.parent; return !!q && ((ts.isPropertyAssignment(q) || ts.isJsxAttribute(q)) && UI.test(q.name.getText().replace(/['"]/g, ''))); };
    const add = (k, kind, n) => {
      if (/<[a-z/!?]|\{\d\}[;:]\s*[a-z-]+:|^[\W\d_]*$/i.test(k)) return;
      const vi = VI.test(k); if (!vi && !(/[A-Za-z]{2}/.test(k) && (kind === 'jsx' || (kind === 'str' && named(n))))) return;
      const at = `${rel}:${src.getLineAndCharacterOfPosition(n.getStart()).line + 1}`; const o = out.get(k); if (!o) out.set(k, { kind, vi, at }); else if (o.kind === 'jsx' && kind !== 'jsx') o.kind = kind; // khóa có biến chỉ gặp trong JSX thì không cần dò bằng mẫu
    };
    const ent = (t) => t.replace(/&nbsp;/g, '\u00a0').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&');
    const visit = (n) => {
      if (ts.isJsxElement(n) || ts.isJsxFragment(n)) {
        const parts = []; let has = false;
        for (const c of n.children) {
          if (ts.isJsxText(c)) { const t = ent(jsxText(c.text)); if (t) { parts.push(t); if (/\S/.test(t)) has = true; } }
          else if (ts.isJsxExpression(c)) { if (!c.expression) continue; parts.push(null); }
          else parts.push(null);
        }
        if (has) { let i = 0; add(parts.map((x) => (x === null ? `{${i++}}` : x)).join(''), 'jsx', n); }
      } else if (ts.isStringLiteralLike(n) && !ts.isImportDeclaration(n.parent)) add(n.text, 'str', n);
      else if (ts.isTemplateExpression(n)) { let k = n.head.text; n.templateSpans.forEach((s, i) => { k += `{${i}}` + s.literal.text; }); add(k, 'tpl', n); }
      ts.forEachChild(n, visit);
    };
    visit(src);
  }
  return out;
}
if (process.argv[1]?.endsWith('i18n-extract.mjs')) {
  const m = extract(process.cwd()); let f = '';
  for (const [k, v] of m) { const g = v.at.split(':')[0]; if (g !== f) console.log('### ' + (f = g)); console.log((v.vi ? '' : '~') + JSON.stringify(k).slice(1, -1)); }
}
