import { describe, expect, it } from 'vitest';
import { scopeCss, scopeOf, unscope } from '../../src/shell/scope-css';
import { styleCss } from '../../src/apps/writer/styles';
import { headNumCss, numCss, NUM_LIB } from '../../src/apps/writer/textfmt';

describe('scopeCss', () => {
  const S = scopeOf(7), P = ':where([data-doc="7"]) ';
  it('thêm phạm vi cho từng bộ chọn, giữ chuỗi, ngoặc, :root và luật @', () => {
    expect(scopeCss('.ed a,.doc:is(b,i){x:1}/* ,{ */.p::before{content:"{,}"}', S)).toBe(`${P}.ed a,${P}.doc:is(b,i){x:1}${P}.p::before{content:"{,}"}`);
    expect(scopeCss(':root .hnum p{a:1}', S)).toBe(`:root ${P}.hnum p{a:1}`);
    expect(scopeCss('@media print{.a{b:1}}@font-face{font-family:x}', S)).toBe(`@media print{${P}.a{b:1}}@font-face{font-family:x}`);
  });
  it('bỏ phạm vi thì trả lại đúng luật của kiểu, danh sách thật', () => {
    const css = numCss([...NUM_LIB]) + headNumCss(null) + styleCss([]), n = (s: string) => s.replace(/\/\*[\s\S]*?\*\//g, '').replace(/\s*([{},;])\s*/g, '$1').trim();
    expect(css.length).toBeGreaterThan(1000);
    expect(n(unscope(scopeCss(css, S)))).toBe(n(css));
  });
});
