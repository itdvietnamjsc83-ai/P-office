/* 30/12/2026 (W167, rà cùng W166): từng mục của hộp Phông chữ đặt rồi bỏ trên cả tài liệu có chữ, đề mục, bảng: mọi chữ phải đổi, bỏ thì về hết;
   mở lại hộp phải thấy đúng mục đang có (trước đây luôn hiện là chưa đặt, chữ Ẩn không bỏ được, chỉ số trên bỏ sót). */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  await page.setViewportSize({ width: 1500, height: 900 }); const H = '.doc-host:not([hidden]) ', bad = [];
  const f = join(out, 'font-dlg.docx'); execFileSync('python3', ['-I', join(fixtures, 'make_struck_table.py'), f]);
  await page.goto(baseURL); await page.waitForSelector('button.launch.open'); const [ch] = await Promise.all([page.waitForEvent('filechooser'), page.locator('button.launch.open:visible').first().click()]); await ch.setFiles(f); await page.waitForSelector(H + '.body-ed table'); await page.waitForTimeout(800);
  const val = (fn) => page.evaluate(([H, fn]) => { const f = eval(fn), m = new Set(), tw = document.createTreeWalker(document.querySelector(H + '.body-ed'), 4); for (let n; (n = tw.nextNode());) if (n.data.trim() && !n.parentElement.closest('.pg-gap')) m.add(String(f(n.parentElement)).replace(/(\d+\.\d{2})\d*px/, '$1px')); return [...m].join(' , '); }, [H, '(' + fn + ')']);
  const dlg = async (fn, adv) => { await page.keyboard.press('Control+d'); await page.waitForSelector('.dlg'); if (adv) await page.locator('.dlg .seg button:text-is("Nâng cao")').click(); await fn(); await page.locator('.dlg button:text-is("OK")').click(); await page.waitForTimeout(250); };
  const cs = (k) => `(e) => getComputedStyle(e).${k}`, up = (x) => `(e) => { for (; e && !/^(P|H\\d|LI|TD)$/.test(e.tagName); e = e.parentElement) { ${x} } return 'không'; }`;
  const VA = up('const v = getComputedStyle(e).verticalAlign; if (v !== "baseline") return v;'), SC = up('const v = e.style.transform; if (v) return v;');
  await page.locator(H + '.body-ed p').first().click(); await page.keyboard.press('Control+a');
  const one = async (n, fn, on, set, seen, unset, adv) => { const a = await val(fn); await dlg(set, adv); const b = await val(fn); if (b !== on) bad.push(`${n}: đặt cho cả tài liệu, còn lẫn: ${b}`); let s; await dlg(async () => { s = await seen(); await unset(); }, adv); if (!s) bad.push(`${n}: mở lại hộp không thấy đang đặt`); const c = await val(fn); if (c !== a) bad.push(`${n}: bỏ đi thì ${c}, đúng ra ${a}`); };
  step('Hiệu ứng: chữ hoa nhỏ, chữ hoa, chỉ số trên, dưới, ẩn');
  const box = (n) => page.locator('.dlg label.check:visible').filter({ hasText: new RegExp('^\\s*' + n) }).locator('input');
  for (const [n, fn, on] of [['Chữ hoa nhỏ', cs('fontVariantCaps'), 'small-caps'], ['Tất cả chữ hoa', cs('textTransform'), 'uppercase'], ['Chỉ số trên', VA, 'super'], ['Chỉ số dưới', VA, 'sub'], ['Ẩn', '(e) => !!e.closest(".hid")', 'true']]) await one(n, fn, on, () => box(n).check(), () => box(n).isChecked(), () => box(n).uncheck());
  step('Nâng cao: giãn cách, vị trí, tỉ lệ ngang');
  const sel = (n) => page.locator('.dlg label.field:visible').filter({ hasText: n }).locator('select');
  for (const [n, a, b, fn, on] of [['Giãn cách', 'expanded', 'normal', cs('letterSpacing'), '1.33px'], ['Vị trí', 'raised', 'normal', VA, '4px'], ['Tỉ lệ ngang', '150', '100', SC, 'scaleX(1.5)']]) await one(n, fn, on, () => sel(n).selectOption(a), async () => await sel(n).inputValue() === a, () => sel(n).selectOption(b), true);
  step('Kiểu chữ, cỡ, phông'); const li = (n) => page.locator(`.dlg .fd-list button:text-is("${n}")`).click();
  for (const [n, fn, on] of [['Nghiêng', cs('fontStyle'), 'italic'], ['20', cs('fontSize'), '26.66px'], ['Arial', cs('fontFamily'), 'Arial']]) { await dlg(() => li(n)); const v = await val(fn); if (v !== on) bad.push(`${n}: ${v}`); }
  expect.equal(bad.join('\n'), '', 'hộp Phông chữ');
};
