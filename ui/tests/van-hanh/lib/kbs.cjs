// Trợ giúp Sheet
module.exports = (t) => {
  const { page, H } = t, G = H + ' .sheet-scroll:not(.pane)';
  const s = {
    G,
    docDu: false, // đọc đủ chữ số của số lớn trong cột hẹp
    ready: (ms = 250) => page.waitForTimeout(ms),
    go: async (ref) => { const nb = page.locator(H + ' .namebox').first(); await nb.fill(ref); await nb.press('Enter'); await page.waitForTimeout(60); },
    td: (a) => page.locator(`${H} td[data-a="${a}"]`).first(),
    txt: async (a) => {
      await s.go(a); const x = (await s.td(a).innerText()).replace(/▾/g, '').trim();
      if (!s.docDu || !/^-?[\d,]+E\+\d+$/.test(x)) return x;
      // cột hẹp nên số lớn hiện dạng 1,17E+11 như Excel: tạm đổi sang định dạng số và nới cột để đọc đủ chữ số, rồi hoàn tác
      const f = (e) => e.replace(/[▾.]/g, '').replace(/,00$/, '').trim();
      await page.keyboard.press('Control+Shift+Digit1'); await page.waitForTimeout(80);
      const th = page.locator(`${G} .cells thead th`).filter({ hasText: new RegExp('^' + a.replace(/\d+/, '') + '$') }).first(); await th.locator('.col-rsz').dblclick(); await page.waitForTimeout(150);
      const y = f(await s.td(a).innerText()); for (let i = 0; i < 2; i++) { await page.keyboard.press('Control+z'); await page.waitForTimeout(120); if ((await s.td(a).innerText()).replace(/▾/g, '').trim() === x) break; }
      await s.go(a);
      return y;
    },
    see: async (a) => { const l = page.locator(`${H} td[data-a="${a}"]`); return (await l.count()) ? (await l.first().innerText()).replace(/▾/g, '').trim() : null; },
    raw: async (a) => { await s.go(a); return page.locator(H + ' textarea.fx-input').last().inputValue(); },
    put: async (a, v) => { await s.go(a); if (/^[^\x00-\x7f]/.test(String(v))) { await page.keyboard.press('F2'); await page.keyboard.press('Control+a'); } await page.keyboard.type(String(v)); await page.keyboard.press('Enter'); await page.waitForTimeout(60); },
    row: async (a, vals) => { await s.go(a); for (const v of vals) { if (/^[^\x00-\x7f]/.test(String(v))) await page.keyboard.press('F2'); if (v !== '') await page.keyboard.type(String(v)); await page.keyboard.press('Tab'); } },
    rows: async (col, r0, rows) => { for (let i = 0; i < rows.length; i++) await s.row(col + (r0 + i), rows[i]); await page.keyboard.press('Enter'); },
    key: async (...ks) => { for (const k of ks) { await page.keyboard.press(k); await page.waitForTimeout(80); } },
    css: (a, p) => s.td(a).evaluate((e, q) => getComputedStyle(e)[q], p),
    sheet: async (n) => { await page.locator(`${H} .sheet-tabs button`).filter({ hasText: new RegExp('^\\s*' + n.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\s*$') }).first().click(); await page.waitForTimeout(200); },
    sheets: () => page.$$eval(H + ' .sheet-tabs button:not(.add)', (b) => b.map((x) => x.textContent.trim()).filter(Boolean)),
    dlg: async (sel = '.dlg') => page.$$eval(sel + ' :is(input,select,button,textarea)', (x) => x.map((e) => `${e.tagName[0]}:${e.type || ''}[${(e.getAttribute('aria-label') || e.closest('label')?.textContent || e.textContent || e.title || '').trim().slice(0, 40)}]=${e.type === 'checkbox' || e.type === 'radio' ? e.checked : (e.tagName === 'SELECT' ? [...e.options].map((o) => o.textContent).join('/').slice(0, 160) : e.value || '')}`)),
    ok: async (sel = '.dlg') => { await page.locator(`${sel} button.primary`).last().click(); await page.waitForTimeout(250); },
    status: () => page.$eval(H + ' .statusbar', (e) => e.innerText.replace(/\s+/g, ' ')).catch(() => page.$$eval('.status, .statusbar, footer', (x) => x.map((e) => e.innerText.replace(/\s+/g, ' ')).join('|'))),
    ctx: async (a) => { await s.go(a); await s.td(a).click({ button: 'right' }); await page.waitForTimeout(150); },
    lo: (f, out = 'xlsx') => { t.sh('soffice', ['-env:UserInstallation=file:///tmp/lo' + (process.env.E2E_PORT || 1), '--headless', '--convert-to', out, '--outdir', '/tmp/kb/lo', f]); return '/tmp/kb/lo/' + f.split('/').pop().replace(/\.\w+$/, '.' + out); },
  };
  return s;
};
