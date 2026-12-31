/* Tiện ích chung cho kịch bản Sheet: tạo sổ bằng openpyxl, mở, tới ô, chọn thẻ, bấm nút, lưu rồi đọc lại bằng openpyxl */
const { execFileSync } = require('node:child_process'), { join } = require('node:path');
exports.sheetKit = ({ page, out, H = '.doc-host:not([hidden]) ' }) => {
  const py = (code, ...a) => execFileSync('python3', ['-I', '-c', code, ...a], { encoding: 'utf8' });
  const K = {
    H, py, make: (name, code) => { const f = join(out, name); py(`import openpyxl,sys\nw=openpyxl.Workbook(); s=w.active\n${code}\nw.save(sys.argv[1])`, f); return f; },
    open: async (f, p = page) => { const b = p.locator('button.launch.open:visible').first(); const [ch] = await Promise.all([p.waitForEvent('filechooser'), (await b.count()) ? b.click() : p.keyboard.press('Control+o')]); await ch.setFiles(f); await p.waitForSelector(H + 'td[data-a="A1"]'); await p.waitForSelector('.work-loading', { state: 'detached' }); await p.waitForTimeout(300); },
    go: async (a) => { const n = page.locator(H + '.namebox').first(); await n.fill(a); await n.press('Enter'); await page.waitForTimeout(120); },
    type: async (a, v) => { await K.go(a); await page.keyboard.type(v); await page.keyboard.press('Enter'); await page.waitForTimeout(60); },
    tab: (n) => page.locator(H + `.tabs button:text-is("${n}")`).first().click(),
    rb: (l) => page.locator(H + `.ribbon button:has(.rb-label:text-is("${l}")):visible`).first().click(),
    mi: (t) => page.locator('.pop-menu button', { hasText: t }).first(),
    cell: (a) => page.locator(H + `td[data-a="${a}"]`).first(),
    text: async (a) => (await K.cell(a).innerText()).trim(),
    save: async (name) => { const [d] = await Promise.all([page.waitForEvent('download'), page.keyboard.press('Control+s')]); const f = join(out, name); await d.saveAs(f); await page.waitForTimeout(300); return f; },
    read: (f, code) => JSON.parse(py(`import openpyxl,sys,json\nb=openpyxl.load_workbook(sys.argv[1]); s=b.active\n${code}`, f)),
  };
  return K;
};
