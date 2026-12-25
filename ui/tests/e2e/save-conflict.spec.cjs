/* Hai cửa sổ cùng mở một tệp: lưu lần lượt không được âm thầm ghi đè thay đổi của nhau.
   Giả lập vỏ ứng dụng máy tính, "đĩa" nằm ở tiến trình kiểm thử nên hai cửa sổ dùng chung. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
const { readFileSync, writeFileSync } = require('node:fs');

const stub = () => {
  const ok = (v) => Promise.resolve(v);
  const win = { label: 'main', setTitle: () => ok(), close: () => ok(), destroy: () => ok(), isFullscreen: () => ok(false), setFullscreen: () => ok(), onCloseRequested: () => ok(() => {}) };
  const toB64 = (u) => { let s = ''; for (let i = 0; i < u.length; i += 8192) s += String.fromCharCode(...u.subarray(i, i + 8192)); return btoa(s); };
  window.__TAURI__ = {
    core: {
      invoke: async (cmd, args, opts) => {
        if (cmd === 'read_file') return Uint8Array.from(atob(await window.__read(args.path)), (c) => c.charCodeAt(0));
        if (cmd === 'write_file') return window.__write(decodeURIComponent(opts.headers['x-path']), toB64(args));
        return cmd === 'list_printers' || cmd === 'list_fonts' || cmd === 'take_pending_files' ? [] : null;
      },
    },
    dialog: { open: () => ok('/may/chung.docx'), save: (o) => { window.__asked = o.defaultPath; return ok('/may/' + o.defaultPath); }, ask: () => ok(true), message: () => ok() },
    window: { getCurrentWindow: () => win },
    webview: { getCurrentWebview: () => ({ setZoom: () => ok(), onDragDropEvent: () => ok(() => {}) }) },
  };
};

module.exports = async ({ ctx, page, baseURL, expect, step, out }) => {
  const f = join(out, 'chung.docx');
  execFileSync('python3', ['-I', '-c', "import sys\nfrom docx import Document\nd=Document(); d.add_paragraph('Dòng một'); d.add_paragraph('Dòng hai'); d.save(sys.argv[1])", f]);
  const disk = { '/may/chung.docx': readFileSync(f).toString('base64') };
  await ctx.exposeFunction('__read', (p) => { if (!disk[p]) throw new Error('không có tệp'); return disk[p]; });
  await ctx.exposeFunction('__write', (p, b) => { disk[p] = b; });
  await ctx.addInitScript(stub);
  const text = (p) => { const t = join(out, 'chung-doc.docx'); writeFileSync(t, Buffer.from(disk[p], 'base64')); return execFileSync('python3', ['-I', '-c', 'import sys\nfrom docx import Document\nprint("|".join(p.text for p in Document(sys.argv[1]).paragraphs))', t], { encoding: 'utf8' }).trim(); };
  const b = await ctx.newPage();
  const open = async (p) => { await p.goto(baseURL); await p.click('button.launch.open'); await p.waitForFunction(() => /Dòng hai/.test(document.querySelector('.body-ed')?.textContent ?? '')); await p.waitForTimeout(300); };
  const add = async (p, sel, t) => { await p.locator('.body-ed p', { hasText: sel }).click(); await p.keyboard.press('End'); await p.keyboard.type(t); };

  step('mở cùng một tệp ở hai cửa sổ, sửa hai chỗ khác nhau');
  await open(page); await open(b);
  await add(page, 'Dòng một', ' cửa sổ A'); await add(b, 'Dòng hai', ' cửa sổ B');
  step('cửa sổ A lưu: ghi thẳng, không hỏi');
  await page.keyboard.press('ControlOrMeta+s'); await page.waitForSelector('.toast:has-text("Đã lưu")');
  expect.equal(text('/may/chung.docx'), 'Dòng một cửa sổ A|Dòng hai');
  step('cửa sổ B lưu: báo tệp đã đổi; Hủy thì tệp trên máy giữ nguyên, B vẫn chưa lưu');
  await b.keyboard.press('ControlOrMeta+s'); await b.waitForSelector('.dlg .choice-msg');
  expect.match(await b.$eval('.choice-msg', (e) => e.textContent), /đã được cửa sổ khác/);
  await b.click('.dlg button:has-text("Hủy")');
  expect.equal(text('/may/chung.docx'), 'Dòng một cửa sổ A|Dòng hai');
  expect.ok(await b.$('.doc-tab.on:has-text("•")'), 'B còn dấu chưa lưu');
  step('B lưu lần nữa, chọn Lưu thành tệp mới: hai tệp, không mất thay đổi nào');
  await b.keyboard.press('ControlOrMeta+s'); await b.click('.dlg button:has-text("Lưu thành tệp mới")');
  await b.waitForFunction(() => window.__asked);
  await b.waitForSelector('.toast:has-text("Đã lưu")');
  expect.equal(await b.evaluate(() => window.__asked), 'chung (bản của tôi).docx');
  expect.equal(text('/may/chung.docx'), 'Dòng một cửa sổ A|Dòng hai');
  expect.equal(text('/may/chung (bản của tôi).docx'), 'Dòng một|Dòng hai cửa sổ B');
  step('A sửa và lưu tiếp nhiều lần: không hỏi');
  for (const x of [' 1', ' 2']) { const was = disk['/may/chung.docx']; await add(page, 'Dòng hai', x); await page.keyboard.press('ControlOrMeta+s'); for (let i = 0; i < 60 && disk['/may/chung.docx'] === was; i++) await page.waitForTimeout(50); expect.ok(!(await page.$('.dlg .choice-msg')), 'không hỏi khi chính cửa sổ này vừa lưu'); }
  expect.equal(text('/may/chung.docx'), 'Dòng một cửa sổ A|Dòng hai 1 2');
  await b.close();
};
