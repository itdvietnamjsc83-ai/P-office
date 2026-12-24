/* 24/12/2026: bốn kịch bản vận hành trên tệp Word:
   1. bảng dài: chèn, gộp, xóa cột – 2. đổi khổ giấy, hướng, lề giữa tài liệu (kể cả Hoàn tác)
   3. chèn, kéo ảnh, đổi kiểu bao quanh – 4. tệp Word có theo dõi thay đổi, sửa tiếp rồi gửi lại.
   Sau mỗi kịch bản: Hoàn tác hết phải như lúc mở, lưu rồi mở lại phải như lúc lưu. */
const { join } = require('node:path');
const { writeFileSync, readFileSync } = require('node:fs');
const JSZip = require('jszip');
const W = require('./lib/wedit.cjs');

const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const LOREM = 'Nội dung công việc gồm khảo sát hiện trạng, lập phương án kỹ thuật, tính toán khối lượng và tổng hợp chi phí theo quy định hiện hành của cơ quan quản lý.';
const REV = (id) => `w:id="${id}" w:author="Phòng A" w:date="2026-12-20T08:00:00Z"`;
const run = (t, pr = '') => `<w:r>${pr ? `<w:rPr>${pr}</w:rPr>` : ''}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const p = (t, pr = '') => `<w:p>${pr ? `<w:pPr>${pr}</w:pPr>` : ''}${t.startsWith('<') ? t : run(t)}</w:p>`;
const NUM = (l) => `<w:numPr><w:ilvl w:val="${l}"/><w:numId w:val="3"/></w:numPr>`;
/** đoạn danh sách Word thêm có theo dõi: bắt đầu ngay ở cấp 2, thụt dòng đầu riêng, kiểu Normal */
const TRACKED = `<w:p><w:pPr>${NUM(1)}<w:ind w:firstLine="0"/><w:rPr><w:ins ${REV(41)}/><w:lang w:val="vi-VN"/></w:rPr></w:pPr><w:ins ${REV(42)}><w:r><w:rPr><w:lang w:val="vi-VN"/></w:rPr><w:t>Đoạn do Word thêm vào hồ sơ</w:t></w:r></w:ins></w:p>`;
const body = () => {
  const cell = (t, w) => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${p(t)}</w:tc>`;
  const rows = Array.from({ length: 60 }, (_, i) => `<w:tr>${cell(String(i + 1), 800)}${cell('Hạng mục ' + (i + 1), 3000)}${cell('Bộ', 1200)}${cell('Ghi chú ' + (i + 1), 4355)}</w:tr>`).join('');
  const sect = (extra) => `<w:sectPr><w:footerReference w:type="default" r:id="rId9"/>${extra}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>`;
  return p(`<w:r><w:rPr><w:vanish/></w:rPr><w:t xml:space="preserve">X.1. </w:t></w:r>${run('Hình thức quản lý')}`, '<w:pStyle w:val="Heading1"/>')
    + Array.from({ length: 14 }, (_, i) => p(`Đoạn ${i + 1}: ${LOREM}`, '<w:jc w:val="both"/>')).join('')
    + TRACKED
    + `<w:p><w:pPr>${NUM(1)}</w:pPr>${run('Mục cấp hai có sẵn')}<w:del ${REV(43)}><w:r><w:delText xml:space="preserve"> phần bỏ đi</w:delText></w:r></w:del><w:ins ${REV(44)}>${run(' phần thêm vào')}</w:ins></w:p>`
    + `<w:tbl><w:tblPr><w:tblW w:w="9355" w:type="dxa"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((b) => `<w:${b} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`).join('')}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${[800, 3000, 1200, 4355].map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${rows}</w:tbl>`
    + Array.from({ length: 24 }, (_, i) => p(`Phần sau ${i + 1}: ${LOREM}`, '<w:jc w:val="both"/>')).join('') + sect('');
};
async function make(file) {
  const z = new JSZip(), H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const O = 'application/vnd.openxmlformats-officedocument.wordprocessingml', T = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  z.file('[Content_Types].xml', `${H}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${O}.document.main+xml"/>${['styles', 'numbering', 'settings', 'footer1'].map((n) => `<Override PartName="/word/${n}.xml" ContentType="${O}.${n.replace(/\d/, '')}+xml"/>`).join('')}</Types>`);
  const rel = (xs) => `${H}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${xs.map(([id, t, f]) => `<Relationship Id="${id}" Type="${T}/${t}" Target="${f}"/>`).join('')}</Relationships>`;
  z.file('_rels/.rels', rel([['rId1', 'officeDocument', 'word/document.xml']]));
  z.file('word/_rels/document.xml.rels', rel([['rId1', 'styles', 'styles.xml'], ['rId2', 'numbering', 'numbering.xml'], ['rId3', 'settings', 'settings.xml'], ['rId9', 'footer', 'footer1.xml']]));
  z.file('word/settings.xml', `${H}<w:settings ${NS}><w:mirrorMargins/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`);
  z.file('word/footer1.xml', `${H}<w:ftr ${NS}>${p('Chân trang của hồ sơ', '<w:pBdr><w:top w:val="single" w:sz="4" w:space="1" w:color="auto"/></w:pBdr>')}${p('Trang riêng')}</w:ftr>`);
  z.file('word/numbering.xml', `${H}<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>${['-', '+', '*'].map((t, i) => `<w:lvl w:ilvl="${i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="${t}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${720 * (i + 1)}" w:hanging="360"/></w:pPr></w:lvl>`).join('')}</w:abstractNum><w:num w:numId="3"><w:abstractNumId w:val="0"/></w:num></w:numbering>`);
  z.file('word/styles.xml', `${H}<w:styles ${NS}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="26"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:before="60" w:after="60" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/></w:rPr></w:style></w:styles>`);
  z.file('word/document.xml', `${H}<w:document ${NS}><w:body>${body()}</w:body></w:document>`);
  writeFileSync(file, await z.generateAsync({ type: 'nodebuffer' }));
}
const xmlOf = async (f) => (await JSZip.loadAsync(readFileSync(f))).file('word/document.xml').async('string');
/** đoạn chứa chữ t trong document.xml */
const paraOf = (x, t) => (x.match(/<w:p[ >](?:(?!<w:p[ >])[\s\S])*?<\/w:p>/g) ?? []).find((q) => q.includes(t)) ?? '';

/** hình học: khổ từng trang, trang + vị trí + cỡ từng khối thân, ảnh, chân trang */
const GEO = () => {
  const H = '.doc-host:not([hidden]) ', ed = document.querySelector(H + '.body-ed'), S = [...document.querySelectorAll(H + '.body-sec .sheet')].map((s) => s.getBoundingClientRect());
  const at = (r) => { let k = 0; S.forEach((s, i) => { if (s.top <= r.top + 2) k = i; }); return [k + 1, Math.round(r.left - S[k].left), Math.round(r.top - S[k].top), Math.round(r.width), Math.round(r.height)].join(','); };
  return {
    trang: S.map((s) => Math.round(s.width) + 'x' + Math.round(s.height)),
    khối: [...ed.querySelectorAll('p,h1,li,td')].filter((e) => !e.closest('.pg-gap,.pg-ovl')).map((e) => `${e.tagName} ${e.textContent.replace(/[\s\u200b\u00a0]+/g, ' ').trim().slice(0, 28)} @${at(e.getBoundingClientRect())}`),
    ảnh: [...ed.querySelectorAll('img')].map((i) => at(i.getBoundingClientRect())),
    chân: [...document.querySelectorAll(H + '.sheet-ov')].map((o) => [...o.querySelectorAll('.hf')].map((h) => h.textContent.trim() + Math.round(h.getBoundingClientRect().height)).join('|')),
  };
};

module.exports = async ({ page, baseURL, expect, step, out }) => {
  const errs = []; page.on('pageerror', (e) => errs.push(String(e)));
  const src = join(out, 'kich-ban.docx'); await make(src);
  const H = '.doc-host:not([hidden])';
  const open = (f) => W.openDocx(page, baseURL, f, /Phần sau 24/);
  const geo = async () => { await W.settle(page, 900); return page.evaluate(GEO); };
  /** lệch ≤ 1 px do làm tròn không tính */
  const same = (a, b, what) => {
    const bad = [], num = (s) => s.split('@').pop().split(/[,x]/).map(Number), head = (s) => (s.includes('@') ? s.split('@')[0] : '');
    for (const k of Object.keys(a)) {
      if (a[k].length !== b[k].length) { bad.push(`${k}: ${a[k].length} → ${b[k].length}`); continue; }
      a[k].forEach((v, i) => { const w = b[k][i]; if (v === w) return; if (k !== 'chân' && head(v) === head(w) && num(v).every((n, j) => Math.abs(n - num(w)[j]) <= 1)) return; bad.push(`${k} ${i}: ${v} → ${w}`); });
    }
    expect.equal(bad.length, 0, `${what}: ${bad.slice(0, 5).join(' ; ')}`);
  };
  const undoAll = async (n) => { for (let i = 0; i < n; i++) { await page.keyboard.press('ControlOrMeta+z'); await W.settle(page, 220); } };
  const tab = (t) => page.click(`${H} nav.tabs button.tab:text-is("${t}")`);
  const menu = async (t, item) => { const c = page.locator(`${H} .ribbon .rb-split:has(.rb-label:text-is("${t}")) .rb-caret`); if (await c.count()) await c.first().click(); else await page.click(`${H} .ribbon .rb-btn:has(.rb-label:text-is("${t}"))`); await page.locator(`.pop-menu button:has-text("${item}")`).first().click(); };
  /** con trỏ vào đoạn chứa chữ t */
  const caret = (t, off) => page.evaluate(([t, off]) => {
    const ed = document.querySelector('.doc-host:not([hidden]) .body-ed'), w = document.createTreeWalker(ed, NodeFilter.SHOW_TEXT);
    for (let n; (n = w.nextNode());) { const i = n.data.indexOf(t); if (i < 0 || n.parentElement.closest('.pg-ovl')) continue; n.parentElement.scrollIntoView({ block: 'center' }); ed.focus({ preventScroll: true }); getSelection().collapse(n, i + (off ?? t.length)); return true; }
    return false;
  }, [t, off]);

  await step('Theo dõi thay đổi: mở rồi lưu giữ nguyên XML các đoạn có dấu sửa của Word; gõ vào giữa chữ người khác thêm không lồng w:ins, không đổi cấp danh sách', async () => {
    await open(src);
    const f1 = await W.saveDocx(page, join(out, 'kb-luu.docx')); const x1 = await xmlOf(f1);
    expect.ok(x1.includes(TRACKED), 'đoạn thêm có theo dõi giữ nguyên văn: ' + paraOf(x1, 'Đoạn do Word thêm'));
    expect.ok(await caret('Đoạn do', 4), 'thấy đoạn Word thêm');
    await page.keyboard.press('ControlOrMeta+Shift+e'); await page.keyboard.type('XY'); await W.settle(page);
    const f2 = await W.saveDocx(page, join(out, 'kb-sua.docx')); const q = paraOf(await xmlOf(f2), 'XY');
    expect.ok(!/<w:ins [^>]*>(?:(?!<\/w:ins>)[\s\S])*<w:ins /.test(q.replace(/<w:pPr>[\s\S]*?<\/w:pPr>/, '')), 'không lồng w:ins: ' + q);
    expect.equal((q.match(/w:author="Phòng A"/g) ?? []).length, 3, 'dấu đoạn + hai nửa chữ vẫn của Phòng A: ' + q);
    expect.ok(q.includes('<w:ilvl w:val="1"/>') && !q.includes('ListParagraph'), 'cấp danh sách và kiểu đoạn không đổi: ' + q);
    expect.ok(q.includes('w:firstLine="0"'), 'thụt dòng đầu riêng còn nguyên: ' + q);
  });

  await step('Mục lục bỏ chữ ẩn trong đề mục', async () => {
    await caret('Hình thức quản lý', 0); await page.keyboard.press('Home'); await tab('Tham chiếu'); await page.click(`${H} .ribbon .rb-btn:has(.rb-label:text-is("Mục lục")), ${H} .ribbon .rb-split:has(.rb-label:text-is("Mục lục")) .rb-main`).catch(() => 0);
    const it = page.locator('.pop-menu button:visible').first(); if (await it.count()) await it.click();
    await W.settle(page, 900);
    const rows = await page.locator(`${H} .toc .toc-row`).allTextContents();
    expect.ok(rows.length && rows.every((r) => !r.includes('X.1.')), 'dòng mục lục: ' + JSON.stringify(rows));
  });

  await step('Khổ giấy A5, trang ngang từ giữa tài liệu: Hoàn tác về đúng khổ cũ; chân trang của tệp giữ nguyên sau khi lưu', async () => {
    await open(src); const a = await geo();
    await caret('Phần sau 6:'); await tab('Bố cục'); await menu('Hướng', 'Trang ngang từ đây trở đi'); await W.settle(page, 900);
    await caret('Đoạn 3:'); await tab('Bố cục'); await menu('Khổ giấy', 'A5'); const b = await geo();
    expect.ok(new Set(b.trang).size === 2 && b.trang[0] !== a.trang[0], 'đã đổi khổ và hướng: ' + [...new Set(b.trang)]);
    const f = await W.saveDocx(page, join(out, 'kb-kho.docx'));
    await caret('Đoạn 3:'); await undoAll(4); same(a, await geo(), 'hoàn tác khổ giấy');
    await open(f); same(b, await geo(), 'lưu rồi mở lại khổ giấy');
  });

  await step('Bảng dài: chèn cột, gộp ô, xóa cột – không thêm dòng trống, lưu rồi mở lại như cũ', async () => {
    await open(src); const a = await geo();
    const td = (r, c) => page.locator(`${H} .body-ed table`).first().locator('tr:not(.pg-gap)').nth(r).locator('td').nth(c);
    const cm = async (r, c, item) => { await td(r, c).scrollIntoViewIfNeeded(); await td(r, c).click({ position: { x: 6, y: 6 } }); await td(r, c).click({ button: 'right', position: { x: 6, y: 6 } }); await page.locator(`.pop-menu button:has-text("${item}")`).first().click(); await W.settle(page, 700); };
    await cm(3, 1, 'Chèn cột bên phải'); expect.equal(await page.locator(`${H} .body-ed table`).first().locator('tr:not(.pg-gap)').nth(30).locator('td').count(), 5, 'mọi hàng có 5 cột');
    // trang 2 (lề đối xứng: chữ dời ngang): tay nắm kéo cột, thước, khung vùng soạn thảo phải theo chỗ đang hiện
    await td(5, 1).evaluate((x) => x.scrollIntoView({ block: 'center' })); await td(5, 1).click({ position: { x: 30, y: 8 } }); await W.settle(page, 300);
    const off = await page.evaluate(() => {
      const q = (s) => [...document.querySelectorAll('.doc-host:not([hidden]) ' + s)].map((e) => e.getBoundingClientRect()), t = document.querySelector('.doc-host:not([hidden]) .body-ed table');
      const row = [...t.rows].filter((r) => !r.classList.contains('pg-gap'))[5], x = [...row.cells].map((c) => c.getBoundingClientRect().left), sh = q('.body-sec .sheet')[1];
      const near = (l, w) => l.length && w.every((v) => l.some((u) => Math.abs(u.left + u.width / 2 - v) < 2.5));
      const bd = q('.bounds').filter((b) => b.top >= sh.top && b.top < sh.bottom), m = q('.ruler-margin')[0];
      return [near(q('.tt-colresize'), x) ? '' : 'tay nắm cột', bd.every((b) => Math.abs(b.left - x[0]) < 2.5) ? '' : 'khung soạn thảo ' + bd.map((b) => b.left) + ' / ' + x[0], Math.abs(m.right - x[0]) < 2.5 ? '' : `lề trên thước ${m.right} / ${x[0]}`].filter(Boolean);
    });
    expect.equal(off.join('; '), '', 'trang chẵn: ' + off.join('; '));
    const b1 = await td(5, 1).boundingBox(), b2 = await td(5, 2).boundingBox();
    await page.mouse.move(b1.x + 6, b1.y + 8); await page.mouse.down(); await page.mouse.move(b2.x + 6, b2.y + 8, { steps: 6 }); await page.mouse.move(b2.x + b2.width - 6, b2.y + 9, { steps: 6 }); await page.mouse.up(); await W.settle(page, 200);
    await td(5, 1).click({ button: 'right', position: { x: 6, y: 6 } }); await page.locator('.pop-menu button:has-text("Gộp ô")').first().click(); await W.settle(page, 700);
    expect.equal(await td(5, 1).locator('p').count(), 1, 'ô gộp với ô trống không thêm đoạn trống');
    await cm(2, 3, 'Xóa cột'); const b = await geo(); const f = await W.saveDocx(page, join(out, 'kb-bang.docx'));
    await undoAll(5); same(a, await geo(), 'hoàn tác bảng');
    await open(f); same(b, await geo(), 'lưu rồi mở lại bảng');
  });

  await step('Ảnh: kéo ảnh cùng dòng sang đoạn khác, bao quanh hình vuông rồi kéo, menu chuột phải; Hoàn tác và lưu – mở lại như cũ', async () => {
    await open(src); const a = await geo();
    const png = await page.evaluate(() => { const c = document.createElement('canvas'); c.width = 240; c.height = 120; const g = c.getContext('2d'); g.fillStyle = '#c33'; g.fillRect(0, 0, 240, 120); return c.toDataURL('image/png').split(',')[1]; });
    await caret('Đoạn 2:'); await page.locator('input[type=file][accept="image/*"]').first().setInputFiles({ name: 'anh.png', mimeType: 'image/png', buffer: Buffer.from(png, 'base64') }); await W.settle(page, 900);
    const img = page.locator(`${H} .body-ed img`).first();
    const pick = async () => { await img.evaluate((x) => x.scrollIntoView({ block: 'center' })); await W.settle(page, 200); const q = await img.boundingBox(); await page.mouse.click(q.x + q.width / 2, q.y + q.height / 2); await W.settle(page, 250); return img.boundingBox(); };
    const host = () => img.evaluate((x) => x.closest('p').textContent.trim().slice(0, 8));
    const drag = async (dx, dy) => { const q = await pick(), x = q.x + q.width / 2, y = q.y + q.height / 2; await page.mouse.move(x, y); await page.mouse.down(); await page.mouse.move(x + dx / 2, y + dy / 2, { steps: 4 }); await page.mouse.move(x + dx, y + dy, { steps: 4 }); await page.mouse.up(); await W.settle(page, 800); };
    const h0 = await host(); await drag(40, 260); expect.ok((await host()) !== h0, `ảnh cùng dòng chuyển đoạn (${h0} → ${await host()})`);
    await pick(); await tab('Bố cục'); await menu('Chữ bao quanh ảnh', 'hình vuông'); await W.settle(page, 700);
    const p0 = await img.boundingBox(); await drag(280, 60); const p1 = await img.boundingBox(); expect.ok(Math.abs(p1.x - p0.x) > 40, `ảnh bao quanh kéo ngang được (${p0.x} → ${p1.x})`);
    const q = await pick(); await page.mouse.click(q.x + q.width / 2, q.y + q.height / 2, { button: 'right' }); expect.ok(await page.locator('.pop-menu').first().isVisible(), 'chuột phải trên ảnh đang chọn hiện menu'); await page.keyboard.press('Escape');
    const b = await geo(); const f = await W.saveDocx(page, join(out, 'kb-anh.docx'));
    await caret('Đoạn 1:'); await undoAll(6); same(a, await geo(), 'hoàn tác ảnh');
    await open(f); same(b, await geo(), 'lưu rồi mở lại ảnh');
  });
  expect.equal(errs.length, 0, 'không có lỗi JS: ' + errs.join(' | '));
};
