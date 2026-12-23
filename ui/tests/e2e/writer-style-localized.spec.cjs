/* Góp ý 20/12/2026: tệp lưu từ Word TIẾNG VIỆT (Tap1 v44) hiện khác Word nhiều (cỡ chữ 10 thay 13, mất khoảng cách đoạn, 142/137 trang).
   Nguyên nhân: Word bản địa hóa đặt mã kiểu dựng sẵn khác ("Binhthng" = Normal, "u1" = heading 1, "Mucluc1" = toc 1…), tên gốc
   (w:name) vẫn tiếng Anh – Word nhận kiểu dựng sẵn theo TÊN. Kiểm: cùng một tệp thử tổng hợp (make_word_cases.py, 14 trường hợp)
   ở hai bản mã kiểu tiếng Anh và tiếng Việt phải hiện giống hệt từng dòng; lưu lại bản tiếng Việt giữ mã kiểu của tệp, không thêm
   kiểu trùng tên. */
const { join } = require('node:path');
const { execFileSync } = require('node:child_process');
const { readFileSync } = require('node:fs');
const JSZip = require('jszip');
const W = require('./lib/wedit.cjs');
module.exports = async ({ page, baseURL, expect, step, out, fixtures }) => {
  const en = join(out, 'cases-en.docx'), vi = join(out, 'cases-vi.docx');
  execFileSync('python3', ['-I', join(fixtures, 'make_word_cases.py'), en]);
  execFileSync('python3', ['-I', join(fixtures, 'localize_style_ids.py'), en, vi, 'vi']);
  const geo = () => page.evaluate(() => {
    const ed = document.querySelector('.doc-host:not([hidden]) .body-ed');
    const top = ed.getBoundingClientRect().top;
    return [...ed.querySelectorAll('p, h1, h2, h3, li')].filter((p) => !p.closest('.pg-ovl')).map((p) => {
      const r = p.getBoundingClientRect(), cs = getComputedStyle(p);
      return [p.textContent.slice(0, 24), Math.round(r.top - top), Math.round(r.height), cs.fontSize, cs.marginTop, cs.marginBottom, cs.fontWeight, Math.round(parseFloat(cs.textIndent) * 10) / 10];
    });
  });
  step('Mở bản mã kiểu tiếng Anh và bản mã kiểu tiếng Việt: từng đoạn cùng vị trí, cỡ chữ, khoảng cách');
  await W.openDocx(page, baseURL, en, /TH1\./); await W.settle(page);
  const a = await geo();
  await W.openDocx(page, baseURL, vi, /TH1\./); await W.settle(page);
  const b = await geo();
  expect.equal(b.length, a.length, 'cùng số đoạn');
  const diff = a.map((x, i) => [x, b[i]]).filter(([x, y]) => JSON.stringify(x) !== JSON.stringify(y));
  expect.equal(diff.length, 0, `đoạn khác nhau: ${JSON.stringify(diff.slice(0, 3))}`);
  const n1 = a.find((x) => /^Đề án chuyển đổi/.test(x[0]));
  expect.ok(Math.abs(parseFloat(n1[3]) - (13 * 96) / 72) < 0.1, `đoạn Normal cỡ 13 pt (${n1[3]})`);
  expect.ok(Math.abs(parseFloat(n1[4]) - 8) < 0.1, `đoạn Normal cách trước 6 pt (${n1[4]})`);

  step('Đo theo PDF Word của tệp thử: Title viền dưới 1 pt cách chữ 4 pt; đề mục phông chủ đề Calibri cao 1,22 × cỡ chữ × 1,1');
  const g = await page.evaluate(() => {
    const ed = document.querySelector('.doc-host:not([hidden]) .body-ed');
    const t = [...ed.querySelectorAll('h1')].find((e) => /^TỆP THỬ/.test(e.textContent));
    const h2 = [...ed.querySelectorAll('h2')].find((e) => /^TH1\./.test(e.textContent));
    const ct = getComputedStyle(t), c2 = getComputedStyle(h2);
    return { pb: parseFloat(ct.paddingBottom), bw: parseFloat(ct.borderBottomWidth), lh: parseFloat(c2.lineHeight), fs: parseFloat(c2.fontSize) };
  });
  expect.ok(Math.abs(g.pb - (4 * 96) / 72) < 0.1, `Title cách viền 4 pt (${g.pb})`);
  expect.ok(g.bw >= 1 && g.bw <= 96 / 72 + 0.01, `Title viền 1 pt – trình duyệt làm tròn xuống điểm ảnh (${g.bw})`);
  expect.ok(Math.abs(g.lh - 1.22 * 1.1 * g.fs) < 0.3, `đề mục Calibri cao 1,22 × 1,1 × cỡ chữ (${g.lh} / ${g.fs})`);

  step('Vị trí chữ trong dòng như Word: giãn 1,5/gấp đôi – phần giãn dưới chữ (chữ dời lên), chính xác – chân chữ ở 80 % dòng (dời xuống)');
  const sh = await page.evaluate(() => {
    const ed = document.querySelector('.doc-host:not([hidden]) .body-ed');
    const t = (re) => parseFloat(getComputedStyle([...ed.querySelectorAll('p')].find((e) => re.test(e.textContent))).top);
    return { one: t(/^Giãn đơn/), half: t(/^Giãn 1,5/), dbl: t(/^Giãn gấp đôi/), ex: t(/^Giãn chính xác/), al: t(/^Giãn tối thiểu/) };
  });
  expect.ok(Math.abs(sh.one) < 1, `giãn đơn gần như không dời (${sh.one})`);
  expect.ok(sh.half < -4 && sh.half > -6, `giãn 1,5 dời lên ~5 px (${sh.half})`);
  expect.ok(sh.dbl < -9 && sh.dbl > -11, `gấp đôi dời lên ~10 px (${sh.dbl})`);
  expect.ok(sh.ex > 1 && sh.ex < 3.5, `chính xác 20 pt dời xuống ~2 px (${sh.ex})`);
  expect.ok(sh.al > 4 && sh.al < 8, `tối thiểu 24 pt dời xuống ~6 px (${sh.al})`);

  step('Lưu bản tiếng Việt: giữ mã kiểu của tệp (Binhthng, u1…), không thêm kiểu Normal/Heading trùng tên');
  const f = await W.saveDocx(page, join(out, 'cases-vi-saved.docx'));
  const z = await JSZip.loadAsync(readFileSync(f));
  const st = await z.file('word/styles.xml').async('string'), doc = await z.file('word/document.xml').async('string');
  const names = [...st.matchAll(/<w:style\b[^>]*>[\s\S]*?<w:name w:val="([^"]+)"/g)].map((m) => m[1].toLowerCase());
  const dup = names.filter((n, i) => names.indexOf(n) !== i);
  expect.equal(dup.length, 0, `kiểu trùng tên: ${dup.join(', ')}`);
  expect.ok(!/w:styleId="Heading2"|w:styleId="Normal"/.test(st), 'không có mã kiểu tiếng Anh thêm vào');
  expect.ok(/<w:pStyle w:val="u2"\/>/.test(doc), 'đoạn đề mục 2 ghi mã u2 của tệp');
  expect.ok(!/<w:pStyle w:val="Heading\d"\/>/.test(doc), 'không ghi mã HeadingN');

  step('Mở lại tệp đã lưu: hiện như trước khi lưu');
  await W.openDocx(page, baseURL, f, /TH1\./);
  const c = await geo();
  const d2 = b.map((x, i) => [x, c[i]]).filter(([x, y]) => JSON.stringify(x) !== JSON.stringify(y));
  expect.equal(d2.length, 0, `khác sau khi lưu: ${JSON.stringify(d2.slice(0, 3))}`);
};
