/* Góp ý 10:23 18/12/2026: hộp Thuộc tính bảng phải đủ như Word – thẻ Bảng (độ rộng ưu tiên, căn trái/giữa/phải, thụt trái,
   chữ bao quanh, Viền và tô bóng…, Tùy chọn…), Hàng (chiều cao Ít nhất/Chính xác, ngắt qua trang, lặp tiêu đề, Hàng trước/sau),
   Cột (độ rộng, Cột trước/sau), Ô (độ rộng, căn dọc, Tùy chọn… lề ô, ngắt dòng), Văn bản thay thế. Mở từ Bố cục bảng › Thuộc tính
   và menu chuột phải. 10:29: chọn CẢ bảng (nút góc trên trái) rồi bấm Căn giữa/trái/phải → căn cả bảng trên trang, chữ trong ô giữ nguyên.
   Lưu DOCX ghi đúng w:tblPr/w:trPr/w:tcPr, mở lại đọc đúng. */
const { execFileSync } = require('node:child_process');
const { join } = require('node:path');
const W = require('./lib/wedit.cjs');

module.exports = async ({ page, baseURL, expect, step, out }) => {
  const f = W.makeAdminDoc(out, 'tprops.docx', 6);
  await W.openDocx(page, baseURL, f);
  const H = '.doc-host:not([hidden])';
  const D = '.dlg[aria-label="Thuộc tính bảng"]';
  const CM = 96 / 2.54;
  const near = (a, b, t = 2) => Math.abs(a - b) <= t;
  const tbl = () => page.evaluate(() => {
    const t = [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed table')].find((x) => /^A/.test(x.rows[0].cells[0].textContent.trim()));
    const z = t.getBoundingClientRect().width / t.offsetWidth;
    const c = t.rows[0].cells[0], cs = getComputedStyle(c), p = c.querySelector('p') ?? c;
    return { ml: t.style.marginLeft, mr: t.style.marginRight, w: t.offsetWidth, h0: t.rows[0].offsetHeight, hrule: t.rows[0].dataset.hrule ?? '', nosplit: t.rows[0].dataset.nosplit ?? '',
      c0: c.offsetWidth, va: cs.verticalAlign, pl: parseFloat(cs.paddingLeft), ws: cs.whiteSpace, ta: getComputedStyle(p).textAlign, alt: t.dataset.altTitle ?? '', sp: t.style.borderSpacing + ' ' + getComputedStyle(t).borderCollapse,
      bTop: cs.borderTopStyle + ' ' + cs.borderTopColor + ' ' + cs.borderTopWidth, inner: getComputedStyle(t.rows[1].cells[1]).borderTopStyle, z };
  });
  const openFromRibbon = async (tab) => {
    await page.click(`${H} nav.tabs button.tab:text-is("Bố cục bảng")`);
    await page.click(`${H} .ribbon .rb-btn:has(.rb-label:text-is("Thuộc tính"))`);
    await page.waitForSelector(D);
    if (tab) await page.click(`${D} [role=tab]:text-is("${tab}")`);
  };
  const ok = async () => { await page.click(`${D} .dlg-foot button:text-is("OK")`); await W.settle(page); };
  const chk = (label) => page.locator(`${D} label.chk:has-text("${label}") input`);

  step('Chèn bảng 3 × 3, gõ chữ ô đầu; menu chuột phải có "Thuộc tính bảng…" mở hộp 5 thẻ như Word');
  await W.caretAt(page, /^Nhiệm vụ 2:/, 'end');
  await page.keyboard.press('Enter');
  await page.click(`${H} nav.tabs button.tab:text-is("Chèn")`);
  await page.click(`${H} .ribbon .rb-split:has(.rb-label:text-is("Bảng")) .rb-caret`);
  await page.click('.pop-menu button:has-text("Bảng 3 cột × 3 hàng")');
  await W.settle(page);
  const firstTd = await page.evaluateHandle(() => [...document.querySelectorAll('.doc-host:not([hidden]) .body-ed table')].filter((x) => !x.textContent.trim()).pop().rows[0].cells[0]);
  await firstTd.asElement().click();
  await page.keyboard.type('Aa');
  await page.click(`${H} .body-ed td:has-text("Aa")`, { button: 'right' });
  await page.click('.pop-menu button:has-text("Thuộc tính bảng…")');
  await page.waitForSelector(D);
  expect.deepEqual(await page.$$eval(`${D} [role=tab]`, (b) => b.map((x) => x.textContent)), ['Bảng', 'Hàng', 'Cột', 'Ô', 'Văn bản thay thế']);

  step('Thẻ Bảng: độ rộng ưu tiên 12 cm, căn Giữa → bảng rộng 12 cm, nằm giữa trang');
  await chk('Độ rộng ưu tiên').check();
  await page.fill(`${D} input[aria-label="Độ rộng bảng"]`, '12');
  await page.click(`${D} .tp-pick button:has-text("Giữa")`);
  await ok();
  let r = await tbl();
  expect.ok(r.ml === 'auto' && r.mr === 'auto', `căn giữa: ${r.ml} / ${r.mr}`);
  expect.ok(near(r.w, 12 * CM, 3), `rộng ${r.w}px ≈ ${(12 * CM).toFixed(0)}px`);

  step('Thẻ Hàng: chiều cao 1,5 cm Chính xác, không cho ngắt qua trang; Hàng sau chuyển sang "Hàng 2:"');
  await page.click(`${H} .body-ed td:has-text("Aa")`);
  await openFromRibbon('Hàng');
  expect.equal((await page.textContent(`${D} .tp-cap`)).trim(), 'Hàng 1:');
  await chk('Chiều cao:').check();
  await page.fill(`${D} input[aria-label="Chiều cao hàng"]`, '1.5');
  await page.selectOption(`${D} label.tp-unit:has-text("Chiều cao hàng là") select`, 'exact');
  await chk('Cho phép hàng ngắt qua trang').uncheck();
  await page.click(`${D} button:has-text("Hàng sau")`);
  expect.equal((await page.textContent(`${D} .tp-cap`)).trim(), 'Hàng 2:');
  expect.ok(await chk('Cho phép hàng ngắt qua trang').isChecked(), 'hàng 2 vẫn cho ngắt');

  step('Thẻ Cột: cột 1 rộng 5 cm; thẻ Ô: căn dọc Giữa, Tùy chọn… lề trái 0,5 cm riêng, không ngắt dòng');
  await page.click(`${D} [role=tab]:text-is("Cột")`);
  expect.equal((await page.textContent(`${D} .tp-cap`)).trim(), 'Cột 1:');
  await chk('Độ rộng ưu tiên').check();
  await page.fill(`${D} input[aria-label="Độ rộng cột"]`, '5');
  await page.click(`${D} [role=tab]:text-is("Ô")`);
  await page.click(`${D} .tp-pick button:has-text("Giữa")`);
  await page.click(`${D} button:text-is("Tùy chọn…")`);
  const O = '.dlg[aria-label="Tùy chọn ô"]';
  await page.locator(`${O} label.chk:has-text("Giống cả bảng") input`).uncheck();
  await page.fill(`${O} .tp-num:has-text("Trái") input`, '0.5');
  await page.locator(`${O} label.chk:has-text("Ngắt dòng chữ trong ô") input`).uncheck();
  await page.click(`${O} .dlg-foot button:text-is("OK")`);

  step('Thẻ Văn bản thay thế + Bảng › Tùy chọn… khoảng cách giữa các ô 0,1 cm → OK áp tất cả một lần');
  await page.click(`${D} [role=tab]:text-is("Văn bản thay thế")`);
  await page.fill(`${D} label.field:has-text("Tiêu đề") input`, 'Bảng thử');
  await page.fill(`${D} label.field:has-text("Mô tả") textarea`, 'Mô tả bảng thử');
  await page.click(`${D} [role=tab]:text-is("Bảng")`);
  await page.click(`${D} button:text-is("Tùy chọn…")`);
  const TO = '.dlg[aria-label="Tùy chọn bảng"]';
  await page.locator(`${TO} label.chk:has-text("Cho phép khoảng cách") input`).check();
  await page.fill(`${TO} input[aria-label="Khoảng cách giữa các ô"]`, '0.1');
  await page.click(`${TO} .dlg-foot button:text-is("OK")`);
  await ok();
  r = await tbl();
  expect.ok(near(r.h0, 1.5 * CM, 2) && r.hrule === 'exact' && r.nosplit === '1', `hàng 1: ${r.h0}px ${r.hrule} ${r.nosplit}`);
  expect.ok(near(r.c0, 5 * CM, 3), `cột 1: ${r.c0}px`);
  expect.ok(r.va === 'middle' && near(r.pl, 0.5 * CM, 1) && r.ws === 'nowrap', `ô: ${r.va} ${r.pl} ${r.ws}`);
  expect.equal(r.alt, 'Bảng thử');
  expect.ok(/^2\.8\d*pt separate/.test(r.sp), 'khoảng cách ô ' + r.sp);

  step('Ctrl+Z hoàn tác cả lần OK trong một bước');
  await page.keyboard.press('ControlOrMeta+z'); await W.settle(page);
  expect.equal((await tbl()).hrule, '', 'hoàn tác bỏ chiều cao chính xác');
  await page.keyboard.press('ControlOrMeta+y'); await W.settle(page);
  expect.equal((await tbl()).hrule, 'exact', 'làm lại');

  step('Thiết kế bảng › Viền và tô bóng: Khung ngoài 1,5 pt đỏ cho cả bảng → viền ngoài đỏ, trong không viền');
  await page.click(`${H} .body-ed td:has-text("Aa")`);
  await page.click(`${H} nav.tabs button.tab:text-is("Thiết kế bảng")`);
  await page.click(`${H} .ribbon .rb-btn:has(.rb-label:text-is("Viền và tô bóng"))`);
  const B = '.dlg[aria-label="Viền và tô bóng"]';
  await page.click(`${B} button[role=radio]:has-text("Khung ngoài")`);
  await page.selectOption(`${B} label.field:has-text("Độ dày") select`, '1.5');
  await page.fill(`${B} label.field:has-text("Màu nét") input`, '#ff0000');
  await page.selectOption(`${B} label.field:has-text("Áp dụng cho") select`, 'table');
  await page.click(`${B} .dlg-foot button:text-is("OK")`); await W.settle(page);
  r = await tbl();
  expect.ok(/^solid rgb\(255, 0, 0\) 2px/.test(r.bTop) && r.inner === 'none', `viền: ${r.bTop} / trong ${r.inner}`);

  step('Chọn cả bảng (nút góc trên trái) → Căn phải ở Trang đầu căn CẢ BẢNG sang phải, chữ trong ô giữ nguyên');
  const ta0 = r.ta;
  await page.click(`${H} .body-ed td:has-text("Aa")`, { button: 'right' });
  await page.click('.pop-menu button:has-text("Chọn bảng")');
  await page.click(`${H} nav.tabs button.tab:text-is("Trang đầu")`);
  await page.click(`${H} .ribbon button[title^="Căn phải"]`); await W.settle(page);
  r = await tbl();
  expect.ok(r.ml === 'auto' && r.mr === '' && r.ta === ta0, `bảng phải: ${r.ml}/${r.mr}, chữ ô ${r.ta}`);
  expect.ok(await page.$eval(`${H} .ribbon button[title^="Căn phải"]`, (b) => b.classList.contains('active')), 'nút Căn phải sáng theo bảng');
  step('Bôi đen chữ trong ô rồi Căn giữa → chỉ căn chữ, bảng giữ bên phải');
  await page.click(`${H} .body-ed td:has-text("Aa")`, { clickCount: 2 });
  await page.click(`${H} .ribbon button[title^="Căn giữa"]`); await W.settle(page);
  r = await tbl();
  expect.ok(r.ta === 'center' && r.ml === 'auto' && r.mr === '', `chữ ${r.ta}, bảng ${r.ml}/${r.mr}`);

  step('Lưu DOCX → w:jc right, trHeight exact + cantSplit, tcMar/noWrap/vAlign, tblCellSpacing, tblCaption/tblDescription');
  const saved = await W.saveDocx(page, join(out, 'tprops-saved.docx'));
  const py = `
import sys, zipfile, re
x = zipfile.ZipFile(sys.argv[1]).read('word/document.xml').decode()
t = [m for m in re.findall(r'<w:tbl>.*?</w:tbl>', x, re.S) if 'Bảng thử' in m][0]
chk = lambda p: bool(re.search(p, t))
print({k: chk(p) for k, p in {
 'jc': r'<w:jc w:val="right"/>', 'exact': r'<w:trHeight w:val="8\\d\\d" w:hRule="exact"/>', 'cant': r'<w:cantSplit/>',
 'mar': r'<w:tcMar><w:top w:w="\\d+" w:type="dxa"/><w:left w:w="28[34]"', 'nowrap': r'<w:noWrap/>', 'va': r'<w:vAlign w:val="center"/>',
 'sp': r'<w:tblCellSpacing w:w="2[89]" w:type="dxa"/>', 'cap': r'<w:tblCaption w:val="Bảng thử"/>', 'desc': r'<w:tblDescription w:val="Mô tả bảng thử"/>',
 'red': r'w:sz="12" w:space="0" w:color="FF0000"'}.items()})`;
  const res = execFileSync('python3', ['-I', '-c', py, saved]).toString().trim();
  expect.ok(!/False/.test(res), res);

  step('Mở lại tệp đã lưu → Thuộc tính bảng đọc lại đúng: căn Phải, hàng 1 Chính xác 1,5 cm, tiêu đề thay thế');
  await W.openDocx(page, baseURL, saved);
  await page.click(`${H} .body-ed td:has-text("Aa")`);
  await openFromRibbon();
  expect.ok(await page.$eval(`${D} .tp-pick button:has-text("Phải")`, (b) => b.classList.contains('on')), 'căn Phải');
  await page.click(`${D} [role=tab]:text-is("Hàng")`);
  expect.equal(await page.$eval(`${D} label.tp-unit:has-text("Chiều cao hàng là") select`, (s) => s.value), 'exact');
  expect.ok(near(+(await page.inputValue(`${D} input[aria-label="Chiều cao hàng"]`)), 1.5, 0.03), 'chiều cao 1,5 cm');
  await page.click(`${D} [role=tab]:text-is("Văn bản thay thế")`);
  expect.equal(await page.inputValue(`${D} label.field:has-text("Tiêu đề") input`), 'Bảng thử');
};
