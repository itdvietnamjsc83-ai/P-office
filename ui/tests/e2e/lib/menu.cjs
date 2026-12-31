/* Chọn một lệnh trong menu chuột phải: lệnh nằm trong mục con (Chèn hàng, cột; Xóa trong bảng; Chọn trong bảng; Độ rộng cột) thì mở mục con trước. */
const SUB = [[/Chèn (cột|hàng) /, /^Chèn hàng, cột/], [/Xóa \(?(hàng|cột|bảng|các|nội dung ô)/, /^Xóa trong bảng/], [/Chọn (hàng|cột|bảng)/, /^Chọn trong bảng/], [/Phân phối đều|Tự vừa nội dung/, /^Độ rộng cột/]];
module.exports.pick = async (page, name, touch) => {
  const s = typeof name === 'string' ? name : name.source, act = (l) => (touch ? l.tap() : l.click()), at = (t) => page.locator('.pop-menu [role="menuitem"]:visible, .pop-menu button:visible').filter({ hasText: t }).first();
  await page.waitForSelector('.pop-menu');
  const g = SUB.find(([re]) => re.test(s)); if (g) { await act(at(g[1])); await page.waitForTimeout(180); }
  await act(at(name));
};
