/* Bộ display-stability chạy ở chế độ trình duyệt KHÔNG có column-wrap (như WebKit – Mac/iPhone): thu nhỏ thì lưới nhiều trang
   là lưới bản sao (.mp-mirror). Chạy được trên Chromium để bắt lỗi của bản Mac ngay trên máy làm việc. */
const run = require('./display-stability.spec.cjs');
module.exports = async (ctx) => {
  await ctx.page.addInitScript(() => {
    const o = CSS.supports.bind(CSS);
    CSS.supports = (a, c) => (/column-wrap|column-height/.test(String(a)) ? false : c === undefined ? o(a) : o(a, c));
  });
  await run(ctx);
};
