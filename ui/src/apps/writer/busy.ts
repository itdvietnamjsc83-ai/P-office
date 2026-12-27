/* Thông báo "Đang dàn lại trang…" cho lệnh đổi cả tài liệu dài (W126): chia lại hàng trăm trang mất vài giây, trong lúc đó cửa sổ không nhận
   thao tác, không báo gì thì tưởng phần mềm bị treo. Thông báo phải hiện ra màn hình TRƯỚC khi bắt đầu tính. */

let open = 0;

/** hiện thông báo trong khung chứa host, chờ trình duyệt vẽ xong rồi mới chạy job; job xong và trang mới đã vẽ thì gỡ thông báo */
export function busyThen(host: HTMLElement | null, job: () => void) {
  const box = host?.closest<HTMLElement>('.work-center') ?? host?.parentElement ?? document.body;
  let el = box.querySelector<HTMLElement>(':scope > .work-busy');
  if (!el) {
    el = document.createElement('div'); el.className = 'work-busy'; el.setAttribute('role', 'status');
    const s = document.createElement('span'); s.className = 'spin'; s.setAttribute('aria-hidden', 'true');
    el.append(s, 'Đang dàn lại trang, vui lòng chờ…'); box.append(el);
  }
  open++;
  const done = () => { if (--open <= 0) { open = 0; document.querySelectorAll('.work-busy').forEach((x) => x.remove()); } };
  // khung hình kế tiếp vẽ thông báo; setTimeout sau khung đó là lúc thông báo đã lên màn hình
  requestAnimationFrame(() => setTimeout(() => {
    try { job(); } finally { requestAnimationFrame(() => setTimeout(done, 0)); }
  }, 0));
}
