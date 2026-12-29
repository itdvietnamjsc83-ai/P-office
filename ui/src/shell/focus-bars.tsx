import { useEffect, useState, type RefObject } from 'react';
import { PanelBottom, PanelTop } from 'lucide-react';
import { androidBridge } from './desktop';

/* Chế độ tập trung trên máy cảm ứng (yêu cầu 29/12/2026): hàng thẻ tệp và thanh trạng thái thu thành hai nút nhỏ ở mép phải. Chạm nút thì
   thanh hiện ra, nằm đè lên trang nên chữ không bị đẩy; chạm vào nội dung thì thu lại. Vùng giờ, pin của Android trong suốt, văn bản cuộn qua
   phía sau (MainActivity.immersive báo lại phần bị che bằng biến --in-top, --in-bottom).
   Hàng thẻ tệp nằm ngoài Shell (DocTabs) nên trạng thái đặt trên thẻ html: data-zen, data-zen-top, data-zen-bot (styles.css). */
export function FocusBars({ app, light }: { app: RefObject<HTMLElement>; light: boolean }) {
  const [top, setTop] = useState(false);
  const [bot, setBot] = useState(false);
  useEffect(() => {
    const d = document.documentElement.dataset; d.zen = '1';
    return () => { delete d.zen; };
  }, []);
  useEffect(() => {
    try { androidBridge()?.immersive?.(true, light); } catch { /* vỏ cũ */ }
    return () => { try { androidBridge()?.immersive?.(false, light); } catch { /* vỏ cũ */ } };
  }, [light]);
  useEffect(() => {
    const d = document.documentElement.dataset;
    if (top) d.zenTop = '1'; if (bot) d.zenBot = '1';
    return () => { delete d.zenTop; delete d.zenBot; };
  }, [top, bot]);
  useEffect(() => {
    const root = app.current; if (!root || !(top || bot)) return;
    const tap = (e: Event) => {
      const t = e.target as Element;
      if (t.closest('.work-center') && !t.closest('.zen-b, .read-bar')) { setTop(false); setBot(false); }
    };
    root.addEventListener('click', tap, true);
    return () => root.removeEventListener('click', tap, true);
  }, [app, top, bot]);
  const keep = (e: { preventDefault: () => void }) => e.preventDefault(); // không lấy con trỏ khỏi trang
  return (
    <>
      {!top && <button className="zen-b top" title="Hiện hàng thẻ tệp" aria-label="Hiện hàng thẻ tệp" onMouseDown={keep} onClick={() => setTop(true)}><PanelTop size={20} /></button>}
      {!bot && <button className="zen-b bot" title="Hiện thanh trạng thái" aria-label="Hiện thanh trạng thái" onMouseDown={keep} onClick={() => setBot(true)}><PanelBottom size={20} /></button>}
    </>
  );
}
