import { useEffect, useState } from 'react';

/* Kiểm tra chính tả khi gõ (gạch đỏ lượn sóng của WebView). Mặc định TẮT: bộ kiểm tra của hệ điều hành thường
   coi tiếng Việt là lỗi. Kiểm tra tiếng Việt chủ động vẫn dùng được bằng F7. Thuộc tính spellcheck đặt trên <body>
   để mọi vùng soạn thảo, ô nhập của cả ba ứng dụng thừa hưởng. */
const KEY = 'poffice.spellAsType';
const subs = new Set<(v: boolean) => void>();

export function spellAsType(): boolean {
  try { return localStorage.getItem(KEY) === '1'; } catch { return false; }
}
export function applySpellPref(v = spellAsType()) {
  document.body?.setAttribute('spellcheck', v ? 'true' : 'false');
}
export function setSpellAsType(v: boolean) {
  try { localStorage.setItem(KEY, v ? '1' : '0'); } catch { /* bỏ qua */ }
  applySpellPref(v);
  subs.forEach((f) => f(v));
}
export function useSpellAsType(): [boolean, (v: boolean) => void] {
  const [v, setV] = useState(spellAsType);
  useEffect(() => {
    subs.add(setV);
    const st = (e: StorageEvent) => { if (e.key === KEY) { const n = e.newValue === '1'; applySpellPref(n); setV(n); } };
    window.addEventListener('storage', st);
    return () => { subs.delete(setV); window.removeEventListener('storage', st); };
  }, []);
  return [v, setSpellAsType];
}
