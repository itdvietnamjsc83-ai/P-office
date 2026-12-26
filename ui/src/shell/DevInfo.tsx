import { useEffect, useState } from 'react';
import { Globe, Mail, MessageCircle } from 'lucide-react';
import logo from '../assets/itd-logo.png';
import { openExternalUrl } from './desktop';
import { Dialog } from './ui';

/** Nhà phát triển: sửa ở đây là đổi ở mọi chỗ hiện (Trang chủ, hộp Giới thiệu), mọi phiên bản */
export const DEV = { name: 'Công ty cổ phần Công nghệ ITD Việt Nam', short: 'ITD Việt Nam', zalo: '0988095867', email: 'vanthu.itdvn@gmail.com', web: 'itdvietnam.com.vn' };

export function DevInfo() {
  const link = (I: typeof Globe, text: string, url: string, tip: string) => (
    <button className="dev-link" title={tip} onClick={() => openExternalUrl(url)}><I size={14} strokeWidth={1.6} /> {text}</button>
  );
  return (
    <section className="dev-info" aria-label="Nhà phát triển">
      <span className="dev-logo"><img src={logo} alt="ITD Vietnam" draggable={false} /></span>
      <div className="dev-text">
        <span className="dev-head">Nhà phát triển</span>
        <b>{DEV.name.replace(DEV.short, '')}<span className="nowrap">{DEV.short}</span></b>
        <div className="dev-links">
          {link(MessageCircle, `Zalo ${DEV.zalo}`, `https://zalo.me/${DEV.zalo}`, 'Nhắn Zalo cho nhà phát triển')}
          {link(Mail, DEV.email, `mailto:${DEV.email}`, 'Gửi thư cho nhà phát triển')}
          {link(Globe, DEV.web, `https://${DEV.web}`, 'Mở trang web của nhà phát triển')}
        </div>
        <span>Phiên bản {__APP_VERSION__}</span>
      </div>
    </section>
  );
}

/** Mở hộp Giới thiệu P.Office (nút Trợ giúp, menu của hệ điều hành, trang Tệp) */
export const showAbout = () => { window.dispatchEvent(new Event('po-about')); };
export function AboutHost() {
  const [on, setOn] = useState(false);
  useEffect(() => { const f = () => setOn(true); window.addEventListener('po-about', f); return () => window.removeEventListener('po-about', f); }, []);
  if (!on) return null;
  const close = () => setOn(false);
  return (
    <Dialog title="Giới thiệu P.Office" width={460} onClose={close} footer={<button className="btn primary" onClick={close}>Đóng</button>}>
      <div><b>P.Office</b> – bộ phần mềm văn phòng gồm Writer, Sheet, Slide.<br />Bản chạy thử, chưa cấp phép bản quyền.</div>
      <DevInfo />
    </Dialog>
  );
}
