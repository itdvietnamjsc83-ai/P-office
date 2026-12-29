import { lang } from '../i18n/core';
import { useEffect, useState } from 'react';
import { Globe, Info, Mail, MessageCircle } from 'lucide-react';
import logo from '../assets/itd-logo.png';
import { isMobileApp, openExternalUrl } from './desktop';
import { showGuide } from './Guide';
import { useLicense } from './license';
import { LicenseLine } from './LicenseUi';
import { Dialog } from './ui';

/** Nhà phát triển: sửa ở đây là đổi ở mọi chỗ hiện (thanh dưới Trang chủ, bảng Thông tin phần mềm), mọi phiên bản */
export const DEV = { name: 'Công ty cổ phần Công nghệ ITD Việt Nam', short: 'ITD Việt Nam', zalo: '0988095867', email: 'vanthu.itdvn@gmail.com', web: 'itdvietnam.com.vn' };
/** Lưu ý của bản thử nghiệm (người dùng yêu cầu 27/12/2026) – bỏ khi chốt bản chính thức */
export const TRIAL_NOTE = 'Bản thử nghiệm chỉ phát hành nội bộ, chịu trách nhiệm khi phát tán rộng rãi';

/** bar: thanh dưới cùng của Trang chủ (luôn thấy khi cuộn), kèm nút Thông tin phần mềm; side: trong cột trái của trang Tệp */
export function DevInfo({ bar, side }: { bar?: boolean; side?: boolean }) {
  const link = (I: typeof Globe, text: string, short: string, url: string, tip: string) => (
    <button className="dev-link" title={tip} aria-label={text} onClick={() => openExternalUrl(url)}><I size={14} strokeWidth={1.6} /> <span className="dev-full">{text}</span><span className="dev-short">{short}</span></button>
  );
  return (
    <section className={'dev-info' + (bar ? ' bar' : side ? ' side' : '')} aria-label="Nhà phát triển">
      <span className="dev-logo"><img src={logo} alt="ITD Vietnam" draggable={false} /></span>
      <div className="dev-text">
        <span className="dev-head">Nhà phát triển</span>
        <b>{lang() === 'en' ? <><span className="nowrap">ITD Vietnam</span> Technology Joint Stock Company</> : <>{DEV.name.replace(DEV.short, '')}<span className="nowrap">{DEV.short}</span></>}</b>
        <div className="dev-links">
          {link(MessageCircle, `Zalo ${DEV.zalo}`, 'Zalo', `https://zalo.me/${DEV.zalo}`, 'Nhắn Zalo cho nhà phát triển')}
          {link(Mail, DEV.email, 'Thư', `mailto:${DEV.email}`, 'Gửi thư cho nhà phát triển')}
          {link(Globe, DEV.web, 'Trang web', `https://${DEV.web}`, 'Mở trang web của nhà phát triển')}
        </div>
        <b className="dev-note">{TRIAL_NOTE}</b>
        {!side && <LicenseLine />}
        {side && <span>Phiên bản {__APP_VERSION__}</span>}
      </div>
      {bar && (
        <div className="dev-app">
          <button className="btn" aria-label="Thông tin phần mềm" title="Xem số phiên bản, thành phần và loại tệp mở được" onClick={showAbout}><Info size={15} strokeWidth={1.6} /> <span className="dev-full">Thông tin phần mềm</span><span className="dev-short">Phần mềm</span></button>
          <span>Phiên bản {__APP_VERSION__}</span>
        </div>
      )}
    </section>
  );
}

/** Mở bảng Thông tin phần mềm: chỉ khi người dùng bấm nút (cạnh thẻ Xem, thanh dưới Trang chủ, trang Tệp, nút Trợ giúp, menu hệ điều hành) */
export const showAbout = () => { window.dispatchEvent(new Event('po-about')); };
const FACTS: [string, string][] = [
  ['Phiên bản', __APP_VERSION__],
  ['Writer', 'Soạn thảo văn bản: DOCX, DOC'],
  ['Sheet', 'Bảng tính: XLSX, XLS, CSV'],
  ['Slide', 'Trình chiếu: PPTX, PPT'],
  ['Kết nối', 'Làm việc trên máy, không cần Internet'],
  ['Bản quyền', 'Bản chạy thử, chưa cấp phép bản quyền'],
];
export function AboutHost() {
  const [on, setOn] = useState(false);
  const lic = useLicense();
  useEffect(() => { const f = () => setOn(true); window.addEventListener('po-about', f); return () => window.removeEventListener('po-about', f); }, []);
  if (!on) return null;
  const close = () => setOn(false);
  return (
    <Dialog title="Thông tin phần mềm" width={460} onClose={close} footer={<>{isMobileApp() && <button className="btn" onClick={() => { close(); showGuide(); }}>Hướng dẫn sử dụng</button>}<button className="btn primary" onClick={close}>Đóng</button></>}>
      <b className="about-name">P.Office – bộ phần mềm văn phòng</b>
      <dl className="about-facts">{FACTS.map(([k, v]) => <div key={k}><dt>{k}</dt><dd>{k === 'Bản quyền' && lic.required ? 'Bản thử nghiệm, cấp phép theo từng người' : v}</dd></div>)}</dl>
      <DevInfo />
    </Dialog>
  );
}
