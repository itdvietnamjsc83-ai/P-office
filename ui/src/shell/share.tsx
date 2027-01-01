/* Trang Tệp › Chia sẻ: gửi tệp đang mở (đúng nội dung hiện có, kể cả phần chưa lưu) sang ứng dụng khác – chat, thư, lưu trữ (31/12/2026) */
import { useState } from 'react';
import { ChevronRight, FileSpreadsheet, FileText, Presentation } from 'lucide-react';
import { raw } from '../i18n/raw';
import { pdfTo } from './android-print';
import { bytesToB64 } from './blobs';
import { androidBridge } from './desktop';
import { FT, saveFile } from './files';
import { notify } from './ui';

const KINDS = { docx: ['Tệp Word', FileText], xlsx: ['Tệp Excel', FileSpreadsheet], pptx: ['Tệp PowerPoint', Presentation] } as const;
type Ext = keyof typeof KINDS;
/** bytes: nội dung tệp như khi Lưu (đủ mật khẩu đang đặt), không đụng tới tệp trên máy */
export interface ShareSrc { ext: Ext; bytes: () => Promise<Uint8Array> }
export interface ShareDoc { name: string; ext: Ext; file: () => Promise<void> | void; pdf?: () => Promise<void> | void }

/** PDF: dựng từ đúng trang in rồi chia sẻ; vỏ Android cũ thì mở hộp in như Xuất PDF */
export async function sharePdf(run: () => void | Promise<unknown>) { pdfTo.share = true; try { await run(); } finally { pdfTo.share = false; } }

/** Android: chuyển từng phần sang vỏ rồi mở bảng chọn ứng dụng. Nơi khác: bảng chia sẻ của hệ điều hành, không có thì lưu ra tệp để kéo sang ứng dụng chat, thư. */
export async function shareFile(name: string, src: ShareSrc) {
  try {
    const data = await src.bytes(), full = `${name}.${src.ext}`, mime = FT[src.ext].mime, b = androidBridge();
    if (b?.shareBegin && b.shareChunk && b.shareEnd) {
      (window as unknown as { __poShareFail?: () => void }).__poShareFail = () => notify('Chưa mở được bảng chọn ứng dụng của Android. Bạn thử lại sau ít giây.');
      b.shareBegin();
      const N = 393216; // chia hết cho 3: ghép các đoạn base64 vẫn đúng
      for (let i = 0; i < data.length; i += N) { b.shareChunk(bytesToB64(data.subarray(i, i + N))); await new Promise((r) => setTimeout(r, 0)); }
      b.shareEnd(full, mime); return;
    }
    const f = new File([data as BlobPart], full, { type: mime }), n = navigator as Navigator & { canShare?: (d: ShareData) => boolean };
    if (n.canShare?.({ files: [f] })) { try { await n.share({ files: [f], title: full }); return; } catch (e) { if ((e as Error).name === 'AbortError') return; } }
    const ref = await saveFile(data, full, [FT[src.ext]], undefined, true);
    if (ref) notify(`Đã lưu ${ref.name}. Kéo tệp này vào cửa sổ chat hoặc thư để gửi.`);
  } catch (e) { notify(`Chưa chia sẻ được: ${(e as Error).message}`); }
}
export function SharePage({ doc, mobile }: { doc: ShareDoc; mobile: boolean }) {
  const [busy, setBusy] = useState('');
  const go = (k: string, f: () => Promise<void> | void) => () => { if (busy) return; setBusy(k); void Promise.resolve(f()).finally(() => setBusy('')); };
  const [label, Ic] = KINDS[doc.ext];
  return (
    <div className="share-page">
      <h1>Chia sẻ</h1>
      <p className="share-lead">{mobile ? 'Chọn dạng tệp muốn gửi, sau đó chọn ứng dụng: Zalo, Messenger, Gmail, Drive…' : 'Chọn dạng tệp muốn gửi, sau đó chọn ứng dụng nhận hoặc kéo tệp vào cửa sổ chat.'}</p>
      <div className="share-list">
        <button type="button" className="share-row" onClick={go('file', doc.file)} disabled={!!busy}>
          <i className={'share-ic ' + doc.ext}><Ic size={24} /></i>
          <span><b>{label}</b><small>{raw(doc.name + '.' + doc.ext)}</small><small>{busy === 'file' ? 'Đang chuẩn bị tệp…' : 'Người nhận mở và sửa tiếp được'}</small></span><ChevronRight size={20} />
        </button>
        {doc.pdf && (
          <button type="button" className="share-row" onClick={go('pdf', doc.pdf)} disabled={!!busy}>
            <i className="share-ic pdf"><FileText size={24} /></i>
            <span><b>Bản PDF</b><small>{raw(doc.name + '.pdf')}</small><small>{busy === 'pdf' ? 'Đang dựng PDF…' : 'Đúng trang in, người nhận chỉ xem'}</small></span><ChevronRight size={20} />
          </button>
        )}
      </div>
      <p className="muted">Tệp gửi đi gồm cả phần bạn vừa sửa mà chưa lưu. Tệp gốc trên máy giữ nguyên.</p>
    </div>
  );
}
