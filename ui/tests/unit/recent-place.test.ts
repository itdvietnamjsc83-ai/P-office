import { describe, expect, it } from 'vitest';
import { placeOf } from '../../src/shell/recent';

describe('Gần đây: nơi để tệp đọc được', () => {
  const cases: [string, string][] = [
    ['content://com.android.externalstorage.documents/document/primary%3ADownload%2FDu%20an%2FBC.docx', 'Bộ nhớ máy › Tải xuống › Du an'],
    ['content://com.android.externalstorage.documents/document/1A2B-3C4D%3ABC.xlsx', 'Thẻ nhớ'],
    ['content://com.android.providers.downloads.documents/document/msf%3A1000012345', 'Bộ nhớ máy › Tải xuống'],
    ['content://com.android.providers.downloads.documents/document/raw%3A%2Fstorage%2Femulated%2F0%2FDownload%2FZalo%2FBC.docx', 'Bộ nhớ máy › Tải xuống › Zalo'],
    ['content://com.android.providers.media.documents/document/document%3A1000', 'Bộ nhớ máy'],
    ['content://com.google.android.apps.docs.storage/document/acc%3D1%3Bdoc%3Dencoded%3Dabc', 'Google Drive'],
    ['content://com.zing.zalo.provider/files/BC.docx', 'Zalo'],
    ['content://vn.abc.xyz/9', 'Từ ứng dụng khác'],
    ['file:///storage/emulated/0/Documents/BC.docx', 'Bộ nhớ máy › Tài liệu'],
    ['C:\\Ho so\\BC.docx', 'C:\\Ho so\\BC.docx'], ['/Users/a/BC.docx', '/Users/a/BC.docx'], ['Tệp đã mở', 'Tệp đã mở'],
  ];
  for (const [p, out] of cases) it(p, () => expect(placeOf(p)).toBe(out));
});
