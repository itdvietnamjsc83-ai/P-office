// Bản di động: tệp mở từ ứng dụng khác (content:// không có đuôi) phải nhận đúng loại để mở bằng Writer/Sheet/Slide
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { expect, test } from 'vitest';
import { docName } from '../../src/shell/desktop';
test('docName nhận Excel 97–2003 (.xls) từ content:// không đuôi', () => {
  const b = readFileSync(join(__dirname, '../fixtures/legacy/sample.xls'));
  const ab = b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
  expect(docName('content://com.android.providers.downloads.documents/document/12345', ab)).toMatch(/\.xls$/);
  expect(docName('/sdcard/Download/Bang luong.xls', ab)).toBe('Bang luong.xls');
});
test('docName nhận Word 97–2003 (.doc) từ content:// không đuôi', () => {
  const b = readFileSync(join(__dirname, '../fixtures/legacy/sample.doc'));
  const ab = b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
  expect(docName('content://com.android.providers.media.documents/document/987', ab)).toMatch(/\.doc$/);
});
test('docName nhận PowerPoint 97–2003 (.ppt) từ content:// không đuôi', () => {
  const b = readFileSync(join(__dirname, '../fixtures/legacy/sample.ppt'));
  const ab = b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer;
  expect(docName('content://com.android.externalstorage.documents/document/55', ab)).toMatch(/\.ppt$/);
});
