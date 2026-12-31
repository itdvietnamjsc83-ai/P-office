/* Gói Office (docx, xlsx, pptx) không được có mục thư mục rỗng trong ZIP (vd. "docProps/"): JSZip tự thêm khi ghi một phần vào thư mục chưa có.
   Word, Excel, PowerPoint trên máy vẫn mở, nhưng mở qua dịch vụ đám mây (OneDrive, SharePoint, Office trên web) có lúc báo tệp hỏng (KB-175). */
import type JSZip from 'jszip';
export function noDirs<T extends JSZip>(zip: T): T { for (const k of Object.keys(zip.files)) if (zip.files[k].dir) delete (zip.files as Record<string, unknown>)[k]; return zip; }
