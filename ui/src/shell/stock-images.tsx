/* L9 (P2): Chèn › Ảnh › Ảnh mẫu có sẵn… như "Stock Images" của Office, chạy ngoại tuyến:
   Biểu tượng (nét mảnh, chọn màu), Hình minh họa (vẽ sẵn bằng SVG), Nhãn dán (dấu mức độ mật/khẩn theo NĐ 30/2020, dấu xử lý văn bản).
   Chọn nhiều → Chèn (n); mỗi ảnh chuyển thành PNG (độ phân giải gấp đôi) để Word/LibreOffice hiển thị như ảnh thường. */
import { t as t18 } from '../i18n/core';
import { useMemo, useState } from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import {
  Star, House, Phone, Mail, MapPin, Clock, Calendar, CircleCheck, TriangleAlert, Info, Lightbulb, Target, Award, Briefcase, Building2, Flag, Heart, Leaf,
  Shield, TrendingUp, Users, Zap, Settings, Camera, BookOpen, GraduationCap, School, Landmark, Scale, Gavel, FileText, FolderOpen, ClipboardList, Printer,
  Laptop, Monitor, Smartphone, Wifi, Cloud, Database, Server, Lock, Key, Globe, Plane, Car, Bus, Train, Ship, Bike, Truck, Hospital, Stethoscope, Pill,
  HeartPulse, Apple, Coffee, Utensils, ShoppingCart, Wallet, CreditCard, Banknote, PiggyBank, ChartBar, ChartPie, ChartLine, Calculator, Handshake,
  MessagesSquare, MessageCircle, Megaphone, Bell, Gift, Cake, Music, Video, Image, Palette, Pencil, PenTool, Scissors, Ruler, Hammer, Wrench, Construction,
  Factory, Tractor, Sprout, TreePine, Trees, Sun, Moon, CloudRain, Snowflake, Flame, Droplet, Mountain, Waves, Recycle, Baby, User, PersonStanding,
  Accessibility, Smile, ThumbsUp, Rocket, Trophy, Medal, Crown, Sparkles, Puzzle, Compass, Map, Signpost, Search, Eye, Link, Share2, Download, Upload,
  RefreshCw, CheckCheck, CircleX, CircleHelp, Hourglass, Timer, AlarmClock, CalendarCheck, ListChecks, NotebookPen, Library, Newspaper, IdCard, BadgeCheck,
  Stamp, Mailbox, Package, Check, ImagePlus, Shapes, Sticker, type LucideIcon,
} from 'lucide-react';
import { Dialog } from './ui';

const fold = (s: string) => s.normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D').toLowerCase();

type Ic = LucideIcon;
/** [tên, từ khóa tìm kiếm, biểu tượng] */
const ICONS: [string, string, Ic][] = [
  ['Ngôi sao', 'yêu thích đánh giá', Star], ['Nhà', 'trang chủ gia đình', House], ['Điện thoại', 'liên hệ gọi', Phone], ['Thư', 'email liên hệ', Mail],
  ['Địa điểm', 'bản đồ vị trí', MapPin], ['Đồng hồ', 'thời gian giờ', Clock], ['Lịch', 'ngày tháng sự kiện', Calendar], ['Hoàn thành', 'xong đạt dấu tích', CircleCheck],
  ['Cảnh báo', 'chú ý nguy hiểm', TriangleAlert], ['Thông tin', 'ghi chú hướng dẫn', Info], ['Ý tưởng', 'sáng tạo bóng đèn', Lightbulb], ['Mục tiêu', 'đích chiến lược', Target],
  ['Giải thưởng', 'khen thưởng huy chương', Award], ['Công việc', 'cặp kinh doanh', Briefcase], ['Cơ quan', 'tòa nhà văn phòng', Building2], ['Cờ', 'mốc đánh dấu', Flag],
  ['Trái tim', 'yêu thương sức khỏe', Heart], ['Lá', 'môi trường xanh', Leaf], ['Bảo vệ', 'an toàn khiên', Shield], ['Tăng trưởng', 'phát triển xu hướng', TrendingUp],
  ['Nhóm', 'người tập thể', Users], ['Năng lượng', 'điện tia sét', Zap], ['Cài đặt', 'thiết lập bánh răng', Settings], ['Máy ảnh', 'chụp hình', Camera],
  ['Sách', 'đọc thư viện', BookOpen], ['Tốt nghiệp', 'giáo dục học vấn', GraduationCap], ['Trường học', 'giáo dục', School], ['Công trình công', 'nhà nước bảo tàng', Landmark],
  ['Cân công lý', 'pháp luật', Scale], ['Búa phán quyết', 'tòa án pháp luật', Gavel], ['Văn bản', 'tài liệu giấy tờ', FileText], ['Thư mục', 'hồ sơ lưu trữ', FolderOpen],
  ['Danh sách công việc', 'kế hoạch kiểm tra', ClipboardList], ['Máy in', 'in ấn', Printer], ['Máy tính xách tay', 'laptop công nghệ', Laptop], ['Màn hình', 'máy tính', Monitor],
  ['Điện thoại thông minh', 'di động ứng dụng', Smartphone], ['Wi-Fi', 'mạng không dây internet', Wifi], ['Đám mây', 'điện toán lưu trữ', Cloud], ['Cơ sở dữ liệu', 'dữ liệu lưu trữ', Database],
  ['Máy chủ', 'hạ tầng trung tâm dữ liệu', Server], ['Khóa', 'bảo mật', Lock], ['Chìa khóa', 'mật khẩu truy cập', Key], ['Quả địa cầu', 'thế giới quốc tế', Globe],
  ['Máy bay', 'du lịch công tác', Plane], ['Ô tô', 'xe giao thông', Car], ['Xe buýt', 'giao thông công cộng', Bus], ['Tàu hỏa', 'đường sắt', Train],
  ['Tàu thủy', 'biển cảng', Ship], ['Xe đạp', 'thể thao', Bike], ['Xe tải', 'vận chuyển hàng hóa', Truck], ['Bệnh viện', 'y tế', Hospital],
  ['Ống nghe', 'bác sĩ y tế khám', Stethoscope], ['Thuốc', 'y tế dược', Pill], ['Nhịp tim', 'sức khỏe y tế', HeartPulse], ['Quả táo', 'dinh dưỡng trái cây', Apple],
  ['Cà phê', 'nghỉ giải lao', Coffee], ['Ăn uống', 'nhà hàng bữa ăn', Utensils], ['Giỏ hàng', 'mua sắm thương mại', ShoppingCart], ['Ví', 'tiền tài chính', Wallet],
  ['Thẻ', 'thanh toán ngân hàng', CreditCard], ['Tiền', 'tài chính ngân sách', Banknote], ['Heo đất', 'tiết kiệm', PiggyBank], ['Biểu đồ cột', 'thống kê số liệu', ChartBar],
  ['Biểu đồ tròn', 'tỷ lệ cơ cấu', ChartPie], ['Biểu đồ đường', 'xu hướng số liệu', ChartLine], ['Máy tính bỏ túi', 'tính toán kế toán', Calculator], ['Bắt tay', 'hợp tác thỏa thuận', Handshake],
  ['Trao đổi', 'thảo luận tin nhắn', MessagesSquare], ['Bình luận', 'ý kiến tin nhắn', MessageCircle], ['Loa', 'thông báo truyền thông', Megaphone], ['Chuông', 'thông báo nhắc', Bell],
  ['Quà tặng', 'sự kiện', Gift], ['Bánh sinh nhật', 'kỷ niệm', Cake], ['Âm nhạc', 'nốt nhạc', Music], ['Video', 'phim quay', Video],
  ['Hình ảnh', 'ảnh', Image], ['Bảng màu', 'thiết kế nghệ thuật', Palette], ['Bút chì', 'viết sửa', Pencil], ['Bút vẽ', 'thiết kế', PenTool],
  ['Kéo', 'cắt', Scissors], ['Thước kẻ', 'đo lường', Ruler], ['Búa', 'sửa chữa công cụ', Hammer], ['Cờ lê', 'kỹ thuật sửa chữa', Wrench],
  ['Công trường', 'xây dựng thi công', Construction], ['Nhà máy', 'công nghiệp sản xuất', Factory], ['Máy cày', 'nông nghiệp', Tractor], ['Mầm cây', 'nông nghiệp phát triển', Sprout],
  ['Cây thông', 'rừng thiên nhiên', TreePine], ['Rừng cây', 'thiên nhiên môi trường', Trees], ['Mặt trời', 'thời tiết nắng', Sun], ['Mặt trăng', 'đêm', Moon],
  ['Mưa', 'thời tiết', CloudRain], ['Bông tuyết', 'lạnh mùa đông', Snowflake], ['Lửa', 'phòng cháy', Flame], ['Giọt nước', 'nước tài nguyên', Droplet],
  ['Núi', 'thiên nhiên du lịch', Mountain], ['Sóng', 'biển nước', Waves], ['Tái chế', 'môi trường', Recycle], ['Em bé', 'trẻ em gia đình', Baby],
  ['Người', 'cá nhân tài khoản', User], ['Người đứng', 'cá nhân', PersonStanding], ['Tiếp cận', 'người khuyết tật', Accessibility], ['Mặt cười', 'vui hài lòng', Smile],
  ['Thích', 'đồng ý tốt', ThumbsUp], ['Tên lửa', 'khởi nghiệp ra mắt', Rocket], ['Cúp', 'chiến thắng thành tích', Trophy], ['Huy chương', 'thành tích', Medal],
  ['Vương miện', 'cao cấp hàng đầu', Crown], ['Lấp lánh', 'mới nổi bật', Sparkles], ['Mảnh ghép', 'giải pháp tích hợp', Puzzle], ['La bàn', 'định hướng', Compass],
  ['Bản đồ', 'địa lý', Map], ['Biển chỉ dẫn', 'hướng đi', Signpost], ['Tìm kiếm', 'kính lúp tra cứu', Search], ['Con mắt', 'xem giám sát', Eye],
  ['Liên kết', 'kết nối', Link], ['Chia sẻ', 'mạng xã hội', Share2], ['Tải xuống', 'tải về', Download], ['Tải lên', 'gửi', Upload],
  ['Làm mới', 'cập nhật chu trình', RefreshCw], ['Đã duyệt', 'hoàn tất hai dấu tích', CheckCheck], ['Hủy', 'sai từ chối', CircleX], ['Hỏi đáp', 'câu hỏi trợ giúp', CircleHelp],
  ['Đồng hồ cát', 'chờ thời hạn', Hourglass], ['Hẹn giờ', 'thời gian đếm ngược', Timer], ['Báo thức', 'nhắc việc', AlarmClock], ['Lịch hoàn thành', 'lịch đã xong', CalendarCheck],
  ['Danh sách kiểm', 'việc cần làm', ListChecks], ['Sổ ghi chép', 'ghi chú biên bản', NotebookPen], ['Thư viện', 'sách lưu trữ', Library], ['Báo chí', 'tin tức', Newspaper],
  ['Thẻ căn cước', 'định danh nhân thân', IdCard], ['Chứng nhận', 'xác thực đạt chuẩn', BadgeCheck], ['Con dấu', 'đóng dấu văn thư', Stamp], ['Hộp thư', 'bưu chính', Mailbox],
  ['Kiện hàng', 'bưu phẩm giao nhận', Package],
];

/* ---------- Hình minh họa: phong cách phẳng, cùng một bảng màu ---------- */
const C = { a: '#3C81B5', a2: '#9CC3E4', b: '#0F766E', b2: '#7CCFC4', c: '#9D174D', y: '#F2B33D', l: '#E6EFF7', g: '#EEF1F4', d: '#334155', s: '#F2C9A5', h: '#3B2F2F', w: '#FFFFFF' };
const person = (x: number, y: number, shirt: string, k = 1) => `<g transform="translate(${x} ${y}) scale(${k})"><circle cx="0" cy="-34" r="11" fill="${C.s}"/><path d="M-11 -38a11 11 0 0 1 22 0q-4-7-11-7t-11 7z" fill="${C.h}"/><path d="M-18 0v-12a12 12 0 0 1 12-12h12a12 12 0 0 1 12 12v12z" fill="${shirt}"/></g>`;
const ILLUS: [string, string, string][] = [
  ['Họp nhóm', 'cuộc họp thảo luận làm việc nhóm', `<rect x="0" y="0" width="240" height="160" rx="10" fill="${C.l}"/>${person(70, 104, C.a)}${person(120, 98, C.b)}${person(170, 104, C.c)}<rect x="40" y="104" width="160" height="10" rx="3" fill="${C.d}"/><rect x="55" y="114" width="6" height="30" fill="${C.d}"/><rect x="179" y="114" width="6" height="30" fill="${C.d}"/><rect x="96" y="20" width="48" height="26" rx="8" fill="${C.w}"/><path d="M114 46l6 8 4-8z" fill="${C.w}"/><circle cx="109" cy="33" r="3" fill="${C.a}"/><circle cx="120" cy="33" r="3" fill="${C.a}"/><circle cx="131" cy="33" r="3" fill="${C.a}"/>`],
  ['Tăng trưởng', 'biểu đồ phát triển doanh thu kết quả', `<rect width="240" height="160" rx="10" fill="${C.g}"/><line x1="30" y1="135" x2="215" y2="135" stroke="${C.d}" stroke-width="3"/><rect x="45" y="105" width="26" height="30" rx="3" fill="${C.a2}"/><rect x="85" y="85" width="26" height="50" rx="3" fill="${C.a2}"/><rect x="125" y="62" width="26" height="73" rx="3" fill="${C.a}"/><rect x="165" y="38" width="26" height="97" rx="3" fill="${C.b}"/><path d="M40 95L95 70l35 10 60-55" fill="none" stroke="${C.y}" stroke-width="5" stroke-linecap="round" stroke-linejoin="round"/><path d="M178 22l18-2-3 18z" fill="${C.y}"/>`],
  ['Làm việc với máy tính', 'văn phòng laptop nhân viên', `<rect width="240" height="160" rx="10" fill="${C.l}"/>${person(120, 112, C.a, 1.3)}<rect x="70" y="96" width="100" height="56" rx="4" fill="${C.d}"/><rect x="78" y="102" width="84" height="42" rx="2" fill="${C.a2}"/><rect x="60" y="150" width="120" height="6" rx="3" fill="${C.d}"/><rect x="86" y="110" width="40" height="5" rx="2" fill="${C.w}"/><rect x="86" y="120" width="60" height="5" rx="2" fill="${C.w}"/><rect x="86" y="130" width="30" height="5" rx="2" fill="${C.y}"/><circle cx="200" cy="40" r="16" fill="${C.y}" opacity=".8"/>`],
  ['Ý tưởng', 'sáng tạo bóng đèn sáng kiến', `<rect width="240" height="160" rx="10" fill="${C.g}"/><circle cx="120" cy="70" r="36" fill="${C.y}"/><path d="M104 100h32v14a6 6 0 0 1-6 6h-20a6 6 0 0 1-6-6z" fill="${C.d}"/><rect x="108" y="122" width="24" height="6" rx="3" fill="${C.d}"/><path d="M110 92q10-18 0-34m20 34q-10-18 0-34" fill="none" stroke="${C.w}" stroke-width="3"/>${[0, 1, 2, 3, 4, 5, 6, 7].map((i) => { const t = (i * Math.PI) / 4 - Math.PI / 2; return `<line x1="${120 + Math.cos(t) * 48}" y1="${70 + Math.sin(t) * 48}" x2="${120 + Math.cos(t) * 60}" y2="${70 + Math.sin(t) * 60}" stroke="${C.a}" stroke-width="4" stroke-linecap="round"/>`; }).join('')}`],
  ['Đạt mục tiêu', 'đích thành công kết quả mũi tên', `<rect width="240" height="160" rx="10" fill="${C.l}"/><circle cx="110" cy="85" r="56" fill="${C.w}"/><circle cx="110" cy="85" r="42" fill="${C.c}"/><circle cx="110" cy="85" r="28" fill="${C.w}"/><circle cx="110" cy="85" r="14" fill="${C.c}"/><line x1="110" y1="85" x2="190" y2="30" stroke="${C.d}" stroke-width="5" stroke-linecap="round"/><path d="M180 22l20-6-4 20z" fill="${C.b}"/><path d="M178 40l18 2-6 10z" fill="${C.b}"/>`],
  ['Lịch và kế hoạch', 'lịch làm việc thời gian biểu', `<rect width="240" height="160" rx="10" fill="${C.g}"/><rect x="50" y="28" width="140" height="112" rx="8" fill="${C.w}"/><rect x="50" y="28" width="140" height="26" rx="8" fill="${C.a}"/><rect x="50" y="44" width="140" height="10" fill="${C.a}"/><rect x="72" y="18" width="8" height="20" rx="4" fill="${C.d}"/><rect x="160" y="18" width="8" height="20" rx="4" fill="${C.d}"/>${Array.from({ length: 12 }, (_, i) => `<rect x="${62 + (i % 4) * 30}" y="${64 + Math.floor(i / 4) * 24}" width="22" height="16" rx="3" fill="${[2, 5, 9].includes(i) ? C.b2 : C.g}"/>`).join('')}<path d="M126 70l6 6 10-12" fill="none" stroke="${C.b}" stroke-width="3"/>`],
  ['Tài liệu', 'văn bản hồ sơ giấy tờ bút', `<rect width="240" height="160" rx="10" fill="${C.l}"/><rect x="78" y="30" width="90" height="116" rx="6" fill="${C.a2}" transform="rotate(-6 123 88)"/><rect x="74" y="24" width="90" height="116" rx="6" fill="${C.w}"/>${[44, 58, 72, 86, 100].map((y, i) => `<rect x="88" y="${y}" width="${[62, 52, 62, 40, 56][i]}" height="5" rx="2" fill="${i === 0 ? C.a : C.g}"/>`).join('')}<path d="M150 128l40-52 10 8-40 52-14 6z" fill="${C.y}"/><path d="M150 128l-4 12 14-6z" fill="${C.d}"/>`],
  ['Chuyển đổi số', 'công nghệ đám mây kết nối dữ liệu', `<rect width="240" height="160" rx="10" fill="${C.g}"/><path d="M80 70a26 26 0 0 1 50-10a20 20 0 0 1 32 18a16 16 0 0 1-6 32h-72a20 20 0 0 1-4-40z" fill="${C.a}"/><rect x="108" y="74" width="24" height="18" rx="3" fill="${C.w}"/><circle cx="40" cy="130" r="10" fill="${C.b}"/><circle cx="120" cy="140" r="10" fill="${C.c}"/><circle cx="200" cy="130" r="10" fill="${C.y}"/><path d="M40 120l40-14m40 34v-30m80 20l-40-14" stroke="${C.d}" stroke-width="2" stroke-dasharray="4 3"/>`],
  ['Bảo mật dữ liệu', 'an ninh an toàn thông tin khóa', `<rect width="240" height="160" rx="10" fill="${C.l}"/><path d="M120 18l58 20v38c0 36-26 60-58 70c-32-10-58-34-58-70v-38z" fill="${C.b}"/><path d="M120 30l46 16v30c0 28-20 48-46 56z" fill="${C.b2}" opacity=".5"/><rect x="100" y="76" width="40" height="32" rx="4" fill="${C.w}"/><path d="M108 76v-10a12 12 0 0 1 24 0v10" fill="none" stroke="${C.w}" stroke-width="6"/><circle cx="120" cy="90" r="5" fill="${C.d}"/>`],
  ['Hợp tác', 'mảnh ghép phối hợp liên kết', `<rect width="240" height="160" rx="10" fill="${C.g}"/><path d="M50 50h40a12 12 0 1 1 20 0h20v30a12 12 0 1 0 0 20v30h-80z" fill="${C.a}"/><path d="M130 50h60v80h-60v-30a12 12 0 1 1 0-20z" fill="${C.y}"/>`],
  ['Đô thị', 'thành phố tòa nhà phát triển', `<rect width="240" height="160" rx="10" fill="${C.l}"/><circle cx="190" cy="40" r="16" fill="${C.y}"/><rect x="20" y="80" width="40" height="70" fill="${C.a2}"/><rect x="65" y="50" width="36" height="100" fill="${C.a}"/><rect x="106" y="70" width="44" height="80" fill="${C.b}"/><rect x="155" y="90" width="30" height="60" fill="${C.a2}"/><rect x="190" y="65" width="32" height="85" fill="${C.d}"/>${Array.from({ length: 10 }, (_, i) => `<rect x="${72 + (i % 2) * 14}" y="${60 + Math.floor(i / 2) * 16}" width="8" height="8" fill="${C.w}" opacity=".8"/>`).join('')}<rect x="0" y="148" width="240" height="12" fill="${C.d}"/>`],
  ['Thiên nhiên', 'núi cây môi trường du lịch', `<rect width="240" height="160" rx="10" fill="${C.l}"/><circle cx="185" cy="42" r="18" fill="${C.y}"/><path d="M0 130l60-70 40 45 30-30 60 55z" fill="${C.b}"/><path d="M60 60l14 16-14-4-12 6z" fill="${C.w}"/><path d="M0 130q60-20 120 0t120 0v30h-240z" fill="${C.b2}"/><path d="M200 128l12-34 12 34z" fill="${C.b}"/><rect x="210" y="128" width="4" height="8" fill="${C.h}"/>`],
  ['Giáo dục', 'sách học tập tốt nghiệp đào tạo', `<rect width="240" height="160" rx="10" fill="${C.g}"/><path d="M120 60q-30-14-62-6v76q32-8 62 6z" fill="${C.a}"/><path d="M120 60q30-14 62-6v76q-32-8-62 6z" fill="${C.a2}"/><path d="M120 18l52 18-52 18-52-18z" fill="${C.d}"/><path d="M92 46v16q28 12 56 0v-16l-28 10z" fill="${C.d}"/><line x1="166" y1="38" x2="166" y2="62" stroke="${C.y}" stroke-width="3"/><circle cx="166" cy="64" r="4" fill="${C.y}"/>`],
  ['Sức khỏe', 'y tế tim nhịp tim chăm sóc', `<rect width="240" height="160" rx="10" fill="${C.l}"/><path d="M120 140s-60-36-60-78a30 30 0 0 1 60-10a30 30 0 0 1 60 10c0 42-60 78-60 78z" fill="${C.c}"/><path d="M40 84h50l10-20 14 40 12-28 8 8h66" fill="none" stroke="${C.w}" stroke-width="5" stroke-linejoin="round" stroke-linecap="round"/>`],
  ['Thành công', 'cúp chiến thắng thành tích khen thưởng', `<rect width="240" height="160" rx="10" fill="${C.g}"/><path d="M90 30h60v30a30 30 0 0 1-60 0z" fill="${C.y}"/><path d="M90 38h-16a16 16 0 0 0 18 26M150 38h16a16 16 0 0 1-18 26" fill="none" stroke="${C.y}" stroke-width="6"/><rect x="112" y="88" width="16" height="22" fill="${C.y}"/><rect x="94" y="110" width="52" height="16" rx="3" fill="${C.d}"/><path d="M120 40l5 10 11 2-8 8 2 11-10-5-10 5 2-11-8-8 11-2z" fill="${C.w}"/>${[[44, 40], [196, 48], [56, 110], [186, 112]].map(([x, y]) => `<path d="M${x} ${y - 8}l2 6 6 2-6 2-2 6-2-6-6-2 6-2z" fill="${C.a}"/>`).join('')}`],
];

/* ---------- Nhãn dán: dấu chữ khung chữ nhật, đỏ (độ mật, độ khẩn theo NĐ 30/2020) và dấu xử lý văn bản ---------- */
const STAMPS: [string, string, string][] = [
  ['MẬT', 'độ mật bí mật nhà nước', '#C00000'], ['TỐI MẬT', 'độ mật', '#C00000'], ['TUYỆT MẬT', 'độ mật', '#C00000'],
  ['KHẨN', 'độ khẩn', '#C00000'], ['THƯỢNG KHẨN', 'độ khẩn', '#C00000'], ['HỎA TỐC', 'độ khẩn', '#C00000'],
  ['DỰ THẢO', 'bản nháp', '#1F4E79'], ['BẢN SAO', 'sao y', '#1F4E79'], ['LƯU HÀNH NỘI BỘ', 'nội bộ', '#1F4E79'],
  ['ĐÃ DUYỆT', 'phê duyệt đồng ý', '#0F766E'], ['ĐÃ KÝ', 'ký số', '#0F766E'], ['HOÀN THÀNH', 'xong', '#0F766E'],
  ['QUAN TRỌNG', 'chú ý', '#B45309'], ['MỚI', 'cập nhật', '#B45309'], ['HẾT HIỆU LỰC', 'bãi bỏ hủy', '#6B7280'],
];
const stampSvg = (t: string, col: string) => {
  const w = Math.round(t.length * 15.5 + 40), h = 46;
  return { w, h, svg: `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}"><rect x="2" y="2" width="${w - 4}" height="${h - 4}" fill="none" stroke="${col}" stroke-width="2.5"/><text x="${w / 2}" y="${h / 2 + 8}" text-anchor="middle" font-family="Times New Roman, Liberation Serif, serif" font-weight="bold" font-size="23" fill="${col}">${t}</text></svg>` };
};

export type StockItem = { src: string; w: number; h: number; alt: string };
type Tile = { key: string; label: string; kw: string; svg: (color: string) => { svg: string; w: number; h: number } };
const COLORS = ['#3C81B5', '#0F766E', '#9D174D', '#B45309', '#C00000', '#334155', '#000000'];

/** SVG → PNG (gấp đôi độ phân giải để in rõ) */
async function toPng(svg: string, w: number, h: number): Promise<string> {
  const img = new window.Image();
  // chờ onload thay vì img.decode(): WebKit (Safari, WKWebView trên Mac) từ chối decode() với ảnh SVG
  await new Promise<void>((ok, bad) => { img.onload = () => ok(); img.onerror = () => bad(new Error('Không đọc được ảnh mẫu')); img.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg); });
  const k = 2, cv = document.createElement('canvas');
  cv.width = w * k; cv.height = h * k;
  const g = cv.getContext('2d')!; g.scale(k, k); g.drawImage(img, 0, 0, w, h);
  return cv.toDataURL('image/png');
}

export function StockImagesDialog(p: { onClose: () => void; onInsert: (items: StockItem[]) => void; initialTab?: 'icons' | 'illus' | 'stamps' }) {
  const [tab, setTab] = useState<'icons' | 'illus' | 'stamps'>(p.initialTab ?? 'icons');
  const [q, setQ] = useState('');
  const [color, setColor] = useState(COLORS[0]);
  const [picked, setPicked] = useState<string[]>([]);
  const [busy, setBusy] = useState(false);
  const tiles = useMemo<Record<'icons' | 'illus' | 'stamps', Tile[]>>(() => ({
    icons: ICONS.map(([label, kw, Icon]) => ({ key: 'i:' + label, label, kw, svg: (col) => ({ svg: renderToStaticMarkup(<Icon size={96} color={col} strokeWidth={1.5} />).replace(/^<svg (?![^>]*\bxmlns=)/, '<svg xmlns="http://www.w3.org/2000/svg" '), w: 96, h: 96 }) })),
    illus: ILLUS.map(([label, kw, body]) => ({ key: 'h:' + label, label, kw, svg: () => ({ svg: `<svg xmlns="http://www.w3.org/2000/svg" width="360" height="240" viewBox="0 0 240 160">${body}</svg>`, w: 360, h: 240 }) })),
    stamps: STAMPS.map(([t, kw, col]) => ({ key: 's:' + t, label: t, kw, svg: () => stampSvg(t, col) })),
  }), []);
  const all = [...tiles.icons, ...tiles.illus, ...tiles.stamps];
  const fq = fold(q.trim());
  const shown = tiles[tab].filter((t) => !fq || fold(t.label + ' ' + t18(t.label) + ' ' + t.kw).includes(fq));
  const toggle = (k: string) => setPicked((x) => (x.includes(k) ? x.filter((y) => y !== k) : [...x, k]));
  const insert = async (keys: string[]) => {
    if (!keys.length) return;
    setBusy(true);
    try {
      const out: StockItem[] = [];
      for (const k of keys) {
        const t = all.find((x) => x.key === k); if (!t) continue;
        const s = t.svg(color);
        out.push({ src: await toPng(s.svg, s.w, s.h), w: s.w, h: s.h, alt: t.label });
      }
      p.onInsert(out);
    } finally { setBusy(false); }
  };
  const TABS: [typeof tab, string, Ic][] = [['icons', 'Biểu tượng', Shapes], ['illus', 'Hình minh họa', ImagePlus], ['stamps', 'Nhãn dán', Sticker]];
  return (
    <Dialog title="Ảnh mẫu có sẵn" onClose={p.onClose} width={780} footer={<>
      <span className="muted small" style={{ marginRight: 'auto' }}>{picked.length ? `Đã chọn ${picked.length}` : 'Bấm để chọn (chọn được nhiều), bấm đúp để chèn ngay'}</span>
      <button className="btn" onClick={p.onClose}>Hủy</button>
      <button className="btn primary" disabled={!picked.length || busy} onClick={() => void insert(picked)}>Chèn{picked.length ? ` (${picked.length})` : ''}</button>
    </>}>
      <div className="stk-top">
        <div className="stk-tabs" role="tablist" aria-label="Loại ảnh mẫu">
          {TABS.map(([k, l, I]) => <button key={k} role="tab" aria-selected={tab === k} className={tab === k ? 'on' : ''} onClick={() => setTab(k)}><I size={15} strokeWidth={1.5} /> {l}</button>)}
        </div>
        <input className="stk-q" aria-label="Tìm ảnh mẫu" placeholder="Tìm (vd. tài liệu, khẩn, y tế)…" value={q} onChange={(e) => setQ(e.target.value)} />
      </div>
      {tab === 'icons' && (
        <div className="stk-colors" role="radiogroup" aria-label="Màu biểu tượng">
          <span className="small muted">Màu:</span>
          {COLORS.map((c) => <button key={c} role="radio" aria-checked={color === c} aria-label={`Màu ${c}`} className={color === c ? 'on' : ''} style={{ background: c }} onClick={() => setColor(c)} />)}
        </div>
      )}
      <div className={'stk-grid ' + tab} role="listbox" aria-multiselectable="true" aria-label="Ảnh mẫu">
        {shown.map((t) => {
          const s = t.svg(color), on = picked.includes(t.key);
          return (
            <button key={t.key} role="option" aria-selected={on} aria-label={t.label} title={t.label} className={'stk-tile' + (on ? ' on' : '')} onClick={() => toggle(t.key)} onDoubleClick={() => void insert([t.key])}>
              <span className="stk-img" dangerouslySetInnerHTML={{ __html: s.svg }} />
              {tab !== 'stamps' && <span className="stk-lbl">{t.label}</span>}
              {on && <span className="stk-chk"><Check size={12} strokeWidth={3} /></span>}
            </button>
          );
        })}
        {!shown.length && <p className="muted small">Không có ảnh mẫu nào khớp “{q}”.</p>}
      </div>
    </Dialog>
  );
}
