import type { ReactNode } from 'react';

/* Viền họa tiết của trang – id trùng tên họa tiết trong tệp Word (w:val) nên lưu DOCX rồi mở bằng Word vẫn là họa tiết cùng loại, và tệp Word dùng các họa
   tiết này mở ra có hình tương ứng. Hình tự vẽ trên ô 100 × 100. up: hình đứng, không xoay theo cạnh trang; multi: nhiều màu sẵn, không theo màu chọn. */
export type ArtDef = { id: string; label: string; multi?: boolean; up?: boolean; draw: (s: number, c: string) => ReactNode };
const u = (f: (c: string) => ReactNode) => (s: number, c: string) => <g transform={`scale(${s / 100})`}>{f(c)}</g>;
const P = (d: string, fill: string, k?: number) => <path key={k} d={d} fill={fill} />;
const L = (d: string, c: string, w = 7) => <path d={d} fill="none" stroke={c} strokeWidth={w} strokeLinecap="round" strokeLinejoin="round" />;
const ring = (n: number, f: (a: number, i: number) => ReactNode) => Array.from({ length: n }, (_, i) => f((360 / n) * i, i));
const pts = (n: number, R: number, r: number, a0 = -90) => Array.from({ length: n * 2 }, (_, i) => { const a = ((a0 + (180 / n) * i) * Math.PI) / 180, q = i % 2 ? r : R; return `${(50 + Math.cos(a) * q).toFixed(1)},${(50 + Math.sin(a) * q).toFixed(1)}`; }).join(' ');
const petal = (c: string, n: number, d = 'M50 50C34 34 38 10 50 8C62 10 66 34 50 50Z') => ring(n, (a, i) => <path key={i} d={d} fill={c} transform={`rotate(${a} 50 50)`} />);

export const WORD_ARTS: ArtDef[] = [
  // hình hình học, đen trắng (theo màu đã chọn)
  { id: 'basicBlackDots', label: 'Chấm tròn đặc', draw: u((c) => <circle cx={50} cy={50} r={34} fill={c} />) },
  { id: 'basicWhiteDots', label: 'Vòng tròn', draw: u((c) => <circle cx={50} cy={50} r={32} fill="none" stroke={c} strokeWidth={8} />) },
  { id: 'basicBlackSquares', label: 'Ô vuông đặc', draw: u((c) => <rect x={17} y={17} width={66} height={66} fill={c} />) },
  { id: 'basicWhiteSquares', label: 'Ô vuông rỗng', draw: u((c) => <rect x={19} y={19} width={62} height={62} fill="none" stroke={c} strokeWidth={8} />) },
  { id: 'basicBlackDashes', label: 'Gạch đậm', draw: u((c) => <rect x={12} y={34} width={76} height={32} fill={c} />) },
  { id: 'basicWhiteDashes', label: 'Gạch rỗng', draw: u((c) => <rect x={12} y={34} width={76} height={32} fill="none" stroke={c} strokeWidth={7} />) },
  { id: 'checkered', label: 'Bàn cờ', draw: u((c) => P('M0 0h50v50H0zM50 50h50v50H50z', c)) },
  { id: 'checkedBarBlack', label: 'Bàn cờ hai hàng', draw: u((c) => <>{P('M0 14h100v6H0zM0 80h100v6H0z', c)}{P('M0 24h26v26H0zM50 24h26v26H50zM26 50h24v26H26zM76 50h24v26H76z', c)}</>) },
  { id: 'diamondsGray', label: 'Hình thoi nối', draw: u((c) => <>{P('M50 8L92 50L50 92L8 50Z', c)}<circle cx={0} cy={50} r={7} fill={c} /><circle cx={100} cy={50} r={7} fill={c} /></>) },
  { id: 'doubleDiamonds', label: 'Hình thoi đôi', draw: u((c) => <>{L('M35 14L70 50L35 86L0 50Z', c, 6)}{L('M65 14L100 50L65 86L30 50Z', c, 6)}</>) },
  { id: 'triangles', label: 'Tam giác xen kẽ', draw: u((c) => <>{P('M0 88L25 20L50 88Z', c)}{L('M53 20L75 80L97 20Z', c, 6)}</>) },
  { id: 'sawtooth', label: 'Răng cưa đặc', draw: u((c) => P('M0 100L0 60L50 15L100 60V100Z', c)) },
  { id: 'zigZag', label: 'Dích dắc', draw: u((c) => <path d="M0 75L25 25L50 75L75 25L100 75" fill="none" stroke={c} strokeWidth={10} strokeLinejoin="miter" />) },
  { id: 'zigZagStitch', label: 'Dích dắc hai viền', draw: u((c) => <>{L('M0 70L25 32L50 70L75 32L100 70', c, 7)}{L('M0 8H100M0 92H100', c, 6)}</>) },
  { id: 'waveline', label: 'Sóng đậm', draw: u((c) => <path d="M0 50C15 10 35 10 50 50S85 90 100 50" fill="none" stroke={c} strokeWidth={13} />) },
  { id: 'twistedLines1', label: 'Dây xoắn', draw: u((c) => <>{L('M0 25C35 25 65 75 100 75', c, 9)}<path d="M0 75C15 75 28 66 38 58M62 42C72 34 85 25 100 25" fill="none" stroke={c} strokeWidth={9} /></>) },
  { id: 'crossStitch', label: 'Thêu chữ thập', draw: u((c) => L('M20 20L80 80M80 20L20 80', c, 13)) },
  { id: 'weavingBraid', label: 'Bện dây', draw: u((c) => <>{L('M0 20C30 20 30 80 60 80H70C85 80 90 50 100 20', c, 9)}{L('M0 80C12 80 18 66 24 56M40 34C46 24 52 20 62 20C82 20 82 66 100 80', c, 9)}</>) },
  { id: 'chainLink', label: 'Dây xích', draw: u((c) => <><rect x={8} y={30} width={54} height={40} rx={20} fill="none" stroke={c} strokeWidth={9} /><path d="M46 50H100" stroke={c} strokeWidth={10} /></>) },
  { id: 'archedScallops', label: 'Vòm vỏ sò', draw: u((c) => <>{L('M4 84A46 60 0 0 1 96 84', c, 7)}{L('M24 84A26 36 0 0 1 76 84', c, 6)}<circle cx={50} cy={78} r={9} fill={c} />{L('M0 94H100', c, 6)}</>) },
  { id: 'eclipsingSquares1', label: 'Ô vuông lồng nhau', draw: u((c) => <><rect x={8} y={8} width={58} height={58} fill={c} /><rect x={36} y={36} width={56} height={56} fill="#fff" stroke={c} strokeWidth={7} /></>) },
  { id: 'shadowedSquares', label: 'Ô vuông có bóng', draw: u((c) => <>{P('M24 24H92V92H24Z', c)}<rect x={9} y={9} width={66} height={66} fill="#fff" stroke={c} strokeWidth={6} /></>) },
  { id: 'gradient', label: 'Vạch đậm nhạt', draw: u((c) => <>{[14, 11, 8, 5, 3].map((h, i) => <rect key={i} x={0} y={[6, 28, 48, 67, 86][i]} width={100} height={h} fill={c} />)}</>) },
  { id: 'couponCutoutDashes', label: 'Đường cắt phiếu', draw: u((c) => P('M10 44H90V56H10Z', c)) },
  { id: 'basicThinLines', label: 'Ba nét mảnh', draw: u((c) => P('M0 14H100V22H0ZM0 46H100V54H0ZM0 78H100V86H0Z', c)) },
  { id: 'decoArch', label: 'Vòm trang trí', draw: u((c) => <>{L('M4 92V50A46 42 0 0 1 96 50V92', c, 7)}{L('M50 92V34M28 92V56M72 92V56', c, 6)}</>) },
  { id: 'sun', label: 'Mặt trời', up: true, draw: u((c) => <><circle cx={50} cy={50} r={19} fill={c} />{ring(12, (a, i) => <path key={i} d="M50 6L55 26H45Z" fill={c} transform={`rotate(${a} 50 50)`} />)}</>) },
  { id: 'starsBlack', label: 'Sao đặc', up: true, draw: u((c) => <polygon points={pts(5, 46, 18)} fill={c} />) },
  { id: 'stars', label: 'Sao rỗng', up: true, draw: u((c) => <polygon points={pts(5, 44, 18)} fill="none" stroke={c} strokeWidth={6} strokeLinejoin="round" />) },
  { id: 'starsShadowed', label: 'Sao có bóng', up: true, draw: u((c) => <><polygon points={pts(5, 42, 17)} fill={c} transform="translate(6 6)" /><polygon points={pts(5, 42, 17)} fill="#fff" stroke={c} strokeWidth={5} transform="translate(-4 -4)" /></>) },
  { id: 'stars3d', label: 'Sao tám cánh', up: true, draw: u((c) => <polygon points={pts(8, 46, 22)} fill={c} />) },
  { id: 'starsTop', label: 'Sao sáu cánh', up: true, draw: u((c) => <>{L('M50 8L86 71H14Z', c, 7)}{L('M50 92L14 29H86Z', c, 7)}</>) },
  { id: 'moons', label: 'Trăng khuyết', up: true, draw: u((c) => P('M68 10A42 42 0 1 0 68 90A34 34 0 1 1 68 10Z', c)) },
  { id: 'snowflakes', label: 'Bông tuyết', up: true, draw: u((c) => <>{ring(6, (a, i) => <path key={i} d="M50 50V8M50 26L38 15M50 26L62 15" fill="none" stroke={c} strokeWidth={6} strokeLinecap="round" transform={`rotate(${a} 50 50)`} />)}</>) },
  { id: 'snowflakeFancy', label: 'Bông tuyết cách điệu', up: true, draw: u((c) => <>{ring(8, (a, i) => <g key={i} transform={`rotate(${a} 50 50)`}><path d="M50 42V10" stroke={c} strokeWidth={5} /><circle cx={50} cy={10} r={6} fill={c} /></g>)}<circle cx={50} cy={50} r={13} fill="none" stroke={c} strokeWidth={5} /></>) },
  { id: 'compass', label: 'La bàn', up: true, draw: u((c) => <><circle cx={50} cy={50} r={43} fill="none" stroke={c} strokeWidth={5} /><polygon points={pts(4, 40, 11)} fill={c} /></>) },
  { id: 'musicNotes', label: 'Nốt nhạc', up: true, draw: u((c) => <><ellipse cx={26} cy={78} rx={15} ry={11} fill={c} /><ellipse cx={74} cy={68} rx={15} ry={11} fill={c} />{P('M35 78V22L89 10V68H82V26L41 35V78Z', c)}</>) },
  { id: 'lightning1', label: 'Tia chớp', up: true, draw: u((c) => P('M58 4L18 56H44L34 96L82 40H54Z', c)) },
  { id: 'scissors', label: 'Kéo cắt', draw: u((c) => <><circle cx={20} cy={30} r={12} fill="none" stroke={c} strokeWidth={7} /><circle cx={20} cy={70} r={12} fill="none" stroke={c} strokeWidth={7} />{L('M30 37L94 72M30 63L94 28', c, 7)}</>) },
  { id: 'handmade2', label: 'Mắt thoi thủ công', draw: u((c) => <>{L('M0 50L25 20L50 50L25 80ZM50 50L75 20L100 50L75 80Z', c, 6)}<circle cx={25} cy={50} r={7} fill={c} /><circle cx={75} cy={50} r={7} fill={c} /></>) },
  { id: 'southwest', label: 'Hoa văn thổ cẩm', draw: u((c) => <>{P('M50 6L62 30H88V44L70 50L88 56V70H62L50 94L38 70H12V56L30 50L12 44V30H38Z', c)}<path d="M50 34L64 50L50 66L36 50Z" fill="#fff" /></>) },
  { id: 'tribal1', label: 'Hoa văn bộ lạc', draw: u((c) => <>{P('M0 90L20 40L40 90Z M60 90L80 40L100 90Z', c)}{L('M4 14L28 30L50 14L72 30L96 14', c, 7)}<circle cx={50} cy={66} r={9} fill={c} /></>) },
  { id: 'celticKnotwork', label: 'Nút bện', draw: u((c) => <>{L('M0 50C20 5 45 5 50 50S80 95 100 50', c, 8)}{L('M0 50C20 95 42 95 48 66M53 34C58 5 80 5 100 50', c, 8)}</>) },
  { id: 'vine', label: 'Dây leo', draw: u((c) => <>{L('M0 55C20 30 30 30 50 55S80 80 100 55', c, 6)}{P('M26 38C14 26 18 12 34 8C42 22 38 34 26 38ZM74 72C62 84 66 94 82 96C90 84 86 74 74 72Z', c)}</>) },
  { id: 'flowersBlockPrint', label: 'Hoa in khối', up: true, draw: u((c) => <>{petal(c, 8)}<circle cx={50} cy={50} r={9} fill="#fff" /></>) },
  { id: 'flowersModern1', label: 'Hoa cách điệu', up: true, draw: u((c) => <>{ring(4, (a, i) => <path key={i} d="M50 48C22 40 26 6 50 4C74 6 78 40 50 48Z" fill="none" stroke={c} strokeWidth={6} transform={`rotate(${a} 50 50)`} />)}<circle cx={50} cy={50} r={7} fill={c} /></>) },
  { id: 'flowersTiny', label: 'Hoa nhỏ', up: true, draw: u((c) => <>{petal(c, 5, 'M50 50C40 42 40 26 50 24C60 26 60 42 50 50Z')}</>) },
  { id: 'crowns', label: 'Vương miện', up: true, draw: u((c) => <>{P('M10 80L6 28L30 52L50 14L70 52L94 28L90 80Z', c)}<path d="M14 72H86" stroke="#fff" strokeWidth={5} /></>) },
  { id: 'pencils', label: 'Bút chì', multi: true, draw: u(() => <>{P('M4 36H68V64H4Z', '#F5B301')}{P('M68 36L96 50L68 64Z', '#F3D9B1')}{P('M87 45.5L96 50L87 54.5Z', '#111')}{P('M4 36H16V64H4Z', '#E57373')}{L('M16 50H68', '#B27C00', 3)}</>) },
  // hình nhiều màu
  { id: 'hearts', label: 'Trái tim đỏ', multi: true, up: true, draw: u(() => P('M50 90C8 58 4 34 14 20C28 4 46 14 50 30C54 14 72 4 86 20C96 34 92 58 50 90Z', '#D7263D')) },
  { id: 'apples', label: 'Quả táo', multi: true, up: true, draw: u(() => <>{P('M50 32C30 18 8 30 12 58C16 84 36 98 50 88C64 98 84 84 88 58C92 30 70 18 50 32Z', '#D32F2F')}{L('M50 32C50 20 54 12 60 6', '#5D4037', 6)}{P('M58 20C68 8 82 10 88 14C82 26 68 28 58 20Z', '#43A047')}</>) },
  { id: 'christmasTree', label: 'Cây thông', multi: true, up: true, draw: u(() => <>{P('M50 4L74 34H62L84 62H68L92 86H8L32 62H16L38 34H26Z', '#2E7D32')}{P('M42 86H58V98H42Z', '#6D4C41')}<circle cx={40} cy={54} r={5} fill="#FDD835" /><circle cx={62} cy={74} r={5} fill="#E53935" /></>) },
  { id: 'balloons3Colors', label: 'Bóng bay', multi: true, up: true, draw: u(() => <>{L('M28 50L50 96L72 50M50 60V96', '#616161', 3)}<ellipse cx={26} cy={34} rx={18} ry={23} fill="#E53935" /><ellipse cx={74} cy={34} rx={18} ry={23} fill="#1E88E5" /><ellipse cx={50} cy={40} rx={18} ry={23} fill="#FDD835" /></>) },
  { id: 'flowersDaisies', label: 'Hoa cúc', multi: true, up: true, draw: u(() => <>{ring(10, (a, i) => <ellipse key={i} cx={50} cy={22} rx={9} ry={20} fill="#fff" stroke="#9E9E9E" strokeWidth={3} transform={`rotate(${a} 50 50)`} />)}<circle cx={50} cy={50} r={14} fill="#FBC02D" /></>) },
  { id: 'flowersRedRose', label: 'Hoa hồng đỏ', multi: true, up: true, draw: u(() => <>{P('M20 62C4 58 2 74 6 82C20 86 30 76 30 66ZM80 62C96 58 98 74 94 82C80 86 70 76 70 66Z', '#2E7D32')}<circle cx={50} cy={46} r={36} fill="#C62828" />{L('M50 46C44 36 62 32 64 46C66 62 40 66 34 50C28 30 56 18 70 32', '#FFCDD2', 5)}</>) },
  { id: 'flowersTeacup', label: 'Hoa tulip', multi: true, up: true, draw: u(() => <>{L('M50 50V96', '#388E3C', 7)}{P('M50 84C36 60 22 62 16 66C22 84 38 90 50 88ZM50 84C64 60 78 62 84 66C78 84 62 90 50 88Z', '#43A047')}{P('M24 12L38 26L50 6L62 26L76 12C82 40 72 56 50 56S18 40 24 12Z', '#D81B60')}</>) },
  { id: 'earth1', label: 'Địa cầu', multi: true, up: true, draw: u(() => <><circle cx={50} cy={50} r={43} fill="#1E88E5" />{P('M22 30C34 14 52 18 50 30C48 40 38 38 36 52C34 64 18 58 14 48ZM56 48C70 40 86 46 86 58C78 80 62 86 58 74C56 64 50 56 56 48Z', '#43A047')}</>) },
  { id: 'cakeSlice', label: 'Bánh kem', multi: true, up: true, draw: u(() => <>{P('M8 50L88 34V80L8 88Z', '#F8BBD0')}{P('M8 50L56 18L88 34Z', '#EC407A')}{P('M8 64L88 52V60L8 72Z', '#fff')}<circle cx={56} cy={20} r={9} fill="#C62828" /></>) },
  { id: 'gems', label: 'Đá quý', multi: true, up: true, draw: u(() => <>{P('M24 20H76L96 44L50 92L4 44Z', '#26C6DA')}{P('M24 20L36 44H4ZM76 20L64 44H96Z', '#80DEEA')}{P('M36 44H64L50 92Z', '#00ACC1')}</>) },
  { id: 'packages', label: 'Hộp quà', multi: true, up: true, draw: u(() => <>{P('M12 40H88V92H12Z', '#1E88E5')}{P('M6 26H94V42H6Z', '#1565C0')}{P('M43 26H57V92H43Z', '#FDD835')}{L('M50 26C30 26 24 6 36 6C46 6 50 20 50 26C50 20 54 6 64 6C76 6 70 26 50 26', '#FDD835', 6)}</>) },
  { id: 'firecrackers', label: 'Pháo đỏ', multi: true, up: true, draw: u(() => <>{L('M60 24C70 10 80 18 88 6', '#F9A825', 5)}<rect x={30} y={26} width={36} height={66} rx={5} fill="#D32F2F" transform="rotate(14 48 58)" /><rect x={30} y={38} width={36} height={8} fill="#FDD835" transform="rotate(14 48 58)" /><rect x={30} y={72} width={36} height={8} fill="#FDD835" transform="rotate(14 48 58)" /></>) },
  { id: 'fans', label: 'Quạt giấy', multi: true, up: true, draw: u(() => <>{P('M50 86L4 40A64 64 0 0 1 96 40Z', '#E57373')}{L('M50 86L4 40M50 86L20 26M50 86L38 18M50 86L62 18M50 86L80 26M50 86L96 40', '#8E2424', 4)}</>) },
  { id: 'mapleLeaf', label: 'Lá phong', multi: true, up: true, draw: u(() => <>{P('M50 6L58 26L72 18L70 42L92 36L82 54L92 62L62 72L64 82H36L38 72L8 62L18 54L8 36L30 42L28 18L42 26Z', '#E64A19')}{L('M50 80V97', '#BF360C', 5)}</>) },
  { id: 'palmsColor', label: 'Cây cọ', multi: true, up: true, draw: u(() => <>{L('M46 96C50 76 52 60 50 40', '#8D6E63', 9)}{P('M50 40C34 22 14 26 4 44C20 34 36 36 50 40ZM50 40C66 22 86 26 96 44C80 34 64 36 50 40ZM50 40C36 14 22 8 10 12C28 18 38 28 50 40ZM50 40C64 14 78 8 90 12C72 18 62 28 50 40Z', '#388E3C')}</>) },
  { id: 'houseFunky', label: 'Ngôi nhà', multi: true, up: true, draw: u(() => <>{P('M16 46H84V94H16Z', '#FFE0B2')}{P('M50 8L94 48H6Z', '#D84315')}{P('M42 62H60V94H42Z', '#6D4C41')}{P('M22 56H36V70H22ZM66 56H80V70H66Z', '#64B5F6')}</>) },
  { id: 'lightBulb', label: 'Bóng đèn', multi: true, up: true, draw: u(() => <>{P('M50 6C24 6 14 28 24 46C32 58 36 62 36 72H64C64 62 68 58 76 46C86 28 76 6 50 6Z', '#FDD835')}{P('M37 75H63V82H37ZM40 85H60V92H40Z', '#757575')}</>) },
  { id: 'people', label: 'Hình người', up: true, draw: u((c) => <><circle cx={50} cy={18} r={13} fill={c} />{P('M26 36H74C80 36 82 42 80 48L72 64L68 96H54V70H46V96H32L28 64L20 48C18 42 20 36 26 36Z', c)}</>) },
];
export const WORD_ART_IDS = new Set(WORD_ARTS.map((a) => a.id));
