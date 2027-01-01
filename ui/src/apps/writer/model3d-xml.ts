/** Mô hình 3D trong DOCX: am3d:model3d (Word 2019 trở lên xoay được) kèm ảnh cho bản không biết 3D, theo lược đồ MS-ODRAWXML 5.29 */
import { CAM, FOV, type View } from '../../shell/model3d';
export const M3_NS = 'http://schemas.microsoft.com/office/drawing/2017/model3d', M3_REL = 'http://schemas.microsoft.com/office/2017/06/relationships/model3d', M3_MIME = 'model/gltf.binary';
const E = 36000000; // 1 mét của cảnh = 36.000.000 EMU
const ratio = (v: number) => { let d = 1e6; while (v * d < 1e5 && d < 1e15) d *= 10; return `n="${Math.max(1, Math.round(v * d))}" d="${d}"`; };
const one = 'n="1000000" d="1000000"';
const clr = (r: number, g: number, b: number) => `<am3d:clr><a:scrgbClr r="${r}" g="${g}" b="${b}"/></am3d:clr>`;
const light = (c: string, n: number, x: number, y: number, z: number) => `<am3d:ptLight rad="0">${c}<am3d:intensity n="${n}" d="1000000"/><am3d:pos x="${x}" y="${y}" z="${z}"/></am3d:ptLight>`;
/** g: tâm (3 số), cạnh dài nhất, bán kính hình cầu bao của mô hình theo đơn vị của tệp GLB */
export function modelGraphic(ridModel: string, ridImg: string, v: View, g: number[], cx: number, cy: number): string {
  const [x, y, z, size, rad] = g, ang = (a: number) => Math.round(a * 60000);
  return `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="${M3_NS}"><am3d:model3d r:embed="${ridModel}"><am3d:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></am3d:spPr>`
    + `<am3d:camera><am3d:pos x="0" y="0" z="${Math.round(((2 * rad) / size) * CAM * E)}"/><am3d:up dx="0" dy="${E}" dz="0"/><am3d:lookAt x="0" y="0" z="0"/><am3d:perspective fov="${FOV * 60000}"/></am3d:camera>`
    + `<am3d:trans><am3d:meterPerModelUnit ${ratio(1 / size)}/><am3d:preTrans dx="${Math.round((-x / size) * E)}" dy="${Math.round((-y / size) * E)}" dz="${Math.round((-z / size) * E)}"/><am3d:scale><am3d:sx ${one}/><am3d:sy ${one}/><am3d:sz ${one}/></am3d:scale><am3d:rot ax="${ang(v[0])}" ay="${ang(v[1])}" az="${ang(v[2])}"/><am3d:postTrans dx="0" dy="0" dz="0"/></am3d:trans>`
    + `<am3d:raster rName="Office3DRenderer" rVer="16.0.8326"><am3d:blip r:embed="${ridImg}"/></am3d:raster><am3d:objViewport viewportSz="${Math.round(Math.min(cx, cy) * v[3])}"/>`
    + `<am3d:ambientLight>${clr(50000, 50000, 50000)}<am3d:illuminance n="500000" d="1000000"/></am3d:ambientLight>`
    + light(clr(100000, 75000, 50000), 9765625, 21959998, 70920001, 16344003) + light(clr(40000, 60000, 95000), 12250000, -37964106, 51130435, 57631972) + light(clr(86837, 72700, 100000), 3125000, -37739122, 58056624, -34769649)
    + '</am3d:model3d></a:graphicData></a:graphic>';
}
/** Vỏ mc:AlternateContent: d là w:drawing có ảnh (dùng làm phần dự phòng), graphic là phần 3D thay vào vỏ đó */
export const modelAlt = (d: string, graphic: string) => `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:am3d="${M3_NS}"><mc:Choice Requires="am3d">${d.replace(/<a:graphic\b[\s\S]*<\/a:graphic>/, () => graphic)}</mc:Choice><mc:Fallback>${d}</mc:Fallback></mc:AlternateContent>`;
