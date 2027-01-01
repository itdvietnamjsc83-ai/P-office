/** Chỗ con trỏ lúc Ctrl + con lăn hoặc chụm hai ngón vừa thu phóng (Shell ghi, phần mềm đọc để giữ điểm dưới con trỏ đứng yên) */
export const zoomPoint = { x: 0, y: 0, t: 0 };
export const noteZoomPoint = (e: Event) => { const w = e as MouseEvent; if (typeof w.clientX !== 'number') return; zoomPoint.x = w.clientX; zoomPoint.y = w.clientY; zoomPoint.t = performance.now(); };
