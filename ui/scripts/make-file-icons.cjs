/* Biểu tượng tệp Pw, Ps, Pl (hiện trên tệp khi P.Office là ứng dụng mặc định) → src-tauri/icons/files/{writer,sheet,slide}.{icns,ico}
     node scripts/make-file-icons.cjs [A|B|C]      (cần phông Inter và Playwright)
   A = trang giấy + thẻ chữ, B = trang màu, C = dải màu ở chân. Cỡ tới 20 px và tới 40 px có bản vẽ riêng cho rõ chữ. */
const fs = require('fs'), path = require('path'), { chromium } = require('playwright');
const A={w:{l:'Pw',c:'#3C81B5',d:'#2A618C',t:'#DCEAF5',m:'#9CC3E0'},s:{l:'Ps',c:'#0F766E',d:'#0A544E',t:'#D8EEEA',m:'#86C2BA'},p:{l:'Pl',c:'#9D174D',d:'#741038',t:'#F7DFE8',m:'#DB9AB5'}};
const PG='M232 64H620L840 284V888Q840 960 768 960H256Q184 960 184 888V136Q184 64 256 64Z';
// "Pl" (Slide): chữ l nhỏ hơn một chút, chân ngang chân chữ P và có móc cong sang phải để không nhầm với chữ i (người dùng dặn 29/12/2026).
// Chữ l vẽ bằng nét: cao .64, thân dày .155, móc rộng .28 (theo cỡ chữ)
const T=(l,x,y,s,f='#fff')=>{const t=(a,x,c)=>`<text x="${x}" y="${y}" font-family="Inter" font-weight="800" font-size="${s}" text-anchor="${a}" letter-spacing="${-s*.03}" fill="${f}">${c}</text>`;
 if(l!=='Pl')return t('middle',x,l);
 const w=s*.155,x0=x-s*.54,q=x0+s*.72+w/2,b=y-w/2,r=s*.13; // P rộng khoảng .66
 return t('start',x0,'P')+`<path d="M${q} ${y-s*.64}V${b-r}Q${q} ${b} ${q+r} ${b}H${q+s*.28}" fill="none" stroke="${f}" stroke-width="${w}"/>`;};
const R=(x,y,w,h,r,f,e='')=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" rx="${r}" fill="${f}" ${e}/>`;
function motif(k,a,x,y,w,h,c1,c2){let o='';
 if(k==='w'){const g=h/4;for(let i=0;i<4;i++)o+=R(x,y+i*g+g*.2,i===3?w*.6:w,g*.42,g*.21,i===0?c1:c2);}
 if(k==='s'){const gp=w*.045,cw=(w-2*gp)/3,ch=(h-3*gp)/4;for(let r=0;r<4;r++)for(let c=0;c<3;c++)o+=R(x+c*(cw+gp),y+r*(ch+gp),cw,ch,14,(r===0||c===0)?c1:c2);}
 if(k==='p'){const bw=w*.2,g=(w-4*bw)/3;[.45,.7,.55,1].forEach((v,i)=>o+=R(x+i*(bw+g),y+h*(1-v),bw,h*v,18,i===3?c1:c2));}
 return o;}
const draw=(st,k,size)=>{const a=A[k],S=size<=20,M=size<=40;let b='';
 const sh=`<filter id="f" x="-20%" y="-20%" width="140%" height="140%"><feDropShadow dx="0" dy="10" stdDeviation="14" flood-color="#000" flood-opacity=".28"/></filter>`;
 const pg=PG.replace('M232','M256');
 const grad=`<linearGradient id="g" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="${a.c}"/><stop offset="1" stop-color="${a.d}"/></linearGradient><clipPath id="c"><path d="${pg}"/></clipPath>`;
 const fs=S?'':'filter="url(#f)"';
 if(st==='A'){ // trang trắng + thẻ chữ như trên thanh tab
  const edge=S?48:M?28:10, ec=M?a.c:'#B9C3CD';
  b+=`<g ${fs}><path d="${pg}" fill="#fff" stroke="${ec}" stroke-width="${edge}"/></g>`;
  b+=`<path d="M620 64V220Q620 284 684 284H840Z" fill="${M?a.c:a.m}"/>`;
  if(!M) b+=(k==='w'?motif(k,a,270,200,280,230,a.m,a.t):motif(k,a,270,190,280,230,a.m,a.t));
  if(S) b+=R(0,400,1024,624,110,a.c)+T(a.l,502,922,580);
  else if(M) b+=R(40,440,760,520,96,a.c)+T(a.l,413,856,430);
  else b+=`<g ${fs}>${R(64,470,590,440,84,'url(#g)')}</g>`+T(a.l,354,812,335);
 }
 if(st==='B'){ // trang màu, chữ trắng lớn
  b+=`<g ${fs}><path d="${pg}" fill="url(#g)"/></g><path d="M620 64V220Q620 284 684 284H840Z" fill="#fff" fill-opacity=".5"/>`;
  if(M) b+=T(a.l,512,S?800:770,S?430:410);
  else b+=T(a.l,505,630,370)+`<g opacity=".9">${motif(k,a,322,730,380,150,'#fff','rgba(255,255,255,.5)')}</g>`;
 }
 if(st==='C'){ // trang trắng, dải màu ở chân
  const top=S?440:M?500:590;
  b+=`<g ${fs}><path d="${pg}" fill="#fff"/><g clip-path="url(#c)">${R(184,top,656,500,0,'url(#g)')}</g><path d="${pg}" fill="none" stroke="${M?a.c:'#B9C3CD'}" stroke-width="${S?48:M?28:10}"/></g>`;
  b+=`<path d="M620 64V220Q620 284 684 284H840Z" fill="${M?a.c:a.m}"/>`;
  if(!M) b+=motif(k,a,290,340,444,200,a.c,a.m);
  b+=T(a.l,512,S?856:M?875:884,S?430:M?400:300);
 }
 return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1024 1024" width="${size}" height="${size}"><defs>${sh}${grad}</defs>${b}</svg>`;};

// gói biểu tượng macOS: 16 và 32 px dạng ARGB nén RLE (như iconutil), còn lại PNG
const argb = (px) => { const out = [Buffer.from('ARGB')]; for (const c of [3, 0, 1, 2]) { const n = px.length / 4; for (let i = 0; i < n; i += 128) { const m = Math.min(128, n - i), b = Buffer.alloc(m + 1); b[0] = m - 1; for (let j = 0; j < m; j++) b[j + 1] = px[(i + j) * 4 + c]; out.push(b); } } return Buffer.concat(out); };
const icns = (parts) => { const ch = parts.map(([t, d]) => { const h = Buffer.alloc(8); h.write(t, 'latin1'); h.writeUInt32BE(d.length + 8, 4); return Buffer.concat([h, d]); }), b = Buffer.concat(ch), h = Buffer.alloc(8); h.write('icns'); h.writeUInt32BE(b.length + 8, 4); return Buffer.concat([h, b]); };
const ico = (list) => { const h = Buffer.alloc(6 + 16 * list.length); h.writeUInt16LE(1, 2); h.writeUInt16LE(list.length, 4); let at = h.length; list.forEach(([z, d], i) => { const o = 6 + 16 * i; h[o] = h[o + 1] = z & 255; h.writeUInt16LE(1, o + 4); h.writeUInt16LE(32, o + 6); h.writeUInt32LE(d.length, o + 8); h.writeUInt32LE(at, o + 12); at += d.length; }); return Buffer.concat([h, ...list.map((x) => x[1])]); };

if (require.main !== module) module.exports = { draw };
else (async () => {
  const st = process.argv[2] || 'A', out = path.resolve(__dirname, '../src-tauri/icons/files'), b = await chromium.launch(), p = await b.newPage();
  fs.mkdirSync(out, { recursive: true });
  // size: cỡ dùng để chọn bản vẽ; k: số điểm ảnh trên một đơn vị (màn hình Retina = 2)
  const shot = (app, size, k = 1) => p.evaluate(async ([svg, z]) => {
    await document.fonts.ready; const im = new Image(); im.src = 'data:image/svg+xml;charset=utf-8,' + encodeURIComponent(svg); await im.decode();
    const c = document.createElement('canvas'); c.width = c.height = z; const g = c.getContext('2d'); g.drawImage(im, 0, 0, z, z);
    return { png: c.toDataURL('image/png').split(',')[1], px: z <= 32 ? [...g.getImageData(0, 0, z, z).data] : null };
  }, [draw(st, app, size).replace(/width="\d+" height="\d+">/, `width="${size * k}" height="${size * k}">`), size * k]).then((r) => ({ png: Buffer.from(r.png, 'base64'), px: r.px }));
  for (const [app, name] of [['w', 'writer'], ['s', 'sheet'], ['p', 'slide']]) {
    const P = async (z, k) => (await shot(app, z, k)).png;
    fs.writeFileSync(`${out}/${name}.icns`, icns([['ic04', argb((await shot(app, 16)).px)], ['ic11', await P(16, 2)], ['ic05', argb((await shot(app, 32)).px)], ['ic12', await P(32, 2)], ['ic07', await P(128)], ['ic13', await P(128, 2)], ['ic08', await P(256)], ['ic14', await P(256, 2)], ['ic09', await P(512)], ['ic10', await P(512, 2)]]));
    const l = []; for (const z of [16, 20, 24, 32, 40, 48, 64, 128, 256]) l.push([z, await P(z)]); fs.writeFileSync(`${out}/${name}.ico`, ico(l));
  }
  await b.close();
})();
