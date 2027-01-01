// chụp heap, tìm đường giữ ngắn nhất tới các nút tách rời
const fs=require('fs');
exports.take=async(ctx,page,f)=>{const c=await ctx.newCDPSession(page);await c.send('HeapProfiler.collectGarbage');await c.send('HeapProfiler.collectGarbage');const w=fs.createWriteStream(f);c.on('HeapProfiler.addHeapSnapshotChunk',(m)=>w.write(m.chunk));await c.send('HeapProfiler.takeHeapSnapshot',{reportProgress:false});await new Promise(r=>w.end(r));await c.detach();};
if(require.main===module){
 const s=JSON.parse(fs.readFileSync(process.argv[2]));const re=new RegExp(process.argv[3]);const M=+(process.argv[4]||6);
 const nf=s.snapshot.meta.node_fields,ef=s.snapshot.meta.edge_fields,NT=s.snapshot.meta.node_types[0],ET=s.snapshot.meta.edge_types[0];
 const N=nf.length,E=ef.length,n=s.nodes,e=s.edges,S=s.strings,nc=n.length/N;const iT=nf.indexOf('type'),iN=nf.indexOf('name'),iC=nf.indexOf('edge_count');
 const first=new Uint32Array(nc+1);let p=0;for(let i=0;i<nc;i++){first[i]=p;p+=n[i*N+iC];}first[nc]=p;
 const par=new Int32Array(nc).fill(-1),pe=new Int32Array(nc);const q=[0];par[0]=0;
 for(let h=0;h<q.length;h++){const u=q[h];for(let k=first[u];k<first[u+1];k++){const t=ET[e[k*E]];if(t==='weak')continue;const v=e[k*E+2]/N;const nm=t==='element'||t==='hidden'?String(e[k*E+1]):S[e[k*E+1]];if(/part of key .* -> value .* pair in WeakMap/.test(nm)&&0)continue;if(par[v]<0){par[v]=u;pe[v]=k;q.push(v);}}}
 let c=0;const seen=new Set();for(let i=0;i<nc&&c<M;i++){const nm=S[n[i*N+iN]];if(!re.test(nm)||par[i]<0)continue;const path=[];let v=i;while(v){const k=pe[v];const t=ET[e[k*E]];path.push((t==='element'||t==='hidden'?'['+e[k*E+1]+']':'.'+S[e[k*E+1]].slice(0,60))+' → '+S[n[v*N+iN]].slice(0,70));v=par[v];}path.reverse();const key=path.slice(0,6).join();if(seen.has(key))continue;seen.add(key);c++;console.log('---',nm.slice(0,60),path.length);console.log(path.slice(0,30).join('\n'));}
}
