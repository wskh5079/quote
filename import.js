/* 견적서 파일 읽기: 한글(hwp·hwpx), 워드(docx), PDF → 표가 살아 있는 HTML로 바꿔요. 파일은 이 기기 안에서만 읽고 어디에도 보내지 않아요. */
window.QImport=(()=>{
const E=s=>String(s).replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]));
const err=m=>Object.assign(new Error(m),{user:true});
const P=t=>t.split('\n').map(x=>`<p>${E(x)}</p>`).join('');
async function inflate(u8){if(typeof DecompressionStream!=='function')throw err('이 브라우저는 오래돼서 이 파일을 읽지 못해요. 크롬을 최신으로 올려 주세요.');
  const r=new Blob([u8]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader(),out=[];let n=0;
  try{for(;;){const {done,value}=await r.read();if(done)break;out.push(value);n+=value.length;if(n>8e7)throw err('파일이 너무 커요.')}}catch(e){if(e.user)throw e;if(!n)throw err('파일이 손상된 것 같아요.')}
  const o=new Uint8Array(n);let p=0;for(const c of out){o.set(c,p);p+=c.length}return o}
/* ── zip (docx·hwpx) ── */
async function unzip(u8,want){const d=new DataView(u8.buffer,u8.byteOffset,u8.byteLength);let e=-1;for(let i=u8.length-22;i>=Math.max(0,u8.length-66000);i--)if(d.getUint32(i,true)===0x06054b50){e=i;break}
  if(e<0)throw err('파일을 열 수 없어요. 손상됐거나 암호가 걸린 파일일 수 있어요.');
  const n=d.getUint16(e+10,true),R={};let p=d.getUint32(e+16,true);
  for(let i=0;i<n&&p+46<=u8.length&&d.getUint32(p,true)===0x02014b50;i++){const m=d.getUint16(p+10,true),cs=d.getUint32(p+20,true),nl=d.getUint16(p+28,true),xl=d.getUint16(p+30,true),cl=d.getUint16(p+32,true),lo=d.getUint32(p+42,true),nm=new TextDecoder().decode(u8.subarray(p+46,p+46+nl));
    if(want.test(nm)){const s=lo+30+d.getUint16(lo+26,true)+d.getUint16(lo+28,true),raw=u8.subarray(s,s+cs);R[nm]=new TextDecoder().decode(m===0?raw:await inflate(raw))}
    p+=46+nl+xl+cl}return R}
const xml=s=>{const x=new DOMParser().parseFromString(s,'application/xml');if(x.getElementsByTagName('parsererror').length)throw err('파일 내용이 손상된 것 같아요.');return x};
const kids=(n,...t)=>[...n.children].filter(c=>t.includes(c.localName));
/* ── 워드 ── */
async function docx(u8){const z=await unzip(u8,/^word\/document\.xml$/),s=z['word/document.xml'];if(!s)throw err('워드 파일이 아니에요. .doc(옛 워드)이면 워드에서 열어 .docx로 다시 저장해 주세요.');
  const para=p=>{let o='';const w=n=>{for(const c of n.children){const t=c.localName;if(t==='t')o+=c.textContent;else if(t==='tab')o+=' ';else if(t==='br'||t==='cr')o+='\n';else if(t==='del'||t==='pPr'||t==='rPr'||t==='instrText'||t==='Fallback')continue;else if(t==='txbxContent'){o+='\n';kids(c,'p').forEach(q=>{o+=para(q)+'\n'})}else w(c)}};w(p);return o};
  const body=n=>{let h='';for(const c of n.children){if(c.localName==='p')h+=P(para(c));else if(c.localName==='tbl')h+='<table>'+kids(c,'tr').map(r=>'<tr>'+cells(r).map(t=>'<td>'+body(t)+'</td>').join('')+'</tr>').join('')+'</table>';else if(c.localName==='sdt')kids(c,'sdtContent').forEach(x=>{h+=body(x)})}return h};
  const cells=r=>[...r.children].flatMap(c=>c.localName==='tc'?[c]:c.localName==='sdt'?kids(c,'sdtContent').flatMap(cells):[]).filter(c=>{const v=[...c.children].find(x=>x.localName==='tcPr'),m=v&&[...v.children].find(x=>x.localName==='vMerge');return !m||m.getAttribute('w:val')==='restart'});
  return body(kids(xml(s).documentElement,'body')[0])}
/* ── 한글 새 형식(hwpx) ── */
async function hwpx(u8){const z=await unzip(u8,/^Contents\/section\d+\.xml$/),k=Object.keys(z).sort((a,b)=>+a.match(/\d+/)[0]-+b.match(/\d+/)[0]);if(!k.length)throw err('한글 파일 내용을 찾지 못했어요. 암호가 걸린 파일일 수 있어요.');
  const paras=n=>kids(n,'p').map(para).join('');
  const para=p=>{let o='',h='';const flush=()=>{if(o.trim())h+=P(o);o=''};const w=n=>{for(const c of n.childNodes){if(c.nodeType===3){if(n.localName==='t')o+=c.nodeValue;continue}if(c.nodeType!==1)continue;const t=c.localName;
      if(t==='tbl'){flush();h+='<table>'+kids(c,'tr').map(r=>'<tr>'+kids(r,'tc').map(x=>'<td>'+kids(x,'subList').map(paras).join('')+'</td>').join('')+'</tr>').join('')+'</table>'}
      else if(t==='lineBreak')o+='\n';else if(t==='tab'||t==='nbSpace'||t==='fwSpace')o+=' ';else if(t==='subList'){flush();h+=paras(c)}else if(t==='linesegarray'||t==='secPr')continue;else w(c)}};w(p);flush();return h||'<p></p>'};
  return k.map(n=>paras(xml(z[n]).documentElement)).join('')}
/* ── 한글 옛 형식(hwp 5.0) ── */
function cfb(u8){const d=new DataView(u8.buffer,u8.byteOffset,u8.byteLength),ss=1<<d.getUint16(30,true),ms=1<<d.getUint16(32,true),cut=d.getUint32(56,true),off=i=>(i+1)*ss,END=0xFFFFFFFA;
  const fatS=[];for(let i=0;i<109;i++){const v=d.getUint32(76+i*4,true);if(v<END)fatS.push(v)}
  let x=d.getUint32(68,true),g=0;while(x<END&&g++<5000){for(let i=0;i<ss/4-1;i++){const v=d.getUint32(off(x)+i*4,true);if(v<END)fatS.push(v)}x=d.getUint32(off(x)+ss-4,true)}
  const nx=i=>{const f=fatS[Math.floor(i/(ss/4))];return f===undefined?0xFFFFFFFE:d.getUint32(off(f)+(i%(ss/4))*4,true)};
  const chain=(s,next,lim)=>{const r=[];while(s<END&&r.length<lim){r.push(s);s=next(s)}return r};
  const read=(s,size)=>{const c=chain(s,nx,u8.length/ss+2),o=new Uint8Array(c.length*ss);c.forEach((k,i)=>o.set(u8.subarray(off(k),off(k)+ss),i*ss));return size==null?o:o.subarray(0,size)};
  const dir=read(d.getUint32(48,true)),dd=new DataView(dir.buffer,dir.byteOffset,dir.byteLength),ent=[];
  for(let p=0;p+128<=dir.length;p+=128){const nl=dd.getUint16(p+64,true);let nm='';for(let i=0;i<nl/2-1;i++)nm+=String.fromCharCode(dd.getUint16(p+i*2,true));ent.push({nm,t:dir[p+66],l:dd.getUint32(p+68,true),r:dd.getUint32(p+72,true),c:dd.getUint32(p+76,true),s:dd.getUint32(p+116,true),z:dd.getUint32(p+120,true)})}
  const mfat=read(d.getUint32(60,true)),mv=new DataView(mfat.buffer,mfat.byteOffset,mfat.byteLength),mini=read(ent[0].s,ent[0].z),mnx=i=>i*4+4<=mfat.length?mv.getUint32(i*4,true):0xFFFFFFFE;
  const get=e=>{if(e.z>=cut)return read(e.s,e.z);const c=chain(e.s,mnx,mini.length/ms+2),o=new Uint8Array(c.length*ms);c.forEach((k,i)=>o.set(mini.subarray(k*ms,k*ms+ms),i*ms));return o.subarray(0,e.z)};
  const F={},seen=new Set(),walk=(i,pre)=>{if(i>=ent.length||seen.has(i))return;seen.add(i);const e=ent[i];walk(e.l,pre);walk(e.r,pre);if(e.t===2)F[pre+e.nm]=()=>get(e);else if(e.t===1)walk(e.c,pre+e.nm+'/')};walk(ent[0].c,'');return F}
async function hwp(u8){let F;try{F=cfb(u8)}catch(e){throw err('한글 파일을 열 수 없어요. 손상된 파일일 수 있어요.')}
  if(!F.FileHeader)throw err('한글 97 이전의 옛 파일이에요. 한글에서 열어 다시 저장해 주세요.');
  const fl=F.FileHeader()[36];if(fl&2)throw err('암호가 걸린 한글 파일이에요. 암호를 풀고 저장한 다음 올려 주세요.');if(fl&4)throw err('배포용(읽기 전용) 한글 파일이라 읽을 수 없어요. 일반 문서로 저장해 주세요.');
  const secs=Object.keys(F).filter(k=>/^BodyText\/Section\d+$/.test(k)).sort((a,b)=>+a.match(/\d+/)[0]-+b.match(/\d+/)[0]);let html='';
  for(const s of secs){const raw=F[s](),b=fl&1?await inflate(raw):raw,v=new DataView(b.buffer,b.byteOffset,b.byteLength),root={lv:-1,k:[]},st=[root];
    for(let p=0;p+4<=b.length;){const h=v.getUint32(p,true);let z=h>>>20;p+=4;if(z===0xFFF){if(p+4>b.length)break;z=v.getUint32(p,true);p+=4}const n={tag:h&1023,lv:h>>>10&1023,p,z:Math.min(z,b.length-p),k:[]};p+=z;while(st[st.length-1].lv>=n.lv)st.pop();st[st.length-1].k.push(n);st.push(n)}
    const paras=a=>a.filter(n=>n.tag===66).map(para).join('');
    const ctrl=c=>{const id=c.z>=4?v.getUint32(c.p,true):0;
      if(id===0x74626c20){const rows=new Map();let cell=null;for(const n of c.k){if(n.tag===72&&n.z>=16){cell={r:v.getUint16(n.p+10,true),c:v.getUint16(n.p+8,true),a:[...n.k]};if(!rows.has(cell.r))rows.set(cell.r,[]);rows.get(cell.r).push(cell)}else if(n.tag===66&&cell)cell.a.push(n)}
        return '<table>'+[...rows.keys()].sort((a,b)=>a-b).map(r=>'<tr>'+rows.get(r).sort((a,b)=>a.c-b.c).map(x=>'<td>'+paras(x.a)+'</td>').join('')+'</tr>').join('')+'</table>'}
      if(id===0x67736f20){let o='';const w=n=>{for(const x of n.k){if(x.tag===66)o+=para(x);else w(x)}};w(c);return o}return ''};
    const para=n=>{let o='',h='';const flush=()=>{if(o.trim())h+=P(o);o=''},cs=n.k.filter(x=>x.tag===71),t=n.k.find(x=>x.tag===67);let ci=0;
      if(t)for(let i=0;i+2<=t.z;i+=2){const ch=v.getUint16(t.p+i,true);if(ch>=32){o+=String.fromCharCode(ch);continue}if(ch===10)o+='\n';else if(ch===13||ch===0)continue;else if(ch>=24)o+=ch===24?'-':' ';else{if(ch===9)o+=' ';else if([1,2,3,11,12,14,15,16,17,18,21,22,23].includes(ch)){const c=cs[ci++];if(ch===11&&c){const x=ctrl(c);if(x){flush();h+=x}}}i+=14}}
      flush();return h};
    html+=paras(root.k)}
  return html}
/* ── PDF ── 글자 위치와 표 선으로 칸을 되살려요 */
let PJ=null;
async function pdfLib(){if(PJ)return PJ;const L=await import('./pdf.min.mjs');L.GlobalWorkerOptions.workerSrc=new URL('pdf.worker.min.mjs',document.baseURI).href;
  if(!window.QCMAPS)await new Promise((ok,no)=>{const s=document.createElement('script');s.src='pdfcmaps.js';s.onload=ok;s.onerror=()=>no(err('PDF 도구를 불러오지 못했어요. 인터넷을 확인해 주세요.'));document.head.appendChild(s)});return PJ=L}
class CMap{async fetch({filename}){const b=window.QCMAPS[String(filename).replace(/\.bcmap$/,'')];if(!b)throw new Error('없음 '+filename);const s=atob(b),u=new Uint8Array(s.length);for(let i=0;i<s.length;i++)u[i]=s.charCodeAt(i);return u}}
async function pdf(u8,tick){let L;try{L=await pdfLib()}catch(e){throw e.user?e:err('PDF 도구를 불러오지 못했어요. 인터넷을 확인해 주세요.')}
  let D,K;try{K=L.getDocument({data:u8,BinaryDataFactory:CMap,cMapUrl:'k/',cMapPacked:true,useWorkerFetch:false,isEvalSupported:false,disableFontFace:true,verbosity:0});D=await K.promise}catch(e){throw err(/password/i.test(e.name+e.message)?'암호가 걸린 PDF예요. 암호를 풀고 올려 주세요.':'PDF를 열 수 없어요. 손상된 파일일 수 있어요.')}
  let html='',chars=0;const ROWS=[];const N=Math.min(D.numPages,30);
  for(let pn=1;pn<=N;pn++){tick&&tick(pn,N);const pg=await D.getPage(pn),tc=await pg.getTextContent({disableNormalization:false}),it=tc.items.filter(x=>x.str&&x.str.trim()).map(x=>{const h=Math.hypot(x.transform[2],x.transform[3])||x.height||10;return {s:x.str,x:x.transform[4],y:x.transform[5],w:x.width,h}});chars+=it.reduce((a,x)=>a+x.s.length,0);
    const {H,V}=await rules(L,pg),cells=new Map(),free=[];
    for(const t of it){const cx=t.x+Math.min(t.w,t.h)/2,cy=t.y+t.h*.35;let l=-1,r=1e9,b=-1,tp=1e9;for(const [x,a,z] of V)if(a-2<=cy&&cy<=z+2){if(x<=cx&&x>l)l=x;if(x>cx&&x<r)r=x}for(const [y,a,z] of H)if(a-2<=cx&&cx<=z+2){if(y<=cy&&y>b)b=y;if(y>cy&&y<tp)tp=y}
      const os=b<0&&tp<1e9&&l>=0&&r<1e9,ct=tp>=1e9&&b>=0&&l>=0&&r<1e9;if(os)b=-5;if(ct)tp=9999; /* 쪽 끝에서 열린 칸 */
      if((b>=0||os)&&tp<1e9&&(l>=0||r<1e9)){const k=[l,r,b,tp].map(Math.round).join();if(!cells.has(k))cells.set(k,{l,r,tp,b,os,ct,a:[]});cells.get(k).a.push(t)}else free.push(t)}
    const blocks=[...cells.values()].map(c=>({y:c.tp,x:c.l,r:c.r,os:c.os,ct:c.ct,cell:1,t:flow(c.a,c.r,c.l)})),fl=linesOf(free);fl.forEach(l=>blocks.push({y:l.y+l.h,x:l.x,t:l.t}));
    blocks.sort((a,b)=>Math.abs(a.y-b.y)>3?b.y-a.y:a.x-b.x);
    /* 쪽이 바뀌며 잘린 줄: 맨 앞 칸이 비어 있고 칸 너비가 같으면 앞쪽 줄에 이어 붙임 */
    const last=pn>1&&ROWS.length&&ROWS[ROWS.length-1].c?ROWS[ROWS.length-1].c:null,rows=[];let row=[];const flush=()=>{if(row.length)rows.push({c:row});row=[]};
    for(const b of blocks){if(b.cell){if(row.length&&Math.abs(row[0].y-b.y)>3)flush();row.push(b)}else{flush();const cs=b.t.split('\t').filter(x=>x.trim());rows.push(cs.length>1?{c:cs.map(t=>({t,x:-9}))}:{p:b.t})}}flush();
    if(pn>1&&rows.length){const op=ROWS.filter(r=>r.c).slice(-8).flatMap(r=>r.c).filter(c=>c.os);rows.forEach(r=>{if(!r.c)return;r.c=r.c.filter(c=>{if(!c.ct)return true;const q=op.find(q=>Math.abs(q.x-c.x)<4&&Math.abs(q.r-c.r)<4);if(!q)return true;q.t+='\n'+c.t;q.os=c.os;return false})})}
    for(let i=rows.length-1;i>=0;i--)if(rows[i].c&&!rows[i].c.length)rows.splice(i,1);
    const ft=rows.findIndex(r=>r.c&&r.c[0].x>=0);
    if(last&&ft>=0&&ft<2){const lr=ROWS.filter(r=>r.c).slice(-6).flatMap(r=>r.c),minX=Math.min(...lr.filter(c=>c.x>=0).map(c=>c.x)),r=rows[ft];
      if(r.c[0].x>minX+8){const ok=r.c.every(c=>lr.some(q=>Math.abs(q.x-c.x)<4&&Math.abs(q.r-c.r)<4));if(ok){r.c.forEach(c=>{const q=lr.filter(q=>Math.abs(q.x-c.x)<4&&Math.abs(q.r-c.r)<4).pop();q.t+='\n'+c.t});rows.splice(ft,1)}}}
    ROWS.push(...rows);pg.cleanup()}
  html=ROWS.map(r=>r.c?'<table><tr>'+r.c.map(c=>'<td>'+P(c.t)+'</td>').join('')+'</tr></table>':P(r.p)).join('');
  try{K.destroy()}catch(e){}
  if(chars<30)throw err('글자가 없는 PDF예요(사진·스캔). 이 앱에서 만든 견적서 PDF도 그림이라 읽을 수 없어요. 앱에서 만든 견적은 ‘지난 견적 불러와서 시작’이나 복원용 파일을 쓰세요.');return html}
function linesOf(a){const L=[];a.slice().sort((p,q)=>q.y-p.y||p.x-q.x).forEach(t=>{const l=L.find(l=>Math.abs(l.y-t.y)<Math.max(l.h,t.h)*.45);if(l)l.a.push(t);else L.push({y:t.y,h:t.h,a:[t]})});
  L.forEach(l=>{l.a.sort((p,q)=>p.x-q.x);l.x=l.a[0].x;let s='',e=null;for(const t of l.a){if(e!=null){const g=t.x-e;s+=g>t.h*2.2?'\t':g>t.h*.18&&!/\s$/.test(s)&&!/^\s/.test(t.s)?' ':''}s+=t.s;e=t.x+t.w}l.t=s.trim()});return L}
/* 칸 끝까지 찬 줄은 다음 줄과 이어진 문장으로 봐요 */
const flow=(a,R,X)=>{const L=linesOf(a);L.wd=R-(X>=0?X:-1e9);let o='';L.forEach((l,i)=>{const t=l.t.replace(/\t/g,' '),pv=L[i-1];if(!pv){o=t;return}
  const e=pv.a[pv.a.length-1],nar=L.wd<l.h*9,full=R<1e8&&(!nar||t.length<2)&&R-(e.x+e.w)<l.h*1.75&&pv.y-l.y<l.h*2.1,head=/^([▶■□◆◇●○•·※*☆★\-–]|\d+[.)]|제\s*\d+|\(\d|\d{1,2}:\d\d|[가-힣]{1,3}\s*[:：;])/.test(t);
  o+=full&&!head?((/[ ]$/.test(e.s)||/[A-Za-z0-9,.)]$/.test(pv.t)&&/^[A-Za-z(]/.test(t)||/[,.]$/.test(pv.t))?' ':'')+t:'\n'+t});return o};
async function rules(L,pg){const H=[],V=[],O=L.OPS,ol=await pg.getOperatorList();let m=[1,0,0,1,0,0];const st=[],mul=(a,b)=>[a[0]*b[0]+a[2]*b[1],a[1]*b[0]+a[3]*b[1],a[0]*b[2]+a[2]*b[3],a[1]*b[2]+a[3]*b[3],a[0]*b[4]+a[2]*b[5]+a[4],a[1]*b[4]+a[3]*b[5]+a[5]],T=(x,y)=>[m[0]*x+m[2]*y+m[4],m[1]*x+m[3]*y+m[5]];
  const seg=(p,q)=>{const dx=Math.abs(p[0]-q[0]),dy=Math.abs(p[1]-q[1]);if(dy<1.6&&dx>6)H.push([(p[1]+q[1])/2,Math.min(p[0],q[0]),Math.max(p[0],q[0])]);else if(dx<1.6&&dy>4)V.push([(p[0]+q[0])/2,Math.min(p[1],q[1]),Math.max(p[1],q[1])])};
  const path=d=>{let c=null,s=null;for(let i=0;i<d.length;){const o=d[i++];if(o===0){c=s=T(d[i],d[i+1]);i+=2}else if(o===1){const q=T(d[i],d[i+1]);i+=2;if(c)seg(c,q);c=q}else if(o===2){c=T(d[i+4],d[i+5]);i+=6}else if(o===3){c=T(d[i+2],d[i+3]);i+=4}else if(o===4){if(c&&s)seg(c,s);c=s}else break}};
  ol.fnArray.forEach((f,i)=>{const a=ol.argsArray[i];if(f===O.save)st.push(m);else if(f===O.restore)m=st.pop()||m;else if(f===O.transform)m=mul(m,a);else if(f===O.paintFormXObjectBegin){st.push(m);if(a&&a[0])m=mul(m,a[0])}else if(f===O.paintFormXObjectEnd)m=st.pop()||m;
    else if(f===O.constructPath){const op=a[0];if(op===O.endPath||op===O.clip||op===O.eoClip)return;const d=Array.isArray(a[1])?a[1][0]:a[1];if(d&&d.length)path(d)}});return {H,V}}
async function read(file,tick){if(file.size>4e7)throw err('파일이 너무 커요 (40MB까지).');const u8=new Uint8Array(await file.arrayBuffer()),h=[...u8.subarray(0,8)],n=(file.name||'').toLowerCase();
  if(h[0]===0x25&&h[1]===0x50)return pdf(u8,tick);
  if(h[0]===0xD0&&h[1]===0xCF){if(/\.doc$/.test(n))throw err('옛 워드(.doc) 파일이에요. 워드에서 열어 .docx나 PDF로 저장한 다음 올려 주세요.');return hwp(u8)}
  if(h[0]===0x50&&h[1]===0x4B)return /\.hwpx$/.test(n)?hwpx(u8):/\.docx$/.test(n)?docx(u8):docx(u8).catch(()=>hwpx(u8));
  if(/\.(txt|csv)$/.test(n))return P(new TextDecoder().decode(u8));
  if(new TextDecoder('latin1').decode(u8.subarray(0,17)).startsWith('HWP Document File'))throw err('한글 97 이전의 옛 파일이에요. 한글에서 열어 다시 저장해 주세요.');
  throw err('한글(hwp·hwpx), 워드(docx), PDF 파일만 읽을 수 있어요.')}
return {read}})();
