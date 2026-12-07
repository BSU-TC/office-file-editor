/* pdf.js: PDF viewing (pdf.js) and editing (pdf-lib). Edits are kept as a list of operations and drawn into the PDF on save. */
const PDF_LIBS=['https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js','https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js','https://cdnjs.cloudflare.com/ajax/libs/pdf-lib/1.17.1/pdf-lib.min.js'];
let pdfLibsP=null;
function loadScript(src){return new Promise((res,rej)=>{const s=document.createElement('script');s.src=src;s.onload=res;s.onerror=()=>rej(new Error('load '+src));document.head.appendChild(s)})}
function pdfLibs(){if(!pdfLibsP)pdfLibsP=(async()=>{for(const s of PDF_LIBS)await loadScript(s);pdfjsLib.GlobalWorkerOptions.workerSrc=PDF_LIBS[1]})().catch(e=>{pdfLibsP=null;throw e});return pdfLibsP}

let PD=null;
const PDV={tool:'edit',size:14,bold:false,cur:null,selOp:null,g:null,els:new Map(),W:0};
const PU={st:[],rd:[],t:0,k:''};
const famCss=f=>f==='serif'?'"Times New Roman",Times,serif':f==='monospace'?'"Courier New",Courier,monospace':'Helvetica,Arial,"Malgun Gothic","Apple SD Gothic Neo",sans-serif';
const pgById=id=>PD.pages.find(p=>p.id===id);
const opById=id=>PD.ops.find(o=>o.id===id);
const hexRgb=h=>{h=(h||'#000000').replace('#','');return PDFLib.rgb(parseInt(h.substr(0,2),16)/255,parseInt(h.substr(2,2),16)/255,parseInt(h.substr(4,2),16)/255)};
const dataBytes=u=>{const b=atob(u.split(',')[1]);const a=new Uint8Array(b.length);for(let i=0;i<b.length;i++)a[i]=b.charCodeAt(i);return a};
const famOf=s=>/serif/i.test(s)&&!/sans/i.test(s)?'serif':/mono/i.test(s)?'monospace':'sans-serif';

/* ---------- open ---------- */
async function loadPdf(buf,name,resume){
  say('laptop',t('opening'),true);
  try{await pdfLibs()}catch(e){return fail(t('pLoadFail'))}
  for(const u of (S&&S.urls)||[])URL.revokeObjectURL(u);
  S={kind:'pdf',name,buf,docs:new Map(),touched:new Set(),bins:new Map(),media:new Map(),urls:[]};U.st=[];U.rd=[];PU.st=[];PU.rd=[];XS=null;SL=null;PDV.selOp=null;PDV.tool='edit';
  PD={docs:[buf,...((resume&&resume.extra)||[])],js:[],pages:[],ops:[],form:{},images:{},seq:1};
  for(const b of PD.docs)PD.js.push(await pdfjsLib.getDocument({data:new Uint8Array(b.slice(0))}).promise);
  PD.meta={title:'',lang:''};PD.tagged=false;
  try{const d=await PDFLib.PDFDocument.load(buf.slice(0),{ignoreEncryption:true,updateMetadata:false});PD.encrypted=d.isEncrypted;PD.meta.title=d.getTitle()||'';const lg=d.catalog.lookup(PDFLib.PDFName.of('Lang'));PD.meta.lang=lg&&lg.decodeText?lg.decodeText():'';PD.tagged=!!d.catalog.get(PDFLib.PDFName.of('StructTreeRoot'))}catch(e){PD.encrypted=false}
  PD.meta0=JSON.stringify(PD.meta);
  if(resume&&resume.state){const s=JSON.parse(resume.state);Object.assign(PD,{pages:s.pages,ops:s.ops,form:s.form,seq:s.seq,images:resume.images||{}});if(s.meta)PD.meta=s.meta}
  else PD.pages=Array.from({length:PD.js[0].numPages},(_,i)=>({id:PD.seq++,src:{d:0,i},rot:0}));
  setupEditor('pdf',name);setTool('edit');
  await renderPdf();updUndo();count();
  say(PD.encrypted?'question':'present',PD.encrypted?t('pdfEncrypted'):t('opened',{n:name}),PD.encrypted);
}

/* ---------- render ---------- */
let pdfIO=null,pdfVis=null;
async function renderPdf(){
  const y=scrollY;view.innerHTML='';PDV.els=new Map();if(pdfIO)pdfIO.disconnect();if(pdfVis)pdfVis.disconnect();
  const doc=document.createElement('div');doc.className='pdfDoc';view.appendChild(doc);
  PDV.W=Math.min(900,Math.floor(doc.getBoundingClientRect().width||900));
  const n=PD.pages.length;
  PD.pages.forEach((pg,k)=>{const el=document.createElement('div');el.className='pdfPageWrap';el.dataset.id=pg.id;
    el.innerHTML='<div class="slideHd"><b>'+esc(t('page',{n:k+1}))+'</b>'+[['rot','pgRot',false],['up','slUp',k===0],['down','slDown',k===n-1],['dup','slDup',false],['del','slDel',false]].map(([op,key,dis])=>'<button type="button" data-pop="'+op+'" data-id="'+pg.id+'"'+(dis?' disabled':'')+'>'+esc(t(key))+'</button>').join('')+'</div><div class="pdfPage"><canvas></canvas><div class="pov"></div></div>';
    doc.appendChild(el);PDV.els.set(pg.id,el)});
  for(const pg of PD.pages){const p=await PD.js[pg.src.d].getPage(pg.src.i+1);const rot=(p.rotate+pg.rot)%360;const v1=p.getViewport({scale:1,rotation:rot});const vp=p.getViewport({scale:PDV.W/v1.width,rotation:rot});
    Object.defineProperty(pg,'_p',{value:p,writable:true,configurable:true,enumerable:false});Object.defineProperty(pg,'_vp',{value:vp,writable:true,configurable:true,enumerable:false});Object.defineProperty(pg,'_R',{value:rot,writable:true,configurable:true,enumerable:false});
    const box=PDV.els.get(pg.id).querySelector('.pdfPage');box.style.width=vp.width+'px';box.style.height=vp.height+'px';drawOverlay(pg)}
  pdfIO=new IntersectionObserver(es=>{for(const e of es)if(e.isIntersecting)drawPage(+e.target.dataset.id)},{rootMargin:'800px 0px'});
  pdfVis=new IntersectionObserver(es=>{for(const e of es)if(e.isIntersecting&&e.intersectionRatio>.3)PDV.cur=+e.target.dataset.id},{threshold:[.3,.6]});
  for(const el of PDV.els.values()){pdfIO.observe(el);pdfVis.observe(el)}
  if(!PDV.cur||!pgById(PDV.cur))PDV.cur=PD.pages[0]&&PD.pages[0].id;
  scrollTo(0,y);setTool(PDV.tool);
}
async function drawPage(id){const pg=pgById(id),el=PDV.els.get(id);if(!pg||!el||el.dataset.drawn)return;el.dataset.drawn='1';
  const vp=pg._vp,cv=el.querySelector('canvas'),dpr=Math.min(2,window.devicePixelRatio||1);cv.width=Math.floor(vp.width*dpr);cv.height=Math.floor(vp.height*dpr);
  try{await pg._p.render({canvasContext:cv.getContext('2d'),viewport:vp,transform:[dpr,0,0,dpr,0,0]}).promise}catch(e){}
  try{await pageLines(pg)}catch(e){}
  try{if(!pg._annots)Object.defineProperty(pg,'_annots',{value:(await pg._p.getAnnotations()).filter(a=>a.subtype==='Widget'&&a.fieldName&&!a.readOnly&&['Tx','Btn','Ch'].includes(a.fieldType)&&!a.pushButton),writable:true,configurable:true,enumerable:false})}catch(e){}
  drawOverlay(pg)}
function hid(o,k,v){Object.defineProperty(o,k,{value:v,writable:true,configurable:true,enumerable:false});return v}
async function pageLines(pg){if(pg._lines)return pg._lines;const tc=await pg._p.getTextContent();const lines=[];let cur=null;
  for(const it of tc.items){if(!it.str||!it.transform)continue;const tr=it.transform,size=Math.hypot(tr[2],tr[3])||Math.hypot(tr[0],tr[1]),ang=Math.atan2(tr[1],tr[0]);
    if(cur&&Math.abs(ang-cur.ang)<.02&&Math.abs(size-cur.size)<cur.size*.35){const dx=tr[4]-cur.x,dy=tr[5]-cur.y,al=dx*Math.cos(ang)+dy*Math.sin(ang),pe=-dx*Math.sin(ang)+dy*Math.cos(ang);
      if(Math.abs(pe)<size*.35&&al>=cur.w-size*.6&&al<=cur.w+size*1.2){if(al-cur.w>size*.15&&!/\s$/.test(cur.text)&&!/^\s/.test(it.str))cur.text+=' ';cur.text+=it.str;cur.w=Math.max(cur.w,al+it.width);continue}}
    if(cur)lines.push(cur);cur={x:tr[4],y:tr[5],ang,size,w:it.width,text:it.str,fam:famOf((tc.styles[it.fontName]||{}).fontFamily||''),fontName:it.fontName}}
  if(cur)lines.push(cur);
  const out=lines.map(l=>({...l,text:l.text.replace(/\s+$/,'')})).filter(l=>l.text.trim());
  out.forEach((l,k)=>{l.key='L'+k;try{const f=pg._p.commonObjs.get(l.fontName);l.bold=/bold|black|heavy|semibold|demi/i.test(f&&f.name||'')}catch(e){l.bold=false}});
  return hid(pg,'_lines',out)}
function sampleLine(pg,l){const el=PDV.els.get(pg.id),cv=el&&el.querySelector('canvas');const res={fg:'#000000',bg:'#ffffff'};if(!cv||!cv.width)return res;
  const vp=pg._vp,d=[Math.cos(l.ang),Math.sin(l.ang)],pp=[-Math.sin(l.ang),Math.cos(l.ang)],s=l.size;
  const pts=[[0,-.2],[l.w,-.2],[0,.85],[l.w,.85]].map(([a,b])=>vp.convertToViewportPoint(l.x+d[0]*a+pp[0]*b*s,l.y+d[1]*a+pp[1]*b*s));
  const dpr=cv.width/vp.width,x0=Math.max(0,Math.floor(Math.min(...pts.map(p=>p[0]))*dpr)),y0=Math.max(0,Math.floor(Math.min(...pts.map(p=>p[1]))*dpr)),x1=Math.min(cv.width,Math.ceil(Math.max(...pts.map(p=>p[0]))*dpr)),y1=Math.min(cv.height,Math.ceil(Math.max(...pts.map(p=>p[1]))*dpr));
  if(x1-x0<2||y1-y0<2)return res;let data;try{data=cv.getContext('2d').getImageData(x0,y0,x1-x0,y1-y0).data}catch(e){return res}
  const hist=new Map();for(let i=0;i<data.length;i+=4){const k=(data[i]>>3)<<10|(data[i+1]>>3)<<5|(data[i+2]>>3);hist.set(k,(hist.get(k)||0)+1)}
  let bk=0,bn=-1;for(const [k,n] of hist)if(n>bn){bn=n;bk=k}const br=(bk>>10&31)*8+4,bgc=(bk>>5&31)*8+4,bb=(bk&31)*8+4;
  let best=0,fr=0,fg2=0,fb=0;for(let i=0;i<data.length;i+=4){const dd=Math.abs(data[i]-br)+Math.abs(data[i+1]-bgc)+Math.abs(data[i+2]-bb);if(dd>best){best=dd;fr=data[i];fg2=data[i+1];fb=data[i+2]}}
  const hx=(r,g,b)=>'#'+[r,g,b].map(v=>Math.max(0,Math.min(255,v)).toString(16).padStart(2,'0')).join('');
  return{bg:hx(br,bgc,bb),fg:best>90?hx(fr,fg2,fb):'#000000'}}

/* ---------- overlay ---------- */
function dispAngle(vp,x,y,a){const [x0,y0]=vp.convertToViewportPoint(x,y),[x1,y1]=vp.convertToViewportPoint(x+Math.cos(a),y+Math.sin(a));return Math.atan2(y1-y0,x1-x0)}
function drawOverlay(pg){const el=PDV.els.get(pg.id);if(!el||!pg._vp)return;const ov=el.querySelector('.pov'),vp=pg._vp,sc=vp.scale;ov.innerHTML='';ov.dataset.id=pg.id;
  for(const l of pg._lines||[]){const op=PD.ops.find(o=>o.type==='rep'&&o.pid===pg.id&&o.key===l.key);const s=document.createElement('span');s.className='pl'+(op?' done':'');s.dataset.key=l.key;
    const [x0,y0]=vp.convertToViewportPoint(l.x,l.y),fs=l.size*sc,a=dispAngle(vp,l.x,l.y,l.ang);
    s.style.cssText='left:'+x0+'px;top:'+(y0-fs*.9)+'px;font-size:'+fs+'px;line-height:'+(fs*1.15)+'px;min-width:'+(l.w*sc)+'px;transform:rotate('+a+'rad);transform-origin:0 '+(fs*.9)+'px;font-family:'+famCss(l.fam)+';font-weight:'+(l.bold?700:400);
    s.textContent=op?op.text:l.text;if(op){s.style.background=op.bg;s.style.color=op.fg}ov.appendChild(s)}
  for(const a of pg._annots||[]){const r=vp.convertToViewportRectangle(a.rect),L=Math.min(r[0],r[2]),T2=Math.min(r[1],r[3]),W=Math.abs(r[2]-r[0]),H=Math.abs(r[3]-r[1]);let f;const nm=a.fieldName;const v=PD.form[nm];
    if(a.fieldType==='Tx'){f=document.createElement(a.multiLine?'textarea':'input');if(!a.multiLine)f.type='text';f.value=v??(a.fieldValue||'');f.style.fontSize=Math.max(9,Math.min(H*.7,16))+'px'}
    else if(a.fieldType==='Btn'&&a.radioButton){f=document.createElement('input');f.type='radio';f.name='r_'+pg.id+'_'+nm;f.value=a.buttonValue;f.checked=(v??a.fieldValue)===a.buttonValue}
    else if(a.fieldType==='Btn'){f=document.createElement('input');f.type='checkbox';f.checked=v!=null?!!v:!!a.fieldValue&&a.fieldValue!=='Off'}
    else{f=document.createElement('select');for(const o of a.options||[]){const opt=document.createElement('option');opt.value=o.displayValue??o.exportValue;opt.textContent=o.displayValue??o.exportValue;f.appendChild(opt)}const fv=Array.isArray(a.fieldValue)?a.fieldValue[0]:a.fieldValue;f.value=v??fv??''}
    f.className='pf';f.dataset.field=nm;f.style.cssText+='left:'+L+'px;top:'+T2+'px;width:'+W+'px;height:'+H+'px;';ov.appendChild(f)}
  for(const o of PD.ops)if(o.pid===pg.id&&o.type!=='rep')ov.appendChild(opEl(o,pg));
}
function opEl(o,pg){const vp=pg._vp,sc=vp.scale,w=document.createElement('div');w.className='op op-'+o.type+(PDV.selOp===o.id?' sel':'');w.dataset.oid=o.id;
  const hx='<button type="button" class="hx" aria-label="delete">&times;</button>';
  if(o.type==='text'||o.type==='img'){const [x,y]=vp.convertToViewportPoint(o.x,o.y),a=dispAngle(vp,o.x,o.y,o.rot*Math.PI/180);w.style.cssText='left:'+x+'px;top:'+y+'px;transform:rotate('+a+'rad);transform-origin:0 0;';
    if(o.type==='text'){w.innerHTML='<span class="hg" aria-hidden="true"></span>'+hx;const tx=document.createElement('div');tx.className='tx';tx.textContent=o.text;tx.style.cssText='font-size:'+(o.size*sc)+'px;color:'+o.color+';font-weight:'+(o.bold?700:400)+';font-family:'+famCss(o.fam);editable(tx);w.appendChild(tx)}
    else{w.style.width=o.w*sc+'px';w.style.height=o.h*sc+'px';w.innerHTML='<img alt="" src="'+PD.images[o.img]+'">'+hx+'<span class="hr" aria-hidden="true"></span>'}}
  else if(o.type==='note'){const [x,y]=vp.convertToViewportPoint(o.x,o.y),a=dispAngle(vp,o.x,o.y,o.rot*Math.PI/180);w.style.cssText='left:'+x+'px;top:'+y+'px;width:'+(o.w*sc)+'px;transform:rotate('+a+'rad);transform-origin:0 0;';w.innerHTML='<span class="hg" aria-hidden="true"></span>'+hx;const tx=document.createElement('div');tx.className='tx';tx.textContent=o.text;tx.style.cssText='font-size:'+(10*sc)+'px;padding:'+(6*sc)+'px';editable(tx);w.appendChild(tx)}
  else if(o.type==='redact'){const r=vp.convertToViewportRectangle([o.x1,o.y1,o.x2,o.y2]);w.style.cssText='left:'+Math.min(r[0],r[2])+'px;top:'+Math.min(r[1],r[3])+'px;width:'+Math.abs(r[2]-r[0])+'px;height:'+Math.abs(r[3]-r[1])+'px;background:#000';w.innerHTML=hx}
  else if(o.type==='white'||o.type==='hl'){const r=vp.convertToViewportRectangle([o.x1,o.y1,o.x2,o.y2]);w.style.cssText='left:'+Math.min(r[0],r[2])+'px;top:'+Math.min(r[1],r[3])+'px;width:'+Math.abs(r[2]-r[0])+'px;height:'+Math.abs(r[3]-r[1])+'px;background:'+o.color+(o.type==='hl'?';opacity:.4':'');w.innerHTML=hx}
  else if(o.type==='draw'){const pts=o.pts.map(p=>vp.convertToViewportPoint(p[0],p[1])),xs=pts.map(p=>p[0]),ys=pts.map(p=>p[1]),pad=o.w*sc+4,l=Math.min(...xs)-pad,tp=Math.min(...ys)-pad,W=Math.max(...xs)-l+pad,H=Math.max(...ys)-tp+pad;
    w.style.cssText='left:'+l+'px;top:'+tp+'px;width:'+W+'px;height:'+H+'px';w.innerHTML='<svg width="'+W+'" height="'+H+'"><polyline points="'+pts.map(p=>(p[0]-l).toFixed(1)+','+(p[1]-tp).toFixed(1)).join(' ')+'" fill="none" stroke="'+esc(o.color)+'" stroke-width="'+(o.w*sc)+'" stroke-linecap="round" stroke-linejoin="round"/></svg>'+hx}
  return w}
function redrawOverlays(){for(const pg of PD.pages)drawOverlay(pg)}

/* ---------- state, undo ---------- */
const pState=()=>JSON.stringify({pages:PD.pages.map(({id,src,rot})=>({id,src,rot})),ops:PD.ops,form:PD.form,seq:PD.seq,meta:PD.meta});
function pcp(key){const now=Date.now();if(key&&key===PU.k&&now-PU.t<1500){PU.t=now;return}PU.st.push(pState());if(PU.st.length>80)PU.st.shift();PU.rd=[];PU.t=now;PU.k=key||'';updUndo()}
async function pRestore(js){const old=JSON.stringify(PD.pages.map(({id,src,rot})=>({id,src,rot})));const s=JSON.parse(js);PD.ops=s.ops;PD.form=s.form;PD.seq=s.seq;if(s.meta)PD.meta=s.meta;
  if(JSON.stringify(s.pages)!==old){PD.pages=s.pages;await renderPdf()}else redrawOverlays();PU.k='';updUndo();pdfChanged()}
async function pdfUndo(){const s=PU.st.pop();if(!s)return;PU.rd.push(pState());await pRestore(s);say('think',t('undone'))}
async function pdfRedo(){const s=PU.rd.pop();if(!s)return;PU.st.push(pState());await pRestore(s)}
function structChanged(){return PD.pages.length!==PD.js[0].numPages||PD.pages.some((p,i)=>p.src.d!==0||p.src.i!==i)}
function pdfCount(){return PD?PD.ops.length+Object.keys(PD.form).length+(structChanged()||PD.pages.some(p=>p.rot)?1:0)+(JSON.stringify(PD.meta)!==PD.meta0?1:0):0}
function pdfChanged(){S.touched.add('pdf');countSoon();scheduleAuto()}
async function pdfAutoSave(){await IDB.put({kind:'pdf',name:S.name,buf:PD.docs[0],extra:PD.docs.slice(1),state:pState(),images:PD.images,parts:{pdf:1},time:Date.now()})}

/* ---------- tools ---------- */
function setTool(tl){PDV.tool=tl;$$('[data-ptool]').forEach(b=>b.setAttribute('aria-pressed',b.dataset.ptool===tl));$$('#view .pov').forEach(o=>o.className='pov '+tl)}
function ptFrom(e,ov){const r=ov.getBoundingClientRect(),pg=pgById(+ov.dataset.id),f=pg._vp.width/r.width;return[(e.clientX-r.left)*f,(e.clientY-r.top)*f]}
function newText(pg,x,y){const [px,py]=pg._vp.convertToPdfPoint(x,y-PDV.size*pg._vp.scale*.2);pcp();const o={id:PD.seq++,type:'text',pid:pg.id,x:px,y:py,rot:pg._R,size:PDV.size,bold:PDV.bold,color:$('#fColor').value,fam:'sans-serif',text:''};PD.ops.push(o);PDV.selOp=o.id;drawOverlay(pg);const tx=$('#view .op[data-oid="'+o.id+'"] .tx');if(tx)tx.focus();setTool('edit')}
function selectOp(id){PDV.selOp=id;$$('#view .op').forEach(e=>e.classList.toggle('sel',+e.dataset.oid===id))}
function removeOp(id){const o=opById(id);if(!o)return;pcp();PD.ops=PD.ops.filter(x=>x.id!==id);if(PDV.selOp===id)PDV.selOp=null;drawOverlay(pgById(o.pid));pdfChanged()}
function moveOp(o,dx,dy,vp){const [ax,ay]=vp.convertToPdfPoint(0,0),[bx,by]=vp.convertToPdfPoint(dx,dy),mx=bx-ax,my=by-ay;
  if(o.type==='text'||o.type==='img'||o.type==='note'){o.x+=mx;o.y+=my}else if(o.type==='draw')o.pts=o.pts.map(p=>[p[0]+mx,p[1]+my]);else{o.x1+=mx;o.x2+=mx;o.y1+=my;o.y2+=my}}
function bindPdf(){
  $('#plist').addEventListener('click',e=>{if(S&&S.kind==='pdf')pdfPanelClick(e)});
  view.addEventListener('pointerdown',e=>{if(!S||S.kind!=='pdf')return;const ov=e.target.closest('.pov');if(!ov)return;const pg=pgById(+ov.dataset.id);if(!pg)return;PDV.cur=pg.id;{const p0=ptFrom(e,ov);PDV.lastPt={pid:pg.id,x:p0[0],y:p0[1]}}
    const hx=e.target.closest('.hx');if(hx){e.preventDefault();removeOp(+hx.closest('.op').dataset.oid);return}
    const opw=e.target.closest('.op');
    if(opw){const o=opById(+opw.dataset.oid);selectOp(o.id);if(e.target.closest('.tx'))return;e.preventDefault();const rs=e.target.closest('.hr');PDV.g={kind:rs?'resize':'move',o,pg,el:opw,x:e.clientX,y:e.clientY,w0:opw.offsetWidth,h0:opw.offsetHeight,l0:opw.offsetLeft,t0:opw.offsetTop};ov.setPointerCapture(e.pointerId);return}
    if(e.target.closest('.pl,.pf'))return;selectOp(null);
    const [x,y]=ptFrom(e,ov);
    if(PDV.tool==='text'){e.preventDefault();newText(pg,x,y);return}
    if(PDV.tool==='white'||PDV.tool==='hl'||PDV.tool==='redact'){e.preventDefault();const d=document.createElement('div');d.className='op op-'+PDV.tool+' tmp';d.style.cssText='left:'+x+'px;top:'+y+'px;width:0;height:0;background:'+(PDV.tool==='hl'?'#ffeb3b;opacity:.4':PDV.tool==='redact'?'#000':'#ffffff;outline:1px dashed #999');ov.appendChild(d);PDV.g={kind:'rect',pg,el:d,x0:x,y0:y,ov};ov.setPointerCapture(e.pointerId);return}
    if(PDV.tool==='draw'){e.preventDefault();const svg=document.createElementNS('http://www.w3.org/2000/svg','svg');svg.setAttribute('class','tmpdraw');svg.setAttribute('width',pg._vp.width);svg.setAttribute('height',pg._vp.height);const pl=document.createElementNS('http://www.w3.org/2000/svg','polyline');pl.setAttribute('fill','none');pl.setAttribute('stroke',$('#fColor').value);pl.setAttribute('stroke-width',2.2*pg._vp.scale);pl.setAttribute('stroke-linecap','round');pl.setAttribute('stroke-linejoin','round');svg.appendChild(pl);ov.appendChild(svg);PDV.g={kind:'draw',pg,pl,pts:[[x,y]],ov};ov.setPointerCapture(e.pointerId)}});
  view.addEventListener('pointermove',e=>{const g=PDV.g;if(!g)return;
    if(g.kind==='move'){g.el.style.left=g.l0+(e.clientX-g.x)+'px';g.el.style.top=g.t0+(e.clientY-g.y)+'px'}
    else if(g.kind==='resize'){const w=Math.max(16,g.w0+(e.clientX-g.x));g.el.style.width=w+'px';g.el.style.height=w*g.h0/g.w0+'px'}
    else if(g.kind==='rect'){const [x,y]=ptFrom(e,g.ov);Object.assign(g.el.style,{left:Math.min(x,g.x0)+'px',top:Math.min(y,g.y0)+'px',width:Math.abs(x-g.x0)+'px',height:Math.abs(y-g.y0)+'px'})}
    else if(g.kind==='draw'){g.pts.push(ptFrom(e,g.ov));g.pl.setAttribute('points',g.pts.map(p=>p.join(',')).join(' '))}});
  const end=e=>{const g=PDV.g;if(!g)return;PDV.g=null;const vp=g.pg._vp;
    if(g.kind==='move'){const dx=e.clientX-g.x,dy=e.clientY-g.y;if(Math.abs(dx)+Math.abs(dy)>2){pcp();moveOp(g.o,dx,dy,vp);pdfChanged()}drawOverlay(g.pg)}
    else if(g.kind==='resize'){const f=g.el.offsetWidth/g.w0;if(Math.abs(f-1)>.01){pcp();g.o.w*=f;g.o.h*=f;pdfChanged()}drawOverlay(g.pg)}
    else if(g.kind==='rect'){const [x,y]=ptFrom(e,g.ov);g.el.remove();if(Math.abs(x-g.x0)>3&&Math.abs(y-g.y0)>3){const [x1,y1]=vp.convertToPdfPoint(g.x0,g.y0),[x2,y2]=vp.convertToPdfPoint(x,y);pcp();PD.ops.push({id:PD.seq++,type:PDV.tool,pid:g.pg.id,x1,y1,x2,y2,color:PDV.tool==='hl'?'#ffeb3b':PDV.tool==='redact'?'#000000':'#ffffff'});pdfChanged()}drawOverlay(g.pg)}
    else if(g.kind==='draw'){g.pl.parentNode.remove();if(g.pts.length>1){pcp();PD.ops.push({id:PD.seq++,type:'draw',pid:g.pg.id,pts:g.pts.map(p=>vp.convertToPdfPoint(p[0],p[1])),w:2.2,color:$('#fColor').value});pdfChanged()}drawOverlay(g.pg)}};
  view.addEventListener('pointerup',end);view.addEventListener('pointercancel',end);
  view.addEventListener('click',e=>{if(!S||S.kind!=='pdf'||PDV.tool!=='edit')return;const s=e.target.closest('.pl');if(s&&!s.isContentEditable)startLineEdit(s,e)});
  view.addEventListener('focusin',e=>{if(!S||S.kind!=='pdf')return;const tx=e.target.closest('.op .tx');if(tx)selectOp(+tx.closest('.op').dataset.oid)});
  view.addEventListener('focusout',e=>{if(!S||S.kind!=='pdf')return;const s=e.target.closest('.pl.editing');if(s){commitLineEdit(s);return}const tx=e.target.closest('.op .tx');if(tx){const o=opById(+tx.closest('.op').dataset.oid);if(o&&!o.text.trim()){PD.ops=PD.ops.filter(x=>x!==o);drawOverlay(pgById(o.pid));pdfChanged()}}});
  view.addEventListener('input',e=>{if(!S||S.kind!=='pdf')return;const tx=e.target.closest('.op .tx');if(tx){const o=opById(+tx.closest('.op').dataset.oid);if(o){pcp('t'+o.id);o.text=tx.innerText.replace(/\n$/,'');pdfChanged()}return}
    const f=e.target.closest('.pf');if(f&&f.type==='text'||f&&f.tagName==='TEXTAREA'){pcp('f'+f.dataset.field);PD.form[f.dataset.field]=f.value;pdfChanged()}});
  view.addEventListener('change',e=>{if(!S||S.kind!=='pdf')return;const f=e.target.closest('.pf');if(!f||f.type==='text'||f.tagName==='TEXTAREA')return;pcp();PD.form[f.dataset.field]=f.type==='checkbox'?f.checked:f.value;pdfChanged()});
  view.addEventListener('keydown',e=>{if(!S||S.kind!=='pdf')return;const s=e.target.closest('.pl.editing');if(s){if(e.key==='Enter'&&!e.isComposing){e.preventDefault();s.blur()}if(e.key==='Escape'){s.dataset.cancel='1';s.blur()}}});
  view.addEventListener('click',e=>{if(!S||S.kind!=='pdf')return;const b=e.target.closest('[data-pop]');if(b)pageOp(b.dataset.pop,+b.dataset.id)});
  document.addEventListener('keydown',e=>{if(!S||S.kind!=='pdf'||!PDV.selOp)return;if((e.key==='Delete'||e.key==='Backspace')&&!e.target.closest('input,textarea,select,[contenteditable]')){e.preventDefault();removeOp(PDV.selOp)}});
}
function startLineEdit(s,e){const pg=pgById(+s.closest('.pov').dataset.id),l=(pg._lines||[]).find(x=>x.key===s.dataset.key);if(!l)return;const op=PD.ops.find(o=>o.type==='rep'&&o.pid===pg.id&&o.key===l.key);
  const col=op?{fg:op.fg,bg:op.bg}:sampleLine(pg,l);s.dataset.fg=col.fg;s.dataset.bg=col.bg;s.style.background=col.bg;s.style.color=col.fg;s.classList.add('editing');editable(s);s.focus();
  try{const r=document.caretRangeFromPoint?document.caretRangeFromPoint(e.clientX,e.clientY):null;if(r&&s.contains(r.startContainer)){const sel=getSelection();sel.removeAllRanges();sel.addRange(r)}}catch(err){}}
function commitLineEdit(s){const pg=pgById(+s.closest('.pov').dataset.id),l=pg._lines.find(x=>x.key===s.dataset.key);s.removeAttribute('contenteditable');s.classList.remove('editing');
  const op=PD.ops.find(o=>o.type==='rep'&&o.pid===pg.id&&o.key===l.key);const txt=s.textContent.replace(/\n/g,' ');
  if(s.dataset.cancel){delete s.dataset.cancel;drawOverlay(pg);return}
  if(op){if(txt===op.text){drawOverlay(pg);return}pcp();if(txt===l.text)PD.ops=PD.ops.filter(o=>o!==op);else op.text=txt}
  else{if(txt===l.text){drawOverlay(pg);return}pcp();PD.ops.push({id:PD.seq++,type:'rep',pid:pg.id,key:l.key,x:l.x,y:l.y,ang:l.ang,size:l.size,w:l.w,fam:l.fam,bold:l.bold,fg:s.dataset.fg||'#000000',bg:s.dataset.bg||'#ffffff',text:txt,orig:l.text})}
  pdfChanged();drawOverlay(pg)}
function curPage(){return pgById(PDV.cur)||PD.pages[0]}
function placeImage(url,nw,nh,maxFrac){const pg=curPage(),vp=pg._vp,sc=vp.scale,pw=vp.width/sc;const w=Math.min(nw*.75,pw*maxFrac),h=w*nh/nw;const el=PDV.els.get(pg.id),vis=el.getBoundingClientRect();
  const cy=Math.max(40,Math.min(vp.height-h*sc-10,(innerHeight/2-vis.top)-h*sc/2)),cx=(vp.width-w*sc)/2;const [x,y]=vp.convertToPdfPoint(cx,cy);
  const id='i'+PD.seq++;PD.images[id]=url;pcp();const o={id:PD.seq++,type:'img',pid:pg.id,x,y,w,h,rot:pg._R,img:id};PD.ops.push(o);PDV.selOp=o.id;drawOverlay(pg);pdfChanged()}
function trimCanvas(c){const ctx=c.getContext('2d'),d=ctx.getImageData(0,0,c.width,c.height).data;let x0=c.width,y0=c.height,x1=0,y1=0;for(let y=0;y<c.height;y++)for(let x=0;x<c.width;x++)if(d[(y*c.width+x)*4+3]>10){if(x<x0)x0=x;if(x>x1)x1=x;if(y<y0)y0=y;if(y>y1)y1=y}
  if(x1<x0)return null;const o=document.createElement('canvas');o.width=x1-x0+8;o.height=y1-y0+8;o.getContext('2d').drawImage(c,x0-4,y0-4,o.width,o.height,0,0,o.width,o.height);return o}
let pdelArmed=-1,pdelT=0;
async function pageOp(op,id){const i=PD.pages.findIndex(p=>p.id===id);if(i<0)return;const pg=PD.pages[i];
  if(op==='del'){if(PD.pages.length<2)return say('think',t('lastPage'));if(pdelArmed!==id||Date.now()-pdelT>5000){pdelArmed=id;pdelT=Date.now();return say('question',t('confirmDelPage'))}pdelArmed=-1}
  if((op==='up'&&i===0)||(op==='down'&&i===PD.pages.length-1))return;pcp();
  if(op==='rot')pg.rot=(pg.rot+90)%360;
  else if(op==='up'||op==='down'){const j=op==='up'?i-1:i+1;[PD.pages[i],PD.pages[j]]=[PD.pages[j],PD.pages[i]]}
  else if(op==='dup'){const np={id:PD.seq++,src:{...pg.src},rot:pg.rot};PD.pages.splice(i+1,0,np);for(const o of PD.ops.filter(x=>x.pid===id))PD.ops.push({...JSON.parse(JSON.stringify(o)),id:PD.seq++,pid:np.id})}
  else if(op==='del'){PD.pages.splice(i,1);PD.ops=PD.ops.filter(o=>o.pid!==id)}
  await renderPdf();pdfChanged()}
async function addPdfPages(f){try{const buf=await f.arrayBuffer();const js=await pdfjsLib.getDocument({data:new Uint8Array(buf.slice(0))}).promise;pcp();PD.docs.push(buf);PD.js.push(js);const d=PD.docs.length-1;
  for(let i=0;i<js.numPages;i++)PD.pages.push({id:PD.seq++,src:{d,i},rot:0});await renderPdf();pdfChanged();say('thumbs',t('pdfAdded',{n:js.numPages}))}catch(e){console.error(e);say('question',t('broken'))}}
async function pdfReplaceAll(f,rp){let n=0;const hits=[];for(const pg of PD.pages){await drawPage(pg.id);for(const l of await pageLines(pg)){const op=PD.ops.find(o=>o.type==='rep'&&o.pid===pg.id&&o.key===l.key);const cur=op?op.text:l.text;if(cur.includes(f))hits.push({pg,l,op,cur})}}
  if(!hits.length)return 0;pcp();for(const h of hits){const nt=h.cur.split(f).join(rp);n+=h.cur.split(f).length-1;if(h.op)h.op.text=nt;else{const c=sampleLine(h.pg,h.l);PD.ops.push({id:PD.seq++,type:'rep',pid:h.pg.id,key:h.l.key,x:h.l.x,y:h.l.y,ang:h.l.ang,size:h.l.size,w:h.l.w,fam:h.l.fam,bold:h.l.bold,fg:c.fg,bg:c.bg,text:nt,orig:h.l.text})}}
  redrawOverlays();pdfChanged();return n}
function applyPdfStyle(k,v){const o=opById(PDV.selOp);if(k==='size')PDV.size=v;if(k==='bold')PDV.bold=v;
  if(o&&o.type==='text'){pcp();if(k==='size')o.size=v;if(k==='bold')o.bold=v;if(k==='color')o.color=v;drawOverlay(pgById(o.pid));pdfChanged()}
  else if(o&&o.type==='draw'&&k==='color'){pcp();o.color=v;drawOverlay(pgById(o.pid));pdfChanged()}}

/* ---------- panel ---------- */
function renderPdfPanel(box){const items=[];const pn=id=>t('page',{n:PD.pages.findIndex(p=>p.id===id)+1});
  for(const o of PD.ops){const lb={rep:'opRep',text:'opText',white:'opWhite',hl:'opHl',draw:'opDraw',img:'opImg',note:'opNote',redact:'opRedact'}[o.type];items.push('<div class="pitem" data-poid="'+o.id+'"><small>'+esc(pn(o.pid)+' · '+t(lb))+'</small>'+(o.type==='rep'?'<del>'+esc(cut(o.orig))+'</del> <ins>'+esc(cut(o.text))+'</ins>':o.type==='text'||o.type==='note'?'<ins>'+esc(cut(o.text))+'</ins>':'')+'<div class="acts"><button type="button" data-prm="'+o.id+'">'+esc(t('revertOne'))+'</button></div></div>')}
  for(const [k,v] of Object.entries(PD.form))items.push('<div class="pitem"><small>'+esc(t('opForm'))+'</small>'+esc(k)+': <ins>'+esc(String(v))+'</ins><div class="acts"><button type="button" data-pfrm="'+esc(k)+'">'+esc(t('revertOne'))+'</button></div></div>');
  if(JSON.stringify(PD.meta)!==PD.meta0)items.push('<div class="pitem"><small>'+esc(t('opMeta'))+'</small>'+esc([PD.meta.title,PD.meta.lang].filter(Boolean).join(' · '))+'</div>');
  if(structChanged()||PD.pages.some(p=>p.rot))items.push('<div class="pitem"><small>'+esc(t('structChanged'))+'</small></div>');
  box.innerHTML=items.length?items.join(''):'<p class="empty">'+esc(t('noChanges'))+'</p>';
}
function pdfPanelClick(e){const rm=e.target.closest('[data-prm]');if(rm){removeOp(+rm.dataset.prm);return}const fr=e.target.closest('[data-pfrm]');if(fr){pcp();delete PD.form[fr.dataset.pfrm];redrawOverlays();pdfChanged();return}
    const it=e.target.closest('[data-poid]');if(it){const o=opById(+it.dataset.poid);const el=o&&PDV.els.get(o.pid);if(el)el.scrollIntoView({behavior:'smooth',block:'start'})}}

/* ---------- save ---------- */
async function drawTextLine(doc,page,text,x,y,size,rotDeg,fam,bold,color,font){if(!text)return;const f=await font(fam,bold);
  try{f.encodeText(text);page.drawText(text,{x,y,size,font:f,color:hexRgb(color),rotate:PDFLib.degrees(rotDeg)});return}catch(e){}
  const k=4,c=document.createElement('canvas'),ctx=c.getContext('2d'),css=(bold?'700 ':'400 ')+(size*k)+'px '+famCss(fam);ctx.font=css;const w=Math.ceil(ctx.measureText(text).width)+8;c.width=w;c.height=Math.ceil(size*k*1.35);ctx.font=css;ctx.fillStyle=color;ctx.textBaseline='alphabetic';ctx.fillText(text,4,size*k);
  const im=await doc.embedPng(dataBytes(c.toDataURL('image/png'))),r=rotDeg*Math.PI/180,dn=[Math.sin(r),-Math.cos(r)],h=c.height/k,below=h-size,pad=4/k;
  page.drawImage(im,{x:x+dn[0]*below-Math.cos(r)*pad,y:y+dn[1]*below-Math.sin(r)*pad,width:w/k,height:h,rotate:PDFLib.degrees(rotDeg)})}
async function savePdf(o){
  if(PD.encrypted)return say('question',t('pdfEncrypted'),true);
  say('check',t('making'),true);
  try{const {PDFDocument,StandardFonts,degrees}=PDFLib;const doc=await PDFDocument.load(PD.docs[0].slice(0),{ignoreEncryption:true});const others=[];
    let pages;if(structChanged()){for(let d=1;d<PD.docs.length;d++)if(PD.pages.some(p=>p.src.d===d))others[d]=await PDFDocument.load(PD.docs[d].slice(0),{ignoreEncryption:true});
      const orig=doc.getPages(),used=new Set(),plan=[];for(const pg of PD.pages){if(pg.src.d===0&&!used.has(pg.src.i)){used.add(pg.src.i);plan.push(orig[pg.src.i])}else{const [c]=await doc.copyPages(pg.src.d===0?doc:others[pg.src.d],[pg.src.i]);plan.push(c)}}
      for(let i=doc.getPageCount()-1;i>=0;i--)doc.removePage(i);for(const p of plan)doc.addPage(p);pages=plan}else pages=doc.getPages();
    let flat=0;for(let k=0;k<PD.pages.length;k++){const pg=PD.pages[k],mine=PD.ops.filter(x=>x.pid===pg.id);if(!mine.some(x=>x.type==='redact')&&!(o.safe&&mine.some(x=>x.type==='rep')))continue;pages[k]=await flattenPage(doc,k,pg,mine);flat++}
    const fonts={},font=async(fam,bold)=>{const k={serif:bold?'TimesRomanBold':'TimesRoman',monospace:bold?'CourierBold':'Courier'}[fam]||(bold?'HelveticaBold':'Helvetica');return fonts[k]||(fonts[k]=await doc.embedFont(StandardFonts[k]))};
    const imgs={},embed=async id=>imgs[id]||(imgs[id]=PD.images[id].startsWith('data:image/png')?await doc.embedPng(dataBytes(PD.images[id])):await doc.embedJpg(dataBytes(PD.images[id])));
    for(let k=0;k<PD.pages.length;k++){const pg=PD.pages[k],page=pages[k];if(pg.rot)page.setRotation(degrees((page.getRotation().angle+pg.rot)%360));
      for(const op of PD.ops){if(op.pid!==pg.id)continue;
        if(op.type==='white'||op.type==='hl')page.drawRectangle({x:Math.min(op.x1,op.x2),y:Math.min(op.y1,op.y2),width:Math.abs(op.x2-op.x1),height:Math.abs(op.y2-op.y1),color:hexRgb(op.color),opacity:op.type==='hl'?.4:1,borderWidth:0});
        else if(op.type==='draw'){for(let i=1;i<op.pts.length;i++)page.drawLine({start:{x:op.pts[i-1][0],y:op.pts[i-1][1]},end:{x:op.pts[i][0],y:op.pts[i][1]},thickness:op.w,color:hexRgb(op.color),lineCap:PDFLib.LineCapStyle.Round})}
        else if(op.type==='img'){const im=await embed(op.img),r=op.rot*Math.PI/180;page.drawImage(im,{x:op.x+Math.sin(r)*op.h,y:op.y-Math.cos(r)*op.h,width:op.w,height:op.h,rotate:degrees(op.rot)})}
        else if(op.type==='rep'){const a=op.ang,d=[Math.cos(a),Math.sin(a)],pp=[-Math.sin(a),Math.cos(a)],s=op.size;page.drawRectangle({x:op.x-pp[0]*.28*s-d[0]*.6,y:op.y-pp[1]*.28*s-d[1]*.6,width:op.w+1.2,height:1.3*s,color:hexRgb(op.bg),rotate:degrees(a*180/Math.PI),borderWidth:0});await drawTextLine(doc,page,op.text,op.x,op.y,s,a*180/Math.PI,op.fam,op.bold,op.fg,font)}
        else if(op.type==='note')await drawNote(doc,page,op,font);
        else if(op.type==='redact'){}
        else if(op.type==='text'){const r=op.rot*Math.PI/180,dn=[Math.sin(r),-Math.cos(r)];const ls=op.text.split('\n');for(let i=0;i<ls.length;i++)await drawTextLine(doc,page,ls[i],op.x+dn[0]*(.9+i*1.25)*op.size,op.y+dn[1]*(.9+i*1.25)*op.size,op.size,op.rot,op.fam,op.bold,op.color,font)}}}
    if(PD.meta.title)doc.setTitle(PD.meta.title,{showInWindowTitleBar:true});if(PD.meta.lang)doc.catalog.set(PDFLib.PDFName.of('Lang'),PDFLib.PDFString.of(PD.meta.lang));
    let needApp=false;const names=Object.keys(PD.form);
    if(names.length){const form=doc.getForm();for(const n of names){const v=PD.form[n];try{const f=form.getField(n);
        if(f instanceof PDFLib.PDFTextField){f.setText(String(v));try{(await font('sans-serif',false)).encodeText(String(v))}catch(e){needApp=true}}
        else if(f instanceof PDFLib.PDFCheckBox)v?f.check():f.uncheck();else if(f instanceof PDFLib.PDFRadioGroup)f.select(String(v));else if(f instanceof PDFLib.PDFDropdown||f instanceof PDFLib.PDFOptionList)f.select(String(v))}catch(e){console.warn(n,e)}}
      if(needApp)form.acroForm.dict.set(PDFLib.PDFName.of('NeedAppearances'),PDFLib.PDFBool.True)}
    let bytes;try{bytes=await doc.save({updateFieldAppearances:!needApp})}catch(e){if(names.length){doc.getForm().acroForm.dict.set(PDFLib.PDFName.of('NeedAppearances'),PDFLib.PDFBool.True)}bytes=await doc.save({updateFieldAppearances:false})}
    let name=(o.name||S.name).replace(/[\\/:*?"<>|]/g,'');if(!/\.pdf$/i.test(name))name=name.replace(/\.[a-z0-9]+$/i,'')+'.pdf';S.saveName=name;
    await download(name,new Blob([bytes],{type:'application/pdf'}));S.savedAt=PU.st.length;say('celebrate',flat?t('savedRedact',{n:name}):t('saved',{n:name}))}
  catch(err){console.error(err);if(err&&err.code==='declined')say('think',t('declined'));else say('question',t('saveFail'),true)}}

/* ---------- notes, safe redaction ---------- */
function pdfNote(text,author,multi){const pg=curPage(),vp=pg._vp,sc=vp.scale;let x,y;
  if(PDV.lastPt&&PDV.lastPt.pid===pg.id){x=PDV.lastPt.x+8;y=PDV.lastPt.y+8}else{const el=PDV.els.get(pg.id),vis=el.getBoundingClientRect();x=vp.width-230*sc;y=Math.max(20,Math.min(vp.height-120*sc,(innerHeight*.3-vis.top)))}
  const nw=multi?230:200;x=Math.max(4,Math.min(x,vp.width-nw*sc-6));const lines=text.split('\n').reduce((n,l)=>n+Math.max(1,Math.ceil(l.length/(nw/5.2))),0);PDV.lastPt={pid:pg.id,x:x-8,y:y+(lines*12.5+20)*sc};const [px,py]=vp.convertToPdfPoint(x,y);pcp();const o={id:PD.seq++,type:'note',pid:pg.id,x:px,y:py,rot:pg._R,w:nw,text,author};PD.ops.push(o);PDV.selOp=o.id;drawOverlay(pg);pdfChanged()}
function wrapLines(text,f,size,maxW){const out=[];for(const para of text.split('\n')){let line='';for(const w of para.split(/(\s+)/)){const tryL=line+w;let wd;try{wd=f.widthOfTextAtSize(tryL,size)}catch(e){wd=tryL.length*size*.55}if(wd>maxW&&line.trim()){out.push(line.trimEnd());line=w.trimStart()}else line=tryL}out.push(line.trimEnd())}return out}
async function drawNote(doc,page,op,font){const f=await font('sans-serif',false),s=10,pad=6,r=op.rot*Math.PI/180,dn=[Math.sin(r),-Math.cos(r)],d=[Math.cos(r),Math.sin(r)];
  const lines=wrapLines(op.text,f,s,op.w-pad*2),h=lines.length*s*1.25+pad*2;
  page.drawRectangle({x:op.x+dn[0]*h,y:op.y+dn[1]*h,width:op.w,height:h,color:PDFLib.rgb(1,.965,.76),borderColor:PDFLib.rgb(.88,.69,0),borderWidth:.8,rotate:PDFLib.degrees(op.rot)});
  for(let i=0;i<lines.length;i++)await drawTextLine(doc,page,lines[i],op.x+d[0]*pad+dn[0]*(pad+s*.95+i*s*1.25),op.y+d[1]*pad+dn[1]*(pad+s*.95+i*s*1.25),s,op.rot,'sans-serif',false,'#3d3200',font);
  const ctx=doc.context,an=ctx.obj({Type:'Annot',Subtype:'Text',Rect:[op.x-2,op.y+2,op.x+14,op.y+18],Contents:PDFLib.PDFHexString.fromText(op.text),T:PDFLib.PDFHexString.fromText(op.author||'Reviewer'),Name:'Comment',C:[1,.85,0],F:4,Open:false});page.node.addAnnot(ctx.register(an))}
async function flattenPage(doc,k,pg,mine){const p=await PD.js[pg.src.d].getPage(pg.src.i+1),view=p.view,W=view[2]-view[0],H=view[3]-view[1],sc=2.5;
  const vp=p.getViewport({scale:sc,rotation:0}),cv=document.createElement('canvas');cv.width=Math.ceil(vp.width);cv.height=Math.ceil(vp.height);const ctx=cv.getContext('2d');ctx.fillStyle='#fff';ctx.fillRect(0,0,cv.width,cv.height);
  await p.render({canvasContext:ctx,viewport:vp,annotationMode:pdfjsLib.AnnotationMode.ENABLE}).promise;ctx.fillStyle='#000';
  for(const o of mine)if(o.type==='redact'){const r=vp.convertToViewportRectangle([o.x1,o.y1,o.x2,o.y2]);ctx.fillRect(Math.min(r[0],r[2]),Math.min(r[1],r[3]),Math.abs(r[2]-r[0]),Math.abs(r[3]-r[1]))}
  const im=await doc.embedJpg(dataBytes(cv.toDataURL('image/jpeg',.9)));const old=doc.getPage(k),rot=old.getRotation().angle;
  const np=doc.insertPage(k,[W,H]);np.setMediaBox(view[0],view[1],W,H);np.drawImage(im,{x:view[0],y:view[1],width:W,height:H});np.setRotation(PDFLib.degrees(rot));doc.removePage(k+1);return np}
