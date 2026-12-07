/* core.js: shared state, XML helpers, text engine, undo, autosave, selection and run tools */
const NS={w:'http://schemas.openxmlformats.org/wordprocessingml/2006/main',a:'http://schemas.openxmlformats.org/drawingml/2006/main',p:'http://schemas.openxmlformats.org/presentationml/2006/main',s:'http://schemas.openxmlformats.org/spreadsheetml/2006/main',r:'http://schemas.openxmlformats.org/officeDocument/2006/relationships',pr:'http://schemas.openxmlformats.org/package/2006/relationships',ct:'http://schemas.openxmlformats.org/package/2006/content-types',xml:'http://www.w3.org/XML/1998/namespace',w14:'http://schemas.microsoft.com/office/word/2010/wordml',p14:'http://schemas.microsoft.com/office/powerpoint/2010/main',wp:'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'};
const MIME={pdf:'application/pdf',docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document',xlsx:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation'};
const COL={pdf:'var(--pdf)',docx:'var(--w)',xlsx:'var(--x)',pptx:'var(--p)'};
const REL='http://schemas.openxmlformats.org/officeDocument/2006/relationships/';

let L='en';try{const v=localStorage.getItem('ofe-lang2');if(v&&T[v])L=v}catch(e){}
const t=(k,v={})=>((T[L]&&T[L][k])||T.en[k]||k).replace(/\{(\w+)\}/g,(_,x)=>v[x]??'');
const $=s=>document.querySelector(s);
const $$=s=>[...document.querySelectorAll(s)];
const esc=s=>String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const store={get(k){try{return localStorage.getItem(k)}catch(e){return null}},set(k,v){try{localStorage.setItem(k,v)}catch(e){}},del(k){try{localStorage.removeItem(k)}catch(e){}}};

/* ---------- guide character ---------- */
let bubT;
function say(pose,msg,stay){const d=$('#dock');$('#pose').src='img/'+pose+'.webp';const b=$('#bub');b.textContent=msg;b.classList.remove('off');clearTimeout(bubT);if(!stay)bubT=setTimeout(()=>b.classList.add('off'),7000);if(d.classList.contains('hide')){$('#startBub').textContent=msg;$('#start .guide img').src='img/'+pose+'.webp'}}

/* ---------- xml helpers ---------- */
const kids=(el,ns,n)=>el?[...el.children].filter(c=>c.namespaceURI===NS[ns]&&c.localName===n):[];
const kid=(el,ns,n)=>kids(el,ns,n)[0]||null;
const all=(el,ns,n)=>el?[...el.getElementsByTagNameNS(NS[ns],n)]:[];
const at=(el,n)=>el?el.getAttribute(n):null;
const rid=(el,n='embed')=>el?el.getAttributeNS(NS.r,n):null;
const wv=(el,n)=>{const x=kid(el,'w',n);return x?(x.getAttributeNS(NS.w,'val')??''):null};
function mkEl(doc,ns,n){const pre=doc.documentElement.lookupPrefix(NS[ns]);return doc.createElementNS(NS[ns],pre?pre+':'+n:(doc.documentElement.namespaceURI===NS[ns]?n:ns+':'+n))}
function path(el,steps){for(const [ns,n] of steps){el=kid(el,ns,n);if(!el)return null}return el}
function ordChild(parent,ns,name,order){let el=kid(parent,ns,name);if(el)return el;el=mkEl(parent.ownerDocument,ns,name);const i=order.indexOf(name);const next=[...parent.children].find(c=>{const j=order.indexOf(c.localName);return (j<0?999:j)>i});parent.insertBefore(el,next||null);return el}
const parseX=s=>new DOMParser().parseFromString(s,'application/xml');
function ser(d){let s=new XMLSerializer().serializeToString(d);if(!s.startsWith('<?xml'))s='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'+s;return s}
const strip=s=>s.replace(/ ofe(?:chg|o|new)="[^"]*"/g,'');
const serOut=d=>strip(ser(d));

let S=null;const B=new WeakMap();const R=new WeakMap();const IMG=new WeakMap();
async function xml(p){if(S.docs.has(p))return S.docs.get(p);const f=S.zip.file(p);if(!f)return null;const d=parseX(await f.async('string'));if(d.getElementsByTagName('parsererror').length)return null;S.docs.set(p,d);return d}
const relsOf=p=>{const i=p.lastIndexOf('/');return p.slice(0,i+1)+'_rels/'+p.slice(i+1)+'.rels'};
function resolve(base,tg){if(tg.startsWith('/'))return tg.slice(1);const parts=base.split('/');parts.pop();for(const s of tg.split('/')){if(s==='..')parts.pop();else if(s&&s!=='.')parts.push(s)}return parts.join('/')}
function relTarget(fromPart,toPart){const a=fromPart.split('/');a.pop();const b=toPart.split('/');let i=0;while(i<a.length&&i<b.length-1&&a[i]===b[i])i++;return '../'.repeat(a.length-i)+b.slice(i).join('/')}
async function rels(p){const d=await xml(relsOf(p));const m={};for(const r of all(d,'pr','Relationship')){m[at(r,'Id')]={type:at(r,'Type')||'',target:at(r,'TargetMode')==='External'?null:resolve(p,at(r,'Target')),el:r}}return m}
const relByType=(m,end)=>Object.values(m).find(r=>r.type.endsWith(end));
async function relsDoc(p){let d=await xml(relsOf(p));if(!d){d=parseX('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>');S.docs.set(relsOf(p),d)}return d}
function addRel(d,type,target,id){const ids=all(d,'pr','Relationship').map(r=>at(r,'Id'));id=id||(()=>{let n=1;while(ids.includes('rIdO'+n))n++;return 'rIdO'+n})();const r=d.createElementNS(NS.pr,'Relationship');r.setAttribute('Id',id);r.setAttribute('Type',REL+type);r.setAttribute('Target',target);d.documentElement.appendChild(r);return id}
async function ctDoc(){return xml('[Content_Types].xml')}
function ctOverride(ct,part,type){const pn='/'+part;if(all(ct,'ct','Override').some(o=>at(o,'PartName')===pn))return;const o=ct.createElementNS(NS.ct,'Override');o.setAttribute('PartName',pn);o.setAttribute('ContentType',type);ct.documentElement.appendChild(o)}
function ctRemove(ct,part){for(const o of all(ct,'ct','Override'))if(at(o,'PartName')==='/'+part)o.remove()}
function ctDefault(ct,ext,type){if(all(ct,'ct','Default').some(o=>(at(o,'Extension')||'').toLowerCase()===ext))return;const o=ct.createElementNS(NS.ct,'Default');o.setAttribute('Extension',ext);o.setAttribute('ContentType',type);ct.documentElement.insertBefore(o,ct.documentElement.firstChild)}

/* ---------- dirty tracking, change marks ---------- */
function dirty(p){S.touched.add(p);scheduleAuto()}
function changedList(){const out=[];for(const [p,d] of S.docs){if(p.endsWith('.rels')||p.startsWith('['))continue;for(const el of d.querySelectorAll('[ofechg]'))out.push({el,p})}return out}
function count(){if(!S)return;const n=S.kind==='pdf'?pdfCount():changedList().length;$('#countBtn').textContent=n?t('edits',{n}):t('noEdits');if($('#panel').classList.contains('open')&&!['a11y','fb'].includes(pTab))renderPanel()}
function markP(p,f){if(!p.hasAttribute('ofechg')){p.setAttribute('ofeo',textOf(p,f));p.setAttribute('ofechg','1')}}
function markEl(el,orig){if(!el.hasAttribute('ofechg')){if(orig!=null)el.setAttribute('ofeo',orig);el.setAttribute('ofechg','1')}}

/* ---------- text engine: change only the differing span ---------- */
function fixSpace(n){if(n.namespaceURI===NS.w||n.namespaceURI===NS.s)n.setAttributeNS(NS.xml,'xml:space','preserve')}
function applyEdit(nodes,nt,make){
  if(!nodes.length){if(nt){const n=make();n.textContent=nt;fixSpace(n)}return}
  const tx=nodes.map(n=>n.textContent),ot=tx.join('');if(ot===nt)return;
  let p=0;const m=Math.min(ot.length,nt.length);while(p<m&&ot[p]===nt[p])p++;
  let s=0;while(s<m-p&&ot[ot.length-1-s]===nt[nt.length-1-s])s++;
  const ds=p,de=ot.length-s,ins=nt.slice(p,nt.length-s);
  const st=[];let a=0;for(const x of tx){st.push(a);a+=x.length}
  const tg=de>ds?ds:ds-1;
  let ii=tg<0?tx.findIndex(x=>x.length):tx.findIndex((x,i)=>x.length&&st[i]<=tg&&tg<st[i]+x.length);if(ii<0)ii=0;
  nodes.forEach((n,i)=>{const x=tx[i],ls=Math.max(0,Math.min(x.length,ds-st[i])),le=Math.max(0,Math.min(x.length,de-st[i]));const v=x.slice(0,ls)+(i===ii?ins:'')+x.slice(le);if(v!==x){n.textContent=v;fixSpace(n)}});
}
function nearestP(n,ns){n=n.parentNode;while(n&&!(n.localName==='p'&&n.namespaceURI===NS[ns]))n=n.parentNode;return n}
const FMT={
 w:{nodes:p=>all(p,'w','t').filter(x=>nearestP(x,'w')===p),make:p=>()=>{const d=p.ownerDocument,r=mkEl(d,'w','r'),x=mkEl(d,'w','t');r.appendChild(x);p.appendChild(r);return x},render:(p,b)=>docxPara(p,b)},
 a:{nodes:p=>all(p,'a','t'),make:p=>()=>{const d=p.ownerDocument,r=mkEl(d,'a','r'),x=mkEl(d,'a','t'),end=kid(p,'a','endParaRPr');if(end){const rp=mkEl(d,'a','rPr');for(const a2 of end.attributes)rp.setAttribute(a2.name,a2.value);for(const c of end.children)rp.appendChild(c.cloneNode(true));r.appendChild(rp)}r.appendChild(x);p.insertBefore(r,end);return x},render:(p,b)=>pptPara(p,b)}};
const textOf=(p,f)=>FMT[f].nodes(p).map(n=>n.textContent).join('');
function cleanClone(p,f){const c=p.cloneNode(true);c.removeAttribute('ofeo');c.setAttribute('ofeo','');c.setAttribute('ofechg','1');c.setAttribute('ofenew','1');
  if(f==='w'){c.removeAttributeNS(NS.w14,'paraId');c.removeAttributeNS(NS.w14,'textId');for(const n of [...all(c,'w','bookmarkStart'),...all(c,'w','bookmarkEnd'),...all(c,'w','sectPr'),...all(c,'w','commentRangeStart'),...all(c,'w','commentRangeEnd')])n.remove();for(const r of all(c,'w','r'))if(r.querySelector('drawing,pict,object,AlternateContent,footnoteReference,endnoteReference,commentReference'))r.remove()}return c}
const hasObj=p=>!!p.querySelector('drawing,pict,object,AlternateContent');

/* replace engine shared by find/replace, batch and merge */
function replaceIn(nodesFn,make,finder){let tx=nodesFn().map(n=>n.textContent).join(''),from=0,n=0,m;while((m=finder(tx,from))){if(m.rep===tx.substr(m.i,m.len)){from=m.i+Math.max(1,m.len);continue}const nt=tx.slice(0,m.i)+m.rep+tx.slice(m.i+m.len);applyEdit(nodesFn(),nt,make);tx=nt;from=m.i+m.rep.length;if(++n>20000)break}return n}
function pairFinder(pairs,cs){const P=pairs.filter(x=>x[0]).map(([f,r])=>[cs?f:f.toLowerCase(),r,f.length]);return(tx,from)=>{const T2=cs?tx:tx.toLowerCase();let best=null;for(const [f,r,len] of P){const i=T2.indexOf(f,from);if(i>=0&&(!best||i<best.i))best={i,len,rep:r}}return best}}
function regexFinder(re,fn){return(tx,from)=>{re.lastIndex=from;const m=re.exec(tx);if(!m)return null;const rep=fn(m);return{i:m.index,len:m[0].length,rep:rep==null?m[0]:rep}}}
/* text units of a package: paragraphs, shared strings, inline strings */
async function packUnits(paths,kind,getDoc){
  const re=kind==='docx'?/^word\/(document|header\d*|footer\d*|footnotes|endnotes)\.xml$/:kind==='pptx'?/^ppt\/(slides|notesSlides)\/[^/]+\.xml$/:/^xl\/(sharedStrings\.xml|worksheets\/[^/]+\.xml)$/;
  const out=[];
  for(const p of [...new Set(paths)].filter(x=>re.test(x)).sort()){const d=await getDoc(p);if(!d)continue;
    if(kind==='docx')for(const el of all(d,'w','p'))out.push({p,el,f:'w',nodes:()=>FMT.w.nodes(el),make:FMT.w.make(el)});
    else if(kind==='pptx')for(const el of all(d,'a','p'))out.push({p,el,f:'a',nodes:()=>FMT.a.nodes(el),make:FMT.a.make(el)});
    else for(const el of [...all(d,'s','si'),...all(d,'s','is')])out.push({p,el,f:'s',nodes:()=>all(el,'s','t').filter(x=>x.parentNode.localName!=='rPh'),make:()=>{const x=mkEl(d,'s','t');el.appendChild(x);return x}})}
  return out}
const unitText=u=>u.nodes().map(n=>n.textContent).join('');

/* ---------- undo / redo (snapshots of the parts an action touches) ---------- */
const U={st:[],rd:[],t:0,k:''};
function snap(paths){return [...new Set(paths)].map(p=>({p,x:S.docs.has(p)?ser(S.docs.get(p)):null}))}
function cp(paths,key){if(!S)return;const now=Date.now();if(key&&key===U.k&&now-U.t<1500){U.t=now;return}U.st.push(snap(paths));if(U.st.length>60)U.st.shift();U.rd=[];U.t=now;U.k=key||'';updUndo()}
async function restore(e){for(const {p,x} of e){if(x===null){S.docs.delete(p);S.touched.delete(p)}else{S.docs.set(p,parseX(x));dirty(p)}}U.k='';await rerender();updUndo()}
async function undo(){if(S&&S.kind==='pdf')return pdfUndo();const e=U.st.pop();if(!e)return;U.rd.push(snap(e.map(x=>x.p)));await restore(e);say('think',t('undone'))}
async function redo(){if(S&&S.kind==='pdf')return pdfRedo();const e=U.rd.pop();if(!e)return;U.st.push(snap(e.map(x=>x.p)));await restore(e)}
function updUndo(){const st=S&&S.kind==='pdf'?PU:U;$('#undoBtn').disabled=!st.st.length;$('#redoBtn').disabled=!st.rd.length}

/* ---------- autosave in this browser (IndexedDB) ---------- */
const IDB={db:null,open(){if(this.db)return Promise.resolve(this.db);return new Promise((res,rej)=>{const r=indexedDB.open('ofe',1);r.onupgradeneeded=()=>r.result.createObjectStore('s');r.onsuccess=()=>{this.db=r.result;res(r.result)};r.onerror=()=>rej(r.error)})},
  async op(mode,fn){const db=await this.open();return new Promise((res,rej)=>{const tx=db.transaction('s',mode);const q=fn(tx.objectStore('s'));tx.oncomplete=()=>res(q&&q.result);tx.onerror=()=>rej(tx.error)})},
  put(v){return this.op('readwrite',s=>s.put(v,'cur'))},get(){return this.op('readonly',s=>s.get('cur'))},del(){return this.op('readwrite',s=>s.delete('cur'))}};
let autoT;function scheduleAuto(){clearTimeout(autoT);autoT=setTimeout(autoSave,900)}
addEventListener('visibilitychange',()=>{if(document.visibilityState==='hidden'){clearTimeout(autoT);autoSave()}});addEventListener('pagehide',()=>{clearTimeout(autoT);autoSave()});
async function autoSave(){if(!S||!S.touched.size)return;if(S.kind==='pdf'){try{await pdfAutoSave()}catch(e){console.warn('autosave',e)}return}try{const parts={};for(const p of S.touched)if(S.docs.has(p))parts[p]=ser(S.docs.get(p));await IDB.put({name:S.name,kind:S.kind,buf:S.buf,parts,bins:Object.fromEntries(S.bins),time:Date.now()})}catch(e){}}

/* ---------- selection helpers ---------- */
let lastRange=null;
document.addEventListener('selectionchange',()=>{const s=getSelection();if(!s.rangeCount)return;const n=s.anchorNode&&(s.anchorNode.nodeType===1?s.anchorNode:s.anchorNode.parentNode);if(n&&n.closest&&n.closest('#view .ed'))lastRange=s.getRangeAt(0).cloneRange()});
function offIn(el,node,off){const pre=document.createRange();pre.selectNodeContents(el);pre.setEnd(node,off);return pre.toString().length}
function selEds(wholeIfCollapsed){const r=lastRange;if(!r)return[];const eds=$$('#view .ed').filter(ed=>B.has(ed)&&r.intersectsNode(ed));
  const out=eds.map(ed=>{const len=ed.textContent.length;let s=0,e=len;if(ed.contains(r.startContainer))s=offIn(ed,r.startContainer,r.startOffset);if(ed.contains(r.endContainer))e=offIn(ed,r.endContainer,r.endOffset);return{ed,s,e,b:B.get(ed)}});
  if(wholeIfCollapsed&&out.length===1&&out[0].s===out[0].e){out[0].s=0;out[0].e=out[0].ed.textContent.length}return out}
function caretEd(){const r=lastRange;if(!r)return null;const n=r.startContainer.nodeType===1?r.startContainer:r.startContainer.parentNode;const ed=n.closest&&n.closest('.ed');return ed&&B.has(ed)?ed:null}
function caret(el){const s=getSelection();if(!s.rangeCount)return[0,0];const r=s.getRangeAt(0);return[offIn(el,r.startContainer,r.startOffset),offIn(el,r.endContainer,r.endOffset)]}
function posIn(el,off){const w=document.createTreeWalker(el,NodeFilter.SHOW_TEXT);let n,a=0,last=null;while(n=w.nextNode()){last=n;if(a+n.length>=off)return[n,off-a];a+=n.length}return last?[last,last.length]:[el,0]}
function setCaret(el,off){el.focus();const r=document.createRange();r.setStart(...posIn(el,off));r.collapse(true);const s=getSelection();s.removeAllRanges();s.addRange(r);lastRange=r.cloneRange()}
function setSel(e1,o1,e2,o2){if(!e1||!e2)return;e1.focus();const r=document.createRange();r.setStart(...posIn(e1,o1));r.setEnd(...posIn(e2,o2));const s=getSelection();s.removeAllRanges();s.addRange(r);lastRange=r.cloneRange()}
function rerow(p,b){const old=R.get(p);if(!old||!old.isConnected)return null;const nr=FMT[b.f].render(p,b);old.replaceWith(nr);return nr}
const edOf=p=>{const r=R.get(p);return r&&r.querySelector('.ed')};

/* ---------- run splitting and run properties ---------- */
function textRuns(p,f){const out=[];let a=0;for(const x of FMT[f].nodes(p)){const n=x.textContent.length;out.push({t:x,run:x.parentNode,s:a,e:a+n});a+=n}return out}
function splitAt(p,f,off){for(const x of textRuns(p,f)){if(off>x.s&&off<x.e){const run=x.run;if(run.localName!=='r')return;const ka=[...run.childNodes],idx=ka.indexOf(x.t),r2=run.cloneNode(true);run.parentNode.insertBefore(r2,run.nextSibling);const kb=[...r2.childNodes];
  for(let i=ka.length-1;i>idx;i--)run.removeChild(ka[i]);for(let i=0;i<idx;i++)if(kb[i].localName!=='rPr')r2.removeChild(kb[i]);
  const k=off-x.s,full=x.t.textContent;x.t.textContent=full.slice(0,k);fixSpace(x.t);kb[idx].textContent=full.slice(k);fixSpace(kb[idx]);return}}}
function runsIn(p,f,s,e){if(s>=e)return[];splitAt(p,f,s);splitAt(p,f,e);const out=[];for(const x of textRuns(p,f))if(x.s>=s&&x.e<=e&&x.e>x.s&&x.run.localName==='r'&&!out.includes(x.run))out.push(x.run);return out}
const W_RPR=['rStyle','rFonts','b','bCs','i','iCs','caps','smallCaps','strike','dstrike','outline','shadow','emboss','imprint','noProof','snapToGrid','vanish','webHidden','color','spacing','w','kern','position','sz','szCs','highlight','u','effect','bdr','shd','fitText','vertAlign','rtl','cs','em','lang','eastAsianLayout','specVanish','oMath'];
function rPrOf(run,f,create){const ns=f==='w'?'w':'a';let rp=kid(run,ns,'rPr');if(!rp&&create){rp=mkEl(run.ownerDocument,ns,'rPr');run.insertBefore(rp,run.firstChild)}return rp}
function fmtOn(run,f,prop){const rp=rPrOf(run,f,false);if(!rp)return false;
  if(f==='w'){const v=wv(rp,prop);if(prop==='u')return v!==null&&v!=='none';return v!==null&&v!=='0'&&v!=='false'}
  const v=at(rp,prop);return prop==='u'?!!v&&v!=='none':v==='1'||v==='true'}
function fmtSet(run,f,prop,val){const rp=rPrOf(run,f,true);
  if(f==='w'){const el=ordChild(rp,'w',prop==='color'?'color':prop,W_RPR);
    if(prop==='color'){el.setAttributeNS(NS.w,'w:val',val.replace('#','').toUpperCase());for(const a of ['themeColor','themeTint','themeShade'])el.removeAttributeNS(NS.w,a)}
    else if(prop==='u')el.setAttributeNS(NS.w,'w:val',val?'single':'none');
    else if(val)el.removeAttributeNS(NS.w,'val');else el.setAttributeNS(NS.w,'w:val','0');return}
  if(prop==='color'){for(const c of [...rp.children])if(['noFill','solidFill','gradFill','blipFill','pattFill','grpFill'].includes(c.localName))c.remove();const sf=mkEl(rp.ownerDocument,'a','solidFill'),cl=mkEl(rp.ownerDocument,'a','srgbClr');cl.setAttribute('val',val.replace('#','').toUpperCase());sf.appendChild(cl);const ln=kid(rp,'a','ln');rp.insertBefore(sf,ln?ln.nextSibling:rp.firstChild);return}
  rp.setAttribute(prop,prop==='u'?(val?'sng':'none'):(val?'1':'0'))}
