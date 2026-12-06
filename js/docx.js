/* docx.js: Word rendering, comments, tracked changes, paragraph and table tools */
async function renderDocx(){
  const doc=await xml(S.main),dr=await rels(S.main),st=await xml('word/styles.xml');S.styles={};S.wrels=dr;S.hrels={};
  for(const s of all(st,'w','style')){const n=kid(s,'w','name');S.styles[s.getAttributeNS(NS.w,'styleId')]=(n?n.getAttributeNS(NS.w,'val'):'').toLowerCase()}
  S.comments=new Map();const cr=relByType(dr,'/comments');S.cpath=cr?cr.target:'word/comments.xml';const cd=await xml(S.cpath);
  for(const c of all(cd,'w','comment'))S.comments.set(c.getAttributeNS(NS.w,'id'),{author:c.getAttributeNS(NS.w,'author')||'',text:all(c,'w','p').map(p=>textOf(p,'w')).join('\n'),el:c});
  const paper=document.createElement('div');paper.className='paper';view.appendChild(paper);
  const ref=kind=>all(doc,'w',kind+'Reference').map(r=>dr[rid(r,'id')]).filter(Boolean).map(r=>r.target).filter((v,i,a)=>a.indexOf(v)===i);
  const body=kid(doc.documentElement,'w','body');walk(body,paper,{f:'w',path:S.main});
  for(const [kind,cls] of [['header','head'],['footer','foot']])for(const p of ref(kind)){const d=await xml(p);if(!d||!all(d,'w','t').length)continue;const box=document.createElement('div');box.className='hf '+cls;box.dataset.l=t(kind);S.hrels[p]=await rels(p);walk(d.documentElement,box,{f:'w',path:p});cls==='foot'?paper.appendChild(box):paper.prepend(box)}
}
function walk(parent,out,b){
  for(const el of parent.children){if(el.namespaceURI!==NS.w)continue;
    if(el.localName==='p')out.appendChild(docxPara(el,b));
    else if(el.localName==='tbl'){const tb=document.createElement('table');for(const tr of kids(el,'w','tr')){const r=tb.insertRow();for(const tc of kids(tr,'w','tc')){const pr=kid(tc,'w','tcPr'),vm=kid(pr,'w','vMerge');if(vm&&vm.getAttributeNS(NS.w,'val')!=='restart')continue;const c=r.insertCell(),gs=kid(pr,'w','gridSpan');if(gs)c.colSpan=+gs.getAttributeNS(NS.w,'val')||1;const sh=kid(pr,'w','shd'),fill=sh&&sh.getAttributeNS(NS.w,'fill');if(fill&&/^[0-9a-f]{6}$/i.test(fill))c.style.background='#'+fill;walk(tc,c,b)}}out.appendChild(tb)}
    else if(el.localName==='sdt'){const c=kid(el,'w','sdtContent');if(c)walk(c,out,b)}
  }
}
function docxPara(p,b){
  const row=document.createElement('div');row.className='para';R.set(p,row);if(p.hasAttribute('ofechg'))row.classList.add('chg');const pPr=kid(p,'w','pPr');
  const sn=S.styles[wv(pPr,'pStyle')]||'';const h=sn.match(/^heading (\d)/);if(h)row.classList.add('h'+Math.min(+h[1],3));else if(sn==='title')row.classList.add('title');else if(sn==='subtitle')row.classList.add('sub');
  if(kid(pPr,'w','numPr')||sn==='list paragraph')row.classList.add('li');
  const jc=wv(pPr,'jc');if(jc)row.style.textAlign={center:'center',right:'right',end:'right',both:'justify'}[jc]||'left';
  const rm=b.path===S.main?S.wrels:S.hrels[b.path]||{};
  for(const bl of all(p,'a','blip')){if(nearestP(bl,'w')!==p)continue;const tg=rm[rid(bl)],u=tg&&S.media.get(tg.target);if(u){const im=document.createElement('img');im.src=u;im.className='pimg';im.alt='';im.title=t('imgHint');IMG.set(im,{blip:bl,part:b.path,kind:'docx',p});row.appendChild(im)}}
  const ed=document.createElement('span');
  for(const r of all(p,'w','r')){if(nearestP(r,'w')!==p)continue;const ts=kids(r,'w','t');if(!ts.length)continue;const sp=document.createElement('span');sp.textContent=ts.map(x=>x.textContent).join('');const rp=kid(r,'w','rPr');
    if(rp){const on=n=>{const v=wv(rp,n);return v!==null&&v!=='0'&&v!=='false'};if(on('b'))sp.style.fontWeight='700';if(on('i'))sp.style.fontStyle='italic';const u=wv(rp,'u');if(u!==null&&u!=='none')sp.style.textDecoration='underline';if(on('strike'))sp.style.textDecoration='line-through';const c=wv(rp,'color');if(c&&/^[0-9a-f]{6}$/i.test(c))sp.style.color='#'+c;const sz=wv(rp,'sz');if(sz&&+sz)sp.style.fontSize=(+sz/2*1.25)+'px';const hl=wv(rp,'highlight');if(hl&&hl!=='none')sp.style.background=hl}
    ed.appendChild(sp)}
  bindEd(ed,p,b);row.appendChild(ed);
  if(b.path===S.main)for(const cr of all(p,'w','commentReference')){if(nearestP(cr,'w')!==p)continue;const id=cr.getAttributeNS(NS.w,'id'),c=S.comments.get(id);if(!c)continue;const box=document.createElement('div');box.className='cmt';box.innerHTML='<span><b>'+esc(c.author)+'</b> '+esc(c.text)+'</span><button type="button" data-cid="'+esc(id)+'">'+esc(t('cmtDel'))+'</button>';row.appendChild(box)}
  return row;
}

/* ---------- comments ---------- */
const initials=a=>(a||'R').split(/\s+/).map(x=>x[0]||'').join('').slice(0,3).toUpperCase();
async function addComment(text,author){
  const sel=selEds(true).filter(x=>x.b.path===S.main);if(!sel.length)return say('think',t('caretFirst'));
  const relP=relsOf(S.main);await relsDoc(S.main);await ctDoc();await xml(S.cpath);
  cp([S.main,relP,'[Content_Types].xml',S.cpath]);
  let cd=S.docs.get(S.cpath);
  if(!cd){cd=parseX('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="'+NS.w+'"/>');S.docs.set(S.cpath,cd);addRel(S.docs.get(relP),'comments',relTarget(S.main,S.cpath));ctOverride(S.docs.get('[Content_Types].xml'),S.cpath,'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml');dirty(relP);dirty('[Content_Types].xml')}
  const d=S.docs.get(S.main);const ids=[...all(cd,'w','comment'),...all(d,'w','commentRangeStart'),...all(d,'w','commentReference')].map(c=>+c.getAttributeNS(NS.w,'id')||0);const id=String(Math.max(-1,...ids)+1);
  const first=sel[0],last=sel[sel.length-1];
  const r1=runsIn(first.b.p,'w',first.s,first===last?first.e:textOf(first.b.p,'w').length);
  const r2=first===last?r1:runsIn(last.b.p,'w',0,last.e);
  const mk=n=>{const e=mkEl(d,'w',n);e.setAttributeNS(NS.w,'w:id',id);return e};
  const cs=mk('commentRangeStart'),ce=mk('commentRangeEnd'),refRun=mkEl(d,'w','r');refRun.appendChild(mk('commentReference'));
  if(r1.length)r1[0].parentNode.insertBefore(cs,r1[0]);else first.b.p.appendChild(cs);
  const lr=r2[r2.length-1];if(lr){lr.parentNode.insertBefore(ce,lr.nextSibling);ce.parentNode.insertBefore(refRun,ce.nextSibling)}else{last.b.p.appendChild(ce);last.b.p.appendChild(refRun)}
  const c=mkEl(cd,'w','comment');c.setAttributeNS(NS.w,'w:id',id);c.setAttributeNS(NS.w,'w:author',author||'Reviewer');c.setAttributeNS(NS.w,'w:date',new Date().toISOString().replace(/\.\d+Z$/,'Z'));c.setAttributeNS(NS.w,'w:initials',initials(author));
  text.split(/\r?\n/).forEach((line,i)=>{const cp2=mkEl(cd,'w','p');if(i===0){const ar=mkEl(cd,'w','r');ar.appendChild(mkEl(cd,'w','annotationRef'));cp2.appendChild(ar)}const r=mkEl(cd,'w','r'),tt=mkEl(cd,'w','t');tt.textContent=line;fixSpace(tt);r.appendChild(tt);cp2.appendChild(r);c.appendChild(cp2)});
  cd.documentElement.appendChild(c);dirty(S.main);dirty(S.cpath);
  await rerender();say('thumbs',t('cmtAdded'));
}
async function deleteComment(id){
  const extra=['word/commentsExtended.xml','word/commentsIds.xml','word/commentsExtensible.xml'];for(const p of extra)await xml(p);
  cp([S.main,S.cpath,...extra.filter(p=>S.docs.has(p))]);
  const d=S.docs.get(S.main),cd=S.docs.get(S.cpath);
  for(const n of [...all(d,'w','commentRangeStart'),...all(d,'w','commentRangeEnd')])if(n.getAttributeNS(NS.w,'id')===id)n.remove();
  for(const n of all(d,'w','commentReference'))if(n.getAttributeNS(NS.w,'id')===id){const r=n.parentNode;r.localName==='r'?r.remove():n.remove()}
  const c=all(cd,'w','comment').find(x=>x.getAttributeNS(NS.w,'id')===id);const pids=c?all(c,'w','p').map(p=>p.getAttributeNS(NS.w14,'paraId')).filter(Boolean):[];if(c)c.remove();
  const durable=[];for(const p of extra){const x=S.docs.get(p);if(!x)continue;for(const el of [...x.documentElement.children]){const attrs=[...el.attributes];const pid=attrs.find(a=>a.localName==='paraId'),dur=attrs.find(a=>a.localName==='durableId');if((pid&&pids.includes(pid.value))||(dur&&durable.includes(dur.value)&&!pid)){if(dur)durable.push(dur.value);el.remove();dirty(p)}}}
  dirty(S.main);dirty(S.cpath);await rerender();
}

/* ---------- tracked changes (applied to a copy at save time) ---------- */
const tokens=s=>s.match(/\s+|[^\s]+/g)||[];
function diffOps(a,b){const A=tokens(a),Bt=tokens(b),n=A.length,m=Bt.length;let p=0;while(p<n&&p<m&&A[p]===Bt[p])p++;let q=0;while(q<n-p&&q<m-p&&A[n-1-q]===Bt[m-1-q])q++;
  const a2=A.slice(p,n-q),b2=Bt.slice(p,m-q),N=a2.length,M=b2.length,ops=[];const push=(k,s)=>{if(!s)return;const l=ops[ops.length-1];if(l&&l.t===k)l.s+=s;else ops.push({t:k,s})};
  push('eq',A.slice(0,p).join(''));
  if(N*M>4e6){push('del',a2.join(''));push('ins',b2.join(''))}else{const dp=[];for(let i=0;i<=N;i++)dp.push(new Uint32Array(M+1));for(let i=N-1;i>=0;i--)for(let j=M-1;j>=0;j--)dp[i][j]=a2[i]===b2[j]?dp[i+1][j+1]+1:Math.max(dp[i+1][j],dp[i][j+1]);
    let i=0,j=0;while(i<N||j<M){if(i<N&&j<M&&a2[i]===b2[j]){push('eq',a2[i]);i++;j++}else if(i<N&&(j>=M||dp[i+1][j]>=dp[i][j+1])){push('del',a2[i]);i++}else{push('ins',b2[j]);j++}}}
  push('eq',A.slice(n-q).join(''));return ops}
function trackP(p,author,date,idc){
  const d=p.ownerDocument,O=at(p,'ofeo')??'',N=textOf(p,'w');
  const rev=n=>{const e=mkEl(d,'w',n);e.setAttributeNS(NS.w,'w:id',String(idc.n++));e.setAttributeNS(NS.w,'w:author',author);e.setAttributeNS(NS.w,'w:date',date);return e};
  if(p.hasAttribute('ofenew')){let pPr=kid(p,'w','pPr');if(!pPr){pPr=mkEl(d,'w','pPr');p.insertBefore(pPr,p.firstChild)}let rp=kid(pPr,'w','rPr');if(!rp){rp=mkEl(d,'w','rPr');pPr.insertBefore(rp,kid(pPr,'w','sectPr')||kid(pPr,'w','pPrChange'))}rp.insertBefore(rev('ins'),rp.firstChild)}
  if(O===N)return;
  const segs=[];let pos=0;for(const o of diffOps(O,N)){if(o.t==='del')segs.push({t:'del',at:pos,s:o.s});else{segs.push({t:o.t,a:pos,b:pos+o.s.length});pos+=o.s.length}}
  for(const g of segs)if(g.t!=='del'){splitAt(p,'w',g.a);splitAt(p,'w',g.b)}
  const tr=textRuns(p,'w').filter(x=>x.e>x.s);
  for(const g of segs)if(g.t==='ins')for(const r of [...new Set(tr.filter(x=>x.s>=g.a&&x.e<=g.b).map(x=>x.run))]){if(r.localName!=='r'||r.parentNode.localName==='ins')continue;const w=rev('ins');r.parentNode.insertBefore(w,r);w.appendChild(r)}
  const up=r=>r.parentNode.localName==='ins'?r.parentNode:r;
  for(const g of segs)if(g.t==='del'){const ref=tr.find(x=>x.s>=g.at),prev=[...tr].reverse().find(x=>x.e<=g.at),src=prev||ref;const dr=mkEl(d,'w','r'),srp=src&&kid(src.run,'w','rPr');if(srp)dr.appendChild(srp.cloneNode(true));const dt=mkEl(d,'w','delText');dt.textContent=g.s;dt.setAttributeNS(NS.xml,'xml:space','preserve');dr.appendChild(dt);const del=rev('del');del.appendChild(dr);
    if(ref){const a=up(ref.run);a.parentNode.insertBefore(del,a)}else if(prev){const a=up(prev.run);a.parentNode.insertBefore(del,a.nextSibling)}else p.appendChild(del)}
}
function trackDoc(doc,author,date){const idc={n:90000};for(const p of [...doc.querySelectorAll('[ofechg]')])if(p.namespaceURI===NS.w&&p.localName==='p')trackP(p,author,date,idc)}

/* ---------- paragraph move and table rows ---------- */
const isBlock=e=>e&&e.namespaceURI===NS.w&&['p','tbl','sdt'].includes(e.localName);
function sibBlock(el,dir){let s=dir<0?el.previousElementSibling:el.nextElementSibling;while(s&&!isBlock(s)){if(s.localName==='sectPr')return null;s=dir<0?s.previousElementSibling:s.nextElementSibling}return s}
async function movePara(dir){const ed=caretEd();if(!ed)return say('think',t('caretFirst'));const b=B.get(ed),p=b.p,s=sibBlock(p,dir);if(!s)return;cp([b.path]);
  if(dir<0)p.parentNode.insertBefore(p,s);else p.parentNode.insertBefore(p,s.nextSibling);markP(p,'w');dirty(b.path);await rerender();const ne=edOf(p);if(ne){R.get(p).scrollIntoView({block:'center'});setCaret(ne,0)}}
async function tableRow(add){const ed=caretEd();if(!ed)return say('think',t('inTable'));const b=B.get(ed);let tr=b.p.parentNode;while(tr&&!(tr.localName==='tr'&&tr.namespaceURI===NS.w))tr=tr.parentNode;if(!tr)return say('think',t('inTable'));
  if(!add&&kids(tr.parentNode,'w','tr').length<2)return say('think',t('oneRow'));cp([b.path]);
  if(add){const nr=tr.cloneNode(true);for(const tc of kids(nr,'w','tc')){const ps=kids(tc,'w','p');for(const el of [...tc.children])if(el.localName!=='tcPr'&&el!==ps[0])el.remove();let p0=ps[0];if(!p0){p0=mkEl(tc.ownerDocument,'w','p');tc.appendChild(p0)}
      for(const r of all(p0,'w','r'))if(r.querySelector('drawing,pict,object,AlternateContent,commentReference'))r.remove();for(const n of [...all(p0,'w','commentRangeStart'),...all(p0,'w','commentRangeEnd'),...all(p0,'w','bookmarkStart'),...all(p0,'w','bookmarkEnd')])n.remove();
      applyEdit(FMT.w.nodes(p0),'',FMT.w.make(p0));p0.removeAttributeNS(NS.w14,'paraId');p0.removeAttributeNS(NS.w14,'textId');p0.setAttribute('ofeo','');p0.setAttribute('ofechg','1');p0.setAttribute('ofenew','1')}
    tr.parentNode.insertBefore(nr,tr.nextSibling)}
  else{tr.parentNode.setAttribute('ofechg','1');tr.remove()}
  dirty(b.path);await rerender()}
