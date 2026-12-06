/* pptx.js: PowerPoint rendering, thumbnails, slide reorder/duplicate/delete */
let SL;
function hexMod(hex,el){let [r,g,bb]=[0,2,4].map(i=>parseInt(hex.substr(i,2),16)/255);const get=n=>{const x=kid(el,'a',n);return x?+at(x,'val')/100000:null};
  const lm=get('lumMod'),lo=get('lumOff'),sh=get('shade'),ti=get('tint');
  if(lm!==null||lo!==null){const mx=Math.max(r,g,bb),mn=Math.min(r,g,bb);let l=(mx+mn)/2,h=0,s=0;if(mx!==mn){const d=mx-mn;s=l>.5?d/(2-mx-mn):d/(mx+mn);h=mx===r?(g-bb)/d+(g<bb?6:0):mx===g?(bb-r)/d+2:(r-g)/d+4;h/=6}l=Math.min(1,Math.max(0,l*(lm??1)+(lo??0)));const q=l<.5?l*(1+s):l+s-l*s,pp=2*l-q,f=tt=>{tt=(tt+1)%1;return tt<1/6?pp+(q-pp)*6*tt:tt<.5?q:tt<2/3?pp+(q-pp)*(2/3-tt)*6:pp};[r,g,bb]=s?[f(h+1/3),f(h),f(h-1/3)]:[l,l,l]}
  if(sh!==null)[r,g,bb]=[r,g,bb].map(v=>v*sh);if(ti!==null)[r,g,bb]=[r,g,bb].map(v=>v+(1-v)*(1-ti));
  return'#'+[r,g,bb].map(v=>Math.round(Math.min(1,Math.max(0,v))*255).toString(16).padStart(2,'0')).join('')}
function color(holder){if(!holder)return null;const sf=holder.localName==='solidFill'?holder:kid(holder,'a','solidFill');if(!sf)return null;const c=sf.firstElementChild;if(!c)return null;
  let hex=null;if(c.localName==='srgbClr')hex=at(c,'val');else if(c.localName==='sysClr')hex=at(c,'lastClr');else if(c.localName==='schemeClr'){let n=at(c,'val');n={bg1:'lt1',tx1:'dk1',bg2:'lt2',tx2:'dk2'}[n]||n;hex=SL.theme[n]}
  return hex&&/^[0-9a-f]{6}$/i.test(hex)?hexMod(hex,c):null}
async function renderPptx(){
  const pres=await xml(S.main),pr=await rels(S.main),sz=kid(pres.documentElement,'p','sldSz');
  SL={cx:+at(sz,'cx')||12192000,cy:+at(sz,'cy')||6858000,theme:{},list:[]};SL.wpt=SL.cx/12700;
  const grid=document.createElement('div');grid.className='pptGrid';const th=document.createElement('nav');th.className='thumbs';const main=document.createElement('div');grid.append(th,main);view.appendChild(grid);SL.main=main;SL.thumbs=th;
  for(const id of kids(kid(pres.documentElement,'p','sldIdLst'),'p','sldId')){const r=pr[rid(id,'id')];if(!r)continue;SL.list.push({id,path:r.target});await renderSlide(r.target,SL.list.length-1)}
  buildThumbs();
}
async function renderSlide(sp,i){
  const sd=await xml(sp),sr=await rels(sp),lay=relByType(sr,'/slideLayout'),ld=lay&&await xml(lay.target),lr=lay?await rels(lay.target):{},mas=relByType(lr,'/slideMaster'),md=mas&&await xml(mas.target),mr=mas?await rels(mas.target):{};
  const th=relByType(mr,'/theme'),td=th&&await xml(th.target);if(td&&!Object.keys(SL.theme).length)for(const c of (all(td,'a','clrScheme')[0]||{children:[]}).children){const v=c.firstElementChild;if(v)SL.theme[c.localName]=v.localName==='sysClr'?at(v,'lastClr'):at(v,'val')}
  const ctx={sd,ld,md,sp,tx:md&&kid(md.documentElement,'p','txStyles')};
  const wrap=document.createElement('div');wrap.className='slideWrap';wrap.dataset.i=i;
  wrap.innerHTML='<div class="slideHd"><b>'+esc(t('slide',{n:i+1}))+'</b>'+[['up','slUp',i===0],['down','slDown',false],['dup','slDup',false],['del','slDel',false]].map(([op,k,dis])=>'<button type="button" data-op="'+op+'" data-i="'+i+'"'+(dis?' disabled':'')+'>'+esc(t(k))+'</button>').join('')+'</div>';
  const sl=document.createElement('div');sl.className='slide';sl.style.aspectRatio=SL.cx+'/'+SL.cy;wrap.appendChild(sl);SL.main.appendChild(wrap);
  for(const [d,rm] of [[sd,sr],[ld,lr],[md,mr]]){const bg=d&&path(d.documentElement,[['p','cSld'],['p','bg'],['p','bgPr']]);if(!bg)continue;const c=color(bg);if(c){sl.style.background=c;break}const bl=all(bg,'a','blip')[0],u=bl&&rm[rid(bl)]&&S.media.get(rm[rid(bl)].target);if(u){sl.style.background='url("'+u+'") center/cover';break}}
  const id0=()=>({x0:0,y0:0,sx:1,sy:1});
  if(md&&(!ld||at(ld.documentElement,'showMasterSp')!=='0'))tree(path(md.documentElement,[['p','cSld'],['p','spTree']]),sl,{...ctx,rm:mr,deco:true},id0());
  if(ld)tree(path(ld.documentElement,[['p','cSld'],['p','spTree']]),sl,{...ctx,rm:lr,deco:true},id0());
  tree(path(sd.documentElement,[['p','cSld'],['p','spTree']]),sl,{...ctx,rm:sr,deco:false},id0());
  const nt=relByType(sr,'/notesSlide');if(nt){(SL.notes=SL.notes||{})[nt.target]=i;const nd=await xml(nt.target);const body=nd&&all(nd,'p','sp').find(s=>{const ph=all(s,'p','ph')[0];return ph&&at(ph,'type')==='body'});const txb=body&&kid(body,'p','txBody');if(txb){const box=document.createElement('div');box.className='notes';box.innerHTML='<small>'+esc(t('notes'))+'</small>';for(const p of kids(txb,'a','p'))box.appendChild(pptPara(p,{f:'a',path:nt.target,plain:true}));wrap.appendChild(box)}}
}
function phOf(sp){const nv=sp.firstElementChild,ph=nv&&all(nv,'p','ph')[0];if(!ph)return null;return{type:at(ph,'type')||'body',idx:at(ph,'idx')}}
const normT=x=>({ctrTitle:'title',subTitle:'body',obj:'body'}[x]||x);
function findPh(d,ph,byIdx){if(!d)return null;for(const s of all(d,'p','sp')){const q=phOf(s);if(!q)continue;if(byIdx&&ph.idx!=null&&q.idx===ph.idx)return s;if(!byIdx&&normT(q.type)===normT(ph.type))return s}return null}
function xfrmOf(sp,ctx,ph){const tryX=s=>{if(!s)return null;const pr=kid(s,'p','spPr')||kid(s,'p','grpSpPr');const x=kid(pr,'a','xfrm')||kid(s,'p','xfrm');return x&&kid(x,'a','off')?x:null};
  const x=tryX(sp);if(x||!ph)return x;return tryX(findPh(ctx.ld,ph,true))||tryX(findPh(ctx.ld,ph,false))||tryX(findPh(ctx.md,ph,false))}
function tree(node,sl,ctx,tf){if(!node)return;
  for(const el of node.children){if(el.namespaceURI!==NS.p)continue;const ln=el.localName;if(!['sp','pic','graphicFrame','grpSp'].includes(ln))continue;
    const ph=phOf(el);if(ctx.deco&&ph)continue;
    const x=xfrmOf(el,ctx,ph);if(!x)continue;const off=kid(x,'a','off'),ext=kid(x,'a','ext');
    const X=tf.x0+(+at(off,'x'))*tf.sx,Y=tf.y0+(+at(off,'y'))*tf.sy,W=(+at(ext,'cx'))*tf.sx,H=(+at(ext,'cy'))*tf.sy;
    if(ln==='grpSp'){const co=kid(x,'a','chOff'),ce=kid(x,'a','chExt');const sx=ce&&+at(ce,'cx')?W/+at(ce,'cx'):tf.sx,sy=ce&&+at(ce,'cy')?H/+at(ce,'cy'):tf.sy;tree(el,sl,ctx,{x0:X-(co?+at(co,'x')*sx:0),y0:Y-(co?+at(co,'y')*sy:0),sx,sy});continue}
    const box=document.createElement('div');box.className='shp'+(ctx.deco?' deco':'');Object.assign(box.style,{left:X/SL.cx*100+'%',top:Y/SL.cy*100+'%',width:W/SL.cx*100+'%',height:H/SL.cy*100+'%'});
    const rot=+at(x,'rot')||0;if(rot)box.style.transform='rotate('+rot/60000+'deg)';
    if(ln==='pic'){const bl=all(el,'a','blip')[0],r=bl&&ctx.rm[rid(bl)],u=r&&S.media.get(r.target);box.innerHTML=u?'<img alt="" src="'+u+'">':'<div class="noimg"></div>';if(!ctx.deco&&bl){box.classList.add('pic');box.title=t('imgHint');IMG.set(box,{blip:bl,part:ctx.sp,kind:'pptx',pic:el})}sl.appendChild(box);continue}
    if(ln==='graphicFrame'){const tbl=all(el,'a','tbl')[0];if(!tbl)continue;const grid=kids(kid(tbl,'a','tblGrid'),'a','gridCol').map(g=>+at(g,'w')),tw=grid.reduce((a,b2)=>a+b2,0)||1;const T2=document.createElement('table');T2.innerHTML='<colgroup>'+grid.map(g=>'<col style="width:'+(g/tw*100)+'%">').join('')+'</colgroup>';
      for(const tr of kids(tbl,'a','tr')){const r=T2.insertRow();for(const tc of kids(tr,'a','tc')){if(at(tc,'hMerge')==='1'||at(tc,'vMerge')==='1')continue;const c=r.insertCell();if(at(tc,'gridSpan'))c.colSpan=+at(tc,'gridSpan');if(at(tc,'rowSpan'))c.rowSpan=+at(tc,'rowSpan');const f=color(kid(tc,'a','tcPr'));if(f)c.style.background=f;for(const p of kids(kid(tc,'a','txBody'),'a','p'))c.appendChild(pptPara(p,{f:'a',path:ctx.sp,deco:ctx.deco,def:{sz:14,col:null}}))}}
      box.appendChild(T2);sl.appendChild(box);continue}
    const spPr=kid(el,'p','spPr'),fill=color(spPr);if(fill)box.style.background=fill;const ln2=kid(spPr,'a','ln');if(ln2&&!kid(ln2,'a','noFill')){const lc=color(ln2);if(lc)box.style.outline=Math.max(1,(+at(ln2,'w')||12700)/12700*.6)+'px solid '+lc}
    const prst=kid(spPr,'a','prstGeom');if(prst&&at(prst,'prst')==='ellipse')box.style.borderRadius='50%';if(prst&&at(prst,'prst')==='roundRect')box.style.borderRadius='1.2cqw';
    const txb=kid(el,'p','txBody');
    if(txb&&kids(txb,'a','p').length){const bp=kid(txb,'a','bodyPr'),tb=document.createElement('div');tb.className='tb';const an=at(bp,'anchor');tb.style.justifyContent=an==='ctr'?'center':an==='b'?'flex-end':'flex-start';
      const na=kid(bp,'a','normAutofit'),scale=na&&at(na,'fontScale')?+at(na,'fontScale')/100000:1;
      const pt=ph?normT(ph.type):null,styleNode=ctx.tx&&(pt==='title'?kid(ctx.tx,'p','titleStyle'):pt?kid(ctx.tx,'p','bodyStyle'):null);
      const def={sz:pt==='title'?(ph.type==='ctrTitle'?44:36):pt?20:18,col:null,styleNode,bul:pt==='body'&&ph.type!=='subTitle'&&!ctx.deco,scale,center:!!ph&&(ph.type==='ctrTitle'||ph.type==='subTitle')};
      for(const p of kids(txb,'a','p'))tb.appendChild(pptPara(p,{f:'a',path:ctx.sp,deco:ctx.deco,def}));box.appendChild(tb)}
    sl.appendChild(box)}
}
function lvlStyle(def,lvl){const s=def&&def.styleNode&&kid(def.styleNode,'a','lvl'+(lvl+1)+'pPr');const d=kid(s,'a','defRPr');return{sz:d&&at(d,'sz')?+at(d,'sz')/100:null,col:color(d),bu:s&&kid(s,'a','buNone')?false:null}}
function pptPara(p,b){
  const row=document.createElement('div');row.className='para';if(!b.deco){R.set(p,row);if(p.hasAttribute('ofechg'))row.classList.add('chg')}
  const pPr=kid(p,'a','pPr'),def=b.def||{sz:15},lvl=+at(pPr,'lvl')||0,ls=lvlStyle(def,lvl);
  const al=at(pPr,'algn');row.style.textAlign=al==='ctr'?'center':al==='r'?'right':al==='just'?'justify':def.center?'center':'left';if(lvl)row.style.marginLeft=(lvl*1.6)+'em';
  if(def.bul&&!kid(pPr,'a','buNone')&&ls.bu!==false)row.classList.add('bul');
  if(kid(pPr,'a','buChar')||kid(pPr,'a','buAutoNum'))row.classList.add('bul');
  const sc=def.scale||1,baseSz=(ls.sz||def.sz)*sc,u=b.plain?null:(x=>x/SL.wpt*100+'cqw');
  const end=kid(p,'a','endParaRPr');row.style.fontSize=u?u(end&&at(end,'sz')?+at(end,'sz')/100*sc:baseSz):'';const dc=ls.col||def.col;if(dc&&!b.plain)row.style.color=dc;
  const ed=document.createElement('span');
  for(const r of [...p.children].filter(c=>c.localName==='r'||c.localName==='fld')){const tx=kid(r,'a','t');if(!tx)continue;const sp=document.createElement('span');sp.textContent=tx.textContent;const rp=kid(r,'a','rPr');
    if(rp){if(at(rp,'b')==='1')sp.style.fontWeight='700';if(at(rp,'i')==='1')sp.style.fontStyle='italic';if(at(rp,'u')&&at(rp,'u')!=='none')sp.style.textDecoration='underline';if(at(rp,'sz')&&u)sp.style.fontSize=u(+at(rp,'sz')/100*sc);const c=color(rp);if(c&&!b.plain)sp.style.color=c}
    if(u&&!sp.style.fontSize)sp.style.fontSize=u(baseSz);ed.appendChild(sp)}
  if(b.deco)ed.className='ed';else bindEd(ed,p,b);row.appendChild(ed);return row;
}

/* ---------- thumbnails ---------- */
function miniOf(wrap){const m=wrap.querySelector('.slide').cloneNode(true);m.classList.add('mini');m.querySelectorAll('[contenteditable]').forEach(e=>e.removeAttribute('contenteditable'));return m}
function buildThumbs(){const ws=[...SL.main.querySelectorAll('.slideWrap')];ws.forEach((w,k)=>{const d=w.querySelector('[data-op=down]');if(d)d.disabled=k===ws.length-1});SL.thumbs.innerHTML='';for(const wrap of SL.main.querySelectorAll('.slideWrap')){const b=document.createElement('button');b.type='button';b.textContent=+wrap.dataset.i+1;b.appendChild(miniOf(wrap));b.onclick=()=>wrap.scrollIntoView({behavior:'smooth',block:'start'});SL.thumbs.appendChild(b)}}
const thumbT=new Map();
function updateThumb(el){const wrap=el.closest('.slideWrap');if(!wrap||!SL)return;clearTimeout(thumbT.get(wrap));thumbT.set(wrap,setTimeout(()=>{const b=SL.thumbs.children[+wrap.dataset.i];if(b){const old=b.querySelector('.mini');old&&old.replaceWith(miniOf(wrap))}},600))}

/* ---------- slide operations ---------- */
let delArmed=-1,delT=0;
async function slideOp(op,i){
  const presP=S.main,prelsP=relsOf(S.main),ctP='[Content_Types].xml';await relsDoc(S.main);await ctDoc();
  const pres=S.docs.get(presP),lst=kid(pres.documentElement,'p','sldIdLst'),ids=kids(lst,'p','sldId'),el=ids[i];if(!el)return;
  const sections=all(pres,'p14','sldId');
  if(op==='up'||op==='down'){const j=op==='up'?i-1:i+1;if(j<0||j>=ids.length)return;cp([presP]);op==='up'?lst.insertBefore(el,ids[j]):lst.insertBefore(ids[j],el)}
  else if(op==='del'){if(ids.length<2)return say('think',t('lastSlide'));if(delArmed!==i||Date.now()-delT>5000){delArmed=i;delT=Date.now();return say('question',t('confirmDel'))}delArmed=-1;
    cp([presP,prelsP]);const r=el.getAttributeNS(NS.r,'id'),sid=at(el,'id');el.remove();for(const x of all(S.docs.get(prelsP),'pr','Relationship'))if(at(x,'Id')===r)x.remove();for(const s of sections)if(at(s,'id')===sid)s.remove()}
  else if(op==='dup'){const src=SL.list[i].path;await xml(src);await xml(relsOf(src));
    const nums=[...Object.keys(S.zip.files),...S.docs.keys()].map(p=>(p.match(/^ppt\/slides\/slide(\d+)\.xml$/)||[])[1]).filter(Boolean).map(Number);const n=Math.max(0,...nums)+1,np='ppt/slides/slide'+n+'.xml';
    cp([presP,prelsP,ctP,np,relsOf(np)]);
    S.docs.set(np,parseX(ser(S.docs.get(src))));const sr=S.docs.get(relsOf(src));if(sr){const nr=parseX(ser(sr));for(const x of all(nr,'pr','Relationship'))if(/\/(notesSlide|comments)$/.test(at(x,'Type')||''))x.remove();S.docs.set(relsOf(np),nr);dirty(relsOf(np))}
    ctOverride(S.docs.get(ctP),np,'application/vnd.openxmlformats-officedocument.presentationml.slide+xml');
    const newRid=addRel(S.docs.get(prelsP),'slide',relTarget(presP,np));
    const newId=String(Math.max(255,...kids(lst,'p','sldId').map(x=>+at(x,'id')))+1);const ne=mkEl(pres,'p','sldId');ne.setAttribute('id',newId);ne.setAttributeNS(NS.r,'r:id',newRid);lst.insertBefore(ne,el.nextSibling);
    for(const s of sections)if(at(s,'id')===at(el,'id')){const c=s.cloneNode(false);c.setAttribute('id',newId);s.parentNode.insertBefore(c,s.nextSibling)}
    dirty(np);dirty(ctP)}
  else return;
  lst.setAttribute('ofechg','1');dirty(presP);dirty(prelsP);await rerender();
}
async function finishPptx(){
  const pr=await rels(S.main);const refd=new Set(Object.values(pr).filter(r=>r.type.endsWith('/slide')).map(r=>r.target));let removed=false;
  const ct=await ctDoc();
  for(const p of new Set([...Object.keys(S.zip.files),...S.docs.keys()].filter(x=>/^ppt\/slides\/slide\d+\.xml$/.test(x))))if(!refd.has(p)){
    const sr=await rels(p),nt=relByType(sr,'/notesSlide');const kill=[p,relsOf(p)];if(nt)kill.push(nt.target,relsOf(nt.target));
    for(const k of kill){S.zip.remove(k);S.docs.delete(k);S.touched.delete(k);ctRemove(ct,k)}removed=true}
  if(removed){S.touched.add('[Content_Types].xml');U.st=[];U.rd=[];updUndo()}
}
