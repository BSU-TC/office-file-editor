/* a11y.js: accessibility checker with one-click fixes, Word paragraph styles, AI alt text */
NS.dc='http://purl.org/dc/elements/1.1/';NS.xdr='http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
let AX=[];
const BAD_ALT=/^(image|img|picture|pic|graphic|photo|screenshot|logo|chart|그림|사진|이미지|스크린샷)[\s_-]*\d*$/i;
const altBad=v=>{v=(v||'').trim();return v.length<3||/\.(png|jpe?g|gif|bmp|emf|wmf|svg|tiff?|webp)$/i.test(v)||BAD_ALT.test(v)};
const hex2=(r,g,b)=>[r,g,b].map(v=>Math.round(Math.max(0,Math.min(255,v))).toString(16).padStart(2,'0')).join('');
function lum(h){const c=[0,2,4].map(i=>parseInt(h.substr(i,2),16)/255).map(v=>v<=.03928?v/12.92:Math.pow((v+.055)/1.055,2.4));return .2126*c[0]+.7152*c[1]+.0722*c[2]}
function contrast(a,b){const x=lum(a),y=lum(b);return(Math.max(x,y)+.05)/(Math.min(x,y)+.05)}
function fixColor(h,bg,need){let [r,g,b]=[0,2,4].map(i=>parseInt(h.substr(i,2),16));const dark=lum(bg)>.4;for(let k=0;k<60&&contrast(hex2(r,g,b),bg)<need;k++){if(dark){r*=.9;g*=.9;b*=.9}else{r+=(255-r)*.1;g+=(255-g)*.1;b+=(255-b)*.1}}return hex2(r,g,b).toUpperCase()}
function b64(bytes){let s='';for(let i=0;i<bytes.length;i+=0x8000)s+=String.fromCharCode.apply(null,bytes.subarray(i,i+0x8000));return btoa(s)}
async function imgOf(part,blip){const rm=await rels(part),tg=rm[rid(blip)];if(!tg||!tg.target)return null;const e=tg.target.split('.').pop().toLowerCase(),mime={png:'image/png',jpg:'image/jpeg',jpeg:'image/jpeg',gif:'image/gif',webp:'image/webp'}[e];if(!mime)return null;
  const bytes=S.bins.get(tg.target)||(S.zip.file(tg.target)&&await S.zip.file(tg.target).async('uint8array'));return bytes?{mime,b64:b64(bytes)}:null}
async function aiAlt(img){if(!img)throw new Error(t('axImgNo'));const out=await aiCall('You write alt text for images in school documents.','Write concise alt text (at most 125 characters) that describes this image for a screen reader user. Write it in '+langName(L,'en')+'. Return only the alt text, with no quotes.',[img]);return out.trim().replace(/^["']|["']$/g,'')}
async function corePath(){const r=relByType(await rels(''),'/core-properties');return r&&r.target}
async function docTitle(){const p=await corePath(),d=p&&await xml(p),el=d&&all(d,'dc','title')[0];return{p,val:el?el.textContent:''}}
async function setDocTitle(v){const p=await corePath();if(!p)return;const d=await xml(p);cp([p]);let el=all(d,'dc','title')[0];if(!el){el=d.createElementNS(NS.dc,'dc:title');d.documentElement.appendChild(el)}el.textContent=v;markEl(el,'');dirty(p)}
const TR_ORD=['cnfStyle','divId','gridBefore','gridAfter','wBefore','wAfter','cantSplit','trHeight','tblHeader','tblCellSpacing','jc','hidden','ins','del','trPrChange'];

/* ---------- checks ---------- */
async function a11yDocx(out){const doc=S.docs.get(S.main),body=kid(doc.documentElement,'w','body');
  const tt=await docTitle();if(tt.p&&!tt.val.trim())out.push({sev:'err',title:t('axNoTitle'),detail:t('axNoTitleD'),fix:{type:'text',ph:t('axTitlePh'),apply:v=>setDocTitle(v)}});
  for(const dp of all(doc,'wp','docPr')){const bl=all(dp.parentNode,'a','blip')[0],ds=(at(dp,'descr')||'').trim(),p=nearestP(dp,'w');
    if(!bl){const uri=at(all(dp.parentNode,'a','graphicData')[0],'uri')||'';if(/chart|diagram/.test(uri)&&!ds)out.push({sev:'err',title:t('axChartAlt'),detail:t('axChartAltD'),jump:()=>flashRow(R.get(p)),fix:{type:'text',ph:t('axAltPh'),apply:v=>{cp([S.main]);dp.setAttribute('descr',v);markEl(dp,'');dirty(S.main)}}});continue}
    if(ds&&!altBad(ds))continue;
    out.push({sev:'err',title:ds?t('axAltBad',{x:cut(ds)}):t('axAlt'),detail:ds?t('axAltBadD'):t('axAltD'),jump:()=>flashRow(R.get(p)),fix:{type:'alt',img:()=>imgOf(S.main,bl),apply:v=>{cp([S.main]);dp.setAttribute('descr',v);markEl(dp,'');dirty(S.main)}}})}
  const ps=all(body,'w','p').filter(p=>textOf(p,'w').trim()),hs=[];for(const p of ps){const m=(S.styles[wv(kid(p,'w','pPr'),'pStyle')]||'').match(/^heading (\d)/);if(m)hs.push({lv:+m[1],p})}
  if(!hs.length&&ps.length>=6)out.push({sev:'warn',title:t('axNoHead'),detail:t('axNoHeadD'),jump:()=>flashRow(R.get(ps[0]))});
  let prev=0;for(const h of hs){if(prev&&h.lv>prev+1)out.push({sev:'warn',title:t('axSkip',{a:prev,b:h.lv}),detail:t('axSkipD'),jump:()=>flashRow(R.get(h.p))});prev=h.lv}
  const hsSet=new Set(hs.map(h=>h.p)),inTbl=p=>{let n=p.parentNode;while(n){if(n.localName==='tbl')return true;n=n.parentNode}return false};let fh=0;
  for(let i=0;i<ps.length-1&&fh<10;i++){const p=ps[i];if(hsSet.has(p)||inTbl(p)||/title|heading|list|caption|toc/.test(S.styles[wv(kid(p,'w','pPr'),'pStyle')]||''))continue;const tx=textOf(p,'w').trim();if(tx.length<2||tx.length>80||/[.:;,!?\u3002]$/.test(tx))continue;
    const runs=all(p,'w','r').filter(r=>nearestP(r,'w')===p&&kids(r,'w','t').some(x=>x.textContent.trim()));if(!runs.length)continue;const rpv=(r,n)=>wv(kid(r,'w','rPr'),n);
    if(!runs.every(r=>{const v=rpv(r,'b');return v!==null&&v!=='0'&&v!=='false'})&&!runs.every(r=>(+rpv(r,'sz')||0)>=28))continue;fh++;const lv=hs.length?2:1;
    out.push({sev:'warn',title:t('axFakeHead',{x:cut(tx)}),detail:t('axFakeHeadD'),jump:()=>flashRow(R.get(p)),fix:{type:'btn',label:t('axMakeHead',{n:lv}),rerender:true,apply:()=>styleP(p,S.main,'h'+lv)}})}
  const LIST_RE=/^\s*([\u2022\u00b7\u25aa\u25cf\-\*\u2013]|\d{1,2}[.)]|[a-zA-Z][.)])\s+/;let run=[];const flush=()=>{if(run.length>=2){const p0=run[0];out.push({sev:'warn',title:t('axManualList',{n:run.length}),detail:t('axManualListD'),jump:()=>flashRow(R.get(p0))})}run=[]};
  for(const p of ps){if(!inTbl(p)&&!kid(kid(p,'w','pPr'),'w','numPr')&&LIST_RE.test(textOf(p,'w')))run.push(p);else flush()}flush();
  for(const tbl of all(doc,'w','tbl')){const tr=kids(tbl,'w','tr')[0];if(!tr||kids(tbl,'w','tr').length<2)continue;const pr=kid(tr,'w','trPr');if(pr&&kid(pr,'w','tblHeader'))continue;const p=all(tr,'w','p')[0];
    out.push({sev:'warn',title:t('axTblHead'),detail:t('axTblHeadD'),jump:()=>p&&flashRow(R.get(p)),fix:{type:'btn',label:t('axFixHead'),apply:()=>{cp([S.main]);let pr2=kid(tr,'w','trPr');if(!pr2){pr2=mkEl(doc,'w','trPr');const ex=kid(tr,'w','tblPrEx');tr.insertBefore(pr2,ex?ex.nextSibling:tr.firstChild)}ordChild(pr2,'w','tblHeader',TR_ORD);markEl(tbl);dirty(S.main)}}})}
  const bad=new Map();for(const r of all(body,'w','r')){const rp=kid(r,'w','rPr'),c=wv(rp,'color');if(!c||!/^[0-9a-f]{6}$/i.test(c)||!kids(r,'w','t').some(x=>x.textContent.trim()))continue;const sz=+wv(rp,'sz')||22,bold=wv(rp,'b')!==null&&wv(rp,'b')!=='0',need=sz>=36||(bold&&sz>=28)?3:4.5,cr=contrast(c,'ffffff');
    if(cr<need){const k=c.toUpperCase();if(!bad.has(k))bad.set(k,{n:0,cr,need,p:nearestP(r,'w')});bad.get(k).n++}}
  for(const [c,v] of bad)out.push({sev:'err',title:t('axContrast',{c:'#'+c,n:v.n}),detail:t('axContrastD',{r:v.cr.toFixed(1)}),jump:()=>flashRow(R.get(v.p)),fix:{type:'btn',label:t('axFixDark'),rerender:true,apply:()=>{cp([S.main]);const nc=fixColor(c,'ffffff',4.6);for(const r of all(body,'w','r')){const cl=kid(kid(r,'w','rPr'),'w','color');if(cl&&(cl.getAttributeNS(NS.w,'val')||'').toUpperCase()===c){cl.setAttributeNS(NS.w,'w:val',nc);const p=nearestP(r,'w');if(p)markP(p,'w')}}dirty(S.main)}}});
  for(const hl of all(doc,'w','hyperlink')){const tx=all(hl,'w','t').map(x=>x.textContent).join('').trim();if(/^(click here|here|link|read more|more|this|여기|클릭|링크)$/i.test(tx)||(/^https?:\/\//i.test(tx)&&tx.length>45))out.push({sev:'info',title:t('axLink'),detail:t('axLinkD',{x:cut(tx)}),jump:()=>flashRow(R.get(nearestP(hl,'w')))})}}
async function a11yPptx(out){const tt=await docTitle();if(tt.p&&!tt.val.trim())out.push({sev:'err',title:t('axNoTitle'),detail:t('axNoTitleD'),fix:{type:'text',ph:t('axTitlePh'),apply:v=>setDocTitle(v)}});
  const titles=new Map();
  for(let i=0;i<SL.list.length;i++){const sp=SL.list[i].path,sd=S.docs.get(sp);if(!sd)continue;const go=()=>{const w=SL.main.querySelector('.slideWrap[data-i="'+i+'"]');if(w)w.scrollIntoView({behavior:'smooth',block:'start'})};
    for(const gf of all(sd,'p','graphicFrame')){const nv=path(gf,[['p','nvGraphicFramePr'],['p','cNvPr']]),uri=at(all(gf,'a','graphicData')[0],'uri')||'';if(!nv||!/chart|diagram/.test(uri)||(at(nv,'descr')||'').trim())continue;
      out.push({sev:'err',title:t('axChartAlt')+' · '+t('slide',{n:i+1}),detail:t('axChartAltD'),jump:go,fix:{type:'text',ph:t('axAltPh'),apply:v=>{cp([sp]);nv.setAttribute('descr',v);markEl(nv,'');dirty(sp)}}})}
    for(const pic of all(sd,'p','pic')){const nv=path(pic,[['p','nvPicPr'],['p','cNvPr']]),bl=all(pic,'a','blip')[0],ds=(at(nv,'descr')||'').trim();if(!nv||!bl||(ds&&!altBad(ds)))continue;
      out.push({sev:'err',title:(ds?t('axAltBad',{x:cut(ds)}):t('axAlt'))+' · '+t('slide',{n:i+1}),detail:ds?t('axAltBadD'):t('axAltD'),jump:go,fix:{type:'alt',img:()=>imgOf(sp,bl),apply:v=>{cp([sp]);nv.setAttribute('descr',v);markEl(nv,'');dirty(sp)}}})}
    const tsp=all(sd,'p','sp').find(s=>{const ph=phOf(s);return ph&&(ph.type==='title'||ph.type==='ctrTitle')});
    const txt=tsp?all(tsp,'a','t').map(x=>x.textContent).join('').trim():'';
    if(!tsp)out.push({sev:'warn',title:t('axSlideTitle',{n:i+1}),detail:t('axSlideTitleD'),jump:go});
    else if(!txt)out.push({sev:'err',title:t('axSlideTitle',{n:i+1}),detail:t('axSlideTitleD'),jump:go,fix:{type:'text',ph:t('axTitlePh'),rerender:true,apply:v=>{cp([sp]);let txb=kid(tsp,'p','txBody');if(!txb)return;let p=kids(txb,'a','p')[0];if(!p){p=mkEl(sd,'a','p');txb.appendChild(p)}markP(p,'a');applyEdit(FMT.a.nodes(p),v,FMT.a.make(p));dirty(sp)}}});
    else titles.set(txt,(titles.get(txt)||0)+1);
    if(tsp&&tsp.parentNode&&tsp.parentNode.localName==='spTree'){const tree=tsp.parentNode,shapes=[...tree.children].filter(c=>['sp','pic','graphicFrame','grpSp','cxnSp','contentPart'].includes(c.localName));if(shapes[0]!==tsp)out.push({sev:'warn',title:t('axOrder',{n:i+1}),detail:t('axOrderD'),jump:go,fix:{type:'btn',label:t('axFixOrder'),apply:()=>{cp([sp]);tree.insertBefore(tsp,shapes[0]);markEl(tsp);dirty(sp)}}})}
    for(const tbl of all(sd,'a','tbl')){let pr=kid(tbl,'a','tblPr');if(pr&&at(pr,'firstRow')==='1')continue;out.push({sev:'warn',title:t('axTblHead')+' · '+t('slide',{n:i+1}),detail:t('axTblHeadD'),jump:go,fix:{type:'btn',label:t('axFixHead'),apply:()=>{cp([sp]);if(!pr){pr=mkEl(sd,'a','tblPr');tbl.insertBefore(pr,tbl.firstChild)}pr.setAttribute('firstRow','1');markEl(tbl);dirty(sp)}}})}}
  for(const [x,n] of titles)if(n>1)out.push({sev:'info',title:t('axDupTitle',{x:cut(x)}),detail:t('axSlideTitleD')})}
async function a11yXlsx(out){const tt=await docTitle();if(tt.p&&!tt.val.trim())out.push({sev:'err',title:t('axNoTitle'),detail:t('axNoTitleD'),fix:{type:'text',ph:t('axTitlePh'),apply:v=>setDocTitle(v)}});
  for(let i=0;i<XS.sheets.length;i++){const sh=XS.sheets[i],go=()=>showSheet(i);const n=all(sh.doc,'s','mergeCell').length;
    if(/^(sheet|시트)\s*\d+$/i.test(sh.name))out.push({sev:'info',title:t('axSheetName',{s:sh.name}),detail:t('axSheetNameD'),jump:go});
    if(n)out.push({sev:'warn',title:t('axMerged',{s:sh.name,n}),detail:t('axMergedD'),jump:go});
    const dr=relByType(await rels(sh.path),'/drawing');const dd=dr&&await xml(dr.target);
    for(const gf of all(dd,'xdr','graphicFrame')){const nv=all(gf,'xdr','cNvPr')[0];if(!nv||(at(nv,'descr')||'').trim())continue;
      out.push({sev:'err',title:t('axChartAlt')+' · '+sh.name,detail:t('axChartAltD'),jump:go,fix:{type:'text',ph:t('axAltPh'),apply:v=>{cp([dr.target]);nv.setAttribute('descr',v);markEl(nv,'');dirty(dr.target)}}})}
    for(const pic of all(dd,'xdr','pic')){const nv=all(pic,'xdr','cNvPr')[0],bl=all(pic,'a','blip')[0],ds=(at(nv,'descr')||'').trim();if(!nv||!bl||(ds&&!altBad(ds)))continue;
      out.push({sev:'err',title:(ds?t('axAltBad',{x:cut(ds)}):t('axAlt'))+' · '+sh.name,detail:ds?t('axAltBadD'):t('axAltD'),jump:go,fix:{type:'alt',img:()=>imgOf(dr.target,bl),apply:v=>{cp([dr.target]);nv.setAttribute('descr',v);markEl(nv,'');dirty(dr.target)}}})}}}
async function a11yPdf(out){const m=PD.meta;
  if(!m.title.trim()||/^(untitled|무제|sans titre|sin título)$/i.test(m.title.trim()))out.push({sev:'err',title:t('axNoTitle'),detail:t('axNoTitleD'),fix:{type:'text',ph:t('axTitlePh'),apply:v=>{pcp();m.title=v;pdfChanged()}}});
  if(!m.lang.trim())out.push({sev:'warn',title:t('axPdfLang'),detail:t('axPdfLangD'),fix:{type:'text',ph:L==='ko'?'ko-KR':'en-US',val:L==='ko'?'ko-KR':'en-US',apply:v=>{pcp();m.lang=v;pdfChanged()}}});
  if(!PD.tagged)out.push({sev:'warn',title:t('axPdfTag'),detail:t('axPdfTagD')});
  for(let k=0;k<PD.pages.length;k++){const pg=PD.pages[k];if(!pg._p)continue;let ls=[];try{ls=await pageLines(pg)}catch(e){}if(!ls.length)out.push({sev:'warn',title:t('axScan',{n:k+1}),detail:t('axScanD'),jump:()=>{const el=PDV.els.get(pg.id);if(el)el.scrollIntoView({behavior:'smooth',block:'start'})}})}}
async function runA11y(){const out=[];try{if(S.kind==='docx')await a11yDocx(out);else if(S.kind==='pptx')await a11yPptx(out);else if(S.kind==='xlsx')await a11yXlsx(out);else await a11yPdf(out)}catch(e){console.error(e)}
  const o={err:0,warn:1,info:2};out.sort((a,b)=>o[a.sev]-o[b.sev]);return AX=out}

/* ---------- panel ---------- */
async function renderA11y(box){box.innerHTML='<p class="empty">...</p>';await runA11y();if(pTab!=='a11y')return;
  const e=AX.filter(x=>x.sev==='err').length,w=AX.filter(x=>x.sev==='warn').length;
  const head='<div class="axhead"><b>'+esc(AX.length?t('axSum',{e,w}):t('axNone'))+'</b><button type="button" class="ghost" data-axrun>'+esc(t('axRun'))+'</button></div>';
  box.innerHTML=head+AX.map((x,k)=>'<div class="pitem ax ax-'+x.sev+'" data-axi="'+k+'"><small>'+esc(t(x.sev==='err'?'axErr':x.sev==='warn'?'axWarn':'axInfo'))+'</small><b>'+esc(x.title)+'</b><div class="axd">'+esc(x.detail||'')+'</div>'+
    (x.fix?(x.fix.type==='btn'?'<div class="acts"><button type="button" data-axbtn="'+k+'">'+esc(x.fix.label)+'</button></div>':'<div class="axfix"><input type="text" data-axin="'+k+'" placeholder="'+esc(x.fix.type==='alt'?t('axAltPh'):x.fix.ph)+'" value="'+esc(x.fix.val||'')+'"><div class="acts">'+(x.fix.type==='alt'?'<button type="button" data-axai="'+k+'">'+esc(t('axAiAlt'))+'</button>':'')+'<button type="button" data-axsave="'+k+'">'+esc(t('axSave'))+'</button></div></div>'):'')+'</div>').join('')}
async function a11yClick(e){const b=e.target.closest('button');const box=$('#plist');
  if(b&&b.hasAttribute('data-axrun'))return renderA11y(box);
  const k=b&&(b.dataset.axbtn??b.dataset.axsave??b.dataset.axai);const x=k!=null?AX[+k]:null;
  if(b&&b.dataset.axai!=null){b.disabled=true;b.textContent=t('aiWorking');try{const v=await aiAlt(await x.fix.img());const inp=box.querySelector('[data-axin="'+k+'"]');if(inp)inp.value=v}catch(err){say('question',t('aiFail',{e:err.message||err}))}b.disabled=false;b.textContent=t('axAiAlt');return}
  if(b&&(b.dataset.axbtn!=null||b.dataset.axsave!=null)){let v;if(b.dataset.axsave!=null){v=box.querySelector('[data-axin="'+k+'"]').value.trim();if(!v)return}await x.fix.apply(v);if(x.fix.rerender||S.kind==='pdf'&&false)await rerender();say('thumbs',t(x.fix.type==='alt'?'axAltSaved':'axFixed'));count();return renderA11y(box)}
  if(e.target.closest('input'))return;const it=e.target.closest('[data-axi]');if(it){const y=AX[+it.dataset.axi];if(y&&y.jump)y.jump()}}

/* ---------- Word paragraph styles ---------- */
function createStyle(st,k){const lv={h1:1,h2:2,h3:3}[k],id=k==='title'?'Title':'Heading'+lv,s=mkEl(st,'w','style');s.setAttributeNS(NS.w,'w:type','paragraph');s.setAttributeNS(NS.w,'w:styleId',id);
  const add=(par,n,v)=>{const e=mkEl(st,'w',n);if(v!=null)e.setAttributeNS(NS.w,'w:val',v);par.appendChild(e);return e};add(s,'name',k==='title'?'Title':'heading '+lv);add(s,'basedOn','Normal');add(s,'next','Normal');add(s,'uiPriority',k==='title'?'10':'9');add(s,'qFormat');
  const pPr=add(s,'pPr');add(pPr,'keepNext');if(lv)add(pPr,'outlineLvl',String(lv-1));const rPr=add(s,'rPr');add(rPr,'b');add(rPr,'sz',String(k==='title'?56:[0,32,28,24][lv]));st.documentElement.appendChild(s);return id}
async function styleIdFor(k){const stP='word/styles.xml',st=await xml(stP),name={normal:'normal',h1:'heading 1',h2:'heading 2',h3:'heading 3',title:'title'}[k];let id=Object.keys(S.styles).find(i=>S.styles[i]===name);if(!id&&st&&k!=='normal'){id=createStyle(st,k);S.styles[id]=name;dirty(stP)}return id}
function setPStyle(p,id){const d=p.ownerDocument;let pPr=kid(p,'w','pPr');if(!pPr){pPr=mkEl(d,'w','pPr');p.insertBefore(pPr,p.firstChild)}let ps=kid(pPr,'w','pStyle');if(!id){if(ps)ps.remove();return}if(!ps){ps=mkEl(d,'w','pStyle');pPr.insertBefore(ps,pPr.firstChild)}ps.setAttributeNS(NS.w,'w:val',id)}
async function styleP(p,path,k){await xml('word/styles.xml');cp([path,'word/styles.xml']);const id=await styleIdFor(k);markP(p,'w');setPStyle(p,k==='normal'?null:id);dirty(path)}
async function setParaStyle(k){const sel=selEds(true).filter(x=>x.b.f==='w');if(!sel.length){$('#pStyle').value='';return say('think',t('caretFirst'))}
  const stP='word/styles.xml',st=await xml(stP),name={normal:'normal',h1:'heading 1',h2:'heading 2',h3:'heading 3',title:'title'}[k];
  cp([...new Set(sel.map(x=>x.b.path)),stP]);let id=Object.keys(S.styles).find(i=>S.styles[i]===name);
  if(!id&&st&&k!=='normal'){id=createStyle(st,k);S.styles[id]=name;dirty(stP)}
  for(const x of sel){const p=x.b.p,d=p.ownerDocument;let pPr=kid(p,'w','pPr');if(!pPr){pPr=mkEl(d,'w','pPr');p.insertBefore(pPr,p.firstChild)}let ps=kid(pPr,'w','pStyle');
    if(k==='normal'||!id){if(ps)ps.remove()}else{if(!ps){ps=mkEl(d,'w','pStyle');pPr.insertBefore(ps,pPr.firstChild)}ps.setAttributeNS(NS.w,'w:val',id)}markP(p,'w');dirty(x.b.path);rerow(p,x.b)}
  $('#pStyle').value='';countSoon()}
