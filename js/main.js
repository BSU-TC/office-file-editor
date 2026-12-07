/* main.js: editing events, open/save, toolbar wiring, language, start screen */
const view=$('#view');
function editable(el){try{el.contentEditable='plaintext-only'}catch(e){}if(el.contentEditable!=='plaintext-only')el.contentEditable='true'}
function bindEd(ed,p,b){ed.className='ed';editable(ed);ed.spellcheck=true;B.set(ed,{...b,p})}
let countT;function countSoon(){clearTimeout(countT);countT=setTimeout(count,300)}
function afterEdit(ed){countSoon();if(S.kind==='pptx'&&ed)updateThumb(ed)}

/* ---------- paragraph editing ---------- */
function commit(ed,text,focusLine=-1,off=0){
  const b=B.get(ed),F=FMT[b.f],lines=text.split(/\r?\n/);
  if(lines.length===1){cp([b.path],'type:'+b.path);markP(b.p,b.f);applyEdit(F.nodes(b.p),text,F.make(b.p));const row=R.get(b.p);if(row)row.classList.add('chg');dirty(b.path);afterEdit(ed);return}
  cp([b.path]);markP(b.p,b.f);const orig=b.p.cloneNode(true);applyEdit(F.nodes(b.p),lines[0],F.make(b.p));
  const row=R.get(b.p)||ed.closest('.para'),nr=F.render(b.p,b);row.replaceWith(nr);let prevX=b.p,prevR=nr;const eds=[nr.querySelector('.ed')];
  for(let i=1;i<lines.length;i++){const c=cleanClone(orig,b.f);prevX.parentNode.insertBefore(c,prevX.nextSibling);applyEdit(F.nodes(c),lines[i],F.make(c));const r=F.render(c,b);prevR.after(r);prevX=c;prevR=r;eds.push(r.querySelector('.ed'))}
  dirty(b.path);if(focusLine>=0)setCaret(eds[focusLine],off);afterEdit(eds[0]);
}
view.addEventListener('input',e=>{const ed=e.target.closest('.ed');if(!ed||!B.has(ed))return;const txt=ed.textContent;if(txt.includes('\n')){const [c]=caret(ed);const before=txt.slice(0,c).split('\n');commit(ed,txt,before.length-1,before[before.length-1].length)}else commit(ed,txt)});
view.addEventListener('paste',e=>{const ed=e.target.closest('.ed');if(!ed||!B.has(ed))return;e.preventDefault();document.execCommand('insertText',false,(e.clipboardData||window.clipboardData).getData('text/plain'))});
view.addEventListener('keydown',e=>{
  const ed=e.target.closest('.ed');if(!ed||!B.has(ed))return;const b=B.get(ed);
  if(e.key==='Enter'&&!e.isComposing){e.preventDefault();const txt=ed.textContent,[a,z]=caret(ed);commit(ed,txt.slice(0,a)+'\n'+txt.slice(z),1,0);return}
  if(e.key==='Backspace'&&!e.isComposing){const [a,z]=caret(ed);if(a!==0||z!==0)return;const row=ed.closest('.para'),pr=row.previousElementSibling,ped=pr&&pr.classList.contains('para')&&pr.querySelector('.ed'),pb=ped&&B.get(ped);
    if(!pb||pb.p.parentNode!==b.p.parentNode||hasObj(b.p))return;e.preventDefault();cp([b.path]);const F=FMT[b.f],pt=textOf(pb.p,b.f),ct=textOf(b.p,b.f);
    if(ct===''&&pt!==''){b.p.remove();row.remove();dirty(b.path);countSoon();setCaret(ped,pt.length);return}
    markP(pb.p,b.f);applyEdit(F.nodes(pb.p),pt+ct,F.make(pb.p));b.p.remove();row.remove();const nr=rerow(pb.p,pb);dirty(b.path);countSoon();if(nr)setCaret(nr.querySelector('.ed'),pt.length)}
});
view.addEventListener('click',e=>{const c=e.target.closest('[data-cid]');if(c){deleteComment(c.dataset.cid);return}const op=e.target.closest('[data-op]');if(op){slideOp(op.dataset.op,+op.dataset.i);return}
  const im=e.target.closest('.pimg,.pic');if(im&&IMG.get(im)){imgTarget=IMG.get(im);$('#imgFile').click()}});
$('#imgFile').onchange=async()=>{const f=$('#imgFile').files[0];$('#imgFile').value='';if(f&&imgTarget)await replaceImage(imgTarget,f)};

/* ---------- formatting ---------- */
function applyFmt(kind,val){if(!S||S.kind==='pdf')return;if(S.kind==='xlsx')return fmtCells(kind,val);if(!['b','i','u','color'].includes(kind))return;
  const sel=selEds(false).filter(x=>x.e>x.s);if(!sel.length)return say('think',t('selFirst'));cp([...new Set(sel.map(x=>x.b.path))]);
  const groups=sel.map(x=>({x,runs:runsIn(x.b.p,x.b.f,x.s,x.e)}));let v=val;if(kind!=='color')v=!groups.every(g=>g.runs.every(r=>fmtOn(r,g.x.b.f,kind)));
  for(const g of groups){markP(g.x.b.p,g.x.b.f);for(const r of g.runs)fmtSet(r,g.x.b.f,kind,v);dirty(g.x.b.path);rerow(g.x.b.p,g.x.b)}
  const f=sel[0],l=sel[sel.length-1];setSel(edOf(f.b.p),f.s,edOf(l.b.p),l.e);countSoon();if(S.kind==='pptx')updateThumb(edOf(f.b.p))}
$$('[data-fmt]').forEach(b=>{b.addEventListener('mousedown',e=>e.preventDefault());b.addEventListener('click',()=>applyFmt(b.dataset.fmt))});
$('#fColor').addEventListener('change',e=>{if(S&&S.kind==='pdf')applyPdfStyle('color',e.target.value);else applyFmt('color',e.target.value)});
$('#fFill').addEventListener('change',e=>{if(S&&S.kind==='xlsx')fmtCells('fill',e.target.value)});
['#refineBtn','#cmtBtn','#pUpBtn','#pDownBtn','#rowAddBtn','#rowDelBtn'].forEach(s=>$(s).addEventListener('mousedown',e=>e.preventDefault()));
$('#refineBtn').onclick=()=>$('#pop').classList.contains('hide')?openRefine():closePop();
$('#cmtBtn').onclick=()=>{const sel=selEds(true).filter(x=>x.b.path===S.main);if(!sel.length)return say('think',t('caretFirst'));const q=sel.map(x=>textOf(x.b.p,'w').slice(x.s,x.e)).join(' ');$('#cmtQuote').textContent=q?'"'+cut(q)+'"':'';$('#cmtText').value='';$('#cmtAuthor').value=store.get('ofe-author')||'';$('#cmtDlg').showModal();$('#cmtText').focus()};
$('#cmtGo').onclick=async()=>{const txt=$('#cmtText').value.trim();if(!txt)return;const a=$('#cmtAuthor').value.trim();store.set('ofe-author',a);$('#cmtDlg').close();await addComment(txt,a||'Reviewer')};
$('#pUpBtn').onclick=()=>movePara(-1);$('#pDownBtn').onclick=()=>movePara(1);
$('#rowAddBtn').onclick=()=>tableRow(true);$('#rowDelBtn').onclick=()=>tableRow(false);
$('#xRowIns').onclick=()=>xStruct('r',true);$('#xRowDel').onclick=()=>xStruct('r',false);$('#xColIns').onclick=()=>xStruct('c',true);$('#xColDel').onclick=()=>xStruct('c',false);
document.addEventListener('mousedown',e=>{if(!$('#pop').classList.contains('hide')&&!e.target.closest('#pop,#refineBtn'))closePop()});

/* ---------- undo, redo, shortcuts ---------- */
$('#undoBtn').onclick=undo;$('#redoBtn').onclick=redo;
document.addEventListener('keydown',e=>{if(!S||$('#editor').classList.contains('hide'))return;const mod=e.ctrlKey||e.metaKey;if(!mod)return;const k=e.key.toLowerCase(),inField=e.target.closest&&e.target.closest('input,textarea,select,dialog');
  if(k==='z'&&!inField){e.preventDefault();e.shiftKey?redo():undo()}else if(k==='y'&&!inField){e.preventDefault();redo()}else if(k==='s'){e.preventDefault();openSave()}
  else if(['b','i','u'].includes(k)&&!inField&&e.target.closest('.ed,#gw')){e.preventDefault();applyFmt(k)}});

/* ---------- open ---------- */
const fileIn=$('#file');
$('#pickBtn').onclick=()=>fileIn.click();
fileIn.onchange=()=>{if(fileIn.files[0])openFile(fileIn.files[0]);fileIn.value=''};
const drop=$('#drop');
['dragenter','dragover'].forEach(ev=>document.addEventListener(ev,e=>{e.preventDefault();if(!$('#start').classList.contains('hide'))drop.classList.add('over');if(!$('#checker').classList.contains('hide'))$('#ckDrop').classList.add('over')}));
['dragleave','drop'].forEach(ev=>document.addEventListener(ev,e=>{e.preventDefault();if(ev==='drop'||!e.relatedTarget){drop.classList.remove('over');$('#ckDrop').classList.remove('over')}}));
document.addEventListener('drop',e=>{const fs=[...e.dataTransfer.files];if(!fs.length)return;if(!$('#checker').classList.contains('hide')){ckAdd(fs);return}if(!$('#batch').classList.contains('hide')){addBatchFiles(fs);return}if(!$('#merge').classList.contains('hide'))return;openFile(fs[0])});
async function openFile(f){const ext=(f.name.split('.').pop()||'').toLowerCase();
  if(['doc','xls','ppt'].includes(ext))return fail(t('legacy'));if(!MIME[ext])return fail(t('badType'));
  if(ext==='pdf')return loadPdf(await f.arrayBuffer(),f.name).catch(err=>{console.error(err);fail(t('broken'))});
  say('laptop',t('opening'),true);try{await load(await f.arrayBuffer(),ext,f.name);say('present',t('opened',{n:f.name}))}catch(err){console.error(err);fail(t('broken'))}}
function fail(m){say('question',m,true)}
function setAppTitle(){const ck=!$('#checker').classList.contains('hide');$('#homeBtn').textContent=t(ck?'chkName':'appName');document.title=t(ck?'chkName':'appName')}
function show(id){for(const s of ['start','editor','batch','merge','checker'])$('#'+s).classList.toggle('hide',s!==id);if(id!=='editor'&&id!=='checker'){CK.from=false;$('#ckBack').classList.add('hide')}setAppTitle();try{if(id==='checker'){if(location.hash!=='#checker')location.hash='checker'}else if(location.hash==='#checker')history.replaceState(null,'',location.pathname+location.search)}catch(e){}$('#dock').classList.toggle('hide',id==='start'||id==='checker');if(id!=='editor')$('#panel').classList.remove('open');window.scrollTo(0,0)}
async function load(buf,kind,name,resume){
  const zip=await JSZip.loadAsync(buf.slice(0));
  for(const u of (S&&S.urls)||[])URL.revokeObjectURL(u);
  S={kind,name,zip,buf,docs:new Map(),touched:new Set(),bins:new Map(),media:new Map(),urls:[]};U.st=[];U.rd=[];XS=null;SL=null;
  const root=await rels('');const main=Object.values(root).find(r=>r.type.endsWith('/officeDocument'));if(!main)throw new Error('no main');S.main=main.target;
  if(resume){for(const [p,b] of Object.entries(resume.bins||{})){zip.file(p,b);S.bins.set(p,b)}for(const [p,x] of Object.entries(resume.parts||{})){S.docs.set(p,parseX(x));S.touched.add(p)}}
  for(const p of Object.keys(zip.files))if(/\/media\/.+\.(png|jpe?g|gif|bmp|svg|webp)$/i.test(p)){const e=p.split('.').pop().toLowerCase(),m={jpg:'image/jpeg',jpeg:'image/jpeg',svg:'image/svg+xml'}[e]||'image/'+e;const u=URL.createObjectURL(new Blob([await zip.file(p).async('uint8array')],{type:m}));S.media.set(p,u);S.urls.push(u)}
  setupEditor(kind,name);
  if(kind==='docx')await renderDocx();else if(kind==='pptx')await renderPptx();else await renderXlsx(0);
  updUndo();count();window.scrollTo(0,0);
}
function setupEditor(kind,name){show('editor');document.body.dataset.kind=kind;$$('[data-k]').forEach(el=>el.classList.toggle('kh',!el.dataset.k.split(' ').includes(kind)));
  document.documentElement.style.setProperty('--acc',COL[kind]);$('#badge').textContent=kind.toUpperCase();$('#badge').style.background=COL[kind];$('#fnShow').textContent=name;
  $('#findBar').classList.add('hide');closePop();view.innerHTML='';$('#help').textContent=t('help'+kind[0].toUpperCase()+kind.slice(1));pTab='chg'}
async function rerender(){if(!S)return;if(S.kind==='pdf'){await renderPdf();count();return}const y=scrollY;view.innerHTML='';closePop();if(S.kind==='docx')await renderDocx();else if(S.kind==='pptx')await renderPptx();else await renderXlsx(XS?XS.cur:0);scrollTo(0,y);count()}

/* ---------- find and replace in the open file ---------- */
$('#findBtn').onclick=()=>{$('#findBar').classList.toggle('hide');$('#fFind').focus()};
$('#findBar').onsubmit=async e=>{e.preventDefault();const f=$('#fFind').value,rp=$('#fRep').value;if(!f)return;if(S.kind==='pdf'){const n=await pdfReplaceAll(f,rp);return say(n?'thumbs':'think',n?t('replaced',{n}):t('notFound'))}if(document.activeElement&&document.activeElement.closest&&document.activeElement.closest('#gw'))document.activeElement.blur();
  const units=await packUnits([...new Set([...Object.keys(S.zip.files),...S.docs.keys()])],S.kind,p=>xml(p));const hit=units.filter(u=>unitText(u).includes(f));if(!hit.length)return say('think',t('notFound'));
  cp([...new Set(hit.map(u=>u.p))]);let n=0;const finder=pairFinder([[f,rp]],true);for(const u of hit){const old=unitText(u);if(u.f==='s')markEl(u.el,old);else markP(u.el,u.f);n+=replaceIn(u.nodes,u.make,finder);dirty(u.p)}
  await rerender();say('thumbs',t('replaced',{n}))};

/* ---------- save ---------- */
function openSave(){if(!S)return;if(document.activeElement&&document.activeElement.closest&&document.activeElement.closest('#gw'))document.activeElement.blur();$('#sName').value=S.saveName||S.name;$('#sTrack').checked=store.get('ofe-track')==='1';$('#sAuthor').value=store.get('ofe-author')||'';$('#saveDlg').showModal()}
$('#saveBtn').onclick=openSave;
$('#sGo').onclick=()=>{const o={name:$('#sName').value.trim(),track:S.kind==='docx'&&$('#sTrack').checked,author:$('#sAuthor').value.trim(),safe:S.kind==='pdf'&&$('#sSafe').checked};store.set('ofe-track',$('#sTrack').checked?'1':'0');if(o.author)store.set('ofe-author',o.author);$('#saveDlg').close();doSave(o)};
async function doSave(o){if(S.kind==='pdf')return savePdf(o);say('check',t('making'),true);
  try{if(S.kind==='xlsx'&&S.touched.size)await finishXlsx();if(S.kind==='pptx')await finishPptx();
    const date=new Date().toISOString().replace(/\.\d+Z$/,'Z');
    for(const p of S.touched){const d=S.docs.get(p);if(!d)continue;if(o.track&&/^word\/(document|header\d*|footer\d*)\.xml$/.test(p)){const c=parseX(ser(d));trackDoc(c,o.author||'Reviewer',date);S.zip.file(p,serOut(c))}else S.zip.file(p,serOut(d))}
    const blob=await S.zip.generateAsync({type:'blob',compression:'DEFLATE',compressionOptions:{level:6},mimeType:MIME[S.kind]});
    let name=(o.name||S.name).replace(/[\\/:*?"<>|]/g,'');if(!name.toLowerCase().endsWith('.'+S.kind))name=name.replace(/\.(docx|xlsx|pptx)$/i,'')+'.'+S.kind;S.saveName=name;
    await download(name,blob);S.savedAt=U.st.length;say('celebrate',t(o.track?'savedTrack':'saved',{n:name}))}
  catch(err){console.error(err);if(err&&err.code==='declined')say('think',t('declined'));else say('question',t('saveFail'),true)}}

/* ---------- other toolbar actions ---------- */
$('#panelBtn').onclick=()=>$('#panel').classList.contains('open')?$('#panel').classList.remove('open'):openPanel('chg');
$('#countBtn').onclick=()=>openPanel('chg');
$('#tabChg').onclick=()=>openPanel('chg');$('#tabCmt').onclick=()=>openPanel('cmt');$('#tabA11y').onclick=()=>openPanel('a11y');$('#tabFb').onclick=()=>openPanel('fb');
$('#a11yBtn').onclick=()=>openPanel('a11y');$('#fbBtn').onclick=()=>openPanel('fb');
$('#plist').addEventListener('click',e=>{if(pTab==='a11y')a11yClick(e);else if(pTab==='fb')fbClick(e)});
['change','input'].forEach(ev=>$('#plist').addEventListener(ev,e=>{if(pTab==='fb')fbChange(e)}));
$('#pStyle').onchange=e=>{if(e.target.value)setParaStyle(e.target.value)};$('#panelX').onclick=()=>$('#panel').classList.remove('open');
$('#plist').onclick=e=>{const rv=e.target.closest('[data-rev]');if(rv){revertOne(PL[+rv.dataset.rev]);return}const cd=e.target.closest('[data-cid]');if(cd){deleteComment(cd.dataset.cid);return}
  const it=e.target.closest('.pitem');if(!it)return;if(it.dataset.i!=null)jump(PL[+it.dataset.i]);else if(it.dataset.cmt!=null){const r=all(S.docs.get(S.main),'w','commentReference').find(x=>x.getAttributeNS(NS.w,'id')===it.dataset.cmt);if(r)flashRow(R.get(nearestP(r,'w')))}};
$('#trBtn').onclick=openTr;$('#trGo').onclick=runTr;$('#trStop').onclick=()=>{trStop=true;$('#trDlg').close()};
$('#aiSetBtn').onclick=openAiDlg;
$('#aiProv').onchange=()=>$('#aiModel').placeholder=defModel($('#aiProv').value);
$('#aiSave').onclick=()=>{const c={provider:$('#aiProv').value,model:$('#aiModel').value.trim(),key:$('#aiKey').value.trim()};if($('#aiRemember').checked){store.set('ofe-ai',JSON.stringify(c));AIC.mem={}}else{store.set('ofe-ai',JSON.stringify({provider:c.provider,model:c.model}));AIC.mem={key:c.key}}$('#aiDlg').close();say('thumbs',t('aiSaved'))};
$$('dialog [data-close]').forEach(b=>b.onclick=()=>b.closest('dialog').close());
$('#printBtn').onclick=()=>window.print();
try{if(window.self!==window.top)$('#printBtn').classList.add('hide')}catch(e){$('#printBtn').classList.add('hide')}
$('#revertBtn').onclick=async()=>{if(!S)return;if(S.kind==='pdf')await loadPdf(S.buf,S.name);else await load(S.buf,S.kind,S.name);try{await IDB.del()}catch(e){}say('wave',t('reverted'))};
let armed=0;
function leaveOk(){const pdf=S&&S.kind==='pdf';if(S&&(pdf?pdfCount():changedList().length)&&S.savedAt!==(pdf?PU.st.length:U.st.length)&&Date.now()-armed>5000){armed=Date.now();say('question',t('confirmNew'));return false}armed=0;return true}
$('#newBtn').onclick=()=>{if(leaveOk())fileIn.click()};
$('#homeBtn').onclick=()=>{if(!$('#editor').classList.contains('hide')&&!leaveOk())return;show('start');checkResume()};
$('#pose').onclick=()=>say('idea',t('tip'));

/* ---------- tools pages ---------- */
$('#openBatch').onclick=()=>{show('batch');if(!$('#bPairs').children.length)bRow()};
$('#openMerge').onclick=()=>show('merge');
$$('.backBtn').forEach(b=>b.onclick=()=>{show('start');checkResume()});
function addBatchFiles(fs){for(const f of fs){const ext=f.name.split('.').pop().toLowerCase();if(MIME[ext]&&!BT.files.some(x=>x.name===f.name&&x.size===f.size))BT.files.push(f)}bList()}
$('#bPick').onclick=()=>$('#bFile').click();$('#bFile').onchange=()=>{addBatchFiles([...$('#bFile').files]);$('#bFile').value=''};
$('#bList').onclick=e=>{const b=e.target.closest('button');if(b){BT.files.splice(+b.dataset.i,1);bList()}};
$('#bAdd').onclick=()=>bRow();$('#bRun').onclick=bRun;$('#bZip').onclick=bZip;
$('#bRes').onclick=async e=>{const b=e.target.closest('[data-dl]');if(!b)return;const r=BT.res[+b.dataset.dl];try{await download(r.name,r.blob)}catch(err){}};
$('#mTplBtn').onclick=()=>$('#mTplFile').click();$('#mTplFile').onchange=async()=>{const f=$('#mTplFile').files[0];$('#mTplFile').value='';if(f)try{await mTpl(f)}catch(e){say('question',t('broken'))}};
$('#mDataBtn').onclick=()=>$('#mDataFile').click();$('#mDataFile').onchange=async()=>{const f=$('#mDataFile').files[0];$('#mDataFile').value='';if(f)try{await mData(f)}catch(e){console.error(e);say('question',t('broken'))}};
$('#mGo').onclick=mGo;

/* ---------- language and start ---------- */
function applyLang(){document.documentElement.lang=L;$$('[data-t]').forEach(e=>e.textContent=t(e.dataset.t));$$('[data-tp]').forEach(e=>e.placeholder=t(e.dataset.tp));$$('[data-tt]').forEach(e=>{e.title=t(e.dataset.tt);e.setAttribute('aria-label',t(e.dataset.tt))});
  $$('#bPairs .pair').forEach(d=>{d.children[0].placeholder=t('findPh');d.children[1].placeholder=t('repPh')});bList();if(MG.tpl||MG.head.length)mChips();
  if(S&&!S.headless){$('#help').textContent=t('help'+S.kind[0].toUpperCase()+S.kind.slice(1));count();if(!$('#editor').classList.contains('hide'))rerender()}setAppTitle();if(CK.res.length)ckRender();checkResume()}
const ls=$('#langSel');ls.innerHTML=Object.entries(LANGS).map(([k,n])=>'<option value="'+k+'">'+n+'</option>').join('');ls.value=L;ls.onchange=()=>{L=ls.value;store.set('ofe-lang2',L);applyLang()};
let resumeData=null;
async function checkResume(){try{resumeData=await IDB.get()}catch(e){resumeData=null}const ok=resumeData&&resumeData.parts&&Object.keys(resumeData.parts).length;$('#resume').classList.toggle('hide',!ok);if(ok)$('#resumeTxt').textContent=t('resumeP',{n:resumeData.name,time:new Date(resumeData.time).toLocaleString(L)})}
$('#resumeBtn').onclick=async()=>{if(!resumeData)return;try{if(resumeData.kind==='pdf')await loadPdf(resumeData.buf,resumeData.name,resumeData);else await load(resumeData.buf,resumeData.kind,resumeData.name,resumeData);say('present',t('resumed'))}catch(e){console.error(e);fail(t('broken'))}};
$('#discardBtn').onclick=async()=>{try{await IDB.del()}catch(e){}checkResume()};
/* ---------- PDF toolbar ---------- */
bindPdf();
$$('[data-ptool]').forEach(b=>b.onclick=()=>setTool(b.dataset.ptool));
$('#pSize').onchange=e=>applyPdfStyle('size',+e.target.value);
$('#pBold').onclick=()=>{const v=$('#pBold').getAttribute('aria-pressed')!=='true';$('#pBold').setAttribute('aria-pressed',v);applyPdfStyle('bold',v)};
$('#pImgBtn').onclick=()=>$('#pdfImg').click();
$('#pdfImg').onchange=()=>{const f=$('#pdfImg').files[0];$('#pdfImg').value='';if(!f)return;const rd=new FileReader();rd.onload=()=>{const im=new Image();im.onload=()=>placeImage(rd.result,im.naturalWidth,im.naturalHeight,.4);im.src=rd.result};rd.readAsDataURL(f)};
$('#pAddBtn').onclick=()=>$('#pdfMerge').click();
$('#pdfMerge').onchange=()=>{const f=$('#pdfMerge').files[0];$('#pdfMerge').value='';if(f)addPdfPages(f)};
{const pad=$('#sigPad'),ctx=pad.getContext('2d');let drawing=false,last=null;const pos=e=>{const r=pad.getBoundingClientRect();return[(e.clientX-r.left)*pad.width/r.width,(e.clientY-r.top)*pad.height/r.height]};
  pad.addEventListener('pointerdown',e=>{drawing=true;last=pos(e);pad.setPointerCapture(e.pointerId)});
  pad.addEventListener('pointermove',e=>{if(!drawing)return;const p=pos(e);ctx.strokeStyle=$('#sigColor').value;ctx.lineWidth=4;ctx.lineCap='round';ctx.lineJoin='round';ctx.beginPath();ctx.moveTo(...last);ctx.lineTo(...p);ctx.stroke();last=p});
  pad.addEventListener('pointerup',()=>drawing=false);
  $('#pSigBtn').onclick=()=>{ctx.clearRect(0,0,pad.width,pad.height);$('#sigDlg').showModal()};
  $('#sigClear').onclick=()=>ctx.clearRect(0,0,pad.width,pad.height);
  $('#sigGo').onclick=()=>{const c=trimCanvas(pad);$('#sigDlg').close();if(c)placeImage(c.toDataURL('image/png'),c.width,c.height,.3)}}
let rsT,lastW=innerWidth;addEventListener('resize',()=>{clearTimeout(rsT);rsT=setTimeout(()=>{if(S&&S.kind==='pdf'&&Math.abs(innerWidth-lastW)>40&&!$('#editor').classList.contains('hide')){lastW=innerWidth;renderPdf()}},300)});
bindChecker();
applyLang();updUndo();
if(location.hash==='#checker')show('checker');
addEventListener('hashchange',()=>{if(location.hash==='#checker'&&$('#checker').classList.contains('hide'))show('checker')});
window.__ofe={load,get S(){return S},undo,redo};
