/* tools.js: changes panel, image replace, batch replace, mail merge, AI */

/* ---------- changes and comments panel ---------- */
let pTab='chg',PL=[];
function placePanel(){const b=$('#editor .bar'),ed=$('#editor');$('#panel').style.top=(b&&!ed.classList.contains('hide')?Math.max(0,b.getBoundingClientRect().bottom):0)+'px'}
addEventListener('scroll',()=>{if($('#panel').classList.contains('open'))placePanel()},{passive:true});new ResizeObserver(placePanel).observe($('#editor .bar'));
function openPanel(tab){pTab=tab||pTab;placePanel();$('#panel').classList.add('open');renderPanel()}
const cut=s=>s.length>140?s.slice(0,140)+'...':s;
function where(p){if(S.kind==='docx')return p===S.main?t('body'):/header/.test(p)?t('header'):/footer/.test(p)?t('footer'):p.split('/').pop();
  if(S.kind==='pptx'&&SL){const i=SL.list.findIndex(x=>x.path===p);if(i>=0)return t('slide',{n:i+1});if(SL.notes&&SL.notes[p]!=null)return t('slide',{n:SL.notes[p]+1})+' · '+t('notes');if(p===S.main)return t('slides')}
  if(S.kind==='xlsx'&&XS){const s=XS.sheets.find(x=>x.path===p);if(s)return s.name}return p.split('/').pop()}
function describe(x){const el=x.el,ln=el.localName,w=where(x.p);
  if(ln==='p'){const f=el.namespaceURI===NS.w?'w':'a',now=textOf(el,f);if(el.hasAttribute('ofenew'))return{label:w+' · '+t('newPara'),after:now};const before=at(el,'ofeo')??'';return before===now?{label:w+' · '+t('fmtChanged'),after:now}:{label:w,before,after:now,rev:true}}
  if(ln==='c'){const sh=XS&&XS.sheets.find(s=>s.path===x.p);const now=sh?rawOf(sh,el):'',before=at(el,'ofeo')??'';return{label:w+'!'+at(el,'r'),before:before===now?null:before,after:now,rev:before!==now}}
  if(ln==='si'||ln==='is')return{label:t('sharedText'),before:at(el,'ofeo'),after:siText(el)};
  if(ln==='pic'||ln==='drawing')return{label:w+' · '+t('imgChanged')};
  return{label:w+' · '+t('structChanged')}}
function renderPanel(){const box=$('#plist');for(const [id,k] of [['tabChg','chg'],['tabCmt','cmt'],['tabA11y','a11y'],['tabFb','fb']])$('#'+id).setAttribute('aria-pressed',pTab===k);
  if(pTab==='a11y'){renderA11y(box);return}if(pTab==='fb'){renderFb(box);return}
  if(S&&S.kind==='pdf'){renderPdfPanel(box);return}$('#tabChg').setAttribute('aria-pressed',pTab==='chg');$('#tabCmt').setAttribute('aria-pressed',pTab==='cmt');
  if(pTab==='cmt'&&S.kind==='docx'){const items=[...(S.comments||new Map()).entries()];box.innerHTML=items.length?items.map(([id,c])=>'<div class="pitem" data-cmt="'+esc(id)+'"><small>'+esc(c.author)+'</small>'+esc(c.text)+'<div class="acts"><button type="button" data-cid="'+esc(id)+'">'+esc(t('cmtDel'))+'</button></div></div>').join(''):'<p class="empty">'+esc(t('noCmts'))+'</p>';return}
  PL=changedList();if(!PL.length){box.innerHTML='<p class="empty">'+esc(t('noChanges'))+'</p>';return}
  box.innerHTML=PL.map((x,i)=>{const d=describe(x);return'<div class="pitem" data-i="'+i+'"><small>'+esc(d.label)+'</small>'+(d.before!=null?'<del>'+esc(cut(d.before))+'</del> ':'')+(d.after!=null?'<ins>'+esc(cut(d.after))+'</ins>':'')+(d.rev?'<div class="acts"><button type="button" data-rev="'+i+'">'+esc(t('revertOne'))+'</button></div>':'')+'</div>'}).join('')}
function flashRow(row){if(!row)return;row.scrollIntoView({behavior:'smooth',block:'center'});row.classList.remove('flash');void row.offsetWidth;row.classList.add('flash')}
async function jump(x){const el=x.el;if(el.localName==='c'){const i=XS.sheets.findIndex(s=>s.path===x.p);if(i<0)return;if(i!==XS.cur)await showSheet(i);const td=$('#gw td[data-r="'+at(el,'r')+'"]');if(td){td.scrollIntoView({block:'center',inline:'center'});td.focus()}return}flashRow(R.get(el))}
async function revertOne(x){const el=x.el;cp([x.p]);
  if(el.localName==='c'){const sh=XS.sheets.find(s=>s.path===x.p);setCell(sh,at(el,'r'),at(el,'ofeo')??'');el.removeAttribute('ofechg');el.removeAttribute('ofeo');dirty(x.p);showSheet(XS.cur)}
  else if(el.localName==='p'){const f=el.namespaceURI===NS.w?'w':'a';applyEdit(FMT[f].nodes(el),at(el,'ofeo')??'',FMT[f].make(el));el.removeAttribute('ofechg');el.removeAttribute('ofeo');dirty(x.p);const ed=[...R.get(el)?.querySelectorAll('.ed')||[]][0];const b=ed&&B.get(ed);if(b)rerow(el,b)}
  count()}

/* ---------- replace an image ---------- */
let imgTarget=null;
async function replaceImage(info,file){
  const ext={'image/png':'png','image/jpeg':'jpeg','image/gif':'gif'}[file.type];if(!ext)return say('question',t('imgType'));
  const bytes=new Uint8Array(await file.arrayBuffer());
  const dims=await new Promise(res=>{const u=URL.createObjectURL(file),im=new Image();im.onload=()=>{res([im.naturalWidth,im.naturalHeight]);URL.revokeObjectURL(u)};im.onerror=()=>res(null);im.src=u});
  const base=S.kind==='docx'?'word/media/':'ppt/media/';let n=1;while(S.zip.file(base+'ofe_img'+n+'.'+ext)||S.bins.has(base+'ofe_img'+n+'.'+ext))n++;const mp=base+'ofe_img'+n+'.'+ext;
  const relP=relsOf(info.part);await relsDoc(info.part);await ctDoc();cp([info.part,relP,'[Content_Types].xml']);
  S.zip.file(mp,bytes);S.bins.set(mp,bytes);const url=URL.createObjectURL(new Blob([bytes],{type:file.type}));S.media.set(mp,url);S.urls.push(url);
  ctDefault(S.docs.get('[Content_Types].xml'),ext,file.type);
  info.blip.setAttributeNS(NS.r,'r:embed',addRel(S.docs.get(relP),'image',relTarget(info.part,mp)));
  if(info.kind==='pptx'){const ex=path(info.pic,[['p','spPr'],['a','xfrm'],['a','ext']]);if(ex&&dims)ex.setAttribute('cy',Math.round(+at(ex,'cx')*dims[1]/dims[0]));for(const s of all(info.pic,'a','srcRect'))s.remove();markEl(info.pic)}
  else{let d=info.blip;while(d&&d.localName!=='drawing')d=d.parentNode;if(d){if(dims){const e1=all(d,'wp','extent')[0];if(e1)e1.setAttribute('cy',Math.round(+at(e1,'cx')*dims[1]/dims[0]));const xf=all(d,'a','xfrm')[0],e2=kid(xf,'a','ext');if(e2)e2.setAttribute('cy',Math.round(+at(e2,'cx')*dims[1]/dims[0]))}for(const s of all(d,'a','srcRect'))s.remove();markEl(d)}}
  dirty(info.part);dirty(relP);dirty('[Content_Types].xml');await rerender();say('thumbs',t('imgReplaced'))}

/* ---------- download helper ---------- */
let dl=null;try{window.claude&&window.claude.use&&window.claude.use('downloads').then(x=>dl=x).catch(()=>{})}catch(e){}
async function download(name,blob){if(dl)return dl.save({filename:name,data:blob});const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),5000)}
const safeName=s=>String(s).replace(/[\\/:*?"<>|#&'%]/g,'').replace(/\s+/g,' ').trim().slice(0,120)||'file';

/* ---------- headless package replace (batch and merge) ---------- */
async function replacePack(zip,kind,finder){const docs=new Map();const get=async p=>{if(docs.has(p))return docs.get(p);const f=zip.file(p);if(!f)return null;const d=parseX(await f.async('string'));docs.set(p,d);return d};
  const units=await packUnits(Object.keys(zip.files),kind,get);let n=0;const ch=new Set();for(const u of units){const k=replaceIn(u.nodes,u.make,finder);if(k){n+=k;ch.add(u.p)}}for(const p of ch)zip.file(p,serOut(docs.get(p)));return n}

/* ---------- batch find and replace ---------- */
const BT={files:[],res:[]};
function bRow(f='',r=''){const d=document.createElement('div');d.className='pair';d.innerHTML='<input type="text"><input type="text"><button type="button" class="ghost" aria-label="remove">&times;</button>';d.children[0].placeholder=t('findPh');d.children[1].placeholder=t('repPh');d.children[0].value=f;d.children[1].value=r;d.children[2].onclick=()=>d.remove();$('#bPairs').appendChild(d)}
function bList(){$('#bList').innerHTML=BT.files.map((f,i)=>'<li><span>'+esc(f.name)+'</span><button type="button" class="ghost" data-i="'+i+'">'+esc(t('remove'))+'</button></li>').join('')}
async function bRun(){const pairs=$$('#bPairs .pair').map(d=>[d.children[0].value,d.children[1].value]).filter(p=>p[0]);if(!BT.files.length||!pairs.length){$('#bMsg').textContent=t('bNeed');return}
  const cs=$('#bCase').checked,pg=$('#bProg');pg.classList.remove('hide');BT.res=[];let total=0;$('#bRes').innerHTML='';$('#bZip').classList.add('hide');
  for(let i=0;i<BT.files.length;i++){const f=BT.files[i],kind=f.name.split('.').pop().toLowerCase();try{const zip=await JSZip.loadAsync(await f.arrayBuffer());const n=await replacePack(zip,kind,pairFinder(pairs,cs));BT.res.push({name:f.name,n,blob:await zip.generateAsync({type:'blob',compression:'DEFLATE',mimeType:MIME[kind]})});total+=n}catch(e){BT.res.push({name:f.name,n:-1})}pg.firstElementChild.style.width=((i+1)/BT.files.length*100)+'%'}
  $('#bRes').innerHTML=BT.res.map((r,i)=>'<li><span>'+esc(r.name)+'</span><small>'+esc(r.n<0?t('broken'):t('replaced',{n:r.n}))+'</small>'+(r.blob?'<button type="button" class="ghost" data-dl="'+i+'">'+esc(t('download'))+'</button>':'')+'</li>').join('');
  $('#bMsg').textContent=t('bDone',{n:BT.res.filter(r=>r.blob).length,m:total});if(BT.res.some(r=>r.blob))$('#bZip').classList.remove('hide');say('celebrate',t('bDone',{n:BT.res.filter(r=>r.blob).length,m:total}))}
async function bZip(){const z=new JSZip();for(const r of BT.res)if(r.blob)z.file(r.name,r.blob);try{await download('replaced-files.zip',await z.generateAsync({type:'blob'}))}catch(e){}}

/* ---------- mail merge ---------- */
const MG={tpl:null,kind:null,fields:[],head:[],rows:[]};
const FIELD_RE=/\{\{\s*([^{}]+?)\s*\}\}/g;
async function mTpl(f){const kind=f.name.split('.').pop().toLowerCase();if(!['docx','pptx'].includes(kind))return;const buf=await f.arrayBuffer();const zip=await JSZip.loadAsync(buf.slice(0));
  const get=async p=>{const x=zip.file(p);return x?parseX(await x.async('string')):null};const units=await packUnits(Object.keys(zip.files),kind,get);const set=new Set();for(const u of units)for(const m of unitText(u).matchAll(FIELD_RE))set.add(m[1].trim());
  Object.assign(MG,{tpl:buf,kind,fields:[...set]});$('#mTplName').textContent=f.name;mChips()}
function csvRows(txt){const first=txt.split(/\r?\n/)[0]||'';const d=[',',';','\t'].sort((a,b)=>first.split(b).length-first.split(a).length)[0];const rows=[];let row=[],cell='',q=false;
  for(let i=0;i<txt.length;i++){const c=txt[i];if(q){if(c==='"'){if(txt[i+1]==='"'){cell+='"';i++}else q=false}else cell+=c}else if(c==='"')q=true;else if(c===d){row.push(cell);cell=''}else if(c==='\n'||c==='\r'){if(c==='\r'&&txt[i+1]==='\n')i++;row.push(cell);rows.push(row);row=[];cell=''}else cell+=c}
  if(cell!==''||row.length){row.push(cell);rows.push(row)}return rows}
async function readTable(file){if(/\.csv$/i.test(file.name))return csvRows((await file.text()).replace(/^﻿/,''));
  const zip=await JSZip.loadAsync(await file.arrayBuffer());const get=async p=>{const x=zip.file(p);return x?parseX(await x.async('string')):null};
  const relsZ=async p=>{const d=await get(relsOf(p)),m={};for(const r of all(d,'pr','Relationship'))m[at(r,'Id')]={type:at(r,'Type')||'',target:resolve(p,at(r,'Target'))};return m};
  const main=relByType(await relsZ(''),'/officeDocument').target,wb=await get(main),wr=await relsZ(main);
  const ss=relByType(wr,'/sharedStrings'),sst=all(ss&&await get(ss.target),'s','si').map(siText);const st=relByType(wr,'/styles'),xf=parseStyles(st&&await get(st.target),{});
  const pr=kid(wb.documentElement,'s','workbookPr'),d1904=!!pr&&at(pr,'date1904')==='1';const sh=all(wb,'s','sheet')[0],sd=await get(wr[rid(sh,'id')].target);
  const grid=[];for(const c of all(sd,'s','c')){const {r,c:ci}=parseRef(at(c,'r')||'A1');const ty=at(c,'t'),v=kid(c,'s','v'),vt=v?v.textContent:'';let val='';
    if(ty==='s')val=sst[+vt]??'';else if(ty==='inlineStr')val=siText(kid(c,'s','is'));else if(ty==='b')val=vt==='1'?'TRUE':'FALSE';else if(ty==='str'||ty==='e')val=vt;else if(vt!=='')val=fmtNum(+vt,xf[+at(c,'s')||0],d1904);
    (grid[r-1]=grid[r-1]||[])[ci]=val}
  return Array.from(grid,row=>Array.from(row||[],v=>v??''))}
async function mData(f){const rows=await readTable(f);MG.head=(rows[0]||[]).map(h=>String(h).trim());MG.rows=rows.slice(1).filter(r=>r.some(v=>String(v).trim()));$('#mDataName').textContent=f.name+' · '+t('mRows',{n:MG.rows.length});
  const nm=$('#mName');if(MG.head.length&&(!nm.value||nm.value==='{{Name}}')&&!MG.head.some(h=>h.toLowerCase()==='name'))nm.value='{{'+MG.head[0]+'}}';mChips()}
function mChips(){const hs=new Set(MG.head.map(h=>h.toLowerCase()));const fs=new Set(MG.fields.map(h=>h.toLowerCase()));
  $('#mFieldsBox').classList.toggle('hide',!MG.tpl);$('#mFields').innerHTML=MG.fields.length?MG.fields.map(f=>'<span class="chip '+(MG.head.length?(hs.has(f.toLowerCase())?'ok':'no'):'')+'">{{'+esc(f)+'}}</span>').join(''):'<span class="chip">'+esc(t('mNoFields'))+'</span>';
  $('#mColsBox').classList.toggle('hide',!MG.head.length);$('#mCols').innerHTML=MG.head.map(h=>'<span class="chip '+(fs.has(h.toLowerCase())?'ok':'')+'">'+esc(h)+'</span>').join('')}
async function mGo(){if(!MG.tpl||!MG.rows.length){$('#mMsg').textContent=t('mNeed');return}const pg=$('#mProg');pg.classList.remove('hide');const out=new JSZip(),used=new Set();
  const missing=MG.fields.filter(f=>!MG.head.some(h=>h.toLowerCase()===f.toLowerCase()));
  for(let i=0;i<MG.rows.length;i++){const row=MG.rows[i],map={};MG.head.forEach((h,j)=>map[h.toLowerCase()]=String(row[j]??''));const fill=s=>s.replace(FIELD_RE,(m,k)=>{k=k.trim().toLowerCase();return k in map?map[k]:m});
    const zip=await JSZip.loadAsync(MG.tpl.slice(0));await replacePack(zip,MG.kind,regexFinder(new RegExp(FIELD_RE.source,'g'),m=>{const k=m[1].trim().toLowerCase();return k in map?map[k]:null}));
    let name=safeName(fill($('#mName').value||'document')||('document '+(i+1)));let nn=name,k=2;while(used.has(nn.toLowerCase()))nn=name+' ('+(k++)+')';used.add(nn.toLowerCase());
    out.file(nn+'.'+MG.kind,await zip.generateAsync({type:'uint8array',compression:'DEFLATE'}));pg.firstElementChild.style.width=((i+1)/MG.rows.length*100)+'%'}
  $('#mMsg').textContent=t('mDone',{n:MG.rows.length})+(missing.length?' '+t('mMissing',{x:missing.join(', ')}):'');say('celebrate',t('mDone',{n:MG.rows.length}));
  try{await download('merged-documents.zip',await out.generateAsync({type:'blob'}))}catch(e){}}

/* ---------- AI ---------- */
const AIC={mem:{},get(){let c={};try{c=JSON.parse(store.get('ofe-ai')||'{}')}catch(e){}return Object.assign({provider:'claude',model:'',key:''},c,this.mem)}};
const defModel=p=>p==='gemini'?'gemini-2.5-flash':'claude-sonnet-5-5';
function openAiDlg(){const c=AIC.get();$('#aiProv').value=c.provider;$('#aiKey').value=c.key||'';$('#aiModel').value=c.model||'';$('#aiModel').placeholder=defModel(c.provider);$('#aiRemember').checked=!AIC.mem.key&&!!c.key;$('#aiDlg').showModal()}
async function aiCall(system,user,imgs=[]){const c=AIC.get();if(!c.key){openAiDlg();throw new Error(t('aiNeedKey'))}const model=c.model||defModel(c.provider);let res,j;
  if(c.provider==='gemini'){res=await fetch('https://generativelanguage.googleapis.com/v1beta/models/'+encodeURIComponent(model)+':generateContent',{method:'POST',headers:{'content-type':'application/json','x-goog-api-key':c.key},body:JSON.stringify({systemInstruction:{parts:[{text:system}]},contents:[{role:'user',parts:[...imgs.map(i=>({inlineData:{mimeType:i.mime,data:i.b64}})),{text:user}]}],generationConfig:{temperature:0.2}})});
    j=await res.json().catch(()=>({}));if(!res.ok)throw new Error((j.error&&j.error.message)||'HTTP '+res.status);return(((j.candidates||[])[0]||{}).content||{parts:[]}).parts.map(p=>p.text||'').join('')}
  res=await fetch('https://api.anthropic.com/v1/messages',{method:'POST',headers:{'content-type':'application/json','x-api-key':c.key,'anthropic-version':'2023-06-01','anthropic-dangerous-direct-browser-access':'true'},body:JSON.stringify({model,max_tokens:8192,system,messages:[{role:'user',content:imgs.length?[...imgs.map(i=>({type:'image',source:{type:'base64',media_type:i.mime,data:i.b64}})),{type:'text',text:user}]:user}]})});
  j=await res.json().catch(()=>({}));if(!res.ok)throw new Error((j.error&&j.error.message)||'HTTP '+res.status);return(j.content||[]).map(x=>x.text||'').join('')}
async function aiList(items,instr){const sys='You edit text that will be placed back into a Word, Excel or PowerPoint file. You receive a JSON array of strings. Return ONLY a JSON array of strings with exactly the same number of items in the same order. Never merge or split items. Keep placeholders such as {{Name}}, numbers, URLs and email addresses unchanged. No commentary and no code fences.';
  const out=await aiCall(sys,instr+'\n\n'+JSON.stringify(items));const i=out.indexOf('['),j=out.lastIndexOf(']');let arr;try{arr=JSON.parse(out.slice(i,j+1))}catch(e){throw new Error(t('aiBadReply'))}if(!Array.isArray(arr)||arr.length!==items.length)throw new Error(t('aiBadReply'));return arr.map(x=>String(x))}
const TR_LANGS=['en','es','ko','zh-Hans','zh-Hant','ja','fr','de','vi','pt','ru','ar','hi','id','th','tl','it','uk','pl','tr','sw','so','my','ne','km','ht','fa','bn','ur','ms'];
function langName(code,inL){try{return new Intl.DisplayNames([inL],{type:'language'}).of(code)}catch(e){return code}}
function fillLangs(sel,keep){const v=keep||sel.value;sel.innerHTML=TR_LANGS.map(c=>'<option value="'+c+'">'+esc(langName(c,L))+(L!=='en'?' ('+esc(langName(c,'en'))+')':'')+'</option>').join('');sel.value=v||'es'}
const PRESETS=[['rGrammar','Fix grammar, spelling and punctuation only. Keep the same language, meaning and tone.'],['rConcise','Rewrite each item to be more concise. Keep the same language and meaning.'],['rPolite','Rewrite each item in a warmer, more polite and professional tone. Keep the same language.'],['rSimple','Rewrite each item in simple words an elementary school student can understand. Keep the same language.']];
function refineUnits(){if(S.kind==='xlsx'){const sh=cur_();return selRefs().map(ref=>({ref,c:sh.cells.get(ref)})).filter(x=>x.c&&!kid(x.c,'s','f')&&typeof typed(x.c)==='string'&&typed(x.c).trim()).map(x=>({kind:'cell',ref:x.ref,text:typed(x.c)}))}
  return selEds(true).filter(x=>x.e>x.s).map(x=>{const full=textOf(x.b.p,x.b.f);return{kind:'p',b:x.b,s:x.s,e:x.e,full,text:full.slice(x.s,x.e)}})}
function closePop(){$('#pop').classList.add('hide')}
function openRefine(){const units=refineUnits();if(!units.length)return say('think',t(S.kind==='xlsx'?'selCell':'selFirst'));const pop=$('#pop');
  pop.innerHTML=PRESETS.map(([k],i)=>'<button type="button" data-pre="'+i+'">'+esc(t(k))+'</button>').join('')+'<div class="row"><select id="popLang" aria-label="language"></select><button type="button" class="ghost" id="popTr">'+esc(t('rTranslate'))+'</button></div><div class="row"><input type="text" id="popCustom" placeholder="'+esc(t('rCustomPh'))+'"><button type="button" class="ghost" id="popGo">'+esc(t('rCustom'))+'</button></div>';
  fillLangs($('#popLang'),L==='en'?'es':'en');const r=$('#refineBtn').getBoundingClientRect();pop.style.top=Math.min(innerHeight-300,r.bottom+6)+'px';pop.style.left=Math.max(8,Math.min(innerWidth-370,r.left))+'px';pop.classList.remove('hide');
  pop.onclick=e=>{const b=e.target.closest('button');if(!b)return;if(b.dataset.pre)runRefine(PRESETS[+b.dataset.pre][1],units);else if(b.id==='popTr')runRefine('Translate each item into '+langName($('#popLang').value,'en')+'. Keep the meaning and tone.',units);else if(b.id==='popGo'&&$('#popCustom').value.trim())runRefine($('#popCustom').value.trim()+' Keep the same language unless asked otherwise.',units)}}
async function runRefine(instr,units){const pop=$('#pop');pop.onclick=null;pop.innerHTML='<p>'+esc(t('aiWorking'))+'</p>';say('laptop',t('aiWorking'),true);
  try{const out=await aiList(units.map(u=>u.text),instr);pop.innerHTML='<div class="res">'+units.map((u,i)=>'<div><del style="color:#b33">'+esc(cut(u.text))+'</del><br><b>'+esc(out[i])+'</b></div>').join('')+'</div><div class="row"><button type="button" class="ghost" id="popNo">'+esc(t('cancel'))+'</button><button type="button" class="prim" id="popYes">'+esc(t('apply'))+'</button></div>';
    $('#popNo').onclick=closePop;$('#popYes').onclick=()=>applyRefine(units,out);say('idea',t('aiReady'))}
  catch(e){pop.innerHTML='<p>'+esc(t('aiFail',{e:e.message||e}))+'</p><button type="button" class="ghost" id="popNo">'+esc(t('cancel'))+'</button>';$('#popNo').onclick=closePop;say('question',t('aiFail',{e:e.message||e}))}}
function applyRefine(units,out){cp([...new Set(units.map(u=>u.kind==='cell'?cur_().path:u.b.path))]);
  units.forEach((u,i)=>{if(u.kind==='cell')editCell(cur_(),u.ref,out[i],true);else{markP(u.b.p,u.b.f);applyEdit(FMT[u.b.f].nodes(u.b.p),u.full.slice(0,u.s)+out[i]+u.full.slice(u.e),FMT[u.b.f].make(u.b.p));dirty(u.b.path);const nr=rerow(u.b.p,u.b);if(nr&&S.kind==='pptx')updateThumb(nr)}});
  if(S.kind==='xlsx')showSheet(XS.cur);closePop();count();say('thumbs',t('aiApplied'))}
let trStop=false;
function openTr(){const sel=$('#trLang');fillLangs(sel,sel.value||(L==='en'?'es':'en'));$('#trMsg').textContent='';$('#trProg').classList.add('hide');$('#trGo').disabled=false;$('#trDlg').showModal()}
async function runTr(){const name=langName($('#trLang').value,'en');trStop=false;$('#trGo').disabled=true;const pg=$('#trProg');pg.classList.remove('hide');pg.firstElementChild.style.width='0';
  try{const paths=[...new Set([...Object.keys(S.zip.files),...S.docs.keys()])];const units=(await packUnits(paths,S.kind,p=>xml(p))).filter(u=>{const s=unitText(u);return s.trim()&&/\p{L}/u.test(s)});
    if(!units.length)throw new Error(t('notFound'));cp([...new Set(units.map(u=>u.p))]);
    const batches=[];let cur=[],len=0;for(const u of units){const n=unitText(u).length;if(cur.length&&(cur.length>=40||len+n>3500)){batches.push(cur);cur=[];len=0}cur.push(u);len+=n}if(cur.length)batches.push(cur);
    let done=0;for(const bt of batches){if(trStop)break;const out=await aiList(bt.map(unitText),'Translate each item into '+name+'. Keep the meaning, tone and any formatting characters.');
      bt.forEach((u,i)=>{const old=unitText(u);if(u.f==='s')markEl(u.el,old);else markP(u.el,u.f);applyEdit(u.nodes(),out[i],u.make);dirty(u.p)});done+=bt.length;pg.firstElementChild.style.width=(done/units.length*100)+'%';$('#trMsg').textContent=t('trProg',{a:done,b:units.length})}
    $('#trDlg').close();await rerender();say('celebrate',t('trDone'))}
  catch(e){$('#trMsg').textContent=t('aiFail',{e:e.message||e});await rerender()}finally{$('#trGo').disabled=false}}
