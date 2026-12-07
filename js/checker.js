/* checker.js: accessibility checker screen. Checks many files with the same engine as the editor, scores them, adds a manual checklist and exports a report. */
const CK={files:[],res:[],busy:false};
const MANUAL={common:['mAlt','mDeco','mColor','mSize','mLinks','mVideo','mPlain'],docx:['mWOrder','mWLists','mWTables'],pptx:['mPOrder','mPImgText','mPAnim'],xlsx:['mXSheet','mXBlank','mXChart'],pdf:['mDTags','mDForms','mDBook']};

/* prepare a file for checking without showing it in the editor */
async function prepOffice(buf,kind,name){const zip=await JSZip.loadAsync(buf.slice(0));
  S={kind,name,zip,buf,docs:new Map(),touched:new Set(),bins:new Map(),media:new Map(),urls:[],headless:true};
  const main=Object.values(await rels('')).find(r=>r.type.endsWith('/officeDocument'));if(!main)throw new Error('no main');S.main=main.target;
  if(kind==='docx'){await xml(S.main);S.wrels=await rels(S.main);S.hrels={};S.comments=new Map();S.styles={};const st=await xml('word/styles.xml');for(const s of all(st,'w','style')){const n=kid(s,'w','name');S.styles[s.getAttributeNS(NS.w,'styleId')]=(n?n.getAttributeNS(NS.w,'val'):'').toLowerCase()}}
  else if(kind==='pptx'){const pres=await xml(S.main),pr=await rels(S.main);SL={list:[],main:document.createElement('div'),thumbs:document.createElement('div'),theme:{}};for(const id of kids(kid(pres.documentElement,'p','sldIdLst'),'p','sldId')){const r=pr[rid(id,'id')];if(!r)continue;SL.list.push({id,path:r.target});await xml(r.target)}}
  else{const wb=await xml(S.main),wr=await rels(S.main);XS={wb,wr,sheets:[]};for(const s of all(wb,'s','sheet')){const r=wr[rid(s,'id')];if(!r)continue;const doc=await xml(r.target);XS.sheets.push({name:at(s,'name'),path:r.target,doc})}}}
async function prepPdf(buf,name){await pdfLibs();S={kind:'pdf',name,buf,docs:new Map(),touched:new Set(),bins:new Map(),media:new Map(),urls:[],headless:true};
  const js=await pdfjsLib.getDocument({data:new Uint8Array(buf.slice(0))}).promise;PD={docs:[buf],js:[js],pages:[],ops:[],form:{},images:{},seq:1,meta:{title:'',lang:''},tagged:false};
  try{const d=await PDFLib.PDFDocument.load(buf.slice(0),{ignoreEncryption:true,updateMetadata:false});PD.meta.title=d.getTitle()||'';const lg=d.catalog.lookup(PDFLib.PDFName.of('Lang'));PD.meta.lang=lg&&lg.decodeText?lg.decodeText():'';PD.tagged=!!d.catalog.get(PDFLib.PDFName.of('StructTreeRoot'))}catch(e){}
  for(let i=0;i<js.numPages;i++){const pg={id:PD.seq++,src:{d:0,i},rot:0};hid(pg,'_p',await js.getPage(i+1));PD.pages.push(pg)}}
const scoreOf=r=>Math.max(0,100-r.err*10-r.warn*4-r.info);
const scoreCls=s=>s>=90?'good':s>=70?'mid':'low';

async function ckAdd(files){for(const f of files){const ext=(f.name.split('.').pop()||'').toLowerCase();if(!['docx','pptx','xlsx','pdf'].includes(ext))continue;if(CK.files.some(x=>x.name===f.name&&x.size===f.size))continue;CK.files.push(f)}await ckRun()}
async function ckRun(){if(CK.busy)return;CK.busy=true;const todo=CK.files.filter(f=>!CK.res.some(r=>r.file===f));const pg=$('#ckProg');pg.classList.remove('hide');let k=0;
  for(const f of todo){k++;$('#ckMsg').textContent=t('chkChecking',{a:k,b:todo.length});pg.firstElementChild.style.width=(k/todo.length*100)+'%';const kind=f.name.split('.').pop().toLowerCase();const r={file:f,name:f.name,kind,issues:[],err:0,warn:0,info:0,manual:{},error:null};
    try{const buf=await f.arrayBuffer();r.buf=buf;if(kind==='pdf')await prepPdf(buf,f.name);else await prepOffice(buf,kind,f.name);const out=await runA11y();r.issues=out.map(x=>({sev:x.sev,title:x.title,detail:x.detail||''}));for(const x of out)r[x.sev]++}
    catch(e){console.error(e);r.error=t('broken')}
    r.score=r.error?0:scoreOf(r);CK.res.push(r);ckRender()}
  S=null;XS=null;SL=null;PD=null;pg.classList.add('hide');$('#ckMsg').textContent='';CK.busy=false;ckRender();
  if(todo.length){const e=CK.res.reduce((a,r)=>a+r.err,0);say(e?'check':'celebrate',t('chkSummary',{f:CK.res.length,e,w:CK.res.reduce((a,r)=>a+r.warn,0)}))}}
function ckRender(){const box=$('#ckList'),sum=$('#ckSum');const e=CK.res.reduce((a,r)=>a+r.err,0),w=CK.res.reduce((a,r)=>a+r.warn,0);
  sum.classList.toggle('hide',!CK.res.length);$('#ckSumTxt').textContent=t('chkSummary',{f:CK.res.length,e,w});
  box.innerHTML=CK.res.map((r,i)=>{const items=[...MANUAL.common,...(MANUAL[r.kind]||[])];
    return'<article class="ckc"><header><span class="badge" style="background:'+COL[r.kind]+'">'+r.kind.toUpperCase()+'</span><b class="fn">'+esc(r.name)+'</b><span class="sc '+scoreCls(r.score)+'" title="'+esc(t('chkScoreNote'))+'">'+r.score+'</span></header>'+
    (r.error?'<p class="axd">'+esc(r.error)+'</p>':'<p class="cnt"><span class="e">'+esc(t('axErr'))+' '+r.err+'</span><span class="w">'+esc(t('axWarn'))+' '+r.warn+'</span><span class="i">'+esc(t('axInfo'))+' '+r.info+'</span></p>'+
    '<details'+(r.issues.length&&CK.res.length<4?' open':'')+'><summary>'+esc(t('chkDetails'))+' ('+r.issues.length+')</summary>'+(r.issues.length?'<ul class="cki">'+r.issues.map(x=>'<li class="ax-'+x.sev+'"><b>'+esc(x.title)+'</b><span>'+esc(x.detail)+'</span></li>').join('')+'</ul>':'<p class="axd">'+esc(t('chkNoIssues'))+'</p>')+'</details>'+
    '<details><summary>'+esc(t('chkManual'))+' ('+items.filter(k=>r.manual[k]).length+'/'+items.length+')</summary><p class="axd">'+esc(t('chkManualP'))+'</p>'+items.map(k=>'<label class="chk mk"><input type="checkbox" data-ck="'+i+'" data-m="'+k+'"'+(r.manual[k]?' checked':'')+'><span>'+esc(t(k))+'</span></label>').join('')+'</details>'+
    '<div class="acts"><button type="button" class="prim" data-ckfix="'+i+'">'+esc(t('chkFix'))+'</button></div>')+'</article>'}).join('')}
function reportRows(){const rows=[['File','Type','Score','Severity','Issue','Detail']];for(const r of CK.res){if(!r.issues.length)rows.push([r.name,r.kind,r.score,'','','']);for(const x of r.issues)rows.push([r.name,r.kind,r.score,t(x.sev==='err'?'axErr':x.sev==='warn'?'axWarn':'axInfo'),x.title,x.detail]);for(const k of [...MANUAL.common,...(MANUAL[r.kind]||[])])rows.push([r.name,r.kind,r.score,t('chkManual'),t(k),r.manual[k]?'OK':''])}return rows}
async function ckCsv(){const csv='﻿'+reportRows().map(r=>r.map(v=>'"'+String(v).replace(/"/g,'""')+'"').join(',')).join('\r\n');try{await download('accessibility-report.csv',new Blob([csv],{type:'text/csv'}))}catch(e){}}
async function ckHtml(){const d=new Date().toLocaleDateString(L);const e=CK.res.reduce((a,r)=>a+r.err,0),w=CK.res.reduce((a,r)=>a+r.warn,0);
  const body=CK.res.map(r=>{const items=[...MANUAL.common,...(MANUAL[r.kind]||[])];return'<section><h2>'+esc(r.name)+' <small>'+r.kind.toUpperCase()+' · '+esc(t('chkScore'))+' '+r.score+'</small></h2>'+(r.error?'<p>'+esc(r.error)+'</p>':(r.issues.length?'<table><tr><th>'+esc(t('chkSev'))+'</th><th>'+esc(t('chkIssue'))+'</th></tr>'+r.issues.map(x=>'<tr class="'+x.sev+'"><td>'+esc(t(x.sev==='err'?'axErr':x.sev==='warn'?'axWarn':'axInfo'))+'</td><td><b>'+esc(x.title)+'</b><br>'+esc(x.detail)+'</td></tr>').join('')+'</table>':'<p>'+esc(t('chkNoIssues'))+'</p>')+
    '<h3>'+esc(t('chkManual'))+'</h3><ul class="m">'+items.map(k=>'<li>'+(r.manual[k]?'[x] ':'[ ] ')+esc(t(k))+'</li>').join('')+'</ul>')+'</section>'}).join('');
  const html='<!DOCTYPE html><html lang="'+L+'"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>'+esc(t('chkReportTitle'))+'</title><style>body{font:15px/1.5 system-ui,sans-serif;max-width:900px;margin:30px auto;padding:0 16px;color:#141a2e}h1{font-size:28px;margin:0}h2{font-size:19px;margin:28px 0 8px;border-top:2px solid #1f2b4f;padding-top:14px}h2 small{font-weight:400;color:#5b6480}table{border-collapse:collapse;width:100%}td,th{border:1px solid #d8deeb;padding:6px 8px;text-align:left;vertical-align:top}tr.err td:first-child{color:#c62828;font-weight:700}tr.warn td:first-child{color:#9a6b00;font-weight:700}ul.m{list-style:none;padding:0}.note{background:#fff6d9;border-left:4px solid #e0a800;padding:8px 12px}</style></head><body><h1>'+esc(t('chkReportTitle'))+'</h1><p>'+esc(t('chkDate',{d}))+' · '+esc(t('chkSummary',{f:CK.res.length,e,w}))+'</p><p class="note">'+esc(t('chkReportNote'))+'</p>'+body+'</body></html>';
  try{await download('accessibility-report.html',new Blob([html],{type:'text/html'}))}catch(err){}}
async function ckFix(i){const r=CK.res[i];if(!r||!r.buf)return;try{if(r.kind==='pdf')await loadPdf(r.buf.slice(0),r.name);else{await load(r.buf.slice(0),r.kind,r.name);say('present',t('opened',{n:r.name}))}CK.from=true;$('#ckBack').classList.remove('hide');openPanel('a11y')}catch(e){console.error(e);fail(t('broken'))}}
function bindChecker(){
  $('#ckPick').onclick=()=>$('#ckFile').click();$('#ckFile').onchange=()=>{const fs=[...$('#ckFile').files];$('#ckFile').value='';ckAdd(fs)};
  $('#ckCsv').onclick=ckCsv;$('#ckHtml').onclick=ckHtml;$('#ckClear').onclick=()=>{CK.files=[];CK.res=[];ckRender()};
  $('#ckList').addEventListener('click',e=>{const b=e.target.closest('[data-ckfix]');if(b)ckFix(+b.dataset.ckfix)});
  $('#ckList').addEventListener('change',e=>{const c=e.target.closest('[data-ck]');if(!c)return;CK.res[+c.dataset.ck].manual[c.dataset.m]=c.checked;const sm=c.closest('details').querySelector('summary');const r=CK.res[+c.dataset.ck],items=[...MANUAL.common,...(MANUAL[r.kind]||[])];sm.textContent=t('chkManual')+' ('+items.filter(k=>r.manual[k]).length+'/'+items.length+')'});
  $('#ckBack').onclick=()=>{if(!leaveOk())return;show('checker')};
  $('#openChecker').onclick=()=>show('checker');
}
