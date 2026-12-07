/* feedback.js: reusable comment bank and rubric scoring for Word comments and PDF notes */
const DEF_BANK=['Great point. Add a source to support it.','Check APA 7 format for this citation.','This sentence is unclear. Can you rephrase it?','Strong connection to the course reading.','Expand this idea with a classroom example.','Watch verb tense consistency here.'];
const DEF_RUB={name:'Writing rubric',crit:[{n:'Content and ideas',lv:[['Excellent',4],['Good',3],['Developing',2],['Beginning',1]]},{n:'Organization',lv:[['Excellent',4],['Good',3],['Developing',2],['Beginning',1]]},{n:'APA 7 and mechanics',lv:[['Excellent',4],['Good',3],['Developing',2],['Beginning',1]]}]};
const FB={get bank(){try{return JSON.parse(store.get('ofe-bank'))||DEF_BANK.slice()}catch(e){return DEF_BANK.slice()}},set bank(v){store.set('ofe-bank',JSON.stringify(v))},
  get rub(){try{return JSON.parse(store.get('ofe-rubric'))||DEF_RUB}catch(e){return DEF_RUB}},set rub(v){store.set('ofe-rubric',JSON.stringify(v))},pick:{},overall:'',editing:false};
const fbOk=()=>S&&(S.kind==='docx'||S.kind==='pdf');
const rubText=r=>r.crit.map(c=>c.n+' | '+c.lv.map(([l,p])=>l+'='+p).join(' | ')).join('\n');
function parseRub(txt,name){const crit=txt.split('\n').map(l=>l.split('|').map(x=>x.trim()).filter(Boolean)).filter(a=>a.length>1).map(a=>({n:a[0],lv:a.slice(1).map(x=>{const m=x.match(/^(.*?)\s*=\s*(-?\d+(?:\.\d+)?)$/);return m?[m[1],+m[2]]:[x,0]})}));return crit.length?{name,crit}:null}
function rubScore(){const r=FB.rub;let a=0,b=0;const lines=r.crit.map((c,i)=>{const mx=Math.max(...c.lv.map(x=>x[1]));b+=mx;const k=FB.pick[i];if(k==null)return c.n+': -  / '+mx;const [l,p]=c.lv[k];a+=p;return c.n+': '+l+' ('+p+' / '+mx+')'});return{a,b,lines}}
function renderFb(box){if(!fbOk()){box.innerHTML='<p class="empty">'+esc(t('fbNotHere'))+'</p>';return}const r=FB.rub,sc=rubScore();
  box.innerHTML='<div class="fbsec"><h4>'+esc(t('fbBank'))+'</h4><p class="axd">'+esc(t(S.kind==='pdf'?'fbBankPdf':'fbBankHelp'))+'</p><div class="bank">'+FB.bank.map((c,i)=>'<div class="bk"><button type="button" class="bkb" data-fbc="'+i+'">'+esc(c)+'</button><button type="button" class="bkx" data-fbx="'+i+'" aria-label="remove">&times;</button></div>').join('')+'</div>'+
    '<div class="row" style="margin-top:8px"><input type="text" id="fbNew" style="flex:1" placeholder="'+esc(t('fbAddPh'))+'"><button type="button" class="ghost" data-fbadd>'+esc(t('fbAdd'))+'</button></div></div>'+
    '<div class="fbsec"><h4>'+esc(t('fbRub'))+': '+esc(r.name)+'</h4>'+(FB.editing?'<p class="axd">'+esc(t('fbRubHelp'))+'</p><input type="text" id="fbRubName" value="'+esc(r.name)+'" style="width:100%;margin-bottom:6px"><textarea id="fbRubTxt" rows="6">'+esc(rubText(r))+'</textarea><div class="acts"><button type="button" class="prim" data-fbrsave>'+esc(t('fbSaveRub'))+'</button></div>':
    r.crit.map((c,i)=>'<label class="rubrow"><span>'+esc(c.n)+'</span><select data-fbr="'+i+'"><option value="">-</option>'+c.lv.map(([l,p],j)=>'<option value="'+j+'"'+(FB.pick[i]===j?' selected':'')+'>'+esc(l)+' ('+p+')</option>').join('')+'</select></label>').join('')+
    '<p class="rubtot">'+esc(t('fbTotal',{a:sc.a,b:sc.b}))+'</p><textarea id="fbOverall" rows="3" placeholder="'+esc(t('fbOverall'))+'">'+esc(FB.overall)+'</textarea><div class="acts"><button type="button" class="ghost" data-fbedit>'+esc(t('fbEdit'))+'</button><button type="button" class="prim" data-fbins>'+esc(t('fbInsert'))+'</button></div>')+'</div>'}
async function fbComment(text){const author=store.get('ofe-author')||'Reviewer';
  if(S.kind==='docx'){if(!selEds(true).filter(x=>x.b.path===S.main).length)return say('think',t('caretFirst'));await addComment(text,author);return}
  if(S.kind==='pdf'){pdfNote(text,author);say('thumbs',t('fbNoteAdded'))}}
async function fbInsertRubric(){const r=FB.rub,sc=rubScore(),lines=[r.name,...sc.lines,t('fbTotal',{a:sc.a,b:sc.b})];if(FB.overall.trim())lines.push(FB.overall.trim());
  if(S.kind==='pdf'){pdfNote(lines.join('\n'),store.get('ofe-author')||'Reviewer',true);return say('thumbs',t('fbInserted'))}
  const doc=S.docs.get(S.main),body=kid(doc.documentElement,'w','body'),sect=kid(body,'w','sectPr');cp([S.main]);let last=null;
  lines.forEach((line,i)=>{const p=mkEl(doc,'w','p'),r2=mkEl(doc,'w','r'),tt=mkEl(doc,'w','t');if(i===0||i===lines.length-(FB.overall.trim()?2:1)){const rp=mkEl(doc,'w','rPr');rp.appendChild(mkEl(doc,'w','b'));r2.appendChild(rp)}tt.textContent=line;fixSpace(tt);r2.appendChild(tt);p.appendChild(r2);p.setAttribute('ofeo','');p.setAttribute('ofechg','1');p.setAttribute('ofenew','1');body.insertBefore(p,sect);last=p});
  dirty(S.main);await rerender();const row=R.get(last);if(row)flashRow(row);say('thumbs',t('fbInserted'))}
async function fbClick(e){const b=e.target.closest('button,select');if(!b)return;const box=$('#plist');
  if(b.dataset.fbc!=null)return fbComment(FB.bank[+b.dataset.fbc]);
  if(b.dataset.fbx!=null){const bk=FB.bank;bk.splice(+b.dataset.fbx,1);FB.bank=bk;return renderFb(box)}
  if(b.hasAttribute('data-fbadd')){const v=$('#fbNew').value.trim();if(!v)return;const bk=FB.bank;bk.push(v);FB.bank=bk;return renderFb(box)}
  if(b.hasAttribute('data-fbedit')){FB.editing=true;return renderFb(box)}
  if(b.hasAttribute('data-fbrsave')){const r=parseRub($('#fbRubTxt').value,$('#fbRubName').value.trim()||'Rubric');if(r){FB.rub=r;FB.pick={}}FB.editing=false;return renderFb(box)}
  if(b.hasAttribute('data-fbins'))return fbInsertRubric()}
function fbChange(e){const s=e.target.closest('[data-fbr]');if(s){FB.pick[+s.dataset.fbr]=s.value===''?undefined:+s.value;const sc=rubScore();const tot=$('#plist .rubtot');if(tot)tot.textContent=t('fbTotal',{a:sc.a,b:sc.b})}if(e.target.id==='fbOverall')FB.overall=e.target.value}
