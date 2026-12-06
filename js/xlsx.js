/* xlsx.js: Excel grid, styles, live formulas, cell/row/column editing */
let XS;
const colName=c=>{let s='';c++;while(c>0){const m=(c-1)%26;s=String.fromCharCode(65+m)+s;c=(c-m-1)/26}return s};
const colIdx=s=>{let c=0;for(const ch of s.replace(/\$/g,''))c=c*26+ch.charCodeAt(0)-64;return c-1};
const parseRef=r=>{const m=/^\$?([A-Z]+)\$?(\d+)$/.exec(r);return m?{c:colIdx(m[1]),r:+m[2]}:{c:0,r:1}};
const DATEF=new Set([14,15,16,17,18,19,20,21,22,27,30,36,45,46,47,50,57]);
const BUILTIN={1:'0',2:'0.00',3:'#,##0',4:'#,##0.00',9:'0%',10:'0.00%',37:'#,##0',38:'#,##0',39:'#,##0.00',40:'#,##0.00'};
const IDXC='000000FFFFFFFF000000FF000000FFFFFF00FF00FF00FFFF000000FFFFFFFF000000FF000000FFFFFF00FF00FF00FFFF800000008000000080808000800080008080C0C0C0808080'+'9999FF993366FFFFCCCCFFFF660066FF80800066CCCCCCFF000080FF00FFFFFF0000FFFF8000808000000080800000FF00CCFFCCFFFFCCFFCCFFFF9999CCFFFF99CCCC99FFFFCC99'+'3366FF33CCCC99CC00FFCC00FF9900FF6600666699969696003366339966003300333300993300993366333399333333';
const THM=['lt1','dk1','lt2','dk2','accent1','accent2','accent3','accent4','accent5','accent6','hlink','folHlink'];
function tintHex(hex,tint){return [0,2,4].map(i=>{let v=parseInt(hex.substr(i,2),16);v=tint<0?v*(1+tint):v+(255-v)*tint;return Math.round(v).toString(16).padStart(2,'0')}).join('')}
function argb(el,theme){if(!el)return null;const rgb=at(el,'rgb');if(rgb)return'#'+rgb.slice(-6);const th=at(el,'theme');if(th!=null){let h=theme[THM[+th]];if(!h)return null;const tn=+at(el,'tint')||0;if(tn)h=tintHex(h,tn);return'#'+h}const ix=at(el,'indexed');if(ix!=null&&+ix<64)return'#'+IDXC.substr(+ix*6,6);return null}
function parseStyles(sd,theme){const root=sd&&sd.documentElement;const custom={};for(const nf of all(sd,'s','numFmt'))custom[at(nf,'numFmtId')]=at(nf,'formatCode')||'';
  const onv=e=>!!e&&at(e,'val')!=='0'&&at(e,'val')!=='false';
  const fonts=kids(kid(root,'s','fonts'),'s','font').map(f=>({b:onv(kid(f,'s','b')),i:onv(kid(f,'s','i')),u:!!kid(f,'s','u')&&at(kid(f,'s','u'),'val')!=='none',color:argb(kid(f,'s','color'),theme)}));
  const fills=kids(kid(root,'s','fills'),'s','fill').map(f=>{const pf=kid(f,'s','patternFill');return pf&&at(pf,'patternType')==='solid'?argb(kid(pf,'s','fgColor'),theme):null});
  return kids(kid(root,'s','cellXfs'),'s','xf').map(x=>{const id=+at(x,'numFmtId')||0,code=custom[id]||BUILTIN[id]||'',clean=code.split(';')[0].replace(/"[^"]*"|\[[^\]]*\]|\\./g,'');
    const date=DATEF.has(id)||(!!custom[id]&&(/[dy]/i.test(clean)||/h+:m/i.test(clean)));const m=clean.match(/0\.(0+)/);const dec=m?m[1].length:(/0/.test(clean)?0:null);
    const f=fonts[+at(x,'fontId')||0]||{},fill=fills[+at(x,'fillId')||0],al=kid(x,'s','alignment'),h=al&&at(al,'horizontal');let css='';
    if(f.b)css+='font-weight:700;';if(f.i)css+='font-style:italic;';if(f.u)css+='text-decoration:underline;';if(f.color&&f.color.toLowerCase()!=='#000000')css+='color:'+f.color+';';if(fill)css+='background-color:'+fill+';';if(['left','center','right'].includes(h))css+='text-align:'+h+';';
    return{date,dec,pct:/%/.test(clean),grp:/#,##/.test(clean),css,font:f}})}
function toDate(v,d1904){const ms=Math.round((+v-(d1904?24107:25569))*864e5);const d=new Date(ms);const p2=n=>String(n).padStart(2,'0');let s=d.getUTCFullYear()+'-'+p2(d.getUTCMonth()+1)+'-'+p2(d.getUTCDate());if(+v%1)s+=' '+p2(d.getUTCHours())+':'+p2(d.getUTCMinutes());return s}
function fromDate(s,d1904){const m=/^(\d{4})-(\d{1,2})-(\d{1,2})(?: (\d{1,2}):(\d{2}))?$/.exec(s);if(!m)return null;return Date.UTC(+m[1],m[2]-1,+m[3],+(m[4]||0),+(m[5]||0))/864e5+(d1904?24107:25569)}
function fmtNum(n,nf,d1904){if(nf&&nf.date)return toDate(n,d1904);if(nf&&nf.pct)return(n*100).toFixed(nf.dec??0)+'%';if(nf&&nf.dec!=null)return nf.grp?n.toLocaleString('en-US',{minimumFractionDigits:nf.dec,maximumFractionDigits:nf.dec}):n.toFixed(nf.dec);return String(+n.toPrecision(12))}
const siText=si=>all(si,'s','t').filter(x=>x.parentNode.localName!=='rPh').map(x=>x.textContent).join('');

async function renderXlsx(cur=0){
  const wb=await xml(S.main),wr=await rels(S.main);
  const ss=relByType(wr,'/sharedStrings'),sd=ss&&await xml(ss.target);
  const thm=relByType(wr,'/theme'),td=thm&&await xml(thm.target),theme={};for(const c of (all(td,'a','clrScheme')[0]||{children:[]}).children){const v=c.firstElementChild;if(v)theme[c.localName]=v.localName==='sysClr'?at(v,'lastClr'):at(v,'val')}
  const stp=relByType(wr,'/styles'),styd=stp&&await xml(stp.target);const pr=kid(wb.documentElement,'s','workbookPr');
  XS={wb,wr,sst:all(sd,'s','si').map(siText),theme,stylePath:stp&&stp.target,styleDoc:styd,xf:parseStyles(styd,theme),xfCache:{},d1904:!!pr&&(at(pr,'date1904')==='1'||at(pr,'date1904')==='true'),memo:new Map(),visiting:new Set(),unsup:new Set(),
    sheets:all(wb,'s','sheet').map(s=>({name:at(s,'name'),path:(wr[rid(s,'id')]||{}).target})).filter(s=>s.path),sel:null,anchor:null};
  for(const sh of XS.sheets){await xml(sh.path);indexSheet(sh)}
  XS.byName=n=>XS.sheets.find(s=>s.name.toLowerCase()===String(n).toLowerCase());
  XS.cur=Math.min(cur,XS.sheets.length-1);
  const tabs=document.createElement('div');tabs.className='tabs';tabs.innerHTML=XS.sheets.map((s,i)=>'<button type="button" data-i="'+i+'" aria-pressed="'+(i===XS.cur)+'">'+esc(s.name)+'</button>').join('');
  tabs.onclick=e=>{const b2=e.target.closest('button');if(!b2)return;showSheet(+b2.dataset.i)};
  const fb=document.createElement('div');fb.className='fbar';fb.innerHTML='<b id="cref">A1</b><input type="text" id="fx" aria-label="formula">';
  const gw=document.createElement('div');gw.className='gridWrap';gw.id='gw';const cap=document.createElement('p');cap.className='cap';cap.id='cap';
  view.append(tabs,fb,gw,cap);bindGrid(gw);
  $('#fx').addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();const td=XS.focusTd;if(td&&td.isConnected){td.dataset.orig=cellInfo(cur_(),cur_().cells.get(td.dataset.r)).raw;td.textContent=$('#fx').value;cellCommit(td);td.focus()}}});
  await showSheet(XS.cur);
}
const cur_=()=>XS.sheets[XS.cur];
function indexSheet(sh){const doc=S.docs.get(sh.path);sh.doc=doc;sh.cells=new Map();sh.shared={};sh.maxR=0;sh.maxC=0;const sd=all(doc,'s','sheetData')[0];let rn=0;
  for(const row of kids(sd,'s','row')){rn=+at(row,'r')||rn+1;if(!at(row,'r'))row.setAttribute('r',rn);let cn=-1;for(const c of kids(row,'s','c')){let ref=at(c,'r');if(!ref){cn++;ref=colName(cn)+rn;c.setAttribute('r',ref)}else cn=parseRef(ref).c;sh.cells.set(ref,c);const f=kid(c,'s','f');if(f&&at(f,'t')==='shared'&&at(f,'ref')&&f.textContent)sh.shared[at(f,'si')]={ref,text:f.textContent};if(c.children.length){sh.maxR=Math.max(sh.maxR,rn);sh.maxC=Math.max(sh.maxC,cn+1)}}}}

/* ---------- references ---------- */
const REF_RE=/(?<![\w.$'!])((?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?(?![\w(!])/g;
function onRefs(f,cb){return f.split(/("(?:[^"]|"")*")/).map((part,i)=>i%2?part:part.replace(REF_RE,(m,sh,ac,c1,ar,r1,bc,c2,br,r2)=>{const sheet=sh?sh.slice(0,-1).replace(/^'|'$/g,'').replace(/''/g,"'"):null;const a={ac:!!ac,c:colIdx(c1),ar:!!ar,r:+r1},b=c2?{ac:!!bc,c:colIdx(c2),ar:!!br,r:+r2}:null;const o=cb(sheet,a,b,sh||'');return o==null?m:o})).join('')}
const refStr=x=>(x.ac?'$':'')+colName(x.c)+(x.ar?'$':'')+x.r;
function shiftRel(f,dr,dc){return onRefs(f,(sheet,a,b,pre)=>{const mv=x=>({...x,r:x.ar?x.r:x.r+dr,c:x.ac?x.c:x.c+dc});const A=mv(a);if(A.r<1||A.c<0)return pre+'#REF!';return pre+refStr(A)+(b?':'+refStr(mv(b)):'')})}
function fText(sh,c){const f=kid(c,'s','f');if(!f)return null;if(f.textContent)return f.textContent;if(at(f,'t')==='shared'){const m=sh.shared[at(f,'si')];if(m){const a=parseRef(m.ref),b=parseRef(at(c,'r'));return shiftRel(m.text,b.r-a.r,b.c-a.c)}}return null}

/* ---------- formula evaluator ---------- */
const isErr=v=>!!v&&typeof v==='object'&&'err' in v;
const E=e=>({err:e});
const sc=v=>v&&v.rg?(v.rows[0]||[])[0]??null:v;
function num(v){v=sc(v);if(v==null)return 0;if(typeof v==='boolean')return v?1:0;if(typeof v==='number')return v;if(isErr(v))return v;const s=String(v).trim();return s!==''&&!isNaN(+s)?+s:E('#VALUE!')}
function str(v){v=sc(v);if(v==null)return'';if(typeof v==='boolean')return v?'TRUE':'FALSE';if(typeof v==='number')return String(+v.toPrecision(15));return String(v)}
function bool(v){v=sc(v);if(isErr(v))return v;if(v==null)return false;if(typeof v==='number')return v!==0;if(typeof v==='boolean')return v;const s=String(v).toUpperCase();return s==='TRUE'?true:s==='FALSE'?false:E('#VALUE!')}
const errOf=(...a)=>a.map(sc).find(isErr);
function arith(a,b,o){const e=errOf(a,b);if(e)return e;const x=num(a),y=num(b);if(isErr(x))return x;if(isErr(y))return y;return o==='+'?x+y:o==='-'?x-y:o==='*'?x*y:o==='^'?Math.pow(x,y):y===0?E('#DIV/0!'):x/y}
function rank(v){return typeof v==='number'?0:typeof v==='string'?1:2}
function compare(a,b,o){a=sc(a);b=sc(b);const e=errOf(a,b);if(e)return e;if(a==null)a=typeof b==='string'?'':typeof b==='boolean'?false:0;if(b==null)b=typeof a==='string'?'':typeof a==='boolean'?false:0;
  let d;if(rank(a)!==rank(b))d=rank(a)-rank(b);else if(typeof a==='string'){const x=a.toLowerCase(),y=b.toLowerCase();d=x<y?-1:x>y?1:0}else d=+a-+b;
  return o==='='?d===0:o==='<>'?d!==0:o==='<'?d<0:o==='>'?d>0:o==='<='?d<=0:d>=0}
function lex(s){const out=[];let i=0;while(i<s.length){const c=s[i];if(/\s/.test(c)){i++;continue}
  if(c==='"'){let j=i+1,v='';while(j<s.length){if(s[j]==='"'){if(s[j+1]==='"'){v+='"';j+=2;continue}break}v+=s[j++]}out.push({t:'str',v});i=j+1;continue}
  const r=s.slice(i);let m;const sheetOf=x=>x?x.slice(0,-1).replace(/^'|'$/g,'').replace(/''/g,"'"):null;
  if(m=/^((?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!)?(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?(?![\w(])/.exec(r))out.push({t:'ref',sheet:sheetOf(m[1]),a:parseRef(m[2]),b:m[3]?parseRef(m[3]):null});
  else if(m=/^((?:'(?:[^']|'')+'|[A-Za-z_][\w.]*)!)?(\$?[A-Z]{1,3}):(\$?[A-Z]{1,3})(?![\w(])/.exec(r))out.push({t:'ref',sheet:sheetOf(m[1]),a:{c:colIdx(m[2]),r:1},b:{c:colIdx(m[3]),r:-1}});
  else if(m=/^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/.exec(r))out.push({t:'num',v:+m[0]});
  else if(m=/^(TRUE|FALSE)(?![\w(.])/i.exec(r))out.push({t:'bool',v:m[1].toUpperCase()==='TRUE'});
  else if(m=/^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A)/.exec(r))out.push({t:'err',v:m[0]});
  else if(m=/^(?:_xlfn\.|_xlws\.)?([A-Za-z_][\w.]*)\s*(?=\()/.exec(r))out.push({t:'fn',v:m[1].toUpperCase()});
  else if(m=/^(<=|>=|<>|[-+*\/^&=<>%(),;])/.exec(r))out.push({t:'op',v:m[1]===';'?',':m[1]});
  else throw{unsup:1};i+=m[0].length}return out}
class FP{constructor(sh,s){this.sh=sh;this.tk=lex(s);this.i=0}
  pk(){return this.tk[this.i]}nx(){return this.tk[this.i++]}is(v){const x=this.pk();return!!x&&x.t==='op'&&x.v===v}
  parse(){const v=this.cmp();if(this.i<this.tk.length)throw{unsup:1};return v}
  cmp(){let a=this.cat();while(this.pk()&&this.pk().t==='op'&&['=','<>','<','>','<=','>='].includes(this.pk().v)){const o=this.nx().v;a=compare(a,this.cat(),o)}return a}
  cat(){let a=this.add();while(this.is('&')){this.nx();const b=this.add(),e=errOf(a,b);a=e||str(a)+str(b)}return a}
  add(){let a=this.mul();while(this.is('+')||this.is('-')){const o=this.nx().v;a=arith(a,this.mul(),o)}return a}
  mul(){let a=this.pw();while(this.is('*')||this.is('/')){const o=this.nx().v;a=arith(a,this.pw(),o)}return a}
  pw(){let a=this.un();while(this.is('^')){this.nx();a=arith(a,this.un(),'^')}return a}
  un(){if(this.is('-')){this.nx();return arith(0,this.un(),'-')}if(this.is('+')){this.nx();return this.un()}return this.pc()}
  pc(){let a=this.pr();while(this.is('%')){this.nx();a=arith(a,100,'/')}return a}
  pr(){const x=this.nx();if(!x)throw{unsup:1};if(x.t==='num'||x.t==='str'||x.t==='bool')return x.v;if(x.t==='err')return E(x.v);if(x.t==='ref')return refVal(this.sh,x);
    if(x.t==='fn'){const f=FN[x.v];if(!f)throw{unsup:1};this.nx();const args=[];if(!this.is(')')){for(;;){args.push(this.is(',')||this.is(')')?null:this.cmp());if(this.is(',')){this.nx();continue}break}}if(!this.is(')'))throw{unsup:1};this.nx();try{return f(args)}catch(e){if(isErr(e))return e;throw e}}
    if(x.t==='op'&&x.v==='('){const v=this.cmp();if(!this.is(')'))throw{unsup:1};this.nx();return v}throw{unsup:1}}}
function refVal(sh,x){const tg=x.sheet?XS.byName(x.sheet):sh;if(!tg)return E('#REF!');if(!x.b)return cellValue(tg,colName(x.a.c)+x.a.r);
  let r1=Math.min(x.a.r,x.b.r<0?1:x.b.r),r2=x.b.r<0?tg.maxR:Math.max(x.a.r,x.b.r),c1=Math.min(x.a.c,x.b.c),c2=Math.max(x.a.c,x.b.c);if((r2-r1+1)*(c2-c1+1)>200000)r2=Math.min(r2,Math.max(r1,tg.maxR));
  const rows=[];for(let r=r1;r<=r2;r++){const row=[];for(let c=c1;c<=c2;c++)row.push(cellValue(tg,colName(c)+r));rows.push(row)}return{rg:true,rows}}
function typed(c){const ty=at(c,'t'),v=kid(c,'s','v'),vt=v?v.textContent:'';if(ty==='s')return XS.sst[+vt]??'';if(ty==='inlineStr')return siText(kid(c,'s','is'));if(ty==='b')return vt==='1';if(ty==='e')return E(vt);if(ty==='str')return vt;if(ty==='d')return vt;return vt===''?null:+vt}
function cellValue(sh,ref){const key=sh.name+'!'+ref;if(XS.memo.has(key))return XS.memo.get(key);const c=sh.cells.get(ref);if(!c)return null;const ft=fText(sh,c);let v;
  if(ft!=null){if(XS.visiting.has(key))return E('#CYCLE!');XS.visiting.add(key);try{const p=new FP(sh,ft);v=p.parse();if(v&&v.rg)v=sc(v)}catch(e){v=undefined}XS.visiting.delete(key);if(v===undefined){XS.unsup.add(key);v=typed(c)}else XS.unsup.delete(key)}else v=typed(c);
  XS.memo.set(key,v);return v}
function evalCell(sh,ref){return cellValue(sh,ref)}
/* functions */
function flat(args){const out=[];for(const a of args){if(a&&a.rg)for(const row of a.rows)for(const v of row)out.push({v,rg:true});else out.push({v:a,rg:false})}return out}
function nums(args){const out=[];for(const {v,rg} of flat(args)){if(isErr(v))throw v;if(rg){if(typeof v==='number')out.push(v)}else if(v!==null){const n=num(v);if(isErr(n))throw n;out.push(n)}}return out}
const cells=a=>a&&a.rg?a.rows.flat():[sc(a)];
function crit(c){c=sc(c);if(typeof c==='number')return v=>typeof v==='number'?v===c:typeof v==='string'&&v!==''&&+v===c;if(typeof c==='boolean')return v=>v===c;
  const s=str(c),m=/^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(s),op=m[1]||'=',rhs=m[2],rn=rhs!==''&&!isNaN(+rhs)?+rhs:null,cmpOp=(a,b)=>op==='<'?a<b:op==='>'?a>b:op==='<='?a<=b:a>=b;
  if(rn!==null&&op!=='='&&op!=='<>')return v=>typeof v==='number'&&cmpOp(v,rn);
  if(rn!==null)return v=>{const eq=typeof v==='number'?v===rn:str(v).toLowerCase()===rhs.toLowerCase();return op==='='?eq:!eq};
  if(op==='='||op==='<>'){const re=new RegExp('^'+rhs.replace(/[.+^${}()|[\]\\]/g,'\\$&').replace(/~\*/g,'\u0001').replace(/\*/g,'[\\s\\S]*').replace(/\?/g,'.').replace(/\u0001/g,'\\*')+'$','i');return v=>{const ok=rhs===''?(v==null||v===''):re.test(str(v));return op==='='?ok:!ok}}
  return v=>typeof v==='string'&&cmpOp(v.toLowerCase(),rhs.toLowerCase())}
const rnd=(x,n,mode)=>{const f=Math.pow(10,n),a=Math.abs(x)*f,s=Math.sign(x);return s*(mode==='up'?Math.ceil(a-1e-9):mode==='down'?Math.floor(a+1e-9):Math.round(a+1e-9))/f};
const serialToday=()=>{const d=new Date();return Date.UTC(d.getFullYear(),d.getMonth(),d.getDate())/864e5+25569};
const fromSerial=v=>new Date(Math.round((num(v)-25569)*864e5));
function lookupEq(a,b){if(typeof a==='string'&&typeof b==='string')return a.toLowerCase()===b.toLowerCase();return a===b}
function ifsCollect(pairs){const rows=[];for(let i=0;i<pairs.length;i+=2)rows.push([cells(pairs[i]),crit(pairs[i+1])]);return rows}
const FN={
  SUM:a=>nums(a).reduce((x,y)=>x+y,0),
  AVERAGE:a=>{const l=nums(a);return l.length?l.reduce((x,y)=>x+y,0)/l.length:E('#DIV/0!')},
  MIN:a=>{const l=nums(a);return l.length?Math.min(...l):0},MAX:a=>{const l=nums(a);return l.length?Math.max(...l):0},
  MEDIAN:a=>{const l=nums(a).sort((x,y)=>x-y);if(!l.length)return E('#NUM!');const m=l.length>>1;return l.length%2?l[m]:(l[m-1]+l[m])/2},
  PRODUCT:a=>nums(a).reduce((x,y)=>x*y,1),
  COUNT:a=>flat(a).filter(({v,rg})=>typeof v==='number'||(!rg&&v!==null&&!isErr(num(v)))).length,
  COUNTA:a=>flat(a).filter(({v})=>v!==null&&v!=='').length,
  COUNTBLANK:a=>flat(a).filter(({v})=>v===null||v==='').length,
  IF:a=>{const c=bool(a[0]);if(isErr(c))return c;return c?(a.length>1?(a[1]??0):true):(a.length>2?(a[2]??0):false)},
  IFS:a=>{for(let i=0;i<a.length;i+=2){const c=bool(a[i]);if(isErr(c))return c;if(c)return a[i+1]}return E('#N/A')},
  IFERROR:a=>isErr(sc(a[0]))?a[1]:a[0],
  AND:a=>{let r=true;for(const {v} of flat(a)){if(v===null||typeof v==='string')continue;const b=bool(v);if(isErr(b))return b;r=r&&b}return r},
  OR:a=>{let r=false;for(const {v} of flat(a)){if(v===null||typeof v==='string')continue;const b=bool(v);if(isErr(b))return b;r=r||b}return r},
  NOT:a=>{const b=bool(a[0]);return isErr(b)?b:!b},
  ROUND:a=>rnd(num(a[0]),num(a[1]??0)),ROUNDUP:a=>rnd(num(a[0]),num(a[1]??0),'up'),ROUNDDOWN:a=>rnd(num(a[0]),num(a[1]??0),'down'),
  INT:a=>Math.floor(num(a[0])),ABS:a=>Math.abs(num(a[0])),SQRT:a=>{const x=num(a[0]);return x<0?E('#NUM!'):Math.sqrt(x)},POWER:a=>Math.pow(num(a[0]),num(a[1])),PI:()=>Math.PI,
  MOD:a=>{const x=num(a[0]),y=num(a[1]);return y===0?E('#DIV/0!'):x-y*Math.floor(x/y)},
  CONCAT:a=>flat(a).map(({v})=>str(v)).join(''),CONCATENATE:a=>a.map(str).join(''),
  TEXTJOIN:a=>{const d=str(a[0]),ig=bool(a[1]);return flat(a.slice(2)).map(({v})=>str(v)).filter(s=>!ig||s!=='').join(d)},
  LEN:a=>str(a[0]).length,UPPER:a=>str(a[0]).toUpperCase(),LOWER:a=>str(a[0]).toLowerCase(),
  PROPER:a=>str(a[0]).toLowerCase().replace(/(^|[^a-z\u00C0-\uFFFF])([a-z\u00C0-\uFFFF])/g,(m,p,c)=>p+c.toUpperCase()),
  TRIM:a=>str(a[0]).trim().replace(/ {2,}/g,' '),
  LEFT:a=>str(a[0]).slice(0,a.length>1?num(a[1]):1),RIGHT:a=>{const s=str(a[0]),n=a.length>1?num(a[1]):1;return n?s.slice(-n):''},MID:a=>str(a[0]).substr(num(a[1])-1,num(a[2])),
  VALUE:a=>num(a[0]),ISBLANK:a=>sc(a[0])===null,ISNUMBER:a=>typeof sc(a[0])==='number',ISTEXT:a=>typeof sc(a[0])==='string',
  SUMIF:a=>{const r=cells(a[0]),f=crit(a[1]),s=a[2]?cells(a[2]):r;let t2=0;r.forEach((v,i)=>{if(f(v)&&typeof s[i]==='number')t2+=s[i]});return t2},
  COUNTIF:a=>cells(a[0]).filter(crit(a[1])).length,
  AVERAGEIF:a=>{const r=cells(a[0]),f=crit(a[1]),s=a[2]?cells(a[2]):r;const l=[];r.forEach((v,i)=>{if(f(v)&&typeof s[i]==='number')l.push(s[i])});return l.length?l.reduce((x,y)=>x+y,0)/l.length:E('#DIV/0!')},
  SUMIFS:a=>{const s=cells(a[0]),cs=ifsCollect(a.slice(1));let t2=0;s.forEach((v,i)=>{if(typeof v==='number'&&cs.every(([r,f])=>f(r[i])))t2+=v});return t2},
  COUNTIFS:a=>{const cs=ifsCollect(a);const n=cs.length?cs[0][0].length:0;let k=0;for(let i=0;i<n;i++)if(cs.every(([r,f])=>f(r[i])))k++;return k},
  AVERAGEIFS:a=>{const s=cells(a[0]),cs=ifsCollect(a.slice(1)),l=[];s.forEach((v,i)=>{if(typeof v==='number'&&cs.every(([r,f])=>f(r[i])))l.push(v)});return l.length?l.reduce((x,y)=>x+y,0)/l.length:E('#DIV/0!')},
  VLOOKUP:a=>{const v=sc(a[0]),rows=a[1]&&a[1].rg?a[1].rows:[],col=num(a[2]),approx=a.length<4||a[3]===null?true:bool(a[3]);if(col<1||!rows.length||col>rows[0].length)return E('#REF!');
    if(!approx){const r=rows.find(r=>lookupEq(r[0],v));return r?r[col-1]:E('#N/A')}let best=null;for(const r of rows){if(r[0]===null)continue;if(compare(r[0],v,'<='))best=r;else break}return best?best[col-1]:E('#N/A')},
  HLOOKUP:a=>{const v=sc(a[0]),rows=a[1]&&a[1].rg?a[1].rows:[],ri=num(a[2]),approx=a.length<4||a[3]===null?true:bool(a[3]);if(!rows.length||ri<1||ri>rows.length)return E('#REF!');const top=rows[0];
    if(!approx){const i=top.findIndex(x=>lookupEq(x,v));return i<0?E('#N/A'):rows[ri-1][i]}let bi=-1;top.forEach((x,i)=>{if(x!==null&&compare(x,v,'<='))bi=i});return bi<0?E('#N/A'):rows[ri-1][bi]},
  INDEX:a=>{const rows=a[0]&&a[0].rg?a[0].rows:[[sc(a[0])]];let r=num(a[1]??0),c=a.length>2?num(a[2]??0):1;if(rows.length===1&&a.length===2){c=r;r=1}const row=rows[(r||1)-1];return row&&row[(c||1)-1]!==undefined?row[(c||1)-1]:E('#REF!')},
  MATCH:a=>{const v=sc(a[0]),l=cells(a[1]),ty=a.length>2?num(a[2]):1;if(ty===0){const i=l.findIndex(x=>lookupEq(x,v));return i<0?E('#N/A'):i+1}let bi=-1;l.forEach((x,i)=>{if(x!==null&&compare(x,v,ty>0?'<=':'>='))bi=i});return bi<0?E('#N/A'):bi+1},
  XLOOKUP:a=>{const v=sc(a[0]),l=cells(a[1]),r=cells(a[2]),i=l.findIndex(x=>lookupEq(x,v));return i<0?(a.length>3?a[3]:E('#N/A')):r[i]},
  RANK:a=>{const x=num(a[0]),l=nums([a[1]]),d=a.length>2&&num(a[2])!==0;return 1+l.filter(v=>d?v<x:v>x).length},
  TODAY:()=>serialToday(),NOW:()=>{const d=new Date();return serialToday()+(d.getHours()*3600+d.getMinutes()*60+d.getSeconds())/86400},
  DATE:a=>Date.UTC(num(a[0]),num(a[1])-1,num(a[2]))/864e5+25569,
  YEAR:a=>fromSerial(a[0]).getUTCFullYear(),MONTH:a=>fromSerial(a[0]).getUTCMonth()+1,DAY:a=>fromSerial(a[0]).getUTCDate()};
FN['RANK.EQ']=FN.RANK;

/* ---------- display ---------- */
function rawOf(sh,c){if(!c)return'';const ft=fText(sh,c);if(ft!=null)return'='+ft;const v=typed(c);if(v==null)return'';if(typeof v==='boolean')return v?'TRUE':'FALSE';if(isErr(v))return v.err;if(typeof v==='number'){const nf=XS.xf[+at(c,'s')||0];return nf&&nf.date?toDate(v,XS.d1904):String(+v.toPrecision(15))}return String(v)}
function cellInfo(sh,c){if(!c)return{show:'',raw:'',cls:''};const ref=at(c,'r'),nf=XS.xf[+at(c,'s')||0],ft=fText(sh,c),v=cellValue(sh,ref);let show='',cls='';
  if(isErr(v)){show=v.err;cls='err'}else if(typeof v==='number'){show=fmtNum(v,nf,XS.d1904);cls='num'}else if(typeof v==='boolean')show=v?'TRUE':'FALSE';else if(v!=null)show=String(v);
  if(ft!=null&&XS.unsup.has(sh.name+'!'+ref)&&v==null){show='='+ft;cls='fx'}
  return{show,raw:rawOf(sh,c),cls}}
async function showSheet(i){
  XS.cur=i;document.querySelectorAll('.tabs button').forEach(x=>x.setAttribute('aria-pressed',+x.dataset.i===i));
  const sh=cur_(),doc=sh.doc;XS.fcells=[];
  const R=Math.min(Math.max(sh.maxR+15,30),1500),C=Math.min(Math.max(sh.maxC+4,10),80);
  const widths={};for(const col of all(doc,'s','col')){for(let k=+at(col,'min');k<=+at(col,'max')&&k<=C;k++)widths[k-1]=Math.round((+at(col,'width')||8.43)*7.2)}
  const covered=new Set(),spans=new Map();for(const m of all(doc,'s','mergeCell')){const [a,b]=(at(m,'ref')||'').split(':');if(!b)continue;const A=parseRef(a),Bb=parseRef(b);spans.set(colName(A.c)+A.r,{cs:Bb.c-A.c+1,rs:Bb.r-A.r+1});for(let r=A.r;r<=Bb.r;r++)for(let c=A.c;c<=Bb.c;c++)if(r!==A.r||c!==A.c)covered.add(colName(c)+r)}
  let h='<table class="grid'+(R<=300?' stk':'')+'"><colgroup><col style="width:44px">';for(let c=0;c<C;c++)h+='<col style="width:'+(widths[c]||72)+'px">';h+='</colgroup><thead><tr><th class="rh"></th>';
  for(let c=0;c<C;c++)h+='<th>'+colName(c)+'</th>';h+='</tr></thead><tbody>';
  for(let r=1;r<=R;r++){h+='<tr><th class="rh">'+r+'</th>';for(let c=0;c<C;c++){const ref=colName(c)+r;if(covered.has(ref))continue;const cell=sh.cells.get(ref),ci=cellInfo(sh,cell),sp=spans.get(ref);if(cell&&kid(cell,'s','f'))XS.fcells.push(ref);
    const nf=cell?XS.xf[+at(cell,'s')||0]:null;h+='<td tabindex="0" data-r="'+ref+'" class="'+ci.cls+(cell&&cell.hasAttribute('ofechg')?' chg':'')+'"'+(sp?' colspan="'+sp.cs+'" rowspan="'+sp.rs+'"':'')+(nf&&nf.css?' style="'+esc(nf.css)+'"':'')+'>'+esc(ci.show)+'</td>'}h+='</tr>'}
  const gw=$('#gw'),y=gw.scrollTop,x=gw.scrollLeft;gw.innerHTML=h+'</tbody></table>';gw.scrollTop=y;gw.scrollLeft=x;
  $('#cap').textContent=(sh.maxR+15>1500||sh.maxC+4>80)?t('cut',{r:R,c:C}):'';XS.selTds=[];if(XS.sel)paintSel();
}
function refreshFormulas(){XS.memo=new Map();const sh=cur_();for(const ref of XS.fcells){const td=$('#gw td[data-r="'+ref+'"]');if(!td||td===document.activeElement)continue;const ci=cellInfo(sh,sh.cells.get(ref));td.textContent=ci.show;td.classList.toggle('num',ci.cls==='num');td.classList.toggle('err',ci.cls==='err')}}

/* ---------- editing ---------- */
function ensureCell(sh,ref){let cell=sh.cells.get(ref);if(cell)return cell;const doc=sh.doc,{r,c}=parseRef(ref),sd=all(doc,'s','sheetData')[0];
  let row=kids(sd,'s','row').find(x=>+at(x,'r')===r);if(!row){row=mkEl(doc,'s','row');row.setAttribute('r',r);sd.insertBefore(row,kids(sd,'s','row').find(x=>+at(x,'r')>r)||null)}
  cell=mkEl(doc,'s','c');cell.setAttribute('r',ref);const st=at(row,'s');if(st&&at(row,'customFormat')==='1')cell.setAttribute('s',st);row.insertBefore(cell,kids(row,'s','c').find(x=>parseRef(at(x,'r')).c>c)||null);row.removeAttribute('spans');
  sh.cells.set(ref,cell);return cell}
function setCell(sh,ref,raw,forceText){
  const cell=ensureCell(sh,ref),doc=sh.doc,of=kid(cell,'s','f');
  if(of&&at(of,'t')==='shared'&&at(of,'ref')){const si=at(of,'si');for(const [r2,c2] of sh.cells){if(c2===cell)continue;const f2=kid(c2,'s','f');if(f2&&at(f2,'t')==='shared'&&at(f2,'si')===si&&!f2.textContent){f2.textContent=fText(sh,c2)||'';f2.removeAttribute('t');f2.removeAttribute('si')}}delete sh.shared[si]}
  for(const x of [...cell.children])if(['f','v','is'].includes(x.localName))x.remove();cell.removeAttribute('t');
  const st=+at(cell,'s')||0,add=(n,txt)=>{const e=mkEl(doc,'s',n);e.textContent=txt;cell.insertBefore(e,n==='f'?cell.firstChild:null);return e};
  XS.memo=new Map();const {r,c}=parseRef(ref);sh.maxR=Math.max(sh.maxR,r);sh.maxC=Math.max(sh.maxC,c+1);
  if(raw==='')return true;
  if(!forceText&&raw.startsWith('=')&&raw.length>1){add('f',raw.slice(1));return true}
  const nm=raw.replace(/^(-?\d{1,3}(,\d{3})+(\.\d+)?)$/,m=>m.replace(/,/g,''));
  if(!forceText&&/^-?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(nm)){add('v',String(+nm));return true}
  if(!forceText&&/^-?\d+(\.\d+)?%$/.test(raw)){add('v',String(parseFloat(raw)/100));return true}
  if(!forceText&&XS.xf[st]&&XS.xf[st].date){const d=fromDate(raw,XS.d1904);if(d!==null){add('v',String(d));return true}}
  if(!forceText&&/^(TRUE|FALSE)$/i.test(raw)){cell.setAttribute('t','b');add('v',/^t/i.test(raw)?'1':'0');return true}
  cell.setAttribute('t','inlineStr');const is=mkEl(doc,'s','is'),tt=mkEl(doc,'s','t');tt.textContent=raw;fixSpace(tt);is.appendChild(tt);cell.appendChild(is);return true}
function editCell(sh,ref,raw,forceText){const old=rawOf(sh,sh.cells.get(ref));if(old===raw)return false;setCell(sh,ref,raw,forceText);markEl(sh.cells.get(ref),old);dirty(sh.path);return true}
function cellCommit(td){const ref=td.dataset.r,val=td.textContent.replace(/\n/g,' '),sh=cur_();let changed=false;
  if(td.dataset.orig!==undefined&&val!==td.dataset.orig){cp([sh.path],'cell:'+sh.path+ref);changed=editCell(sh,ref,val)}
  delete td.dataset.orig;const ci=cellInfo(sh,sh.cells.get(ref));td.textContent=ci.show;td.classList.toggle('num',ci.cls==='num');td.classList.toggle('err',ci.cls==='err');td.classList.toggle('fx',ci.cls==='fx');if(changed){td.classList.add('chg');if(kid(sh.cells.get(ref),'s','f')&&!XS.fcells.includes(ref))XS.fcells.push(ref);refreshFormulas();count()}
  td.removeAttribute('contenteditable')}
const rect=(a,b)=>({r0:Math.min(a.r,b.r),r1:Math.max(a.r,b.r),c0:Math.min(a.c,b.c),c1:Math.max(a.c,b.c)});
function selRefs(){const s=XS.sel;if(!s)return XS.focusTd?[XS.focusTd.dataset.r]:[];const out=[];for(let r=s.r0;r<=s.r1;r++)for(let c=s.c0;c<=s.c1;c++){out.push(colName(c)+r);if(out.length>20000)return out}return out}
function paintSel(){for(const td of XS.selTds||[])td.classList.remove('sel');XS.selTds=[];const s=XS.sel;if(!s||(s.r0===s.r1&&s.c0===s.c1))return;for(const ref of selRefs().slice(0,4000)){const td=$('#gw td[data-r="'+ref+'"]');if(td){td.classList.add('sel');XS.selTds.push(td)}}}
function bindGrid(gw){
  gw.addEventListener('mousedown',e=>{const td=e.target.closest('td');if(!td)return;const here=parseRef(td.dataset.r);if(e.shiftKey&&XS.anchor){e.preventDefault();XS.sel=rect(XS.anchor,here)}else{XS.anchor=here;XS.sel=rect(here,here);XS.drag=true}paintSel()});
  gw.addEventListener('mouseover',e=>{if(!XS.drag||e.buttons!==1)return;const td=e.target.closest('td');if(!td)return;XS.sel=rect(XS.anchor,parseRef(td.dataset.r));paintSel()});
  document.addEventListener('mouseup',()=>{if(XS)XS.drag=false});
  gw.addEventListener('focusin',e=>{const td=e.target.closest('td');if(!td)return;XS.focusTd=td;const sh=cur_(),c=sh.cells.get(td.dataset.r),raw=rawOf(sh,c);$('#cref').textContent=td.dataset.r;$('#fx').value=raw;if(!td.isContentEditable)editable(td);td.dataset.orig=raw;td.textContent=raw;const rg=document.createRange();rg.selectNodeContents(td);const s=getSelection();s.removeAllRanges();s.addRange(rg);if(!XS.sel||XS.sel.r0===XS.sel.r1&&XS.sel.c0===XS.sel.c1){XS.anchor=parseRef(td.dataset.r);XS.sel=rect(XS.anchor,XS.anchor)}});
  gw.addEventListener('focusout',e=>{const td=e.target.closest('td');if(td)cellCommit(td)});
  gw.addEventListener('input',e=>{const td=e.target.closest('td');if(td)$('#fx').value=td.textContent});
  gw.addEventListener('keydown',e=>{const td=e.target.closest('td');if(!td||e.isComposing)return;const {r,c}=parseRef(td.dataset.r);const go=(rr,cc,ext)=>{if(rr<1||cc<0)return;const n=$('#gw td[data-r="'+colName(cc)+rr+'"]');if(ext){XS.sel=rect(XS.anchor||{r,c},{r:rr,c:cc});paintSel();return}if(n){XS.anchor={r:rr,c:cc};XS.sel=rect(XS.anchor,XS.anchor);paintSel();n.focus()}else td.blur()};
    if(e.key==='Enter'||e.key==='Tab'){e.preventDefault();e.key==='Enter'?go(r+(e.shiftKey?-1:1),c):go(r,c+(e.shiftKey?-1:1))}
    else if(e.key==='ArrowDown'||e.key==='ArrowUp'){e.preventDefault();const d=e.key==='ArrowDown'?1:-1;if(e.shiftKey){const s=XS.sel||rect({r,c},{r,c});const end={r:(XS.anchor&&s.r0===XS.anchor.r?s.r1:s.r0)+d,c:XS.anchor&&s.c0===XS.anchor.c?s.c1:s.c0};go(end.r,end.c,true)}else go(r+d,c)}
    else if(e.key==='Escape'){td.textContent=td.dataset.orig||'';td.blur()}
    else if((e.key==='Delete'||e.key==='Backspace')&&selRefs().length>1){e.preventDefault();clearSel()}});
  gw.addEventListener('copy',e=>{if(selRefs().length<2)return;const s=XS.sel,sh=cur_(),lines=[];for(let r=s.r0;r<=s.r1;r++){const row=[];for(let c=s.c0;c<=s.c1;c++)row.push(cellInfo(sh,sh.cells.get(colName(c)+r)).show);lines.push(row.join('\t'))}e.clipboardData.setData('text/plain',lines.join('\n'));e.preventDefault()});
  gw.addEventListener('paste',e=>{const td=e.target.closest('td');if(!td)return;const txt=(e.clipboardData||window.clipboardData).getData('text/plain');e.preventDefault();if(!/[\t\n]/.test(txt.replace(/\r?\n$/,''))){document.execCommand('insertText',false,txt.replace(/\r?\n$/,''));return}
    const rows=txt.replace(/\r/g,'').replace(/\n$/,'').split('\n').map(l=>l.split('\t'));const {r,c}=parseRef(td.dataset.r),sh=cur_();delete td.dataset.orig;cp([sh.path]);rows.forEach((row,i)=>row.forEach((v,j)=>editCell(sh,colName(c+j)+(r+i),v.trim())));XS.sel=rect({r,c},{r:r+rows.length-1,c:c+Math.max(...rows.map(x=>x.length))-1});showSheet(XS.cur);count()});
}
function clearSel(){const sh=cur_();cp([sh.path]);for(const ref of selRefs())if(sh.cells.get(ref))editCell(sh,ref,'');showSheet(XS.cur);count()}

/* ---------- cell formatting ---------- */
const F_ORD=['b','i','strike','condense','extend','outline','shadow','u','vertAlign','sz','color','name','family','charset','scheme'];
function deriveXf(s,mod){const key=s+JSON.stringify(mod);if(XS.xfCache[key]!=null)return XS.xfCache[key];const sd=XS.styleDoc,root=sd.documentElement,cx=kid(root,'s','cellXfs'),xfs=kids(cx,'s','xf'),base=xfs[s]||xfs[0],nx=base.cloneNode(true);
  if(mod.font){const fonts=kid(root,'s','fonts'),fl=kids(fonts,'s','font'),nf=(fl[+at(base,'fontId')||0]||fl[0]).cloneNode(true);
    for(const [k,v] of Object.entries(mod.font)){if(k==='color'){const c=ordChild(nf,'s','color',F_ORD);for(const a of [...c.attributes])c.removeAttribute(a.name);c.setAttribute('rgb','FF'+v.replace('#','').toUpperCase())}else{const ex=kid(nf,'s',k);if(v){(ex||ordChild(nf,'s',k,F_ORD)).removeAttribute('val')}else if(ex)ex.remove()}}
    fonts.appendChild(nf);const n=kids(fonts,'s','font').length;fonts.setAttribute('count',n);nx.setAttribute('fontId',n-1);nx.setAttribute('applyFont','1')}
  if('fill' in mod){if(mod.fill===null)nx.setAttribute('fillId','0');else{const fills=kid(root,'s','fills'),f=mkEl(sd,'s','fill'),pf=mkEl(sd,'s','patternFill'),fg=mkEl(sd,'s','fgColor'),bg=mkEl(sd,'s','bgColor');pf.setAttribute('patternType','solid');fg.setAttribute('rgb','FF'+mod.fill.replace('#','').toUpperCase());bg.setAttribute('indexed','64');pf.append(fg,bg);f.appendChild(pf);fills.appendChild(f);const n=kids(fills,'s','fill').length;fills.setAttribute('count',n);nx.setAttribute('fillId',n-1)}nx.setAttribute('applyFill','1')}
  if(mod.align){let al=kid(nx,'s','alignment');if(!al){al=mkEl(sd,'s','alignment');nx.insertBefore(al,nx.firstChild)}al.setAttribute('horizontal',mod.align);nx.setAttribute('applyAlignment','1')}
  cx.appendChild(nx);const n=kids(cx,'s','xf').length;cx.setAttribute('count',n);return XS.xfCache[key]=n-1}
function fmtCells(kind,val){const refs=selRefs();if(!refs.length)return say('think',t('selCell'));if(!XS.styleDoc)return;const sh=cur_();if(XS.focusTd&&XS.focusTd.isConnected)XS.focusTd.blur();cp([sh.path,XS.stylePath]);
  let mod;if(['b','i','u'].includes(kind)){const c0=sh.cells.get(refs[0]),f=c0?(XS.xf[+at(c0,'s')||0]||{}).font||{}:{};mod={font:{[kind]:!f[kind]}}}else if(kind==='color')mod={font:{color:val}};else if(kind==='fill')mod={fill:val};else if(kind==='nofill')mod={fill:null};else mod={align:kind};
  for(const ref of refs){const c=ensureCell(sh,ref);markEl(c,rawOf(sh,c));c.setAttribute('s',deriveXf(+at(c,'s')||0,mod))}
  dirty(sh.path);dirty(XS.stylePath);XS.xf=parseStyles(XS.styleDoc,XS.theme);showSheet(XS.cur);count()}

/* ---------- insert / delete rows and columns ---------- */
function shiftOne(x,k,at0,d){if(d>0)return x[k]>=at0?{...x,[k]:x[k]+1}:x;if(x[k]===at0)return null;return x[k]>at0?{...x,[k]:x[k]-1}:x}
function shiftRange(a,b,k,at0,d){if(!b){const s=shiftOne(a,k,at0,d);return s?[s,null]:null}if(d>0)return[shiftOne(a,k,at0,d),shiftOne(b,k,at0,d)];
  if(a[k]===at0&&b[k]===at0)return null;const A=a[k]>at0?{...a,[k]:a[k]-1}:a,Bb=b[k]>=at0?{...b,[k]:b[k]-1}:b;return A[k]>Bb[k]?null:[A,Bb]}
function shiftF(f,k,at0,d,sheetName,same){return onRefs(f,(sheet,a,b,pre)=>{const ap=sheet?sheet.toLowerCase()===sheetName.toLowerCase():same;if(!ap)return null;const res=shiftRange(a,b,k,at0,d);return res?pre+refStr(res[0])+(res[1]?':'+refStr(res[1]):''):pre+'#REF!'})}
function shiftSq(sq,k,at0,d){return sq.split(/\s+/).map(x=>shiftF(x,k,at0,d,'',true)).filter(x=>x&&!x.includes('#REF!')).join(' ')}
async function xStruct(axis,ins){const sh=cur_(),doc=sh.doc;if(all(doc,'s','tablePart').length)return say('question',t('tablesBlock'));
  if(XS.focusTd&&XS.focusTd.isConnected)XS.focusTd.blur();const s=XS.sel||{r0:1,c0:0};const k=axis==='r'?'r':'c',at0=axis==='r'?s.r0:s.c0,d=ins?1:-1;
  cp([...XS.sheets.map(x=>x.path),S.main]);
  const sd=all(doc,'s','sheetData')[0];
  for(const row of kids(sd,'s','row')){const r=+at(row,'r');row.removeAttribute('spans');
    if(k==='r'){if(d<0&&r===at0){row.remove();continue}const nr=d>0?(r>=at0?r+1:r):(r>at0?r-1:r);if(nr!==r){row.setAttribute('r',nr);for(const c of kids(row,'s','c')){const p=parseRef(at(c,'r'));c.setAttribute('r',colName(p.c)+nr)}}}
    else for(const c of kids(row,'s','c')){const p=parseRef(at(c,'r'));if(d<0&&p.c===at0){c.remove();continue}const nc=d>0?(p.c>=at0?p.c+1:p.c):(p.c>at0?p.c-1:p.c);if(nc!==p.c)c.setAttribute('r',colName(nc)+p.r)}}
  for(const o of XS.sheets)for(const f of all(o.doc,'s','f')){if(o===sh&&at(f,'ref')){const v=shiftSq(at(f,'ref'),k,at0,d);v?f.setAttribute('ref',v):f.removeAttribute('ref')}if(f.textContent){const nt=shiftF(f.textContent,k,at0,d,sh.name,o===sh);if(nt!==f.textContent){f.textContent=nt;dirty(o.path)}}}
  for(const n of [...all(doc,'s','formula'),...all(doc,'s','formula1'),...all(doc,'s','formula2')])n.textContent=shiftF(n.textContent,k,at0,d,sh.name,true);
  for(const dn of all(XS.wb,'s','definedName')){const nt=shiftF(dn.textContent,k,at0,d,sh.name,false);if(nt!==dn.textContent){dn.textContent=nt;dirty(S.main)}}
  for(const m of all(doc,'s','mergeCell')){const v=shiftSq(at(m,'ref')||'',k,at0,d);v&&v.includes(':')?m.setAttribute('ref',v):m.remove()}const mc=all(doc,'s','mergeCells')[0];if(mc){const n=kids(mc,'s','mergeCell').length;n?mc.setAttribute('count',n):mc.remove()}
  for(const [tag,attr] of [['dimension','ref'],['autoFilter','ref'],['hyperlink','ref'],['conditionalFormatting','sqref'],['dataValidation','sqref'],['selection','sqref'],['selection','activeCell'],['pane','topLeftCell']])for(const el of all(doc,'s',tag)){if(!el.hasAttribute(attr))continue;const v=shiftSq(at(el,attr),k,at0,d);if(v)el.setAttribute(attr,v);else if(['conditionalFormatting','dataValidation','hyperlink'].includes(tag))el.remove();else el.setAttribute(attr,'A1')}
  if(k==='c')for(const col of all(doc,'s','col')){let mn=+at(col,'min')-1,mx=+at(col,'max')-1;if(d>0){if(mn>=at0){mn++;mx++}else if(mx>=at0)mx++}else{if(mn>at0){mn--;mx--}else if(mx>=at0)mx--}if(mx<mn)col.remove();else{col.setAttribute('min',mn+1);col.setAttribute('max',mx+1)}}
  sd.setAttribute('ofechg','1');dirty(sh.path);XS.memo=new Map();for(const o of XS.sheets)indexSheet(o);showSheet(XS.cur);count()}

/* ---------- before saving ---------- */
async function finishXlsx(){
  for(const sh of XS.sheets){if(!S.touched.has(sh.path))continue;indexSheet(sh);XS.memo=new Map();
    for(const [ref,c] of sh.cells){const f=kid(c,'s','f');if(!f)continue;const v=cellValue(sh,ref);if(XS.unsup.has(sh.name+'!'+ref))continue;
      for(const x of [...c.children])if(x.localName==='v')x.remove();c.removeAttribute('t');const ve=mkEl(sh.doc,'s','v');
      if(isErr(v)){c.setAttribute('t','e');ve.textContent=v.err==='#CYCLE!'?'#VALUE!':v.err}else if(typeof v==='boolean'){c.setAttribute('t','b');ve.textContent=v?'1':'0'}else if(typeof v==='string'){c.setAttribute('t','str');ve.textContent=v}else ve.textContent=String(v==null?0:v);
      c.insertBefore(ve,f.nextSibling)}
    const dim=all(sh.doc,'s','dimension')[0],cs=[...sh.cells.keys()].map(parseRef);if(dim&&cs.length){const r0=Math.min(...cs.map(x=>x.r)),r1=Math.max(...cs.map(x=>x.r)),c0=Math.min(...cs.map(x=>x.c)),c1=Math.max(...cs.map(x=>x.c));dim.setAttribute('ref',colName(c0)+r0+(r0===r1&&c0===c1?'':':'+colName(c1)+r1))}}
  const root=XS.wb.documentElement;let cpr=kid(root,'s','calcPr');if(!cpr){cpr=mkEl(XS.wb,'s','calcPr');const after=['definedNames','externalReferences','functionGroups','sheets'].map(n=>kid(root,'s',n)).find(Boolean);root.insertBefore(cpr,after?after.nextSibling:null)}cpr.setAttribute('fullCalcOnLoad','1');S.touched.add(S.main);
  const wr=await rels(S.main),cc=relByType(wr,'/calcChain');if(cc){S.zip.remove(cc.target);const rd=await xml(relsOf(S.main));cc.el.remove();S.touched.add(relsOf(S.main));const ct=await ctDoc();ctRemove(ct,cc.target);S.touched.add('[Content_Types].xml')}
}
