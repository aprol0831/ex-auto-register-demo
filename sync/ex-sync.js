// EX 網頁與 Excel 的雙向合併。純邏輯，不連網；讀寫由後台負責。
import{COLS,X,attr,cn,cl,serial,rowRe,cellRe}from'../public/ex-core.js';
export const F=COLS.map(c=>c[0]).filter(k=>k!=='idx'),LABEL=Object.fromEntries(COLS);
const S=v=>String(v??'').trim(),NUM=['price','actual'];
const same=(k,a,b)=>{a=S(a);b=S(b);if(a===b)return true;if(NUM.includes(k)&&a&&b){const x=+a.replace(/,/g,''),y=+b.replace(/,/g,'');return x===y}return false};
const pick=v=>Object.fromEntries(F.map(k=>[k,S(v[k])]));
const ID=['date','maker','owner','person','kol','addr','caseNo','client','item'];
const score=(a,b)=>{let n=0,t=0;for(const k of ID){if(!S(a[k])&&!S(b[k]))continue;t++;if(same(k,a[k],b[k]))n++}return n>=3&&n/t>=.6?n/t:0};
// 把 Excel 的列對應到已知的列：先看單號，再看內容；分不出來就不猜
function link(known,rows){
 const by=new Map(),used=new Set(),left=[],count={};for(const r of rows)if(r.v.no)count[r.v.no]=(count[r.v.no]||0)+1;
 const no=new Map();for(const[id,v]of known)if(S(v.no))no.set(S(v.no),id);
 for(const r of rows){const id=r.v.no&&count[r.v.no]===1?no.get(r.v.no):null;if(id&&!used.has(id)){by.set(r,id);used.add(id)}else left.push(r)}
 for(const r of left){if(r.v.no&&count[r.v.no]>1)continue;const c=known.filter(([id,v])=>!used.has(id)&&!(r.v.no&&S(v.no)&&count[S(v.no)])).map(([id,v])=>[id,F.every(k=>same(k,v[k],r.v[k]))?2:score(v,r.v)]).filter(x=>x[1]).sort((a,b)=>b[1]-a[1]);
  if(c.length&&(c.length===1||c[0][1]>c[1][1])){by.set(r,c[0][0]);used.add(c[0][0])}else if(c.length)by.set(r,null)}
 return{by,dup:Object.keys(count).filter(n=>count[n]>1)}}
/* base：上次兩邊一致的內容 {id:列}；web：{id:列}；rows：Excel 的列；choice：{'id|欄位':{pick,web,excel}} */
export function merge({base,web,rows,choice={}}){
 const o={toWeb:[],addWeb:[],delWeb:[],toExcel:[],addExcel:[],delExcel:[],conflicts:[],warn:[],base:{},stop:null};
 const known=[...Object.entries(base).map(([id,v])=>[id,v]),...Object.entries(web).filter(([id])=>!base[id])];
 // 單號可能剛在網頁改過，所以也用網頁目前的單號對應
 const alias=known.map(([id,v])=>[id,v]);const L=link(alias,rows);
 for(const[id,v]of Object.entries(web))if(base[id]&&S(v.no)&&S(v.no)!==S(base[id].no)&&![...L.by.values()].includes(id)){const r=rows.find(r=>r.v.no===S(v.no)&&!L.by.get(r));if(r)L.by.set(r,id)}
 const E=new Map();for(const[r,id]of L.by)if(id)E.set(id,r);
 for(const n of L.dup)o.warn.push(`Excel 裡單號 ${n} 出現超過一次，這幾列先不同步。`);
 const skip=new Set(rows.filter(r=>L.dup.includes(r.v.no)));const dupId=id=>L.dup.includes(S((web[id]||base[id]||{}).no));
 const gone=Object.keys(base).filter(id=>!E.has(id)&&!dupId(id));
 if(gone.length>5&&gone.length>Object.keys(base).length*.2){o.stop=`Excel 一次少了 ${gone.length} 列，已暫停同步，請先確認檔案內容。`;o.base=base;return o}
 const ask=(id,field,w,e,kind)=>{const c=choice[id+'|'+field];if(c&&S(c.web)===S(w)&&S(c.excel)===S(e))return c.pick;const v=web[id]||base[id]||{};o.conflicts.push({id,field,kind:kind||'cell',no:S(v.no),person:S(v.person),web:S(w),excel:S(e)});return null};
 for(const id of new Set([...Object.keys(base),...Object.keys(web)])){
  if(dupId(id)){if(base[id])o.base[id]=base[id];continue}
  const b=base[id],w=web[id],r=E.get(id),e=r&&{...pick(r.v)};
  if(r&&r.v.badDate){e.date=S(b?b.date:w?.date);o.warn.push(`Excel 第 ${r.r} 列的日期「${r.v.badDate}」看不懂，先不同步這一格。`)}
  if(w&&r){const n={},sw={},se={};
   for(const k of F){const x=S(w[k]),y=e[k],z=b?S(b[k]):'';
    if(same(k,x,y))n[k]=y;
    else if(same(k,x,z)&&b){sw[k]=y;n[k]=y}
    else if(same(k,y,z)&&!r.formula?.[k]){se[k]=x;n[k]=x}
    else if(!b&&(!x||!y)){if(x)se[k]=x;else sw[k]=y;n[k]=x||y}
    else{const c=ask(id,k,x,y);if(c==='web'&&!r.formula?.[k]){se[k]=x;n[k]=x}else if(c==='excel'){sw[k]=y;n[k]=y}else n[k]=z}}
   const ix=S(r.v.idx)||'-';if(S(w.idx)!==ix)sw.idx=ix;
   if(Object.keys(sw).length)o.toWeb.push({id,set:sw});if(Object.keys(se).length)o.toExcel.push({r:r.r,set:se});o.base[id]=n}
  else if(w&&!r){
   if(!b){o.addExcel.push({id,v:pick(w)});o.base[id]=pick(w)}
   else{const c=ask(id,'_row','保留這一列','在 Excel 已刪除','gone-excel');if(c==='web'){o.addExcel.push({id,v:pick(w)});o.base[id]=pick(w)}else if(c==='excel')o.delWeb.push(id);else o.base[id]=b}}
  else if(b&&r){ // 網頁刪除
   if(F.every(k=>same(k,b[k],e[k])))o.delExcel.push(r.r);
   else{const c=ask(id,'_row','在網頁已刪除','Excel 又改過這一列','gone-web');if(c==='web')o.delExcel.push(r.r);else if(c==='excel')o.addWeb.push({v:{...e,idx:S(r.v.idx)||'-'}});else o.base[id]=b}}
 }
 for(const r of rows){if(skip.has(r)||L.by.get(r))continue;if(L.by.has(r)){o.warn.push(`Excel 第 ${r.r} 列沒有單號，而且和其他列太像，請補上單號。`);continue}
  o.addWeb.push({v:{...pick(r.v),idx:S(r.v.idx)||'-'}})}
 return o}
// Dropbox 產生的衝突副本：只補新單號，其餘不同的地方請人選
export function mergeCopy({web,rows}){const o={addWeb:[],conflicts:[]};for(const r of rows){if(!r.v.no)continue;const w=Object.entries(web).find(([,v])=>S(v.no)===r.v.no);if(!w){o.addWeb.push({v:{...pick(r.v),idx:'-'}});continue}
  for(const k of F){const x=S(w[1][k]),y=S(r.v[k]);if(y&&!same(k,x,y))o.conflicts.push({id:w[0],field:k,kind:'copy',no:r.v.no,person:S(w[1].person),web:x,excel:y})}}return o}

/* ---- 直接修改原本的 Excel，只動需要的儲存格 ---- */
const REF=/("(?:[^"]|"")*")|((?:'(?:[^']|'')+'|[\w.\u0080-\uffff]+)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?(?![\w(.])/g;
const unq=s=>s.replace(/!$/,'').replace(/^'|'$/g,'').replace(/''/g,"'");
function shiftF(f,at,n,sheet,here,x){return f.replace(REF,(m,q,s,d1,c1,e1,r1,d2,c2,e2,r2,off)=>{if(q||/[\w.]/.test(f[off-1]||''))return m;if(s?unq(s)!==sheet:!here)return m;
  let a=+r1,b=r2?+r2:null;if(n<0){if(b==null){if(a===at-1)throw Error('公式引用了要刪除的列');if(a>=at)a+=n}else{if(a===b&&a===at-1)throw Error('公式引用了要刪除的列');if(a>=at)a+=n;if(b>=at-1)b+=n}}
  else{if(b!=null&&a<at&&b===at-1&&x)b+=n;else if(b!=null&&b>=at)b+=n;if(a>=at)a+=n}
  return(s||'')+d1+c1+e1+a+(b!=null?':'+d2+c2+e2+b:'')})}
const esc=s=>X(s),uf=s=>s.replace(/&#(?:x([0-9a-f]+)|(\d+));/gi,(m,h,n)=>String.fromCodePoint(h?parseInt(h,16):+n)).replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&quot;/g,'"').replace(/&apos;/g,"'").replace(/&amp;/g,'&');
const fmap=(xml,fn)=>xml.replace(/(<f\b[^>]*>)([^<]+)(<\/f>)/g,(m,a,b,c)=>a+esc(fn(uf(b)))+c);
// 從 at 列起整體移動 n 列，連同公式、合併儲存格、篩選與格式範圍
function move(files,sheet,path,at,n){
 const get=p=>files.get(p)||'',names=[...files.keys()],rel=get(path.replace(/([^/]+)$/,'_rels/$1.rels'));
 if(/relationships\/table"/.test(rel)||/<tableParts/.test(get(path)))throw Error('工作表使用 Excel「表格」功能，目前不能自動加列');
 for(const m of rel.matchAll(/Target="([^"]+)"/g)){const t='xl/'+m[1].replace(/^\.\.\//,'').replace(/^\/xl\//,''),x=get(t);if(/comments/i.test(t)&&[...x.matchAll(/ref="[A-Z]+(\d+)"/g)].some(r=>+r[1]>=at))throw Error('資料下方有註解，目前不能自動加列');if(/drawing/.test(t)&&/\.xml$/.test(t)&&[...x.matchAll(/<xdr:row>(\d+)</g)].some(r=>+r[1]>=at-1))throw Error('資料下方有圖片，目前不能自動加列')}
 let xml=get(path);const[pre,data,post]=split(xml);
 let last=0;const body=data.replace(rowRe(),(m,a,b)=>{const r=+(attr(a,'r')||last+1);last=r;if(r<at)return m;if(/<f\b[^>]*t="(shared|array)"/.test(b||''))throw Error('資料下方有共用公式，目前不能自動加列');const q=r+n;return`<row${a.replace(/(^|\s)r="\d+"/,`$1r="${q}"`)}${b==null?'/>':'>'+b.replace(/(<c\b[^>]*?\sr="[A-Z]+)\d+"/g,`$1${q}"`)+'</row>'}`});
 const rng=s=>s.split(' ').map(x=>shiftF(x,at,n,sheet,true,true)).join(' '),fix=t=>t.replace(/(<(?:mergeCell|dataValidation|conditionalFormatting|hyperlink|autoFilter|dimension|protectedRange|ignoredError)\b[^>]*?\s(?:ref|sqref)=")([^"]+)"/g,(m,a,b)=>a+rng(b)+'"').replace(/(<formula[12]?>)([^<]+)(<)/g,(m,a,b,c)=>a+esc(shiftF(uf(b),at,n,sheet,true,true))+c);
 files.set(path,fmap(fix(pre)+body+fix(post),f=>shiftF(f,at,n,sheet,true,true)));
 for(const p of names)if(/^xl\/worksheets\/[^/]+\.xml$/.test(p)&&p!==path)files.set(p,fmap(get(p),f=>shiftF(f,at,n,sheet,false,true)));
 files.set('xl/workbook.xml',get('xl/workbook.xml').replace(/(<definedName\b[^>]*>)([^<]+)(<)/g,(m,a,b,c)=>a+esc(shiftF(uf(b),at,n,sheet,false,true))+c))}
const split=xml=>{const a=xml.indexOf('<sheetData'),s=xml.indexOf('>',a)+1,e=xml.indexOf('</sheetData>');if(a<0||e<0)throw Error('工作表格式不支援');return[xml.slice(0,s),xml.slice(s,e),xml.slice(e)]};
const cellXml=(ref,s,k,v,old,d1904)=>{const S0=s!=null&&s!==''?` s="${s}"`:'';v=S(v);if(!v)return`<c r="${ref}"${S0}/>`;
 const text=old&&['s','str','inlineStr'].includes(old.t)&&old.v!=='';let n=null;
 if(k==='date')n=text?null:serial(v,d1904);else if(NUM.includes(k)&&/^-?[\d,]+(\.\d+)?$/.test(v))n=+v.replace(/,/g,'');else if(k==='idx'&&/^\d+$/.test(v))n=+v;else if((k==='no'||k==='gb')&&!text&&old&&old.v!==''&&/^[1-9]\d{0,14}$/.test(v))n=+v;
 if(k==='date'&&text){const[y,m,d]=v.split('-');v=/^\d{4}/.test(old.v)?`${y}/${+m}/${+d}`:`${+m}月${+d}日`}
 return n!=null&&!isNaN(n)?`<c r="${ref}"${S0}><v>${n}</v></c>`:`<c r="${ref}"${S0} t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`};
function setCells(xml,sheet,r,set,d1904,tpl){return xml.replace(rowRe(),(m,a,b)=>{if(+attr(a,'r')!==r)return m;const cells=new Map();for(const c of(b||'').matchAll(cellRe()))cells.set(cn(attr(c[1],'r').replace(/\d+/,'')),c[0]);
  for(const[k,v]of Object.entries(set)){const col=sheet.col[k];if(!col)continue;const o=cells.get(col);if(o&&/<f\b/.test(o))throw Error(`第 ${r} 列的${LABEL[k]}是公式，不能改寫`);const s=o?attr(o.match(/<c\b([^>]*)/)[1],'s'):null;
   cells.set(col,cellXml(cl(col)+r,s,k,v,tpl?.[col],d1904))}
  return`<row${a.replace(/\/$/,'')}>${[...cells].sort((x,y)=>x[0]-y[0]).map(x=>x[1]).join('')}</row>`})}
// files：Map(檔名→文字)。回傳修改過的檔名；沒辦法安全修改時丟出說明
export function patch(files,book,sheet,{toExcel=[],addExcel=[],delExcel=[]}){
 const src=new Map(files),d=book.d1904,row=r=>sheet.rows.find(x=>x.r===r);let xml=files.get(sheet.path);
 for(const x of toExcel)xml=setCells(xml,sheet,x.r,x.set,d,row(x.r).c);files.set(sheet.path,xml);
 if(addExcel.length){const T=sheet.rows.at(-1);if(!T)throw Error('Excel 沒有可以參考格式的資料列');const at=T.r+1,n=addExcel.length;move(files,sheet.name,sheet.path,at,n);
  let[pre,data,post]=split(files.get(sheet.path)),t=null;for(const m of data.matchAll(rowRe()))if(+attr(m[1],'r')===T.r)t=m;
  let ix=/^\d+$/.test(T.v.idx)?+T.v.idx:sheet.rows.length,add='';const type={};for(const x of sheet.rows)for(const i in x.c)if(x.c[i].v!=='')type[i]=x.c[i];
  addExcel.forEach(({v},i)=>{const r=at+i,cells=[...(t[2]||'').matchAll(cellRe())].map(c=>{const ref=attr(c[1],'r').replace(/\d+/,''),s=attr(c[1],'s'),f=(c[2]||'').match(/<f>([^<]+)<\/f>/);
     if(f)return`<c r="${ref}${r}"${s?` s="${s}"`:''}><f>${esc(uf(f[1]).replace(REF,(m,q,sh,d1,c1,e1,r1)=>q||sh||m.includes(':')||e1||+r1!==T.r?m:d1+c1+r))}</f></c>`;return`<c r="${ref}${r}"${s?` s="${s}"`:''}/>`}).join('');
    add+=setCells(`<row${t[1].replace(/(^|\s)r="\d+"/,`$1r="${r}"`)}>${cells}</row>`,sheet,r,Object.fromEntries(Object.entries({...v,idx:String(++ix)}).filter(([k,x])=>S(x)&&!isF(cells,sheet.col[k],r))),d,type)});
  const p=[...data.matchAll(rowRe())].find(m=>+attr(m[1],'r')===T.r),q=p.index+p[0].length;files.set(sheet.path,pre+data.slice(0,q)+add+data.slice(q)+post)}
 for(const r of[...delExcel].sort((a,b)=>b-a)){const[pre,data,post]=split(files.get(sheet.path));if(post.match(new RegExp(`<mergeCell ref="[A-Z]+${r}:`)))throw Error(`第 ${r} 列有合併儲存格，不能自動刪除`);
  files.set(sheet.path,pre+data.replace(rowRe(),(m,a)=>+attr(a,'r')===r?'':m)+post);move(files,sheet.name,sheet.path,r+1,-1)}
 // 讓 Excel 重新計算；簡單的加總先算好，預覽時就會是新數字
 files.set(sheet.path,recalc(files.get(sheet.path),book.sst));
 const drop=[...files.keys()].find(k=>/calcChain\.xml$/.test(k));if(drop){files.delete(drop);for(const k of['[Content_Types].xml','xl/_rels/workbook.xml.rels'])files.set(k,files.get(k).replace(/<(?:Override|Relationship)\b[^>]*calcChain[^>]*\/>/g,''))}
 let wb=files.get('xl/workbook.xml');wb=/<calcPr\b/.test(wb)?wb.replace(/<calcPr\b([^>]*?)(\/?)>/,(m,a,z)=>`<calcPr${a.replace(/\sfullCalcOnLoad="[^"]*"/,'')} fullCalcOnLoad="1"${z}>`):wb.replace(/(<\/definedNames>|<\/sheets>)(?![\s\S]*<\/definedNames>)/,'$1<calcPr fullCalcOnLoad="1"/>');files.set('xl/workbook.xml',wb);
 return{changed:[...files.keys()].filter(k=>files.get(k)!==src.get(k)),dropped:drop?[drop]:[]}}
const isF=(cells,col,r)=>col&&new RegExp(`<c r="${cl(col)}${r}"[^>]*><f>`).test(cells);
function recalc(xml,sst){const val=new Map(),fs=[];for(const m of xml.matchAll(cellRe())){const ref=attr(m[1],'r'),b=m[2]||'',f=b.match(/<f\b[^>]*>([^<]*)<\/f>/),v=b.match(/<v>([^<]*)<\/v>/),t=attr(m[1],'t');if(f)fs.push([ref,uf(f[1])]);else if(v&&(!t||t==='n'))val.set(ref,+v[1])}
 const done=new Map(),fr=new Set(fs.map(x=>x[0]));for(let i=0;i<4;i++)for(const[ref,f]of fs){if(done.has(ref))continue;let m=f.match(/^SUM\(\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)\)$/i);
   if(m&&m[1]===m[3]){let s=0,ok=1;for(let r=+m[2];r<=+m[4];r++){const k=m[1]+r;if(fr.has(k)&&!done.has(k))ok=0;s+=val.get(k)||0}if(ok){s=Math.round(s*1e6)/1e6;done.set(ref,s);val.set(ref,s)}continue}
   m=f.match(/^\$?([A-Z]+)\$?(\d+)\*(\d+(?:\.\d+)?)$/);if(m){const k=m[1]+m[2];if(!fr.has(k)||done.has(k)){const s=Math.round((val.get(k)||0)*m[3]*1e6)/1e6;done.set(ref,s);val.set(ref,s)}}}
 return xml.replace(cellRe(),(m,a,b)=>{if(!b||!/<f\b/.test(b))return m;const ref=attr(a,'r');if(!done.has(ref))return m;return`<c${a.replace(/\st="[^"]*"/,'')}>${b.replace(/<v>[^<]*<\/v>/,'')}<v>${done.get(ref)}</v></c>`})}
// 合計公式沒有涵蓋最後幾列時提醒
export function sumWarn(sheet){const c=cl(sheet.col.actual||0),last=sheet.rows.at(-1)?.r,first=sheet.rows[0]?.r;if(!c||!last)return[];return[...sheet.xml.matchAll(/<f>SUM\(\$?([A-Z]+)\$?(\d+):\$?[A-Z]+\$?(\d+)\)<\/f>/g)].filter(m=>m[1]===c&&+m[2]<=first+1&&+m[2]>=first-2&&+m[3]<last&&+m[3]>=first).map(m=>`Excel 的合計只算到第 ${m[3]} 列，資料到第 ${last} 列。`)}
