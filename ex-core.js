// Excel 內容的純文字處理，瀏覽器和後台共用
export const COLS=[['idx','編號'],['gb','全球快遞編號'],['date','日期'],['maker','製表人'],['owner','叫件負責人'],['no','託運單號'],['type','叫件類別'],['person','收件/取件人'],['kol','藝人/KOL'],['addr','收件/取件地址'],['caseNo','案號'],['client','客戶'],['item','物件'],['price','價格'],['actual','實際金額']];
export const X=s=>String(s).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'').replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const U=s=>s.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(\w+));/gi,(a,h,n,k)=>h?String.fromCodePoint(parseInt(h,16)):n?String.fromCodePoint(+n):({amp:'&',lt:'<',gt:'>',quot:'"',apos:"'"})[k]??a);
export const attr=(t,k)=>{const m=t.match(new RegExp(`(?:^|\\s)${k}="([^"]*)"`));return m?U(m[1]):null};
const texts=x=>[...x.replace(/<rPh[\s\S]*?<\/rPh>/g,'').matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(m=>U(m[1])).join('');
export const cn=s=>[...s].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);
export const cl=n=>{let s='';while(n){s=String.fromCharCode(65+(n-1)%26)+s;n=Math.floor((n-1)/26)}return s};
export const iso=(n,d1904)=>new Date(Math.round((Math.floor(n)-(d1904?24107:25569))*864e5)).toISOString().slice(0,10);
export const serial=(s,d1904)=>Date.parse(s+'T00:00:00Z')/864e5+(d1904?24107:25569);
const norm=s=>String(s).replace(/\s/g,'').replace('／','/');
const today=()=>new Date();
export function toDate(v,d1904){ // Excel 日期序號，或 12月9日、2026/12/9 這類文字
 v=String(v).trim();if(!v)return'';if(/^\d+(\.\d+)?$/.test(v)&&+v>20000&&+v<80000)return iso(+v,d1904);
 let m=v.match(/^(\d{4})[\/\-.年](\d{1,2})[\/\-.月](\d{1,2})日?/),y;if(m)y=m[1];else{m=v.match(/^(\d{1,2})[\/月](\d{1,2})日?$/);if(!m)return'';const t=today();y=t.getFullYear()-(+m[1]>t.getMonth()+3?1:0);m=[0,y,m[1],m[2]]}
 return`${y}-${String(m[2]).padStart(2,'0')}-${String(m[3]).padStart(2,'0')}`}
export const rowRe=()=>/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g,cellRe=()=>/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
// get(檔名) 回傳 Excel 內部檔案的文字
export function parse(get){
 const wb=get('xl/workbook.xml');if(!wb)throw Error('不是 .xlsx 檔');
 const rel=Object.fromEntries([...get('xl/_rels/workbook.xml.rels').matchAll(/<Relationship\b[^>]*>/g)].map(m=>[attr(m[0],'Id'),attr(m[0],'Target')]));
 const sst=[...get('xl/sharedStrings.xml').matchAll(/<si\b[^>]*?(?:\/>|>([\s\S]*?)<\/si>)/g)].map(m=>texts(m[1]||'')),d1904=/date1904="(1|true)"/.test(wb);
 const book={d1904,sst,sheets:[]};
 for(const m of wb.matchAll(/<sheet\b[^>]*>/g)){const t=rel[attr(m[0],'r:id')];if(!t||!/worksheets/.test(t))continue;
  const path=t.startsWith('/')?t.slice(1):'xl/'+t,xml=get(path),grid=[];
  let last=0;for(const r of xml.matchAll(rowRe())){const n=+(attr(r[1],'r')||last+1);last=n;const c={};let pc=0;
   for(const x of(r[2]||'').matchAll(cellRe())){const ref=attr(x[1],'r'),col=ref?cn(ref.replace(/\d+/,'')):pc+1;pc=col;const ty=attr(x[1],'t'),b=x[2]||'',v=b.match(/<v[^>]*>([\s\S]*?)<\/v>/);
    const val=ty==='inlineStr'?texts(b):v?(ty==='s'?sst[+v[1]]??'':U(v[1])):'';c[col]={v:ty==='e'?'':val,f:/<f\b/.test(b),t:ty||'n'}}
   grid.push({r:n,c})}
  const h=grid.slice(0,30).find(g=>{const s=Object.values(g.c).map(c=>norm(c.v));return s.includes('託運單號')&&s.includes('日期')});if(!h)continue;
  const col={};for(const[i,c]of Object.entries(h.c)){const k=COLS.find(x=>x[1]===norm(c.v))?.[0];if(k&&!col[k])col[k]=+i}
  const rows=[];for(const g of grid){if(g.r<=h.r)continue;const v={};for(const k in col)v[k]=(g.c[col[k]]?.v??'').trim();
   // 合計等列沒有日期、單號和收件人，不算資料
   if(!v.no&&!v.person&&!v.addr&&!v.date)continue;const raw=v.date;v.date=toDate(raw,d1904);if(raw&&!v.date)v.badDate=raw;
   for(const k of['price','actual'])if(/^-?\d+\.\d{6,}$/.test(v[k]))v[k]=String(+(+v[k]).toFixed(4));
   if(/^\d(\.\d+)?E\+?\d+$/i.test(v.no))v.no=String(+v.no);v.no=v.no.replace(/\s/g,'').replace(/\.0$/,'').toUpperCase();rows.push({r:g.r,v,c:g.c})}
  book.sheets.push({name:attr(m[0],'name'),path,xml,col,head:h.r,rows,hidden:/hidden/i.test(attr(m[0],'state')||'')})}
 return book}
