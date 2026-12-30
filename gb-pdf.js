// 讀取全球快遞託運單 PDF。只在瀏覽器裡解析，不會上傳檔案。
import {getDocument,GlobalWorkerOptions} from './pdf.min.js';
GlobalWorkerOptions.workerSrc=new URL('./pdf.worker.min.js',import.meta.url).href;
const line=a=>{const rows=[];for(const i of[...a].sort((p,q)=>p.y-q.y)){const r=rows.find(r=>Math.abs(r.y-i.y)<=3);r?r.a.push(i):rows.push({y:i.y,a:[i]})}
 return rows.map(r=>{let end=null,s='';for(const i of r.a.sort((p,q)=>p.x-q.x)){if(end!==null&&i.x-end>1.2)s+=' ';s+=i.s;end=i.x+i.w}return s.replace(/\s+/g,' ').trim()})};
// 中文換行直接相接，英數之間補空白
const join=l=>l.reduce((s,x)=>s+(s&&/[A-Za-z0-9,]$/.test(s)&&/^[A-Za-z]/.test(x)?' ':'')+x,'').trim();
export function slips(items){ // items: {s,x,y,w}，y 由上往下
 const out=[];
 for(const k of items.filter(i=>i.s.startsWith('叫件編號'))){
  // 只讀右側簽收聯，另外兩聯內容相同
  const R=items.filter(i=>i.x>=k.x-3&&i.y>k.y-205&&i.y<k.y+84),L=(t,a=-205,b=84)=>R.filter(i=>i.s.replace(/\s/g,'').startsWith(t)&&i.y-k.y>a&&i.y-k.y<b).sort((p,q)=>p.y-q.y);
  const rec=L('收件人')[0],day=L('取件日')[0],from=L('聯絡人')[0],no=L('託運單號')[0],memo=L('備註')[0];
  const after=(l,next,max=k.x+197)=>{if(!l)return'';const own=l.s.replace(/^[^：:]*[：:]?/,''),a=R.filter(i=>i!==l&&i.x>l.x+(own.trim()?-1:10)&&i.x<max&&i.y>=l.y-4&&i.y<(next?next.y-4:l.y+4));if(own.trim())a.push({...l,s:own});return join(line(a).filter(Boolean))};
  const block=rec&&day?['電話','公司','地址'].map(t=>L(t).find(i=>i.y>rec.y&&i.y<day.y)):[];
  const [tel,com,adr]=block,num=after(no,null,1e9).match(/\d{10}/)?.[0]||'';
  const d=after(day).match(/(\d{4})\/(\d{1,2})\/(\d{1,2})/);
  const m=memo?R.filter(i=>i.x>=memo.x-3&&i.y>=memo.y-3):[];
  out.push({no:num,call:after(k).match(/^\d+/)?.[0]||'',date:d?`${d[1]}-${d[2].padStart(2,'0')}-${d[3].padStart(2,'0')}`:'',from:after(from),
   person:after(rec,tel),company:after(com,adr),addr:after(adr,day),memo:join(line(m)).replace(/^備註[：:]?\s*/,'')});
 }
 return out}
export async function read(file){
 const task=getDocument({data:new Uint8Array(await file.arrayBuffer()),isEvalSupported:false,verbosity:0}),pdf=await task.promise;
 try{const list=[],seen=new Set();
  for(let p=1;p<=pdf.numPages;p++){const g=await pdf.getPage(p),top=g.view[3],c=await g.getTextContent();
   const items=c.items.filter(i=>i.str).map(i=>({s:i.str,x:i.transform[4],y:top-i.transform[5],w:i.width}));
   for(const i of items)for(const n of i.s.match(/(?<!\d)7\d{9}(?!\d)/g)||[])if(!/電話/.test(i.s))seen.add(n);
   list.push(...slips(items))}
  const ok=[...new Map(list.filter(r=>/^7\d{9}$/.test(r.no)).map(r=>[r.no,r])).values()];
  return{list:ok,bad:Math.max(list.filter(r=>!/^7\d{9}$/.test(r.no)).length,[...seen].filter(n=>!ok.some(r=>r.no===n)).length)}
 }finally{task.destroy()}}
