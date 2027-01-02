// 同步流程。io 由執行環境提供（Google Apps Script 或本機測試），這裡不直接連網。
import{parse}from'../public/ex-core.js';
import{merge,mergeCopy,patch,sumWarn,F,LABEL}from'./ex-sync.js';
const WEB=[...F,'carrier','status','memo','idx'];
const guess=n=>/^7\d{9}$/.test(n)?'全球快遞':/^SF/.test(n)?'順豐':/^LM/.test(n)?'Lalamove':'其他';
export const docId=(c,n)=>encodeURIComponent(c+'|'+n);
const plain=r=>Object.fromEntries(WEB.map(k=>[k,String(r[k]??'')]));
const hash=s=>{let a=5381,b=52711;for(const c of s){const x=c.codePointAt(0);a=(a*33^x)>>>0;b=(b*31^x)>>>0}return a.toString(36)+b.toString(36)};
const open=(files,want)=>{const book=parse(n=>files.get(n)||''),s=book.sheets.filter(x=>!x.hidden);const sheet=want?s.find(x=>x.name===want):s.length===1?s[0]:null;if(!sheet)throw Error(want?`Excel 找不到工作表「${want}」`:s.length?'Excel 有好幾張 EX 工作表，請先指定要同步哪一張':'Excel 找不到 EX 的欄位標題');return{book,sheet}};
/* io：
 state()→{rev,at,rows:{id:列},base,count,copies,quiet} 或 null    saveState(s, writes)  一次寫入網頁資料與進度，任何一筆被別人改過就整批失敗
 meta()→{rev,modified(ms),copies:[{name,rev}]}   file(rev|name)→Map(檔名→文字)   upload(files,changed,dropped,rev)→新 rev；版本不符時丟出 {code:'conflict'}
 changedSince(at)→[{id,...,updatedAt}]   all()→同上   count()→數字   choices()→{docId:{...}}   status(o)   now()   backup() */
export function sync(io,{sheet:want='',wait=120000}={}){
 const now=io.now(),st=io.state()||{rev:'',at:'',rows:{},base:{},count:-1,copies:[],created:{},ask:{}};
 const m=io.meta(),docs=io.choices(),n=io.count(),fresh=st.count<0||!st.at?null:io.changedSince(st.at);
 const chosen=Object.values(docs).some(c=>c.choice),newCopy=m.copies.filter(c=>!st.copies.includes(c.rev));
 if(m.rev===st.rev&&fresh&&!fresh.length&&n===st.count&&!chosen&&!newCopy.length)return'沒有變更';
 // 剛有人存檔時先等一下，避免對方還在連續修改
 if(m.rev!==st.rev&&now-m.modified<wait)return'等待存檔完成';
 let list;const got={...st.rows};
 if(fresh){for(const r of fresh)got[r.id]={...plain(r),_t:r.updateTime,_c:r.created};if(Object.keys(got).length!==n)list=io.all()}else list=io.all();
 const web=list?Object.fromEntries(list.map(r=>[r.id,{...plain(r),_t:r.updateTime,_c:r.created}])):got;
 let at=st.at;for(const r of list||fresh)if(r.updatedAt>at)at=r.updatedAt;
 // 網頁改單號時文件代號會變，用建立時間認出是同一列
 const base={...st.base};for(const id of Object.keys(base))if(!web[id]){const c=st.created[id],to=Object.keys(web).filter(x=>!base[x]&&web[x]._c===c);if(c&&to.length===1){base[to[0]]=base[id];delete base[id]}}
 const files=io.file(),{book,sheet}=open(files,want),choice={};for(const d of Object.values(docs))if(d.choice&&d.kind!=='copy')choice[d.row+'|'+d.field]={pick:d.choice,web:d.web,excel:d.excel};
 const o=merge({base,web,rows:sheet.rows,choice}),warn=[...o.warn,...sumWarn(sheet)];
 if(o.stop){io.status({ok:false,message:o.stop,at:now});return o.stop}
 const sets=[],dels=new Set(),after={...web};let k=0;
 const put=(id,v,created,had)=>{sets.push({id,v:plain(v),created,exists:had});after[id]={...plain(v),_c:created}};
 const put2=(id,set)=>{const old=web[id],v={...old,...set};if('no'in set&&set.no!==old.no&&set.no){const c=old.carrier==='其他'||guess(set.no)!=='其他'?guess(set.no):old.carrier,to=docId(c,set.no);if(after[to]){warn.push(`單號 ${set.no} 已經在網頁的另一列，這一格先不同步。`);return}
   dels.add(id);delete after[id];put(to,{...v,carrier:c},old._c,false);o.base[to]=o.base[id];delete o.base[id]}else{sets.push({id,v:plain(v),created:old._c,exists:true,t:old._t});after[id]={...v}}};
 for(const x of o.toWeb)put2(x.id,x.set);
 const add=v=>{const c=guess(v.no),id=v.no?docId(c,v.no):'x'+hash(JSON.stringify(v)+now+k);if(after[id])return;put(id,{...v,carrier:c,status:'已登記',memo:''},now+k++,false);o.base[id]=Object.fromEntries(F.map(f=>[f,v[f]||'']))};
 for(const x of o.addWeb)add(x.v);for(const id of o.delWeb){dels.add(id);delete after[id]}
 // 衝突副本
 const conf=o.conflicts.map(c=>({...c}));for(const c of newCopy){try{const p=open(io.file(c.name),want||sheet.name),r=mergeCopy({web:after,rows:p.sheet.rows});for(const x of r.addWeb)add(x.v);conf.push(...r.conflicts);warn.push(`Dropbox 出現衝突副本「${c.name}」，不同的地方已列出來。`)}catch(e){warn.push(`Dropbox 出現衝突副本「${c.name}」，但讀不到內容，請人工確認。`)}}
 for(const d of Object.values(docs))if(d.kind==='copy'){if(d.choice==='excel'&&web[d.row]&&!dels.has(d.row)&&web[d.row][d.field]===d.web){const i=sets.findIndex(s=>s.id===d.row);if(i>=0){sets[i].v[d.field]=d.excel;after[d.row][d.field]=d.excel}else put2(d.row,{[d.field]:d.excel})}else if(!d.choice&&web[d.row]?.[d.field]===d.web)conf.push(d)}
 // 先寫 Excel，再寫網頁；中途失敗時下一次會自動接續
 let rev=m.rev,wrote=false;if(o.toExcel.length||o.addExcel.length||o.delExcel.length){
  const f=new Map(files);let p=null;try{p=patch(f,book,sheet,o)}catch(e){io.status({ok:false,message:'Excel 沒有更新：'+e.message+'。',at:now,warn});return'Excel 沒有更新：'+e.message}
  // 寫入前重讀一次，確定新檔案能正常打開而且沒有掉資料
  const v=parse(x=>f.get(x)||'').sheets.find(x=>x.name===sheet.name);if(!v||v.rows.length!==sheet.rows.length+o.addExcel.length-o.delExcel.length){io.status({ok:false,message:'新的 Excel 沒有通過檢查，沒有寫入。',at:now,warn});return'沒有通過檢查'}
  io.backup?.();try{rev=io.upload(f,p.changed,p.dropped,m.rev);wrote=true}catch(e){if(e.code!=='conflict')throw e;return'Excel 剛被別人存檔，下次再同步'}}
 const cdocs={};for(const c of conf){const row=c.row||c.id,x={row,field:c.field,label:c.field==='_row'?'整列':LABEL[c.field],kind:c.kind,no:c.no||'',person:c.person||'',web:c.web,excel:c.excel};cdocs[hash(row+'|'+c.field+(c.kind==='copy'?'|'+c.excel:''))]=x}
 const rows=Object.fromEntries(Object.entries(after).map(([id,v])=>[id,{...plain(v),_c:v._c,_t:v._t}]));
 const next={rev,at,rows,base:o.base,count:Object.keys(after).length,copies:m.copies.map(c=>c.rev),created:Object.fromEntries(Object.entries(after).map(([id,v])=>[id,v._c]))};
 io.saveState(next,{sets,dels:[...dels],conflicts:cdocs,oldConflicts:Object.keys(docs),status:{ok:true,message:'',at:now,warn:warn.slice(0,20),conflicts:Object.keys(cdocs).length}});
 return`網頁更新 ${sets.length}、刪除 ${dels.size}；Excel ${wrote?`更新 ${o.toExcel.length}、新增 ${o.addExcel.length}、刪除 ${o.delExcel.length}`:'不變'}；待選擇 ${Object.keys(cdocs).length}`}
