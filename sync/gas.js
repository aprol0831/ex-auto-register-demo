// Google Apps Script 的連線部分。金鑰只放在「指令碼屬性」，不寫在程式裡。
import{sync}from'./engine.js';
const P=()=>PropertiesService.getScriptProperties(),need=k=>{const v=P().getProperty(k);if(!v)throw Error('缺少設定：'+k);return v};
const http=(url,o,okCodes=[200])=>{const r=UrlFetchApp.fetch(url,{muteHttpExceptions:true,...o}),c=r.getResponseCode();if(!okCodes.includes(c)){const e=Error(`連線失敗 ${c}：${r.getContentText().slice(0,300)}`);e.status=c;e.body=r.getContentText();throw e}return r};
/* Dropbox */
let tok='';const dtoken=()=>tok||(tok=JSON.parse(http('https://api.dropboxapi.com/oauth2/token',{method:'post',payload:{grant_type:'refresh_token',refresh_token:need('DROPBOX_REFRESH_TOKEN'),client_id:need('DROPBOX_APP_KEY'),client_secret:need('DROPBOX_APP_SECRET')}}).getContentText()).access_token);
const ascii=o=>JSON.stringify(o).replace(/[\u007f-\uffff]/g,c=>'\\u'+c.charCodeAt(0).toString(16).padStart(4,'0'));
const api=(p,a)=>JSON.parse(http('https://api.dropboxapi.com/2/'+p,{method:'post',contentType:'application/json',headers:{Authorization:'Bearer '+dtoken()},payload:JSON.stringify(a)}).getContentText());
/* Firestore：用執行者的 Google 授權，不需要服務帳號金鑰 */
const db=()=>`projects/${need('PROJECT_ID')}/databases/(default)/documents`;
const fs=(path,body,method)=>JSON.parse(http('https://firestore.googleapis.com/v1/'+path,{method:method||(body?'post':'get'),contentType:'application/json',headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken(),'X-Goog-User-Project':need('PROJECT_ID')},...(body?{payload:JSON.stringify(body)}:{})}).getContentText()||'{}');
const enc=v=>v==null?{nullValue:null}:typeof v==='boolean'?{booleanValue:v}:typeof v==='number'?(Number.isInteger(v)?{integerValue:String(v)}:{doubleValue:v}):Array.isArray(v)?{arrayValue:{values:v.map(enc)}}:typeof v==='object'?{mapValue:{fields:fields(v)}}:{stringValue:String(v)};
const fields=o=>Object.fromEntries(Object.entries(o).map(([k,v])=>[k,enc(v)]));
const dec=v=>'integerValue'in v?+v.integerValue:'arrayValue'in v?(v.arrayValue.values||[]).map(dec):'mapValue'in v?undec(v.mapValue.fields||{}):'nullValue'in v?null:Object.values(v)[0];
const undec=f=>Object.fromEntries(Object.entries(f||{}).map(([k,v])=>[k,dec(v)])),idOf=n=>n.slice(n.lastIndexOf('/')+1);
const query=q=>fs(db()+':runQuery',{structuredQuery:q}).filter(x=>x.document).map(x=>({...undec(x.document.fields),id:idOf(x.document.name),updateTime:x.document.updateTime}));
const from=c=>[{collectionId:c}],CH=250000;
function io(){const path=need('DROPBOX_PATH'),folder=path.slice(0,path.lastIndexOf('/')),name=path.slice(path.lastIndexOf('/')+1),stem=name.replace(/\.xlsx$/i,'');let blobs={};
 return{now:()=>Date.now(),
 state(){const a=query({from:from('syncstate'),orderBy:[{field:{fieldPath:'n'},direction:'ASCENDING'}]});if(!a.length)return null;const g=a[0].gen;return a.length===a[0].of&&a.every(x=>x.gen===g)?JSON.parse(a.map(x=>x.data).join('')):null},
 meta(){let r=api('files/list_folder',{path:folder}),l=r.entries;while(r.has_more){r=api('files/list_folder/continue',{cursor:r.cursor});l=l.concat(r.entries)}l=l.filter(e=>e['.tag']==='file');
  const f=l.find(e=>e.name.toLowerCase()===name.toLowerCase());if(!f)throw Error('Dropbox 找不到檔案：'+path);return{rev:f.rev,modified:Date.parse(f.server_modified),copies:l.filter(e=>e!==f&&e.name.startsWith(stem)&&/conflicted copy|衝突|冲突/i.test(e.name)&&/\.xlsx$/i.test(e.name)).map(e=>({name:e.name,rev:e.rev}))}},
 file(copy){const r=http('https://content.dropboxapi.com/2/files/download',{method:'post',contentType:'application/octet-stream',headers:{Authorization:'Bearer '+dtoken(),'Dropbox-API-Arg':ascii({path:copy?folder+'/'+copy:path})}}),b=Utilities.unzip(r.getBlob().setContentType('application/zip')),m=new Map();
  for(const x of b){if(!copy)blobs[x.getName()]=x;if(/\.(xml|rels|vml)$/.test(x.getName()))m.set(x.getName(),x.getDataAsString('UTF-8'))}return m},
 upload(f,changed,dropped,rev){for(const d of dropped)delete blobs[d];for(const c of changed)blobs[c]=Utilities.newBlob(f.get(c),'application/xml',c);
  // [Content_Types].xml 要放在最前面
  const names=Object.keys(blobs).sort((a,b)=>(b==='[Content_Types].xml')-(a==='[Content_Types].xml')),z=Utilities.zip(names.map(n=>blobs[n].setName(n)),name);
  try{return JSON.parse(http('https://content.dropboxapi.com/2/files/upload',{method:'post',contentType:'application/octet-stream',headers:{Authorization:'Bearer '+dtoken(),'Dropbox-API-Arg':ascii({path,mode:{'.tag':'update',update:rev},autorename:false,strict_conflict:true,mute:true})},payload:z.getBytes()}).getContentText()).rev}catch(e){if(e.status===409&&/conflict/.test(e.body))throw{code:'conflict'};throw e}},
 // 每天第一次寫入前，先留一份當天的備份
 backup(){const d=Utilities.formatDate(new Date(),'Asia/Taipei','yyyy-MM-dd');if(P().getProperty('BACKUP')===d)return;try{api('files/copy_v2',{from_path:path,to_path:`${folder}/EX 備份/${stem}_${d}.xlsx`})}catch(e){if(!(e.status===409&&/conflict/.test(e.body)))throw e}P().setProperty('BACKUP',d)},
 count:()=>+(fs(db()+':runAggregationQuery',{structuredAggregationQuery:{structuredQuery:{from:from('rows')},aggregations:[{alias:'n',count:{}}]}})[0].result.aggregateFields.n.integerValue),
 changedSince:at=>query({from:from('rows'),where:{fieldFilter:{field:{fieldPath:'updatedAt'},op:'GREATER_THAN',value:{timestampValue:at}}},orderBy:[{field:{fieldPath:'updatedAt'},direction:'ASCENDING'}]}),
 all:()=>query({from:from('rows')}),
 choices:()=>Object.fromEntries(query({from:from('conflicts')}).map(c=>[c.id,c])),
 status:s=>fs(db()+'/sync/status',{fields:fields(s)},'patch'),
 saveState(s,w){const doc=(c,id)=>`${db()}/${c}/${id}`,W=[],J=JSON.stringify(s),of=Math.ceil(J.length/CH),gen=String(Date.now());
  for(const id of w.dels)W.push({delete:doc('rows',id)});
  for(const x of w.sets)W.push({update:{name:doc('rows',x.id),fields:fields({...x.v,created:x.created,updatedBy:'Excel 同步'})},updateTransforms:[{fieldPath:'updatedAt',setToServerValue:'REQUEST_TIME'}],currentDocument:x.exists&&x.t?{updateTime:x.t}:{exists:!!x.exists}});
  for(const id of w.oldConflicts)if(!w.conflicts[id])W.push({delete:doc('conflicts',id)});
  for(const[id,c]of Object.entries(w.conflicts))W.push({update:{name:doc('conflicts',id),fields:fields(c)}});
  for(let i=0;i<of;i++)W.push({update:{name:doc('syncstate',String(i)),fields:fields({n:i,of,gen,data:J.slice(i*CH,(i+1)*CH)})}});
  const old=query({from:from('syncstate'),select:{fields:[{fieldPath:'n'}]}});for(const o of old)if(o.n>=of)W.push({delete:doc('syncstate',o.id)});
  W.push({update:{name:doc('sync','status'),fields:fields(w.status)}});
  if(W.length>500)throw Error('一次變更太多，請聯絡管理員');fs(db()+':commit',{writes:W})}}}
globalThis.syncNow_=()=>{const l=LockService.getScriptLock();if(!l.tryLock(1000))return;try{const r=sync(io(),{sheet:P().getProperty('SHEET')||''});console.log(r);P().deleteProperty('FAILS')}
 catch(e){const n=+(P().getProperty('FAILS')||0)+1;P().setProperty('FAILS',String(n));console.error(e.message||e);if(n===3)try{io().status({ok:false,message:'同步連續失敗 3 次，資料仍保留在網頁。',at:Date.now()})}catch{}}finally{l.releaseLock()}};
globalThis.install_=()=>{for(const t of ScriptApp.getProjectTriggers())if(t.getHandlerFunction()==='syncNow')ScriptApp.deleteTrigger(t);ScriptApp.newTrigger('syncNow').timeBased().everyMinutes(5).create()};
