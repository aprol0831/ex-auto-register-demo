// 用官方 Firestore 模擬器和假的 Dropbox，執行打包後的 Apps Script 程式
import fs from 'fs';import vm from 'vm';import{execFileSync,spawnSync}from'child_process';
let bad=0;const ok=(n,v,x)=>{if(!v)bad++;console.log(v?'ok ':'BAD',n,v?'':JSON.stringify(x)?.slice(0,900))};
const D='tests/.tmp/dbx';fs.rmSync(D,{recursive:true,force:true});fs.mkdirSync(D,{recursive:true});fs.copyFileSync('tests/fixtures/ex.xlsx',D+'/EX 測試.xlsx');
let rev=1,mod=Date.now()-6e5,clock=Date.now(),calls=[],race=null;const BASE='http://127.0.0.1:8080/v1/',DOC='projects/demo-sync/databases/(default)/documents';
const curl=(m,u,b)=>{const r=spawnSync('curl',['-sS','--noproxy','127.0.0.1','-X',m,'-H','Authorization: Bearer owner','-H','Content-Type: application/json','-w','\n%{http_code}',...(b?['--data-binary','@-']:[]),u],{input:b,maxBuffer:1e9,encoding:'utf8'}),i=r.stdout.lastIndexOf('\n');return[+r.stdout.slice(i+1),r.stdout.slice(0,i)]};
const res=(c,t,b)=>({getResponseCode:()=>c,getContentText:()=>t,getBlob:()=>blob(b)}),blob=(b,n='')=>({b,n,setContentType(){return this},getName(){return this.n},setName(x){this.n=x;return this},getDataAsString(){return b.toString('utf8')},getBytes:()=>b});
const props=new Map(Object.entries({PROJECT_ID:'demo-sync',DROPBOX_REFRESH_TOKEN:'t',DROPBOX_APP_KEY:'k',DROPBOX_APP_SECRET:'s',DROPBOX_PATH:'/公司/EX 測試.xlsx'}));
const G={console:{log:m=>calls.push(m),error:m=>calls.push('ERR '+m)},PropertiesService:{getScriptProperties:()=>({getProperty:k=>props.get(k)??null,setProperty:(k,v)=>props.set(k,v),deleteProperty:k=>props.delete(k)})},LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},ScriptApp:{getOAuthToken:()=>'x'},
 Utilities:{unzip:b=>{fs.writeFileSync('tests/.tmp/in.zip',b.b);const o=execFileSync('python3',['-c','import zipfile,sys,json,base64;z=zipfile.ZipFile("tests/.tmp/in.zip");print(json.dumps([[n,base64.b64encode(z.read(n)).decode()] for n in z.namelist()]))'],{encoding:'utf8',maxBuffer:1e9});return JSON.parse(o).map(([n,d])=>blob(Buffer.from(d,'base64'),n))},newBlob:(t,_,n)=>blob(Buffer.from(t),n),zip:a=>{fs.writeFileSync('tests/.tmp/z.json',JSON.stringify(a.map(x=>[x.n,x.b.toString('base64')])));execFileSync('python3',['-c','import zipfile,json,base64;z=zipfile.ZipFile("tests/.tmp/o.zip","w",zipfile.ZIP_DEFLATED);[z.writestr(n,base64.b64decode(d)) for n,d in json.load(open("tests/.tmp/z.json"))];z.close()']);return blob(fs.readFileSync('tests/.tmp/o.zip'))},formatDate:()=>'2026-12-30'},
 UrlFetchApp:{fetch:(u,o)=>{if(u.startsWith('https://firestore.googleapis.com/v1/')){const[c,t]=curl((o.method||'get').toUpperCase(),BASE+encodeURI(u.slice(36)),o.payload);return res(c,t)}
  if(u.includes('oauth2/token'))return res(200,'{"access_token":"a"}');const A=JSON.parse(o.headers['Dropbox-API-Arg']||o.payload);const f=D+'/'+(A.path||'').split('/').pop();
  if(u.endsWith('list_folder'))return res(200,JSON.stringify({entries:[{'.tag':'file',name:'EX 測試.xlsx',rev:'r'+rev,server_modified:new Date(mod).toISOString()}],has_more:false}));
  if(u.endsWith('download'))return res(200,'',fs.readFileSync(f));if(u.endsWith('copy_v2')){calls.push('備份 '+A.to_path);return res(200,'{}')}
  if(u.endsWith('upload')){race?.();if(A.mode.update!=='r'+rev)return res(409,'{"error_summary":"path/conflict/file/"}');fs.writeFileSync(f,o.payload);rev++;return res(200,JSON.stringify({rev:'r'+rev}))}throw Error(u)}}};
G.globalThis=G;const RD=Date;class FD extends RD{constructor(...a){a.length?super(...a):super(clock)}static now(){return clock}}G.Date=FD;
vm.createContext(G);vm.runInContext(fs.readFileSync('sync/dist/Code.gs','utf8'),G);
const run=()=>{clock+=3e5;vm.runInContext('syncNow()',G);return calls.at(-1)},get=c=>(JSON.parse(curl('GET',BASE+DOC+'/'+c+'?pageSize=300')[1]).documents||[]);
const enc=s=>({stringValue:s}),patch=(path,f)=>curl('PATCH',BASE+encodeURI(DOC+'/'+path)+'?'+Object.keys(f).map(k=>'updateMask.fieldPaths='+k).join('&'),JSON.stringify({fields:f}));
let r=run();ok('第一次帶入 8 列',get('rows').length===8,r);r=run();r=run();ok('沒有變更',r==='沒有變更',r);
const row=()=>get('rows').find(x=>x.fields.no.stringValue==='7000000301');const p=row().name.split('/documents/')[1].replace(/%/g,'%25');
const now=()=>({timestampValue:new Date().toISOString()});curl('PATCH',BASE+DOC+'/'+p+'?updateMask.fieldPaths=client&updateMask.fieldPaths=updatedAt',JSON.stringify({fields:{client:enc('網頁改的'),updatedAt:now()}}));
r=run();const read=()=>JSON.parse(execFileSync('python3',['-c','import openpyxl,json;w=openpyxl.load_workbook("tests/.tmp/dbx/EX 測試.xlsx")["EX 12月"];print(json.dumps([[str(c.value) for c in r] for r in w.iter_rows(min_row=3)]))'],{encoding:'utf8'}));
ok('網頁修改寫進 Excel，先做備份',read()[0][11]==='網頁改的'&&calls.some(x=>x==='備份 /公司/EX 備份/EX 測試_2026-12-30.xlsx'),[r,calls]);
r=run();race=()=>{race=null;rev++};curl('PATCH',BASE+DOC+'/'+p+'?updateMask.fieldPaths=client&updateMask.fieldPaths=updatedAt',JSON.stringify({fields:{client:enc('第二次'),updatedAt:now()}}));r=run();ok('Dropbox 版本不符時不覆蓋',/下次再同步/.test(r)&&read()[0][11]==='網頁改的',r);r=run();ok('下一次補上',read()[0][11]==='第二次',r);
execFileSync('python3',['-c','import openpyxl;p="tests/.tmp/dbx/EX 測試.xlsx";b=openpyxl.load_workbook(p);w=b["EX 12月"];w["M3"]="Excel 改的";b.save(p)']);rev++;curl('PATCH',BASE+DOC+'/'+p+'?updateMask.fieldPaths=item&updateMask.fieldPaths=updatedAt',JSON.stringify({fields:{item:enc('網頁也改'),updatedAt:now()}}));
r=run();const c=get('conflicts');ok('衝突寫進資料庫',c.length===1&&c[0].fields.web.stringValue==='網頁也改'&&c[0].fields.excel.stringValue==='Excel 改的'&&c[0].fields.label.stringValue==='物件',[r,c]);
patch(c[0].name.split('/documents/')[1],{choice:enc('excel')});r=run();ok('選 Excel 後網頁更新',row().fields.item.stringValue==='Excel 改的'&&!get('conflicts').length,r);
const s=JSON.parse(curl('GET',BASE+DOC+'/sync/status')[1]);ok('同步狀態',s.fields?.ok.booleanValue===true,s);r=run();r=run();ok('最後穩定',r==='沒有變更',r);
console.log(calls.filter(x=>/^ERR/.test(x)),'失敗',bad);process.exit(bad?1:0);
