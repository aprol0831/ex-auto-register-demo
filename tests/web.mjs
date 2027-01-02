import http from 'http';import fs from 'fs';
import {chromium} from 'playwright';
// 用測試設定取代正式設定，並讓測試讀得到頁面內部狀態；正式檔案不變
http.createServer((q,r)=>{const u=q.url.split('?')[0],p='public'+(u==='/'?'/index.html':u);if(!fs.existsSync(p)){r.writeHead(404);return r.end()}r.setHeader('content-type',p.endsWith('.js')?'text/javascript':'text/html;charset=utf-8');
 if(u==='/config.js')return r.end('window.EX_CONFIG={apiKey:"demo",authDomain:"localhost",projectId:"demo-ex",emulator:true};');
 if(u==='/'){const s=fs.readFileSync(p,'utf8'),i=s.lastIndexOf('if(window.EX_CONFIG&&');return r.end(s.slice(0,i)+"Object.defineProperty(window,'S',{get:()=>S});Object.assign(window,{record,edit});\n"+s.slice(i))}
 r.end(fs.readFileSync(p))}).listen(8130);
const adm=(m,p,b)=>fetch('http://127.0.0.1:8080/v1/projects/demo-ex/databases/(default)/documents/'+p,{method:m,headers:{authorization:'Bearer owner','content-type':'application/json'},body:b&&JSON.stringify(b)});
await adm('PATCH','members/boss@x.test',{fields:{role:{stringValue:'admin'}}});
const b=await chromium.launch(),errs=[];
const open=async()=>{const c=await b.newContext({viewport:{width:1300,height:800}}),p=await c.newPage();p.setDefaultTimeout(8000);p.on('console',m=>m.type()==='error'&&console.log('CON',m.text()));p.on('pageerror',e=>(errs.push(e.message),console.log('ok PAGEERR',e.stack)));await p.goto('http://localhost:8130/');await p.waitForFunction(()=>window.exTestLogin&&!document.getElementById('gate').hidden&&!document.getElementById('gin').hidden);return p};
const A=await open(),C=await open();let bad=0;const ok=(n,v)=>{if(!v)bad++;console.log(v?'ok ':'BAD',n)};
const vis=(p,s)=>p.locator(s).isVisible(),n=p=>p.evaluate(()=>S.rows.length),until=(p,f,a)=>p.waitForFunction(f,a,{timeout:9000}).then(()=>true,()=>false);
ok('未登入只看到登入畫面',!(await vis(A,'#app'))&&await vis(A,'#gin'));

await A.evaluate(()=>exTestLogin('boss@x.test'));ok('管理員進入',await until(A,()=>!document.getElementById('app').hidden&&!document.getElementById('omem').hidden));
await C.evaluate(()=>exTestLogin('amy@x.test'));ok('未開通被擋',await until(C,()=>/還沒有開通/.test(document.getElementById('gmsg').textContent))&&!(await vis(C,'#app')));
await A.click('#omem');await A.fill('#memail','Amy@x.test');await A.click('#mform .go');ok('加入後同事自動進入',await until(C,()=>!document.getElementById('app').hidden));ok('成員看不到名單鈕',!(await vis(C,'#omem')));
await until(A,()=>document.querySelectorAll('#mlist li').length===2);await A.click('#mem [data-x]');
await Promise.all([A,C].map(p=>p.evaluate(()=>record('順豐','SF1234567890123'))));
ok('兩人同時登記同一單號只有一列',await until(A,()=>S.rows.length===1)&&await until(C,()=>S.rows.length===1)&&(await new Promise(r=>setTimeout(r,800)),await n(A)===1&&await n(C)===1));
await A.evaluate(()=>document.querySelectorAll('dialog[open]').forEach(d=>d.close()));await C.evaluate(()=>document.querySelectorAll('dialog[open]').forEach(d=>d.close()));
const id=await A.evaluate(()=>S.rows[0].id);await A.evaluate(i=>edit(i),id);await C.evaluate(i=>edit(i),id);
await A.fill('#e-client','測試客戶');await A.click('#form button.go');await until(A,()=>!document.getElementById('ed').open);
await C.fill('#e-item','道具');await C.click('#form button.go');
ok('兩人改不同欄位都保留',await until(A,()=>S.rows[0].client==='測試客戶'&&S.rows[0].item==='道具'));
await A.evaluate(()=>edit(null));await A.fill('#e-no','SF1234567890123');await A.evaluate(()=>{const c=document.querySelector('#e-carrier');if(c)c.value='順豐'});await A.click('#form button.go');ok('重複單號被拒',await until(A,()=>/已經在表格/.test(document.getElementById('err').textContent)));
await A.fill('#e-no','7000000001');await A.evaluate(()=>{const c=document.querySelector('#e-carrier');if(c)c.value='全球快遞'});await A.click('#form button.go');ok('新增同步到同事',await until(C,()=>S.rows.length===2));
await until(A,()=>S.rows.length===2);await A.evaluate(()=>edit(S.rows[1].id));await A.click('#del');ok('刪除同步',await until(C,()=>S.rows.length===1));await A.click('#undo');ok('復原同步',await until(C,()=>S.rows.length===2));
await C.context().setOffline(true);await C.evaluate(()=>record('順豐','SF9999999999999'));ok('斷線時保留在佇列',await C.evaluate(()=>S.queue.length===1));
await C.context().setOffline(false);ok('恢復後補寫',await until(A,()=>S.rows.length===3)&&await until(C,()=>S.queue.length===0));
await C.evaluate(()=>document.querySelectorAll('dialog[open]').forEach(d=>d.close()));
const k0=await n(A);await Promise.all([A,C].map(async p=>{await p.click('#opdf');await p.setInputFiles('#pfile','tests/fixtures/fake.pdf');await p.waitForSelector('#plist li');await p.click('#pgo');await p.waitForFunction(()=>!document.getElementById('pdf').open)}));
ok('兩人同時匯入同一份 PDF 只新增三列',await until(A,k=>S.rows.length===k,k0+3)&&(await new Promise(r=>setTimeout(r,800)),await n(A)===k0+3&&await n(C)===k0+3));
const k1=await n(A);await Promise.all([A,C].map(async p=>{await p.click('#opdf');await p.setInputFiles('#pfile','tests/fixtures/fake.xlsx');await p.waitForSelector('#plist li');}));await A.click('#pgo');await A.waitForFunction(()=>!document.getElementById('pdf').open);await until(C,k=>S.rows.length===k,k1+5);await C.click('#pgo');await C.waitForFunction(()=>!document.getElementById('pdf').open);
ok('共用模式匯入 Excel 不重複',await n(A)===k1+5&&await n(C)===k1+5);
await adm('PATCH','conflicts/c1',{fields:{row:{stringValue:'x'},field:{stringValue:'item'},label:{stringValue:'物件'},kind:{stringValue:'cell'},no:{stringValue:'7000000001'},person:{stringValue:'測試收件人'},web:{stringValue:'禮盒 <b>'},excel:{stringValue:'香水'}}});await adm('PATCH','sync/status',{fields:{ok:{booleanValue:true},at:{integerValue:String(Date.now())},message:{stringValue:''}}});
ok('兩人都看到衝突與同步狀態',await until(A,()=>/網頁：禮盒 <b>/.test(document.getElementById('cf').textContent))&&await until(C,()=>/同步正常/.test(document.getElementById('sy').textContent)&&!document.getElementById('cf').hidden));
await C.click('#cf [data-p=excel]');ok('一人選好後大家都不再看到',await until(A,()=>document.getElementById('cf').hidden));

await A.click('#omem');const x=A.locator('#mlist button');await x.click();await x.click();ok('移除後立刻看不到資料',await until(C,()=>document.getElementById('app').hidden&&!S.rows.length&&!document.getElementById('rows').innerHTML));
await A.click('#mem [data-x]');await A.click('#out');ok('登出清空畫面',await until(A,()=>!document.getElementById('gin').hidden&&!S.rows.length&&!document.getElementById('rows').innerHTML));
await C.setViewportSize({width:375,height:700});ok('手機寬度不溢出',await C.evaluate(()=>document.documentElement.scrollWidth<=375));
console.log('errs',errs);process.exit(bad||errs.length?1:0)
