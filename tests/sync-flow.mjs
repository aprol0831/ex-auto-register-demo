// 用虛構檔案與記憶體裡的假 Dropbox、假資料庫測整個流程
import fs from 'fs';fs.mkdirSync('tests/.tmp',{recursive:true});
const{open,zip}=await import('../public/ex-xlsx.js'),{sync,docId}=await import('../sync/engine.js');
const enc=new TextEncoder(),dec=new TextDecoder(),clone=structuredClone;let bad=0;const ok=(n,v,x)=>{if(!v)bad++;console.log(v?'ok ':'BAD',n,v?'':JSON.stringify(x)?.slice(0,900))};
const text=b=>new Map([...b.files].filter(([k])=>/\.(xml|rels|vml)$/.test(k)).map(([k,v])=>[k,dec.decode(v)]));
async function world(){const raw=await open(new Uint8Array(fs.readFileSync('tests/fixtures/ex.xlsx')));
 const W={t:1e12,files:text(raw),rev:1,mod:0,copies:[],copy:{},db:{},conf:{},st:null,status:null,reads:0,clock:1,hook:null};
 const stamp=()=>String(W.clock++).padStart(6,'0');
 W.web=(id,v)=>{W.db[id]={...(W.db[id]||{created:W.t+W.clock}),...v,updatedAt:stamp(),updateTime:'u'+W.clock}};
 W.excel=fn=>{let x=W.files.get('xl/worksheets/sheet1.xml');W.files=new Map(W.files).set('xl/worksheets/sheet1.xml',fn(x));W.rev++;W.mod=W.t};
 W.io={now:()=>W.t,state:()=>W.st&&clone(W.st),meta:()=>({rev:'r'+W.rev,modified:W.mod,copies:W.copies}),file:n=>new Map(n?W.copy[n]:W.files),count:()=>Object.keys(W.db).length,choices:()=>clone(W.conf),
  all:()=>{const a=Object.entries(W.db).map(([id,v])=>({id,...v}));W.reads+=a.length;return a},changedSince:at=>{const a=Object.entries(W.db).filter(([,v])=>v.updatedAt>at).map(([id,v])=>({id,...v}));W.reads+=a.length;return a},
  upload:(f,c,d,rev)=>{W.hook?.();if(rev!=='r'+W.rev)throw{code:'conflict'};W.files=f;W.rev++;W.mod=W.t;return'r'+W.rev},status:s=>W.status=s,
  saveState:(s,w)=>{if(W.fail)throw Error('網路中斷');for(const x of w.sets)if(x.exists&&x.t&&W.db[x.id]?.updateTime!==x.t)throw Error('網頁剛被改過');for(const id of w.dels)delete W.db[id];for(const x of w.sets)W.db[x.id]={...x.v,created:x.created,updatedAt:stamp(),updateTime:'u'+W.clock};W.conf=clone(w.conflicts);W.st=clone(s);W.status=w.status}};
 W.run=()=>{W.t+=300000;return sync(W.io)};W.rows=async()=>(await open(await zip(new Map([...W.files].map(([k,v])=>[k,enc.encode(v)]))))).sheets[0].rows.map(r=>r.v);return W}
const cell=(x,ref,v)=>x.replace(new RegExp(`<c r="${ref}"([^>]*?)(?:/>|>[\\s\\S]*?</c>)`),(m,a)=>`<c r="${ref}"${a.replace(/ t="\w+"/,'')} t="inlineStr"><is><t>${v}</t></is></c>`);
let W=await world();ok('第一次把 Excel 帶進網頁',/網頁更新 8/.test(W.run())&&Object.keys(W.db).length===8&&W.rev===1,W.db);
let s=W.run();for(let i=0;i<3&&s!=='沒有變更';i++)s=W.run();ok('之後沒有變更就不動作',s==='沒有變更'&&W.rev===1,s);const r0=W.reads;W.run();W.run();ok('沒有變更時不讀整張表',W.reads===r0);
const one=docId('全球快遞','7000000301');
W.web(one,{client:'網頁客戶'});W.excel(x=>cell(x,'M3','Excel 物件'));s=W.run();ok('兩邊改不同欄位',W.db[one].item==='Excel 物件'&&(await W.rows())[0].client==='網頁客戶',[s,W.db[one]]);W.run();
W.web(one,{item:'網頁版'});W.excel(x=>cell(x,'M3','Excel 版'));W.run();ok('同一格衝突兩邊都不動',Object.keys(W.conf).length===1&&W.db[one].item==='網頁版'&&(await W.rows())[0].item==='Excel 版',W.conf);
W.run();ok('衝突會一直保留到有人選',Object.keys(W.conf).length===1);Object.values(W.conf)[0].choice='web';W.run();ok('選網頁後寫進 Excel',(await W.rows())[0].item==='網頁版'&&!Object.keys(W.conf).length,W.conf);W.run();
W.web(docId('順豐','SF0000000000777'),{no:'SF0000000000777',carrier:'順豐',status:'已登記',date:'2026-12-30',person:'新人',type:'送件',actual:'130'});W.run();let R=await W.rows();ok('網頁新增寫進 Excel',R.length===9&&R[8].no==='SF0000000000777'&&R[8].idx==='9',R[8]);
W.run();W.run();ok('不會重複新增',(await W.rows()).length===9&&Object.keys(W.db).length===9);
{const o=W.db[one];delete W.db[one];W.db[docId('全球快遞','7000000999')]={...o,no:'7000000999',updatedAt:String(W.clock++).padStart(6,'0'),updateTime:'z'}}W.run();R=await W.rows();ok('網頁改單號仍是同一列',R.length===9&&R[0].no==='7000000999'&&R[0].idx==='1',R[0]);W.run();
W.excel(x=>cell(x,'F4','7000000888'));W.run();ok('Excel 改單號仍是同一列',Object.keys(W.db).length===9&&!!W.db[docId('全球快遞','7000000888')]&&!W.db[docId('全球快遞','7000000302')],Object.keys(W.db));W.run();W.run();
W.web(docId('全球快遞','7000000303'),{memo:'x',client:'斷線測試'});W.fail=1;try{W.run()}catch{}W.fail=0;W.run();ok('寫到一半斷線後可接續',(await W.rows())[2].client==='斷線測試'&&!Object.keys(W.conf).length&&(await W.rows()).length===9,W.conf);
W.web(docId('全球快遞','7000000303'),{client:'同時存檔'});W.hook=()=>{W.hook=null;W.excel(x=>cell(x,'D5','同事'))};s=W.run();const mid=(await W.rows())[2];W.run();R=(await W.rows())[2];ok('同時有人存檔不覆蓋',/下次再同步/.test(s)&&mid.maker==='同事'&&R.maker==='同事'&&R.client==='同時存檔',[s,mid,R]);W.run();
W.excel(x=>cell(x,'D5','剛存'));W.mod=W.t+299999;ok('剛存檔先等一下',W.run()==='等待存檔完成');W.run();W.run();
W.copy['EX (衝突複本).xlsx']=new Map(W.files).set('xl/worksheets/sheet1.xml',cell(W.files.get('xl/worksheets/sheet1.xml'),'M6','副本內容'));W.copies=[{name:'EX (衝突複本).xlsx',rev:'c1'}];W.run();const c4=Object.values(W.conf)[0];ok('衝突副本列出差異',c4?.excel==='副本內容'&&c4.kind==='copy',W.conf);
W.run();ok('副本差異不會自己消失',Object.keys(W.conf).length===1);Object.values(W.conf)[0].choice='excel';W.run();W.run();ok('選副本內容後兩邊都更新',(await W.rows())[3].item==='副本內容'&&!Object.keys(W.conf).length,W.conf);W.run();
const id8=docId('全球快遞','7000000308');delete W.db[id8];W.run();ok('網頁刪列',(await W.rows()).length===8);W.run();
W.excel(x=>x.replace(/<row r="9"[\s\S]*?<\/row>/,''));W.run();ok('Excel 刪列先問',Object.values(W.conf)[0]?.kind==='gone-excel'&&Object.keys(W.db).length===8,W.conf);Object.values(W.conf)[0].choice='excel';W.run();ok('選刪除後網頁才刪',Object.keys(W.db).length===7);
W.run();W.run();fs.writeFileSync('tests/.tmp/out2.xlsx',await zip(new Map([...(await open(new Uint8Array(fs.readFileSync('tests/fixtures/ex.xlsx')))).files].filter(([k])=>W.files.has(k)||!/\.(xml|rels|vml)$/.test(k)).map(([k,v])=>[k,W.files.has(k)?enc.encode(W.files.get(k)):v]))));
console.log('最後',W.run(),'失敗',bad);process.exit(bad?1:0);