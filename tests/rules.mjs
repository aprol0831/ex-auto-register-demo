import {initializeTestEnvironment,assertFails,assertSucceeds} from '@firebase/rules-unit-testing';
import {doc,getDoc,getDocs,collection,setDoc,deleteDoc,serverTimestamp} from 'firebase/firestore';import fs from 'fs';
const env=await initializeTestEnvironment({projectId:'demo-rules',firestore:{host:'127.0.0.1',port:8080,rules:fs.readFileSync('firestore.rules','utf8')}});
const E='ex@ex-courier.firebaseapp.com',u=(e,p)=>env.authenticatedContext('u'+e+p,{email:e,email_verified:true,firebase:{sign_in_provider:p}}).firestore();
const W={共用帳號:[u(E,'password'),1],未登入:[env.unauthenticatedContext().firestore(),0],其他密碼帳號:[u('eve@x.test','password'),0],Google帳號:[u('eve@x.test','google.com'),0],同Email但非密碼:[u(E,'google.com'),0],匿名:[env.authenticatedContext('anon',{firebase:{sign_in_provider:'anonymous'}}).firestore(),0]};
await env.withSecurityRulesDisabled(async c=>{const d=c.firestore();await setDoc(doc(d,'members/m'),{role:'admin'});await setDoc(doc(d,'rows/a'),{no:'1'});await setDoc(doc(d,'conflicts/c'),{web:'a',excel:'b'});await setDoc(doc(d,'sync/status'),{ok:true});await setDoc(doc(d,'sync/state'),{x:1})});
const row=(x={})=>({no:'9',carrier:'順豐',status:'已登記',created:1,updatedAt:serverTimestamp(),updatedBy:E,...x});let n=0,bad=0;
const t=async(k,ok,f)=>{n++;try{await(ok?assertSucceeds:assertFails)(f())}catch(e){bad++;console.log('FAIL',k,e.message)}};
for(const[k,[d,ok]]of Object.entries(W)){await t(k+'讀',ok,()=>getDoc(doc(d,'rows/a')));await t(k+'列',ok,()=>getDocs(collection(d,'rows')));await t(k+'寫',ok,()=>setDoc(doc(d,'rows/z'),row()));await t(k+'刪',ok,()=>deleteDoc(doc(d,'rows/z')));await t(k+'衝突',ok,()=>getDoc(doc(d,'conflicts/c')));await t(k+'選',ok,()=>setDoc(doc(d,'conflicts/c'),{choice:'web',by:E},{merge:true}));await t(k+'狀態',ok,()=>getDoc(doc(d,'sync/status')));
 for(const p of['members/m','sync/state','other/x'])await t(k+p,0,()=>getDoc(doc(d,p)));await t(k+'寫名單',0,()=>setDoc(doc(d,'members/n'),{role:'admin'}));await t(k+'寫狀態',0,()=>setDoc(doc(d,'sync/status'),{ok:false}))}
const d=W.共用帳號[0];for(const x of[{x:1},{status:'x'},{carrier:'x'},{updatedBy:'a'}])await t('壞資料',0,()=>setDoc(doc(d,'rows/q'),row(x)));await t('改衝突內容',0,()=>setDoc(doc(d,'conflicts/c'),{web:'z'},{merge:true}));
console.log('rules',n-bad+'/'+n);await env.cleanup();process.exit(bad?1:0)
