// 共用資料：登入、即時同步與成員名單。權限由 firestore.rules 在伺服器端檢查。
import * as F from './firebase.js';
const FIELDS=['gb','date','maker','owner','no','type','person','kol','addr','caseNo','client','item','price','actual','carrier','status','memo','idx'];
export const MAX_ROWS=500;
export function connect(cfg,on){
 const app=F.initializeApp(cfg),auth=F.getAuth(app),db=F.getFirestore(app);
 if(cfg.emulator&&location.hostname==='localhost'){
  F.connectAuthEmulator(auth,'http://127.0.0.1:9099',{disableWarnings:true});F.connectFirestoreEmulator(db,'127.0.0.1',8080);
  window.exTestLogin=(email,ok=true)=>F.signInWithCredential(auth,F.GoogleAuthProvider.credential(JSON.stringify({sub:email,email,email_verified:ok})))}
 const rows=F.collection(db,'rows'),members=F.collection(db,'members');
 let me='',offs=[];
 const off=()=>{offs.forEach(f=>f());offs=[]};
 const rowRef=(carrier,no)=>no?F.doc(rows,encodeURIComponent(carrier+'|'+no)):F.doc(rows);
 const pack=(r,created)=>({...Object.fromEntries(FIELDS.map(k=>[k,String(r[k]??'')])),created:created??Date.now(),updatedAt:F.serverTimestamp(),updatedBy:me});
 const watch=fail=>{
  offs.push(F.onSnapshot(F.query(rows,F.orderBy('created','desc'),F.limit(MAX_ROWS)),q=>on.rows(q.docs.map(d=>({...d.data(),id:d.id})).reverse()),fail));
  offs.push(F.onSnapshot(F.collection(db,'conflicts'),q=>on.conflicts(q.docs.map(d=>({...d.data(),id:d.id}))),()=>{}),F.onSnapshot(F.doc(db,'sync','status'),s=>on.sync(s.exists()?s.data():null),()=>{}));};
 F.onAuthStateChanged(auth,u=>{off();me=(u?.email||'').toLowerCase();if(!u)return on.out();
  // 共用密碼：全公司用同一個帳號，不需要成員名單
  if(cfg.account){if(me!==cfg.account){F.signOut(auth);return}on.in(me,u.uid,false);watch(e=>e?.code==='permission-denied'?on.ended():on.error(e));return}
  let role;
  on.wait(me);
  offs.push(F.onSnapshot(F.doc(members,me),s=>{const next=s.exists()?s.data().role:null;if(next===role)return;role=next;
   offs.splice(1).forEach(f=>f());
   if(!role)return on.denied(me);
   on.in(me,u.uid,role==='admin');
   watch(on.error);
   if(role==='admin')offs.push(F.onSnapshot(members,q=>on.members(q.docs.map(d=>({email:d.id,role:d.data().role}))),on.error));
  },e=>e.code==='permission-denied'?on.denied(me):on.error(e)))});
 return{
  login(){const p=new F.GoogleAuthProvider();p.setCustomParameters({prompt:'select_account'});return F.signInWithPopup(auth,p)},
  enter:pw=>F.signInWithEmailAndPassword(auth,cfg.account,pw),
  logout:()=>F.signOut(auth),
  // 同一單號固定是同一份文件，兩個人同時登記也只會有一列
  upsert:(e,merge)=>F.runTransaction(db,async t=>{const ref=rowRef(e.carrier,e.no),s=await t.get(ref),old=s.exists()?s.data():null,[r,out]=merge(old&&{...old,id:ref.id},e);
   if(!old||FIELDS.some(k=>String(old[k]??'')!==String(r[k]??'')))t.set(ref,pack(r,old?.created));return{out,id:ref.id}}),
  // 只覆寫這次改過的欄位，保留別人剛改的其他欄位
  save:(id,base,v)=>F.runTransaction(db,async t=>{const cur=id?F.doc(rows,id):null,had=cur?await t.get(cur):null;if(cur&&!had.exists())throw{code:'gone'};
   const now=had?.data()||{},next={...now};for(const k of FIELDS)if(!cur||String(v[k]??'')!==String(base[k]??''))next[k]=v[k];
   const same=cur&&next.carrier===now.carrier&&next.no===now.no,ref=same?cur:rowRef(next.carrier,next.no);
   if(!same&&ref.id!==cur?.id&&(await t.get(ref)).exists())throw{code:'duplicate'};
   if(cur&&ref.id!==cur.id)t.delete(cur);t.set(ref,pack(next,now.created));return ref.id}),
  choose:(id,choice)=>F.setDoc(F.doc(db,'conflicts',id),{choice,by:me},{merge:true}),
  remove:id=>F.deleteDoc(F.doc(rows,id)),
  restore:r=>F.setDoc(F.doc(rows,r.id),pack(r,r.created)),
  addMember:(email,role)=>F.setDoc(F.doc(members,email.trim().toLowerCase()),{role}),
  removeMember:email=>F.deleteDoc(F.doc(members,email))}}
