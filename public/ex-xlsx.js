// 讀寫 EX 格式的 Excel。瀏覽器使用，不需要其他套件。
import{COLS,X,cl,serial,parse}from'./ex-core.js';
export{COLS};
const enc=new TextEncoder(),dec=new TextDecoder();
const pipe=async(b,s)=>new Uint8Array(await new Response(new Blob([b]).stream().pipeThrough(s)).arrayBuffer());
const T=Array.from({length:256},(_,n)=>{for(let k=0;k<8;k++)n=n&1?0xEDB88320^(n>>>1):n>>>1;return n>>>0});
const crc=b=>{let c=~0;for(const x of b)c=T[(c^x)&255]^(c>>>8);return~c>>>0};
export async function unzip(bytes){
 const d=new DataView(bytes.buffer,bytes.byteOffset,bytes.byteLength);let e=bytes.length-22;while(e>=0&&d.getUint32(e,true)!==0x06054b50)e--;
 if(e<0)throw Error('不是 Excel 檔');
 const m=new Map();let p=d.getUint32(e+16,true),total=0;
 for(let n=d.getUint16(e+10,true);n--;){
  const how=d.getUint16(p+10,true),size=d.getUint32(p+20,true),full=d.getUint32(p+24,true),nl=d.getUint16(p+28,true),at=d.getUint32(p+42,true),name=dec.decode(bytes.subarray(p+46,p+46+nl));
  if((total+=full)>2e8)throw Error('檔案太大');
  const s=at+30+d.getUint16(at+26,true)+d.getUint16(at+28,true),raw=bytes.subarray(s,s+size);
  m.set(name,how===0?raw.slice():await pipe(raw,new DecompressionStream('deflate-raw')));
  p+=46+nl+d.getUint16(p+30,true)+d.getUint16(p+32,true)}
 return m}
export async function zip(files){
 const parts=[],cen=[];let at=0;
 for(const[name,data]of files){const n=enc.encode(name),z=await pipe(data,new CompressionStream('deflate-raw')),h=new DataView(new ArrayBuffer(30)),c=new DataView(new ArrayBuffer(46)),k=crc(data);
  h.setUint32(0,0x04034b50,true);c.setUint32(0,0x02014b50,true);c.setUint16(4,20,true);
  for(const[v,o]of[[h,4],[c,6]]){v.setUint16(o,20,true);v.setUint16(o+2,0x800,true);v.setUint16(o+4,8,true);v.setUint32(o+6,0x00210000,true);v.setUint32(o+10,k,true);v.setUint32(o+14,z.length,true);v.setUint32(o+18,data.length,true);v.setUint16(o+22,n.length,true)}
  c.setUint32(42,at,true);parts.push(new Uint8Array(h.buffer),n,z);cen.push(new Uint8Array(c.buffer),n);at+=30+n.length+z.length}
 const cs=cen.reduce((a,b)=>a+b.length,0),e=new DataView(new ArrayBuffer(22));e.setUint32(0,0x06054b50,true);e.setUint16(8,files.size,true);e.setUint16(10,files.size,true);e.setUint32(12,cs,true);e.setUint32(16,at,true);
 const out=new Uint8Array(at+cs+22);let p=0;for(const x of[...parts,...cen,new Uint8Array(e.buffer)]){out.set(x,p);p+=x.length}return out}
export async function open(bytes){const files=await unzip(bytes);return{files,...parse(n=>files.has(n)?dec.decode(files.get(n)):'')}}
// 產生同格式的新檔案
export async function create(rows){
 const W=[6,14,10,9,11,15,9,26,20,46,9,11,50,16,10],n=rows.length,S=(s,t)=>({v:t,s});
 const cell=(c,r,x)=>{const ref=cl(c)+r;if(x.f)return`<c r="${ref}" s="${x.s}"><f>${x.f}</f><v>${x.v}</v></c>`;if(x.v===''||x.v==null)return`<c r="${ref}" s="${x.s}"/>`;return typeof x.v==='number'?`<c r="${ref}" s="${x.s}"><v>${x.v}</v></c>`:`<c r="${ref}" s="${x.s}" t="inlineStr"><is><t xml:space="preserve">${X(x.v)}</t></is></c>`};
 const line=(r,a)=>`<row r="${r}">${a.map((x,i)=>x?cell(i+1,r,x):'').join('')}</row>`,num=x=>x!==''&&x!=null&&/^\d[\d,]*(\.\d+)?$/.test(x)?+String(x).replace(/,/g,''):x;
 const hs=i=>i===13?2:i===14?3:1,sum=rows.reduce((a,r)=>a+(typeof num(r.actual)==='number'?num(r.actual):0),0);
 const body=[line(1,COLS.map((_,i)=>S(hs(i),i===0?'藍色由製表人填寫':i===13?'(綠色由叫件人填寫)/系統確認後':''))),line(2,COLS.map((c,i)=>S(hs(i),c[1]))),
  ...rows.map((r,j)=>line(j+3,COLS.map(([k])=>k==='idx'?S(4,num(r.idx)):k==='date'?S(r.date?5:4,r.date?serial(r.date):''):S(k==='addr'?6:4,['price','actual'].includes(k)?num(r[k]):r[k]??'')))),
  line(n+3,[...Array(14).fill(null),{s:4,f:n?`SUM(O3:O${n+2})`:'0',v:sum}]),line(n+4,[...Array(14).fill(null),{s:4,f:`O${n+3}*1.05`,v:Math.round(sum*105)/100}])].join('');
 const NS='http://schemas.openxmlformats.org/',H='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n',xf=(f,l,b,a,d)=>`<xf numFmtId="${d||0}" fontId="${f}" fillId="${l}" borderId="${b}" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="${a}" vertical="center" wrapText="${b?0:1}"/></xf>`,fill=c=>`<fill><patternFill patternType="solid"><fgColor rgb="FF${c}"/></patternFill></fill>`,sd=k=>`<${k} style="thin"><color rgb="FFBFBFBF"/></${k}>`;
 const f=new Map(Object.entries({
 '[Content_Types].xml':`<Types xmlns="${NS}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`,
 '_rels/.rels':`<Relationships xmlns="${NS}package/2006/relationships"><Relationship Id="rId1" Type="${NS}officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
 'xl/workbook.xml':`<workbook xmlns="${NS}spreadsheetml/2006/main" xmlns:r="${NS}officeDocument/2006/relationships"><sheets><sheet name="EX" sheetId="1" r:id="rId1"/></sheets></workbook>`,
 'xl/_rels/workbook.xml.rels':`<Relationships xmlns="${NS}package/2006/relationships"><Relationship Id="rId1" Type="${NS}officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${NS}officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>`,
 'xl/styles.xml':`<styleSheet xmlns="${NS}spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="m&quot;月&quot;d&quot;日&quot;"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${fill('AABFEE')}${fill('A3C585')}</fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border>${['left','right','top','bottom'].map(sd).join('')}<diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="7"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>${xf(1,2,0,'center')}${xf(1,3,0,'center')}${xf(1,0,0,'center')}${xf(0,0,1,'center')}${xf(0,0,1,'center',164)}${xf(0,0,1,'left')}</cellXfs></styleSheet>`,
 'xl/worksheets/sheet1.xml':`<worksheet xmlns="${NS}spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${W.map((w,i)=>`<col min="${i+1}" max="${i+1}" width="${w}" customWidth="1"/>`).join('')}</cols><sheetData>${body}</sheetData></worksheet>`}).map(([k,v])=>[k,enc.encode(H+v)]));
 return zip(f)}
