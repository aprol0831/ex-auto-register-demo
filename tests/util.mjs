import fs from 'fs';import{unzip,zip,open}from'../public/ex-xlsx.js';import{patch}from'../sync/ex-sync.js';
export const dec=new TextDecoder(),enc=new TextEncoder();
export const load=async f=>{const b=await open(new Uint8Array(typeof f==='string'?fs.readFileSync(f):f));return b};
export async function apply(book,ch){const t=new Map([...book.files].filter(([k])=>/\.(xml|rels|vml)$/.test(k)).map(([k,v])=>[k,dec.decode(v)]));const p=patch(t,book,book.sheets[0],ch);const out=new Map(book.files);for(const d of p.dropped)out.delete(d);for(const k of p.changed)out.set(k,enc.encode(t.get(k)));return zip(out)}
