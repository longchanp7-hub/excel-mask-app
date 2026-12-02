import {crc32,zipDirectory,colIndex,officePath} from '../releases/0.1.3/excel.js';
function makeStoredZIP(items){
 const all=[],central=[];const ascii=s=>Array.from(s,c=>c.charCodeAt(0));const put=(a,n,len)=>{for(let i=0;i<len;i++)a.push((n>>>(8*i))&255)};
 for(const [name,content] of items){
  const n=ascii(name),v=ascii(content),offset=all.length,c=crc32(Uint8Array.from(v));const l=[];
  put(l,0x04034b50,4);[20,0,0,0,0].forEach(x=>put(l,x,2));[c,v.length,v.length].forEach(x=>put(l,x,4));[n.length,0].forEach(x=>put(l,x,2));all.push(...l,...n,...v);
  const e=[];put(e,0x02014b50,4);[20,20,0,0,0,0].forEach(x=>put(e,x,2));[c,v.length,v.length].forEach(x=>put(e,x,4));[n.length,0,0,0,0].forEach(x=>put(e,x,2));[0,offset].forEach(x=>put(e,x,4));central.push(...e,...n)
 }
 const start=all.length;all.push(...central);const end=[];put(end,0x06054b50,4);[0,0,items.length,items.length].forEach(x=>put(end,x,2));[central.length,start].forEach(x=>put(end,x,4));put(end,0,2);all.push(...end);return Uint8Array.from(all)
}
function zipTests(){
 let count=0;const ok=(v,m)=>{if(!v)throw Error("FAIL: "+m);count++},throws=(f,m)=>{let t=false;try{f()}catch{t=true}ok(t,m)};
 const decode=b=>String.fromCharCode(...b);
 const good=makeStoredZIP([["a.xml","abc"],["b.xml","def"]]);
 const dir=zipDirectory(good,decode);
 ok(dir.size===2&&dir.get("a.xml").expanded===3,"central directory");
 ok(crc32(Uint8Array.from([49,50,51,52,53,54,55,56,57]))===0xcbf43926,"crc32");
 throws(()=>zipDirectory(makeStoredZIP([["../a","bad"]]),decode),"path traversal");
 throws(()=>zipDirectory(makeStoredZIP([["A","a"],["a","b"]]),decode),"duplicate");
 throws(()=>zipDirectory(good.slice(0,-1),decode),"truncated");
 const bad=good.slice();new DataView(bad.buffer).setUint32(18,999,true);throws(()=>zipDirectory(bad,decode),"local size mismatch");
 ok(colIndex("AA12",12)===26,"cell reference");
 throws(()=>colIndex("A2",1),"cell row mismatch");
 ok(officePath("/xl/worksheets/sheet1.xml","xl/")==="xl/worksheets/sheet1.xml","absolute package path");
 throws(()=>officePath("../worksheet.xml","xl/"),"relationship path traversal");
 return count;
}
console.log('PASS',zipTests(),'zip/structure checks');
