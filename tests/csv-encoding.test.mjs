import {decodeCSV} from '../releases/0.1.2/csv-encoding.js';
import {parseCSV,makeJob,buildOutput,restore} from '../releases/0.1.2/core.js';
const sample='日付,取引先,品目,数量,金額\r\n2026-12-02,架空髙橋㈱,試作①ﾊﾟｰﾂ,2,2500\r\n';
const utf8=new TextEncoder().encode(sample);
const cp932=Uint8Array.from(Buffer.from('93fa95742c8ee688f890e62c956996da2c909497ca2c8be08a7a0d0a323032362d31322d30322c89cb8bf3eee08bb4878a2c8e8e8dec8740cadfb0c22c322c323530300d0a','hex'));
const join=(...parts)=>Uint8Array.from(parts.flatMap(p=>Array.from(p)));
const utf16=(s,be=false)=>Uint8Array.from(s.split('').flatMap(c=>{const n=c.charCodeAt(0);return be?[n>>>8,n&255]:[n&255,n>>>8]}));
let passed=0;
const ok=(v,label)=>{if(!v)throw Error('FAIL '+label);passed++;console.log('PASS '+label)};
for(const [label,bytes,codec] of [
 ['UTF8',utf8,'UTF-8'],['UTF8 BOM',join([239,187,191],utf8),'UTF-8（BOM付き）'],
 ['CP932 including vendor characters',cp932,'Shift-JIS（CP932）'],
 ['UTF16 LE BOM',join([255,254],utf16(sample)),'UTF-16 LE'],
 ['UTF16 BE BOM',join([254,255],utf16(sample,true)),'UTF-16 BE'],
 ['UTF16 LE no BOM',utf16(sample),'UTF-16 LE（BOMなし）'],
 ['UTF16 BE no BOM',utf16(sample,true),'UTF-16 BE（BOMなし）']]){
 const r=decodeCSV(bytes);ok(r.text===sample&&r.encoding===codec,label+' exact decoding');
 const job=makeJob(parseCSV(r.text),'A'.repeat(32)),out=buildOutput(job,'summary');
 ok(!out.text.includes('架空髙橋㈱')&&!out.text.includes('試作①ﾊﾟｰﾂ')&&out.text.includes('"2500"'),label+' masking');
 const t=JSON.parse(out.text.split('\n').at(-1)).rows[0][1];
 ok(restore(t,out.map).text==='架空髙橋㈱',label+' exact restoration');
}
ok(decodeCSV(new TextEncoder().encode('a,b\n1,2')).encoding==='UTF-8','ASCII UTF8 priority');
for(const [label,bytes] of [
 ['malformed UTF8 BOM',[239,187,191,130]],['truncated CP932',[130]],['odd UTF16 BOM',[255,254,65]],
 ['bad UTF16 surrogate',[254,255,216,0]],['UTF32 BOM',[255,254,0,0,65,0,0,0]],
 ['ambiguous binary',[0,65,0,66]],['replacement character',new TextEncoder().encode('a,\ufffd')],
 ['empty',[]],['control bytes',[65,44,1,10]]]){
 let rejected=false;try{decodeCSV(Uint8Array.from(bytes))}catch{rejected=true}
 ok(rejected,label+' rejected');
}
console.log('PASS',passed,'CSV encoding checks');
