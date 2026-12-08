import {parseCSV,parseCSVFile,makeJob,buildOutput,restore,reviewCount,reviewColumn,setDecision} from '../releases/0.1.5/core.js';
import {decodeCSV} from '../releases/0.1.5/csv-encoding.js';
const H='日付,取引先,品目,数量,金額';
const id='A'.repeat(32);
let n=0;const ok=(v,label)=>{if(!v)throw Error('FAIL '+label);n++;console.log('PASS '+label)};
function rejects(fn,label,pattern){let e;try{fn()}catch(err){e=err}ok(e instanceof Error&&(!pattern||pattern.test(e.message)),label)}
function job(s){return makeJob(parseCSVFile(s),id)}
for(const [sep,label] of [[',','カンマ'],['\t','タブ'],[';','セミコロン']]){
 const src=H.replaceAll(',',sep)+'\r\n'+['2026-12-02','架空商事','試作品','2','2500'].join(sep)+'\r\n';
 const t=parseCSVFile(src);ok(t.delimiter===label, label+' detected from header');
 const j=makeJob(t,id),out=buildOutput(j,'summary');
 ok(!out.text.includes('架空商事')&&!out.text.includes('試作品')&&JSON.parse(out.text.split('\n').at(-1)).rows[0][4]==='2500',label+' safe masked output');
 ok(parseCSVFile('sep='+sep+'\r\n'+src).delimiter===label,label+' Excel sep directive');
}
const quoted='日付,取引先,品目,数量,金額,備考\n2026-12-02,"架空,商事","試作""品",2,"2,500","前半\n後半"\n';
const q=parseCSVFile(quoted);ok(q.adjustedRows===0&&q.rows[1][1].value==='架空,商事'&&q.rows[1][2].value==='試作"品'&&q.rows[1][5].value==='前半\n後半','standard escaped quotes and multiline retained');
for(const [label,row,org,item] of [
 ['literal quote','2026-12-02,架空"商事,12"パイプ,2,2500','架空"商事','12"パイプ'],
 ['spaces outside','2026-12-02, "架空,商事" , "試作,品" ,2,2500','架空,商事','試作,品'],
 ['unescaped inner quote','2026-12-02,"架空"商事","試作"品",2,2500','架空"商事','試作"品']]){
 const t=parseCSVFile(H+'\r\n'+row);ok(t.adjustedRows===1,label+' flagged');
 const j=makeJob(t,id);ok(j.data[0][1].decision==='mask'&&j.data[0][2].decision==='mask'&&reviewCount(j)===3,label+' keep cells require review');
 rejects(()=>buildOutput(j,'summary'),label+' blocked before review');
 for(const col of [0,3,4])reviewColumn(j,col,'keep');
 const out=buildOutput(j,'summary'),d=JSON.parse(out.text.split('\n').at(-1)).rows[0];
 ok(!out.text.includes(org)&&!out.text.includes(item)&&d[3]==='2'&&d[4]==='2500',label+' reviewed output');
 ok(restore(d[1]+' / '+d[2],out.map).text===org+' / '+item,label+' exact names');
}
const headerSpace=parseCSVFile(' "日付" , "取引先" , "品目" , "数量" , "金額" \n2026-12-02,A,B,2,2500');
ok(headerSpace.adjustedRows===1&&reviewCount(makeJob(headerSpace,id))===0,'header padding allowed, normal data unchanged');
const withOmit=job(H+',カード番号\n2026-12-02,架空"商事,試作品,2,2500,1111111111111111');
ok(withOmit.data[0][5].decision==='omit'&&reviewCount(withOmit)===3,'repair does not override identifier exclusion');
rejects(()=>parseCSV(H+'\n2026-12-02,架空"商事,B,2,2500'),'strict parser unchanged',/引用符/);
rejects(()=>parseCSVFile(H+'\n2026-12-02,"unclosed,TEST_SECRET,2,2500'),'unterminated quote rejected',/2行目・2列目.*引用符が閉じていません/);
rejects(()=>parseCSVFile(H+'\n2026-12-02,"A"bad,B,2,2500'),'ambiguous post-quote text rejected',/引用符/);
rejects(()=>parseCSVFile(H+'\n2026-12-02,A"b,"multi\nline",2,2500'),'nonstandard quote plus multiline rejected',/安全に判別/);
rejects(()=>parseCSVFile(H+'\n2026-12-02,A,B,2'),'short row rejected',/明細1行目.*5列.*4列/);
rejects(()=>parseCSVFile(H+'\n2026-12-02,A,B,2,2500,extra'),'long row rejected',/明細1行目.*5列.*6列/);
rejects(()=>parseCSVFile('日付,取引先,品目,数量\n2026-12-02,A,B,2'),'unsupported headers diagnosed',/必須5項目中4項目/);
rejects(()=>parseCSVFile('sep=|\n'+H+'\n2026-12-02,A,B,2,2500'),'unsupported sep directive rejected',/未対応/);
rejects(()=>parseCSVFile('sep=;\n'+H+'\n2026-12-02,A,B,2,2500'),'explicit mismatching separator rejected',/見出し/);
rejects(()=>parseCSVFile('日付,取引先,品目,数量,金額,追加;日付;取引先;品目;数量;金額\n2026-12-02,A,B,2,2500,X'),'ambiguous header rejected',/複数候補/);
const tabs=H.replaceAll(',','\t')+'\n2026-12-02\t架空商事\t試作品\t2\t2500';
const utf16=Uint8Array.from(tabs.split('').flatMap(c=>[c.charCodeAt(0)&255,c.charCodeAt(0)>>>8]));
ok(parseCSVFile(decodeCSV(utf16).text).delimiter==='タブ','BOM-less UTF16 tab-separated');
console.log('PASS',n,'CSV dialect checks');
