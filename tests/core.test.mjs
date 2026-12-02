import * as core from '../releases/0.1.3/core.js';
const {fail,cleanValue,cell,parseCSV,norm,dateValue,numericValue,suspicious,classify,makeJob,setDecision,reviewColumn,tokenFor,getCellOutput,reviewCount,buildOutput,restore,LIMITS,FIELDS,TASKS}=core;
const sample="日付,取引先,品目,数量,単価,金額,担当者,備考,カード番号\n2026-11-01,架空みどり商事,試作品A,2,1250,2500,架空担当一,納品済,0000000000000000\n2026-11-02,架空みどり商事,試作品A,3,1250,3750,架空担当一,,0000000000000000\n2026-11-03,架空あお産業,試作品B,1,800,800,架空担当二,確認待ち,1111111111111111\n";
function runTests(){
 let count=0;const ok=(v,m)=>{if(!v)throw Error("FAIL: "+m);count++};const throws=(f,m)=>{let t=false;try{f()}catch{t=true}ok(t,m)};
 const id="A".repeat(32),job=makeJob(parseCSV(sample),id);
 ok(job.data.length===3,"rows");ok(reviewCount(job)===2,"notes");throws(()=>buildOutput(job,"summary"),"review gate");
 reviewColumn(job,7,"omit");ok(reviewCount(job)===0,"bulk");
 const output=buildOutput(job,"summary");ok(!output.text.includes("架空みどり")&&!output.text.includes("試作品A")&&!output.text.includes("0000000000000000")&&!output.text.includes("納品済"),"no original sensitive data");
 ok(output.text.includes('"2500"')&&output.text.includes('"3750"'),"amount");
 const org=getCellOutput(job,job.data[0][1]);ok(org===getCellOutput(job,job.data[1][1]),"stable token");
 ok(org!==getCellOutput(job,job.data[2][1]),"different token");
 const r=restore(org+" "+org+" "+org.replace(id,"B".repeat(32)),output.map);ok(r.restored===2&&r.unknown===1&&r.text.startsWith("架空みどり商事"),"restore unknown");
 ok(restore("なし",output.map).restored===0,"zero");
 ok(restore(org.slice(0,-2),output.map).unknown===1,"broken");
 const weird=parseCSV('a,b\r\n"x,y","改行\r\nと""引用"""\r\n');ok(weird.rows[1][1].value==='改行\r\nと"引用"',"CSV quote");
 throws(()=>parseCSV('a,b\n"unclosed,1'),"malformed");
 throws(()=>makeJob(parseCSV("日付,取引先,会社名,品目,数量,金額\n2026-01-01,A,B,C,1,2"),id),"alias duplication");
 throws(()=>makeJob(parseCSV("日付,取引先,品目,数量\n2026-01-01,A,B,1"),id),"missing amount");
 throws(()=>makeJob(parseCSV("日付,取引先,品目,数量,金額\n2026-01-01,A,B,1,2,3"),id),"extra cell");
 const reorder=makeJob(parseCSV("金額,数量,品名,取引先,日付,実名ヘッダー\n10,1,B,A,2026/1/2,秘密"),id);
 ok(reviewCount(reorder)===1,"unknown column");reviewColumn(reorder,5,"mask");
 ok(!buildOutput(reorder,"data").text.includes("実名ヘッダー")&&!buildOutput(reorder,"data").text.includes("秘密"),"safe headers");
 ok(dateValue(cell("60","number"),false)===null&&dateValue(cell("61","number"),false)==="1900-03-01"&&dateValue(cell("0","number"),true)==="1904-01-01","Excel dates");
 ok(dateValue(cell("2026-02-30"),false)===null,"bad date");
 ok(numericValue(cell("-1,234.50"))==="-1234.50"&&numericValue(cell("0012"))==="0012","number preservation");
 const suspiciousJob=makeJob(parseCSV("日付,取引先,品目,数量,金額\n2026-01-01,A,B,1,123456789012345"),id);
 ok(reviewCount(suspiciousJob)===1,"suspicious numeric");
 const grouped=makeJob(parseCSV('日付,取引先,品目,数量,金額\n2026-01-01,A,B,1,"371,234,567,890,123"'),id);
 ok(reviewCount(grouped)===1,"grouped numeric identifier");
 const leading=makeJob(parseCSV("日付,取引先,品目,数量,金額\n2026-01-01,A,B,1,00001234"),id);
 ok(reviewCount(leading)===1,"leading-zero identifier");
 throws(()=>cleanValue("前\u202e後"),"bidi spoof control");

 for(const value of ["+09012345678","-09012345678","09012345678.0","+00001234","-00001234","00001234.00"]){
  const candidate=makeJob(parseCSV("日付,取引先,品目,数量,金額\n2026-01-01,A,B,1,"+value),id);
  ok(reviewCount(candidate)===1,"signed or decimal identifier requires review: "+value);
 }
 const ordinary=makeJob(parseCSV("日付,取引先,品目,数量,金額\n2026-01-01,A,B,+0.50,-1234.50"),id);
 ok(reviewCount(ordinary)===0,"ordinary signed decimal quantities stay usable");
 throws(()=>makeJob(parseCSV("数量,単価,金額,日付,取引先,品目\n1,100,100,2026-01-01,A,B\n1,,100,,,合計"),id),"total detection follows reordered columns");

 // Excel shared strings can reference one large value many times in a tiny file.
 // Check that output stops early, before reading all repeated values.
 const large="名".repeat(LIMITS.cell),repeated=parseCSV("日付,取引先,品目,数量,金額,備考\n2026-01-01,A,B,1,2,x");
 repeated.rows[1][5]=cell(large);repeated.rows=[repeated.rows[0],...Array(40).fill(repeated.rows[1])];
 const largeJob=makeJob(repeated,id);reviewColumn(largeJob,5,"keep");
 let outputReads=0;
 for(const row of largeJob.data)Object.defineProperty(row[5],"normalized",{get(){outputReads++;return large}});
 let outputError;try{buildOutput(largeJob,"data")}catch(e){outputError=e}
 ok(outputError?.message==="コピーするデータが多すぎます。ファイルを小さく分けてください。","oversized shared values rejected by copy limit");
 ok(outputReads<largeJob.data.length,"copy construction stops before visiting all repeated values");

 let restoredReads=0;
 class CountingMap extends Map{get(key){restoredReads++;return super.get(key)}}
 let restoreError;try{restore(org.repeat(40),new CountingMap([[org,large]]))}catch(e){restoreError=e}
 ok(restoreError?.message==="復元結果が大きすぎます。","expanded restore rejected by result limit");
 ok(restoredReads<40,"restore stops before expanding all repeated tokens");
 const escaped=makeJob(parseCSV('日付,取引先,品目,数量,金額,備考\n2026-01-01,A,B,1,2,"改行\nと""引用"""\n2026-01-02,A,B,2,4,除外対象'),id);
 setDecision(escaped,0,5,"keep");setDecision(escaped,1,5,"omit");
 const payload=JSON.parse(buildOutput(escaped,"data").text.split("\n").at(-1));
 ok(payload.columns.join(",")==="日付,取引先,品目,数量,金額,備考"&&payload.rowCount===2&&payload.rows[0][5]==='改行\nと"引用"'&&payload.rows[1][5]===null,"bounded JSON preserves column order, escaped strings, and null");

 const numericOrg={...cell("123","number"),numberFormat:"number"};
 throws(()=>classify(numericOrg,FIELDS.find(f=>f.key==="org"),false),"formatted numeric names are not silently restored to raw values");
 ok(classify({...cell("46000","number"),numberFormat:"date"},FIELDS.find(f=>f.key==="amount"),false).decision==="review","date format in a money column requires review");
 ok(classify({...cell("46000","number"),numberFormat:"date"},FIELDS.find(f=>f.key==="account"),false).decision==="omit","omitted identifiers remain omitted with date formatting");

 const formulaJob=makeJob({format:"xlsx",rows:[parseCSV("日付,取引先,品目,数量,金額\n2026-01-01,A,B,1,2").rows[0],[cell("2026-01-01"),cell("A"),cell("B"),cell("1","number"),cell("2","number",true)]]},id);
 ok(reviewCount(formulaJob)===1,"formula review");
 throws(()=>makeJob({format:"xlsx",rows:[formulaJob.cols.map(c=>cell(c.label)),[cell("2026-01-01"),cell("A"),cell("B"),cell("1","number"),cell("","error",true)]]},id),"missing formula");
 const same=makeJob(parseCSV("日付,取引先,品目,数量,金額\n2026-01-01,同名,同名,1,2"),id);
 ok(getCellOutput(same,same.data[0][1])!==getCellOutput(same,same.data[0][2]),"type-specific tokens");
 ok(restore("[[MASK:"+id+":ORG:00001]]",new Map([["[[MASK:"+id+":ORG:00001]]","[[MASK:"+id+":ORG:00002]]"],["[[MASK:"+id+":ORG:00002]]","original"]])).text.endsWith("00002]]"),"nonrecursive");
 return count;
}
console.log('PASS',runTests(),'checks');
