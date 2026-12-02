// Generic tables are never exported until the user has selected a range and roles.
// Raw headers, filenames and ignored rows are not copied to external AI.
import {LIMITS,FIELDS,parseCSV,norm,cleanValue,cell,classify,fail} from './core.js';
const LABELS={",":"カンマ","\t":"タブ",";":"セミコロン"};
const empty=c=>!c||(!c.value&&!c.formula&&c.kind!=="error");
export function parseFlexibleCSV(source){
 if(typeof source!=="string")fail("CSVを読み取れません。");
 source=source.replace(/^\uFEFF/,"");
 let separators=[",","\t",";"],startLine=1;
 const directive=source.match(/^sep=([^\r\n]*)(?:\r\n|\r|\n)/i);
 if(directive){
  if(!separators.includes(directive[1]))fail("未対応の区切り指定です。");
  separators=[directive[1]];source=source.slice(directive[0].length);startLine=2;
 }
 const parsed=[],errors=[];
 for(const delimiter of separators){
  try{
   const table=parseCSV(source,{delimiter,compat:true,allowSingle:true,startLine});
   const counts=new Map();let width=0,nonempty=0;
   for(const row of table.rows){if(row.every(empty))continue;width=Math.max(width,row.length);counts.set(row.length,(counts.get(row.length)||0)+1);nonempty++}
   if(!nonempty)continue;
   const matching=Math.max(...counts.values());
   parsed.push({...table,delimiter:LABELS[delimiter],width,nonempty,matching});
  }catch(e){errors.push(LABELS[delimiter]+"："+e.message)}
 }
 const multiple=parsed.filter(t=>t.width>1);
 if(multiple.length)return multiple.sort((a,b)=>b.matching/b.nonempty-a.matching/a.nonempty||b.matching-a.matching||b.width-a.width);
 if(parsed.length&&(!errors.length||separators.length===1))return [parsed[0]];
 fail("CSVの表構造を安全に読み取れません。"+(errors[0]||"データ行がありません。"));
}
export const ROLES=[
 {key:"mask",label:"伏せる（名称・文字列）",type:"mask",kind:"OTHER",safe:"項目"},
 {key:"org",label:"会社・取引先を伏せる",type:"mask",kind:"ORG",safe:"取引先"},
 {key:"item",label:"品目・商品を伏せる",type:"mask",kind:"ITEM",safe:"品目"},
 {key:"person",label:"氏名を伏せる",type:"mask",kind:"PERSON",safe:"氏名"},
 {key:"number",label:"数値を残す",type:"number",safe:"数値"},
 {key:"qty",label:"数量を残す",type:"number",safe:"数量"},
 {key:"price",label:"単価を残す",type:"number",safe:"単価"},
 {key:"amount",label:"金額を残す",type:"number",safe:"金額"},
 {key:"date",label:"日付を残す",type:"date",safe:"日付"},
 {key:"review",label:"一つずつ確認する",type:"review",safe:"確認項目"},
 {key:"omit",label:"除外する",type:"omit",kind:"ID",safe:"除外項目"}
];
function known(header){if(!header||header.formula||header.kind!=="text")return null;const n=norm(header.value);return FIELDS.find(f=>f.aliases.some(a=>norm(a)===n))||null}
export function suggestedHeader(table){
 let best=0,index=0;
 for(let i=0;i<Math.min(table.rows.length-1,50);i++){
  const n=new Set(table.rows[i].map(c=>known(c)?.key).filter(Boolean)).size;
  if(n>best&&n>=2){best=n;index=i+1}
 }
 return index;
}
export function prepareRange(table,{header,start,end,allowRagged=false}){
 if(!table||!Array.isArray(table.rows)||!table.rows.length||table.rows.length>LIMITS.rows+1)fail("表の行数を確認してください。");
 if(![header,start,end].every(Number.isInteger)||header<0||header>=start||start<1||end<start||end>table.rows.length||end-start+1>LIMITS.rows)fail("見出し行と処理範囲を確認してください。");
 const headings=header?table.rows[header-1]:[];
 const records=[];let width=headings.length,blank=0;
 for(let i=start-1;i<end;i++){
  const row=table.rows[i];if(row.every(empty)){blank++;continue}
  width=Math.max(width,row.length);records.push({row,record:i+1});
 }
 if(!records.length||width<1||width>LIMITS.cols)fail("選択範囲に処理できるデータがありません。");
 const ragged=records.filter(x=>x.row.length!==width).length;
 const headerShort=Boolean(header&&headings.length!==width);
 if(table.format==="csv"&&(ragged||headerShort)&&!allowRagged)fail("選択範囲の列数が揃っていません。末尾の空欄として扱える場合だけ、確認欄をオンにしてください。");
 let totals=0,adjustedRows=0,nonempty=0;
 const data=records.map(({row,record})=>{
  const total=row.some(c=>c&&/^(総計|合計|小計|合計行)$/.test(c.value.trim()));if(total)totals++;
  const needsReview=total||row.length!==width||headerShort||row.some(c=>c.csvAdjusted);
  if(needsReview)adjustedRows++;
  const cells=Array.from({length:width},(_,i)=>{
   const c=row[i]||cell("","blank");
   cleanValue(c.value);
   if(c.value!==""&&++nonempty>LIMITS.cells)fail("セル数の上限を超えています。");
   return needsReview?{...c,csvAdjusted:true}:c;
  });
  return {record,cells};
 });
 const cols=Array.from({length:width},(_,i)=>{
  const h=headings[i],field=known(h);
  // Unknown columns default to masking, even when all their values are digits.
  // Only recognized identifiers are excluded; numeric/date roles are proposals.
  let role=field?.type==="omit"?"omit":field?.type==="mask"?(field.key==="org"?"org":field.key==="item"?"item":"person"):field?.type==="number"?field.key:field?.type==="date"?"date":field?.type==="review"?"review":"mask";
  if(role==="mask"&&data.some(r=>r.cells[i].kind==="number"&&r.cells[i].numberFormat&&r.cells[i].numberFormat!=="general"))role="review";
  return {index:i,original:h?.value||("列"+(i+1)),role};
 });
 return {cols,data,blank,ragged,headerShort,totals,adjustedRows,date1904:table.date1904,header,start,end,format:table.format};
}
export function makeGenericJob(range,roles,id){
 if(!/^[A-F0-9]{32}$/.test(id))fail("作業識別子を作成できません。");
 if(!range||!Array.isArray(roles)||roles.length!==range.cols.length)fail("列の処理を選択してください。");
 const cols=range.cols.map((col,i)=>{
  const role=ROLES.find(r=>r.key===roles[i]);if(!role)fail("列の処理を選択してください。");
  return {...role,key:role.key+"-"+i,index:i,original:col.original,label:role.safe+"（列"+(i+1)+"）"};
 });
 const data=range.data.map(({cells,record},r)=>cells.map((c,i)=>{
  if(c.value.includes(id))fail("作業識別子が原文と衝突しました。新規作業で再試行してください。");
  const result=classify(c,cols[i],range.date1904);
  if(c.csvAdjusted&&result.decision==="review")result.reason="列数・引用符・合計行などを含む確認対象の明細です。原文と列を確認してください。";
  return {value:c.value,formula:c.formula,...result,row:r,col:i,record};
 }));
 return {id,cols,data,tokens:new Map(),counter:0,generic:true};
}
