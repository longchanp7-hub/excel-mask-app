// Browser tests for the actual DOMParser and browser ZIP path. Synthetic data only.
import {XML_BUDGET,checkXMLBudget,numberFormatType,openWorkbook,readSheet,readOfficeZIP,crc32} from '../releases/0.1.3/excel.js';

const NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const P='http://schemas.openxmlformats.org/package/2006/relationships';
const C='http://schemas.openxmlformats.org/package/2006/content-types';
const MC='http://schemas.openxmlformats.org/markup-compatibility/2006';
const escape=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/"/g,'&quot;');
const inline=(ref,value,style='')=>`<c r="${ref}" t="inlineStr"${style}><is><t>${escape(value)}</t></is></c>`;

function fixture({numberFormat,formatId=164,item='<c r="C2" t="inlineStr"><is><t>SYNTHETIC_ITEM</t></is></c>',amount='<c r="E2"><v>1000</v></c>',date='<c r="A2" t="inlineStr"><is><t>2026-11-01</t></is></c>',extra='',rowStyle='',columns=''}={}){
 const hasStyles=numberFormat!==undefined;
 const heads=['日付','取引先','品目','数量','金額'].map((s,i)=>inline(String.fromCharCode(65+i)+'1',s)).join('');
 const parts={
  '[Content_Types].xml':`<Types xmlns="${C}"><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/></Types>`,
  '_rels/.rels':`<Relationships xmlns="${P}"><Relationship Id="book" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  'xl/workbook.xml':`<workbook xmlns="${NS}" xmlns:r="${R}"><sheets><sheet name="Synthetic" sheetId="1" r:id="sheet"/></sheets></workbook>`,
  'xl/_rels/workbook.xml.rels':`<Relationships xmlns="${P}"><Relationship Id="sheet" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/>${hasStyles?`<Relationship Id="style" Type="${R}/styles" Target="styles.xml"/>`:''}</Relationships>`,
  'xl/worksheets/sheet1.xml':`<worksheet xmlns="${NS}" xmlns:mc="${MC}">${columns}<sheetData><row r="1">${heads}</row><row r="2"${rowStyle}>${date}${inline('B2','SYNTHETIC_ORG')}${item}<c r="D2"><v>2</v></c>${amount}</row></sheetData>${extra}</worksheet>`
 };
 if(hasStyles)parts['xl/styles.xml']=`<styleSheet xmlns="${NS}"><numFmts count="1"><numFmt numFmtId="${formatId}" formatCode="${escape(numberFormat)}"/></numFmts><cellStyleXfs count="1"><xf numFmtId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" xfId="0"/><xf numFmtId="${formatId}" xfId="0"/></cellXfs></styleSheet>`;
 return parts;
}

function table(parts){return readSheet(openWorkbook(parts),0)}

function storedZIP(parts){
 const encoder=new TextEncoder(),local=[],central=[];let offset=0;
 const record=(length)=>{const bytes=new Uint8Array(length);return {bytes,view:new DataView(bytes.buffer)}};
 for(const [path,text] of Object.entries(parts)){
  const name=encoder.encode(path),data=encoder.encode(text),crc=crc32(data);
  const a=record(30+name.length+data.length),v=a.view;
  v.setUint32(0,0x04034b50,true);v.setUint16(4,20,true);v.setUint32(14,crc,true);v.setUint32(18,data.length,true);v.setUint32(22,data.length,true);v.setUint16(26,name.length,true);
  a.bytes.set(name,30);a.bytes.set(data,30+name.length);local.push(a.bytes);
  const b=record(46+name.length),w=b.view;
  w.setUint32(0,0x02014b50,true);w.setUint16(4,20,true);w.setUint16(6,20,true);w.setUint32(16,crc,true);w.setUint32(20,data.length,true);w.setUint32(24,data.length,true);w.setUint16(28,name.length,true);w.setUint32(42,offset,true);b.bytes.set(name,46);central.push(b.bytes);
  offset+=a.bytes.length;
 }
 const end=record(22),centralSize=central.reduce((n,b)=>n+b.length,0);
 end.view.setUint32(0,0x06054b50,true);end.view.setUint16(8,local.length,true);end.view.setUint16(10,local.length,true);end.view.setUint32(12,centralSize,true);end.view.setUint32(16,offset,true);
 const result=new Uint8Array(offset+centralSize+22);let position=0;
 for(const b of [...local,...central,end.bytes]){result.set(b,position);position+=b.length}
 return result;
}

export async function runParserTests(){
 const labels=[];
 const check=(condition,label)=>{if(!condition)throw new Error(label);labels.push(label)};
 const rejects=async(fn,label,pattern)=>{
  let error=null;try{await fn()}catch(e){error=e}
  check(error&&(!pattern||pattern.test(error.message)),label);
 };
 check(numberFormatType(0)==='general'&&numberFormatType(2)==='number'&&numberFormatType(14)==='date','built-in format classification');
 check(numberFormatType(164,'"¥"#,##0;[Red]("¥"#,##0)')==='number'&&numberFormatType(164,'[$-411]yyyy"年"m"月"d"日"')==='date','limited currency and Japanese date formats');
 check(['0%','0.00E+00','# ?/?','0,','00000','"SECRET_ITEM"','0;0;"SECRET"','0;0','0;+0','0"kg"'].every(code=>numberFormatType(164,code)==='unsupported'),'semantic custom formats are not guessed');
 check(checkXMLBudget('<?xml version="1.0"?><r a="a>b"><!-- <fake> --><![CDATA[<fake>]]><x/></r>').elements===2,'XML budget handles quotes comments and CDATA');
 await rejects(()=>checkXMLBudget('<x>'.repeat(XML_BUDGET.depth+1)+'</x>'.repeat(XML_BUDGET.depth+1)),'deep XML rejected',/深すぎ/);
 await rejects(()=>checkXMLBudget('<r>'+'<x/>'.repeat(XML_BUDGET.elements)+'</r>'),'wide XML rejected',/項目数/);
 await rejects(()=>checkXMLBudget('<!DOCTYPE r [<!ENTITY e "x">]><r>&e;</r>'),'entity declarations rejected',/XML構造/);
 const plain=table(fixture());
 check(plain.rows[1][4].value==='1000'&&plain.rows[1][4].numberFormat==='general','ordinary XLSX values retained');
 const dateParts=fixture({numberFormat:'yyyy-mm-dd',date:'<c r="A2" s="1"><v>46327</v></c>'});
 check(table(dateParts).rows[1][0].numberFormat==='date','ordinary Excel date style retained');
 check(table(fixture({numberFormat:'#,##0.00',amount:'<c r="E2" s="1"><v>1234.5678</v></c>'})).rows[1][4].value==='1234.5678','numeric saved precision retained');
 const risky=fixture({numberFormat:'"SYNTHETIC_ITEM_A"',item:'<c r="C2" s="1"><v>7</v></c>'});
 await rejects(()=>table(risky),'custom displayed item name rejected',/未対応の表示形式/);
 await rejects(()=>table(fixture({numberFormat:'00000',amount:'<c r="E2" s="1"><v>7</v></c>'})),'zero padded numeric code rejected',/未対応の表示形式/);
 const decorated=table(fixture({numberFormat:'"UNUSED_NUMERIC_LITERAL"',item:inline('C2','SYNTHETIC_ITEM',' s="1"')}));
 check(decorated.rows[1][2].value==='SYNTHETIC_ITEM','unused numeric format and string decoration permitted');
 await rejects(()=>table(fixture({numberFormat:'0%',columns:'<cols><col min="5" max="5" style="1"/></cols>'})),'column numeric format is checked',/未対応の表示形式/);
 await rejects(()=>table(fixture({numberFormat:'0%',rowStyle:' s="1" customFormat="1"'})),'row numeric format is checked',/未対応の表示形式/);
 const alt='<c r="C2" t="inlineStr"><is><mc:AlternateContent><mc:Fallback><t>SYNTHETIC_ITEM</t></mc:Fallback></mc:AlternateContent></is></c>';
 await rejects(()=>table(fixture({item:alt})),'alternate content rejected without dropping value',/代替表現/);
 await rejects(()=>table(fixture({item:'<c r="C2" t="inlineStr"><is><unknown xmlns="urn:future">SYNTHETIC_ITEM</unknown></is></c>'})),'unknown data child rejected without blanking',/追加構造/);
 const error=table(fixture({amount:'<c r="E2" t="e"/>'}));
 check(error.rows[1][4].kind==='error','error cell without cached value remains an error');
 await rejects(()=>table(fixture({extra:'<conditionalFormatting sqref="E2"><cfRule type="expression" priority="1"><formula>1</formula></cfRule></conditionalFormatting>'})),'conditional formatting rejected',/条件付き書式/);
 await rejects(()=>table(fixture({amount:'<c r="E2"><f t="array" ref="E2:E3">D2:D3*10</f><v>20</v></c>'})),'array formula rejected',/配列数式/);
 const shared=table(fixture({amount:'<c r="E2"><f t="shared" si="0">D2*10</f><v>20</v></c>'}));
 check(shared.rows[1][4].formula&&shared.rows[1][4].value==='20','shared formula cached value retains review marker');
 await rejects(()=>table(fixture({amount:'<c r="E2" s="99"><v>7</v></c>'})),'missing style reference rejected',/未対応の表示形式/);
 const fromZIP=await readOfficeZIP(storedZIP(dateParts));
 check(typeof fromZIP['xl/styles.xml']==='string'&&table(fromZIP).rows[1][0].numberFormat==='date','ZIP reader carries styles to typed cell');
 const deepParts=fixture();deepParts['xl/worksheets/sheet1.xml']='<x>'.repeat(33)+'</x>'.repeat(33);
 await rejects(()=>readOfficeZIP(storedZIP(deepParts)),'XML depth checked before worker sends workbook',/深すぎ/);
 const manyParts=fixture();const broad='<r>'+'<x/>'.repeat(150000)+'</r>';
 for(let i=3;i<6;i++)manyParts[`xl/worksheets/sheet${i}.xml`]=broad;
 await rejects(()=>readOfficeZIP(storedZIP(manyParts)),'aggregate XML budget enforced',/ブック全体/);
 return {passed:labels.length,labels};
}
