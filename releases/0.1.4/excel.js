import {LIMITS,fail,cell,cleanValue} from './core.js';
const NS="http://schemas.openxmlformats.org/spreadsheetml/2006/main", REL="http://schemas.openxmlformats.org/package/2006/relationships", ODREL="http://schemas.openxmlformats.org/officeDocument/2006/relationships", CT="http://schemas.openxmlformats.org/package/2006/content-types", MC="http://schemas.openxmlformats.org/markup-compatibility/2006";
export const XML_BUDGET={elements:200000,totalElements:400000,depth:32,tag:8192};

// A bounded lexical preflight, not an XML parser. DOMParser still validates XML.
// This runs in the worker before the main thread receives any workbook XML.
export function checkXMLBudget(text){
 if(typeof text!=="string"||!text.length||text.length>LIMITS.xml||/<!\s*(?:DOCTYPE|ENTITY)|<\?xml-stylesheet/i.test(text))fail("対応外または危険なXML構造です。");
 let cursor=0,depth=0,elements=0;
 while(true){
  const start=text.indexOf("<",cursor);if(start<0)break;
  let terminator=null,skip=0;
  if(text.startsWith("<!--",start)){terminator="-->";skip=4}
  else if(text.startsWith("<![CDATA[",start)){terminator="]]>";skip=9}
  else if(text.startsWith("<?",start)){
   if(!/^<\?xml\s/.test(text.slice(start,start+8)))fail("対応外のXML処理命令があります。");
   terminator="?>";skip=2;
  }
  if(terminator){const end=text.indexOf(terminator,start+skip);if(end<0)fail("XMLが途中で終わっています。");cursor=end+terminator.length;continue}
  if(text.startsWith("<!",start))fail("対応外のXML宣言があります。");
  let end=start+1,quote="";
  for(;end<text.length;end++){
   if(end-start>XML_BUDGET.tag)fail("Excelの内部XML項目が長すぎます。");
   const ch=text[end];
   if(quote){if(ch===quote)quote=""}
   else if(ch==='"'||ch==="'")quote=ch;
   else if(ch===">")break;
  }
  if(end===text.length)fail("XMLが途中で終わっています。");
  if(text[start+1]==="/"){if(--depth<0)fail("Excelの内部XML構造が不正です。")}
  else{
   if(++elements>XML_BUDGET.elements)fail("Excelの内部XML項目数が上限を超えています。");
   if(depth+1>XML_BUDGET.depth)fail("Excelの内部XMLが深すぎます。");
   if(text[end-1]!=="/")depth++;
  }
  cursor=end+1;
 }
 if(depth!==0)fail("Excelの内部XML構造が不正です。");
 return {elements};
}
export function crc32(bytes){
 let crc=0xffffffff;
 for(const b of bytes){crc^=b;for(let j=0;j<8;j++)crc=(crc>>>1)^((crc&1)?0xedb88320:0)}
 return (crc^0xffffffff)>>>0
}

export function zipDirectory(bytes,decode){
 if(!(bytes instanceof Uint8Array)||bytes.length<22||bytes.length>LIMITS.file)fail("Excelファイルのサイズまたは形式が対応外です。");
 const d=new DataView(bytes.buffer,bytes.byteOffset,bytes.byteLength);
 const u16=(p)=>d.getUint16(p,true),u32=(p)=>d.getUint32(p,true);
 let end=-1;
 for(let p=bytes.length-22;p>=Math.max(0,bytes.length-65557);p--)if(u32(p)===0x06054b50&&p+22+u16(p+20)===bytes.length){end=p;break}
 if(end<0)fail("通常のxlsx（ZIP形式）ではありません。暗号化・破損ファイルは対象外です。");
 const count=u16(end+10),size=u32(end+12),start=u32(end+16);
 if(u16(end+4)!==0||u16(end+6)!==0||u16(end+8)!==count||!count||count>512||start+size!==end)fail("対応外のZIP構造です。");
 const result=new Map(),names=new Set(),ranges=[];let total=0,p=start;
 for(let i=0;i<count;i++){
  if(p+46>end||u32(p)!==0x02014b50)fail("ZIPの目録を確認できません。");
  const flags=u16(p+8),method=u16(p+10),crc=u32(p+16),compressed=u32(p+20),expanded=u32(p+24),nl=u16(p+28),xl=u16(p+30),cl=u16(p+32),disk=u16(p+34),offset=u32(p+42);
  if(p+46+nl+xl+cl>end||nl===0||nl>512||disk!==0||(flags&~(0x800|0x8|0x6))!==0||![0,8].includes(method))fail("暗号化または対応外のZIP項目があります。");
  const name=decode(bytes.subarray(p+46,p+46+nl));
  if(!/^[\x20-\x7e]+$/.test(name)||name.startsWith("/")||name.includes("\\")||name.split("/").some(s=>s===".."||s===".")||names.has(name.toLowerCase()))fail("ZIP内の名前が不正または重複しています。");
  names.add(name.toLowerCase());total+=expanded;
  if(total>LIMITS.inflate||expanded>LIMITS.inflate||compressed>LIMITS.file)fail("Excel展開サイズの上限を超えています。");
  if(offset+30>start||u32(offset)!==0x04034b50||u16(offset+6)!==flags||u16(offset+8)!==method)fail("ZIP内のデータ位置が不正です。");
  const localName=u16(offset+26),localExtra=u16(offset+28),data=offset+30+localName+localExtra;
  if(data+compressed>start||decode(bytes.subarray(offset+30,offset+30+localName))!==name)fail("ZIP内の項目が一致しません。");
  if(!(flags&8)&&(u32(offset+14)!==crc||u32(offset+18)!==compressed||u32(offset+22)!==expanded))fail("ZIP内のサイズが一致しません。");
  if(method===0&&compressed!==expanded)fail("ZIP内のサイズが一致しません。");
  ranges.push([offset,data+compressed]);
  if(!name.endsWith("/"))result.set(name,{name,method,crc,compressed,expanded,data});
  p+=46+nl+xl+cl;
 }
 if(p!==end)fail("ZIPの目録に余分なデータがあります。");
 ranges.sort((a,b)=>a[0]-b[0]);
 if(ranges.some((r,i)=>i>0&&r[0]<ranges[i-1][1]))fail("ZIP内の項目が重なっています。");
 return result;
}

export async function readOfficeZIP(bytes){
 const decode=(b)=>new TextDecoder("utf-8",{fatal:true}).decode(b);
 const entries=zipDirectory(bytes,decode);
 if([...entries.keys()].some(s=>/vbaProject|activeX|externalLinks|embeddings/i.test(s)))fail("マクロ・埋め込み・外部リンクを含むブックは初期版の対象外です。");
 const want=(s)=>s==="[Content_Types].xml"||s==="_rels/.rels"||s==="xl/workbook.xml"||s==="xl/_rels/workbook.xml.rels"||s==="xl/sharedStrings.xml"||s==="xl/styles.xml"||/^xl\/worksheets\/[^/]+\.xml$/.test(s);
 const parts={};let actual=0,elements=0;
 for(const [name,e] of entries){
  if(!want(name))continue;
  if(e.expanded>LIMITS.xml)fail("Excelの内部XMLが大きすぎます。");
  const compressed=bytes.subarray(e.data,e.data+e.compressed);
  let value;
  if(e.method===0)value=compressed;
  else{
   if(typeof DecompressionStream!=="function")fail("このブラウザではExcelの展開に対応していません。");
   let stream;
   try{stream=new Blob([compressed]).stream().pipeThrough(new DecompressionStream("deflate-raw"))}catch{fail("このブラウザではExcelの展開に対応していません。")}
   const reader=stream.getReader();value=new Uint8Array(e.expanded);let used=0;
   try{
    while(true){const next=await reader.read();if(next.done)break;const chunk=next.value;
     if(used+chunk.length>e.expanded||actual+used+chunk.length>LIMITS.inflate)fail("Excelの実展開量が上限を超えています。");
     value.set(chunk,used);used+=chunk.length;
    }
    if(used!==e.expanded)fail("Excelの展開サイズが一致しません。");
   }finally{try{await reader.cancel()}catch{}}
  }
  actual+=value.length;if(actual>LIMITS.inflate||crc32(value)!==e.crc)fail("Excelの内部データが破損しています。");
  const text=decode(value);
  elements+=checkXMLBudget(text).elements;
  if(elements>XML_BUDGET.totalElements)fail("ブック全体の内部XML項目数が上限を超えています。");
  parts[name]=text;
 }
 for(const key of ["[Content_Types].xml","_rels/.rels","xl/workbook.xml","xl/_rels/workbook.xml.rels"])if(typeof parts[key]!=="string")fail("通常のxlsxの内部構造ではありません。");
 return parts;
}

export function xmlRoot(text,ns,local){
 checkXMLBudget(text);
 const doc=new DOMParser().parseFromString(text,"application/xml");
 const root=doc.documentElement;
 if(doc.getElementsByTagNameNS("*","parsererror").length||root.namespaceURI!==ns||root.localName!==local)fail("Excelの内部XMLを確認できません。");
 if(doc.getElementsByTagNameNS(MC,"AlternateContent").length)fail("代替表現を含むExcel書式は未対応です。通常のセル値にして取り込み直してください。");
 for(const e of doc.getElementsByTagName("*"))if(e.hasAttributeNS(MC,"MustUnderstand")||e.hasAttributeNS(MC,"ProcessContent"))fail("追加の解釈が必要なExcel書式は未対応です。");
 return root
}

export function children(el,name,ns=el.namespaceURI){return Array.from(el.children).filter(x=>x.localName===name&&x.namespaceURI===ns)}

export function one(el,name,ns=el.namespaceURI){
 const list=children(el,name,ns);if(list.length>1)fail("Excelの内部項目が重複しています。");return list[0]||null;
}

function requireChildren(el,allowed,ns=NS){
 if(Array.from(el.children).some(e=>e.namespaceURI!==ns||!allowed.includes(e.localName)))fail("読み取れない追加構造があります。通常のセル値にして取り込み直してください。");
}

export function truth(s){return s==="1"||s==="true"}

export function decodeExcelText(s){return cleanValue(s.replace(/_x([a-fA-F0-9]{4})_/g,(_,n)=>String.fromCharCode(parseInt(n,16))))}

export function richText(el){
 requireChildren(el,["t","r","rPh","phoneticPr"]);
 let result="";
 for(const c of Array.from(el.children)){
  if(c.localName==="t"){requireChildren(c,[]);result+=c.textContent}
  else if(c.localName==="r"){requireChildren(c,["rPr","t"]);const t=one(c,"t");if(t){requireChildren(t,[]);result+=t.textContent}}
 }
 return decodeExcelText(result)
}

const BUILTIN_NUMBER=new Set([1,2,3,4,37,38,39,40]);
const BUILTIN_DATE=new Set([14,15,16,17,22,27,28,29,30,31,36,50,51,54,57,58]);
const DATE_CODES=new Set([
 "m/d/yy","m/d/yyyy","mm/dd/yy","mm/dd/yyyy","yy/mm/dd","yyyy/mm/dd","yyyy/m/d",
 "yyyy-mm-dd","yyyy-m-d","yy-m-d","mm-dd-yy","d-mmm-yy","dd-mmm-yyyy","dd/mm/yyyy",
 "yyyy年m月d日","yyyy年mm月dd日","ge.m.d","ggge年m月d日",
 "yyyy/mm/dd h:mm:ss","yyyy/mm/dd hh:mm:ss","yyyy-mm-dd h:mm:ss","yyyy-mm-dd hh:mm:ss",
 "m/d/yy h:mm","m/d/yyyy h:mm"
]);

// Intentionally limited: never guess percentages, scaling, codes or literals.
export function numberFormatType(id,code){
 if(code===undefined){if(id===0)return "general";if(BUILTIN_NUMBER.has(id))return "number";if(BUILTIN_DATE.has(id))return "date";return "unsupported"}
 if(typeof code!=="string"||code.length>255)return "unsupported";
 let value=code.trim();
 if(/^general$/i.test(value))return "general";
 value=value.replace(/\[\$([$¥￥€£]?)-(?:409|411)\]/gi,(_,symbol)=>symbol);
 const date=value.toLowerCase().replace(/"([年月日])"/g,"$1").replace(/\\([-/.年月日])/g,"$1");
 if(DATE_CODES.has(date))return "date";
 value=value.replace(/\[(?:black|blue|cyan|green|magenta|red|white|yellow)\]/gi,"")
  .replace(/_[- ()]/g,"").replace(/\* /g,"")
  .replace(/"([$¥￥€£]|円)"/g,"$1").replace(/\\([$¥￥€£()\-])/g,"$1");
 const sections=value.split(";");if(sections.length>2||!sections.length)return "unsupported";
 const number=/^(?:[$¥￥€£円]\s*)?(?:0|#,##0)(?:\.[0#]{1,8})?(?:\s*[$¥￥€£円])?$/;
 const valid=sections.every((section,index)=>{
  let s=section.trim();
  if(index===1){
   s=s.replace(/^([$¥￥€£円])-/,"-$1");
   if(s.startsWith("-"))s=s.slice(1);
   else if(s.startsWith("(")&&s.endsWith(")"))s=s.slice(1,-1);
   else return false;
  }
  return (s.match(/[$¥￥€£円]/g)||[]).length<=1&&number.test(s.trim());
 });
 return valid?"number":"unsupported";
}

function uintAttribute(value,message){
 if(!/^\d{1,10}$/.test(value||"")||Number(value)>4294967295)fail(message);
 return Number(value);
}

function workbookStyles(parts,rels){
 const related=[...rels.values()].filter(r=>r.type===ODREL+"/styles");
 if(!related.length)return ["general"];
 if(related.length!==1||related[0].external||officePath(related[0].target,"xl/")!=="xl/styles.xml")fail("表示形式の関連情報が対応外です。");
 const root=xmlRoot(parts["xl/styles.xml"],NS,"styleSheet"),formats=new Map();
 const formatList=one(root,"numFmts");
 if(formatList){
  requireChildren(formatList,["numFmt"]);
  const entries=children(formatList,"numFmt");if(entries.length>4096)fail("表示形式の数が上限を超えています。");
  for(const e of entries){const id=uintAttribute(e.getAttribute("numFmtId"),"表示形式の番号が不正です。");if(formats.has(id)||!e.hasAttribute("formatCode"))fail("表示形式が重複または欠落しています。");formats.set(id,e.getAttribute("formatCode"))}
 }
 const baseRoot=one(root,"cellStyleXfs"),base=baseRoot?children(baseRoot,"xf"):[];
 const cellRoot=one(root,"cellXfs");if(!cellRoot)fail("セルの表示形式が見つかりません。");
 requireChildren(cellRoot,["xf"]);if(baseRoot)requireChildren(baseRoot,["xf"]);
 const xfs=children(cellRoot,"xf");if(!xfs.length||xfs.length>4096||base.length>4096)fail("セルの表示形式の数が対応外です。");
 const typeFor=xf=>{const id=xf.hasAttribute("numFmtId")?uintAttribute(xf.getAttribute("numFmtId"),"表示形式の番号が不正です。"):0;return numberFormatType(id,formats.get(id))};
 return xfs.map(xf=>{
  let inherited="general";
  if(xf.hasAttribute("xfId")){const id=uintAttribute(xf.getAttribute("xfId"),"基準の表示形式の番号が不正です。");if(!base[id])return "unsupported";inherited=typeFor(base[id])}
  const own=xf.hasAttribute("numFmtId")?typeFor(xf):inherited;
  const apply=xf.getAttribute("applyNumberFormat");
  if(apply!==null&&!["0","1","false","true"].includes(apply))return "unsupported";
  if((apply==="0"||apply==="false")&&own!==inherited)return "unsupported";
  if(apply===null&&inherited!=="general"&&own!==inherited)return "unsupported";
  return own;
 });
}

export function relationships(text){
 const root=xmlRoot(text,REL,"Relationships");
 const result=new Map();
 for(const e of children(root,"Relationship")){
  const id=e.getAttribute("Id"),type=e.getAttribute("Type"),target=e.getAttribute("Target"),external=e.getAttribute("TargetMode")==="External";
  if(!id||!type||!target||result.has(id))fail("Excelの関連情報が不正です。");
  result.set(id,{type,target,external});
 }
 return result;
}

export function officePath(target,base){
 if(target.includes("\\")||target.includes("%")||target.includes("#")||target.includes("?")||target.split("/").some(s=>s===".."||s==="."))fail("対応外のExcel内部パスです。");
 return target.startsWith("/")?target.slice(1):base+target;
}

export function openWorkbook(parts){
 const types=xmlRoot(parts["[Content_Types].xml"],CT,"Types");
 const wbType=children(types,"Override").filter(e=>e.getAttribute("PartName")==="/xl/workbook.xml");
 if(wbType.length!==1||wbType[0].getAttribute("ContentType")!=="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")fail("通常のxlsx以外には対応していません。");
 const rootRels=relationships(parts["_rels/.rels"]);
 const office=[...rootRels.values()].filter(r=>r.type===ODREL+"/officeDocument");
 if(office.length!==1||office[0].external||officePath(office[0].target,"")!=="xl/workbook.xml")fail("通常のxlsxのブック構造ではありません。");
 const root=xmlRoot(parts["xl/workbook.xml"],NS,"workbook");
 if(one(root,"externalReferences"))fail("外部参照のあるブックは対象外です。");
 const p=one(root,"workbookPr"),date1904=p?truth(p.getAttribute("date1904")):false;
 const rels=relationships(parts["xl/_rels/workbook.xml.rels"]);
 const styles=workbookStyles(parts,rels);
 let strings=[];const sr=[...rels.values()].filter(r=>r.type===ODREL+"/sharedStrings");
 if(sr.length){
  if(sr.length!==1||sr[0].external||officePath(sr[0].target,"xl/")!=="xl/sharedStrings.xml")fail("共有文字列の構造が対応外です。");
  const ss=xmlRoot(parts["xl/sharedStrings.xml"],NS,"sst");
  requireChildren(ss,["si"]);
  const si=children(ss,"si");if(si.length>LIMITS.cells)fail("共有文字列の数が上限を超えています。");
  strings=si.map(richText)
 }
 const list=one(root,"sheets");if(!list)fail("シートがありません。");
 requireChildren(list,["sheet"]);
 const all=children(list,"sheet");if(!all.length||all.length>100)fail("シート数の上限を確認してください。");
 const sheets=[],paths=new Set();let hidden=0,other=0;
 for(const s of all){
  if((s.getAttribute("state")||"visible")!=="visible"){hidden++;continue}
  const r=rels.get(s.getAttributeNS(ODREL,"id"));
  if(!r||r.external)fail("シートの関連情報を確認できません。");
  if(r.type!==ODREL+"/worksheet"){other++;continue}
  const path=officePath(r.target,"xl/");
  if(!/^xl\/worksheets\/[^/]+\.xml$/.test(path)||typeof parts[path]!=="string"||paths.has(path))fail("対応外のシート構造です。");
  paths.add(path);
  sheets.push({name:cleanValue(s.getAttribute("name")||"シート"),path});
 }
 if(!sheets.length)fail("表示されているワークシートがありません。");
 return {sheets,hidden,other,date1904,strings,styles,parts};
}

export function colIndex(ref,row){
 const m=ref.match(/^([A-Z]{1,3})([1-9]\d*)$/);
 if(!m||Number(m[2])!==row)fail("セル番地の形式が対応外です。");
 let n=0;for(const ch of m[1])n=n*26+ch.charCodeAt(0)-64;
 return n-1
}

export function readExcelCell(c,strings,styles=["general"],defaultStyle=0){
 requireChildren(c,["f","v","is"]);
 const type=c.getAttribute("t")||"n",f=one(c,"f"),v=one(c,"v"),inline=one(c,"is");
 if(!["inlineStr","s","str","n","d","b","e"].includes(type)||c.hasAttribute("vm")||c.hasAttribute("cm"))fail("対応していないセル形式があります。");
 if(f){requireChildren(f,[]);if(![null,"normal","shared"].includes(f.getAttribute("t")))fail("配列数式・データテーブル数式は未対応です。通常の値にして取り込み直してください。")}
 if(v)requireChildren(v,[]);
 if(f&&/\[/.test(f.textContent))fail("外部参照または構造化参照を含む数式は対象外です。");
 if((type==="inlineStr"&&(v||f))||(type!=="inlineStr"&&inline))fail("セル値の内部形式が一致しません。");
 if(type==="e")return cell("","error",Boolean(f));
 if(f&&(!v||v.textContent===""))return cell("","error",true);
 if(type==="inlineStr"){if(!inline)return cell("","blank",Boolean(f));return cell(richText(inline),"text",Boolean(f))}
 if(!v||v.textContent==="")return cell("","blank",Boolean(f));
 const raw=v.textContent;
 if(type==="s"){
  if(!/^\d+$/.test(raw)||Number(raw)>=strings.length)fail("共有文字列の番号が不正です。");
  return cell(strings[Number(raw)],"text",Boolean(f))
 }
 if(type==="str")return cell(decodeExcelText(raw),"text",Boolean(f));
 if(type==="n"){
  const style=c.hasAttribute("s")?uintAttribute(c.getAttribute("s"),"セルの表示形式の番号が不正です。"):defaultStyle;
  const numberFormat=styles[style];
  if(!["general","number","date"].includes(numberFormat))fail("数値に未対応の表示形式があります。百分率・桁縮小・ゼロ埋め・文字で置き換える書式などを通常の値に直してください。");
  return {...cell(raw,"number",Boolean(f)),numberFormat};
 }
 if(type==="d")return cell(raw,"date",Boolean(f));
 if(type==="b")return cell(raw,"bool",Boolean(f));
 fail("対応していないセル形式があります。");
}

export function readSheet(book,index,{flexible=false}={}){
 const sheet=book.sheets[index];if(!sheet)fail("シートを選択してください。");
 const root=xmlRoot(book.parts[sheet.path],NS,"worksheet");
 if(one(root,"mergeCells")||one(root,"autoFilter")||one(root,"tableParts"))fail("結合セル・フィルター・Excelテーブルのある書式は未対応です。通常の明細範囲にして取り込み直してください。");
 if(children(root,"conditionalFormatting").length||one(root,"extLst"))fail("条件付き書式・拡張書式のあるシートは未対応です。通常の値と表示形式にして取り込み直してください。");
 const cols=one(root,"cols");
 if(cols&&children(cols,"col").some(c=>truth(c.getAttribute("hidden"))))fail("非表示の列があります。Excelで表示してから取り込み直してください。");
 const columnStyles=new Map();
 if(cols){requireChildren(cols,["col"]);for(const c of children(cols,"col")){
  if(!c.hasAttribute("style"))continue;
  const start=uintAttribute(c.getAttribute("min"),"列の表示形式の範囲が不正です。"),end=uintAttribute(c.getAttribute("max"),"列の表示形式の範囲が不正です。"),style=uintAttribute(c.getAttribute("style"),"列の表示形式の番号が不正です。");
  if(start<1||start>end||end>16384)fail("列の表示形式の範囲が不正です。");
  for(let i=start-1;i<Math.min(end,LIMITS.cols);i++){if(columnStyles.has(i)&&columnStyles.get(i)!==style)fail("列の表示形式が重複しています。");columnStyles.set(i,style)}
 }}
 const sd=one(root,"sheetData");if(!sd)fail("表が見つかりません。");
 requireChildren(sd,["row"]);
 const rows=[];let last=0,nonempty=0;
 for(const re of children(sd,"row")){
  requireChildren(re,["c"]);
  if(truth(re.getAttribute("hidden")))fail("非表示の行があります。Excelで表示してから取り込み直してください。");
  const r=Number(re.getAttribute("r"));
  if(!Number.isInteger(r)||r<1||r<=last)fail("行番号の形式が対応外です。");
  last=r;const row=[],seen=new Set();
  const rowStyle=re.hasAttribute("s")?uintAttribute(re.getAttribute("s"),"行の表示形式の番号が不正です。"):null;
  for(const ce of children(re,"c")){
   const col=colIndex(ce.getAttribute("r")||"",r);
   if(seen.has(col))fail("セル番地が重複しています。");seen.add(col);
   const c=readExcelCell(ce,book.strings,book.styles,rowStyle??columnStyles.get(col)??0);
   if(c.value===""&&!c.formula&&c.kind!=="error")continue;
   if(r>LIMITS.rows+1||col>=LIMITS.cols||++nonempty>LIMITS.cells)fail("明細の行数・列数・セル数が上限を超えています。");
   row[col]=c;
  }
  if(row.length){
   if(r!==rows.length+1){if(!flexible)fail("見出しは1行目、明細は連続した行にしてください。");while(rows.length<r-1)rows.push([])}
   rows.push(Array.from({length:row.length},(_,i)=>row[i]||cell("","blank")))
  }
 }
 if(rows.length<(flexible?1:2))fail("見出しと明細行が必要です。");
 return {rows,date1904:book.date1904,format:"xlsx"};
}
