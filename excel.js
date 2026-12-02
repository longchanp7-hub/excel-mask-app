import {LIMITS,fail,cell,cleanValue} from './core.js';
const NS="http://schemas.openxmlformats.org/spreadsheetml/2006/main", REL="http://schemas.openxmlformats.org/package/2006/relationships", ODREL="http://schemas.openxmlformats.org/officeDocument/2006/relationships", CT="http://schemas.openxmlformats.org/package/2006/content-types";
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
 const want=(s)=>s==="[Content_Types].xml"||s==="_rels/.rels"||s==="xl/workbook.xml"||s==="xl/_rels/workbook.xml.rels"||s==="xl/sharedStrings.xml"||/^xl\/worksheets\/[^/]+\.xml$/.test(s);
 const parts={};let actual=0;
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
  parts[name]=decode(value);
 }
 for(const key of ["[Content_Types].xml","_rels/.rels","xl/workbook.xml","xl/_rels/workbook.xml.rels"])if(typeof parts[key]!=="string")fail("通常のxlsxの内部構造ではありません。");
 return parts;
}

export function xmlRoot(text,ns,local){
 if(typeof text!=="string"||!text.length||text.length>LIMITS.xml||/<!\s*(?:DOCTYPE|ENTITY)|<\?xml-stylesheet/i.test(text))fail("対応外または危険なXML構造です。");
 const doc=new DOMParser().parseFromString(text,"application/xml");
 const root=doc.documentElement;
 if(doc.getElementsByTagNameNS("*","parsererror").length||root.namespaceURI!==ns||root.localName!==local)fail("Excelの内部XMLを確認できません。");
 return root
}

export function children(el,name,ns=el.namespaceURI){return Array.from(el.children).filter(x=>x.localName===name&&x.namespaceURI===ns)}

export function one(el,name,ns=el.namespaceURI){
 const list=children(el,name,ns);if(list.length>1)fail("Excelの内部項目が重複しています。");return list[0]||null;
}

export function truth(s){return s==="1"||s==="true"}

export function decodeExcelText(s){return cleanValue(s.replace(/_x([a-fA-F0-9]{4})_/g,(_,n)=>String.fromCharCode(parseInt(n,16))))}

export function richText(el){
 let result="";
 for(const c of Array.from(el.children)){
  if(c.namespaceURI!==NS)continue;
  if(c.localName==="t")result+=c.textContent;
  else if(c.localName==="r"){const t=one(c,"t");if(t)result+=t.textContent}
 }
 return decodeExcelText(result)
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
 let strings=[];const sr=[...rels.values()].filter(r=>r.type===ODREL+"/sharedStrings");
 if(sr.length){
  if(sr.length!==1||sr[0].external||officePath(sr[0].target,"xl/")!=="xl/sharedStrings.xml")fail("共有文字列の構造が対応外です。");
  const ss=xmlRoot(parts["xl/sharedStrings.xml"],NS,"sst");
  const si=children(ss,"si");if(si.length>LIMITS.cells)fail("共有文字列の数が上限を超えています。");
  strings=si.map(richText)
 }
 const list=one(root,"sheets");if(!list)fail("シートがありません。");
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
 return {sheets,hidden,other,date1904,strings,parts};
}

export function colIndex(ref,row){
 const m=ref.match(/^([A-Z]{1,3})([1-9]\d*)$/);
 if(!m||Number(m[2])!==row)fail("セル番地の形式が対応外です。");
 let n=0;for(const ch of m[1])n=n*26+ch.charCodeAt(0)-64;
 return n-1
}

export function readExcelCell(c,strings){
 const type=c.getAttribute("t")||"n",f=one(c,"f"),v=one(c,"v"),inline=one(c,"is");
 if(f&&/\[/.test(f.textContent))fail("外部参照または構造化参照を含む数式は対象外です。");
 if(f&&(!v||v.textContent===""))return cell("","error",true);
 if(type==="inlineStr"){if(!inline)return cell("","blank",Boolean(f));return cell(richText(inline),"text",Boolean(f))}
 if(!v||v.textContent==="")return cell("","blank",Boolean(f));
 const raw=v.textContent;
 if(type==="s"){
  if(!/^\d+$/.test(raw)||Number(raw)>=strings.length)fail("共有文字列の番号が不正です。");
  return cell(strings[Number(raw)],"text",Boolean(f))
 }
 if(type==="str")return cell(decodeExcelText(raw),"text",Boolean(f));
 if(type==="n")return cell(raw,"number",Boolean(f));
 if(type==="d")return cell(raw,"date",Boolean(f));
 if(type==="b")return cell(raw,"bool",Boolean(f));
 if(type==="e")return cell("","error",Boolean(f));
 fail("対応していないセル形式があります。");
}

export function readSheet(book,index){
 const sheet=book.sheets[index];if(!sheet)fail("シートを選択してください。");
 const root=xmlRoot(book.parts[sheet.path],NS,"worksheet");
 if(one(root,"mergeCells")||one(root,"autoFilter")||one(root,"tableParts"))fail("結合セル・フィルター・Excelテーブルのある書式は未対応です。通常の明細範囲にして取り込み直してください。");
 const cols=one(root,"cols");
 if(cols&&children(cols,"col").some(c=>truth(c.getAttribute("hidden"))))fail("非表示の列があります。Excelで表示してから取り込み直してください。");
 const sd=one(root,"sheetData");if(!sd)fail("表が見つかりません。");
 const rows=[];let last=0,nonempty=0;
 for(const re of children(sd,"row")){
  if(truth(re.getAttribute("hidden")))fail("非表示の行があります。Excelで表示してから取り込み直してください。");
  const r=Number(re.getAttribute("r"));
  if(!Number.isInteger(r)||r<1||r<=last)fail("行番号の形式が対応外です。");
  last=r;const row=[],seen=new Set();
  for(const ce of children(re,"c")){
   const col=colIndex(ce.getAttribute("r")||"",r);
   if(seen.has(col))fail("セル番地が重複しています。");seen.add(col);
   const c=readExcelCell(ce,book.strings);
   if(c.value===""&&!c.formula&&c.kind!=="error")continue;
   if(r>LIMITS.rows+1||col>=LIMITS.cols||++nonempty>LIMITS.cells)fail("明細の行数・列数・セル数が上限を超えています。");
   row[col]=c;
  }
  if(row.length){
   if(r!==rows.length+1)fail("見出しは1行目、明細は連続した行にしてください。");
   rows.push(Array.from({length:row.length},(_,i)=>row[i]||cell("","blank")))
  }
 }
 if(rows.length<2)fail("見出しと明細行が必要です。");
 return {rows,date1904:book.date1904,format:"xlsx"};
}
