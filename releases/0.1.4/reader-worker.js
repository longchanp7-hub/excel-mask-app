import {LIMITS,parseCSVFile} from './core.js';
import {readOfficeZIP} from './excel.js';
import {decodeCSV} from './csv-encoding.js';
import {parseFlexibleCSV} from './generic.js';
// Local parsing only. No network calls, telemetry or persistent storage.
self.onmessage=async ({data})=>{
 try {
  const {buffer,format}=data;
  if(!(buffer instanceof ArrayBuffer)||buffer.byteLength>LIMITS.file||!buffer.byteLength)throw new Error("5 MiB以内のファイルを選んでください。");
  const bytes=new Uint8Array(buffer);
  if(format==="csv"){
   const {text,encoding}=decodeCSV(bytes);
   let table;
   try{table=parseCSVFile(text)}catch(e){
    if(!e.message.includes("対応する見出しを確認できません"))throw new Error("文字コード："+encoding+"／"+e.message);
    try{const candidates=parseFlexibleCSV(text);self.postMessage({ok:true,format,encoding,candidates});return}catch(err){throw new Error("文字コード："+encoding+"／"+err.message)}
   }
   self.postMessage({ok:true,format,encoding,table});
  }else if(format==="xlsx"){
   const parts=await readOfficeZIP(bytes);
   self.postMessage({ok:true,format,parts});
  }else throw new Error("xlsxまたはCSVを選んでください。");
 }catch(e){self.postMessage({ok:false,message:e instanceof Error?e.message:"ファイルを読み取れませんでした。"});}
};
