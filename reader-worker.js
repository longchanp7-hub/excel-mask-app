import {LIMITS,parseCSV} from './core.js';
import {readOfficeZIP} from './excel.js';
// Local parsing only. No network calls, telemetry or persistent storage.
self.onmessage=async ({data})=>{
 try {
  const {buffer,format}=data;
  if(!(buffer instanceof ArrayBuffer)||buffer.byteLength>LIMITS.file||!buffer.byteLength)throw new Error("5 MiB以内のファイルを選んでください。");
  const bytes=new Uint8Array(buffer);
  if(format==="csv"){
   let text;
   try{text=new TextDecoder("utf-8",{fatal:true}).decode(bytes)}catch{throw new Error("UTF-8のCSVに保存し直してください。")}
   self.postMessage({ok:true,format,table:parseCSV(text)});
  }else if(format==="xlsx"){
   const parts=await readOfficeZIP(bytes);
   self.postMessage({ok:true,format,parts});
  }else throw new Error("xlsxまたはCSVを選んでください。");
 }catch(e){self.postMessage({ok:false,message:e instanceof Error?e.message:"ファイルを読み取れませんでした。"});}
};
