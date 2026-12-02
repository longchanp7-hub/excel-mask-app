// Decode locally using standard browser decoders. No network or storage.
import {LIMITS} from './core.js';
const ERROR="CSVの文字コードを判別できません。UTF-8、Shift-JIS（CP932）、UTF-16のCSVを選んでください。";
function starts(bytes,signature){return signature.every((b,i)=>bytes[i]===b)}
function validated(text,encoding){
 if(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f\ufffd]/.test(text))throw new Error(ERROR);
 return {text,encoding};
}
function strict(bytes,codec,encoding){return validated(new TextDecoder(codec,{fatal:true}).decode(bytes),encoding)}
export function decodeCSV(bytes){
 if(!(bytes instanceof Uint8Array)||!bytes.length||bytes.length>LIMITS.file)throw new Error("5 MiB以内の空でないCSVを選んでください。");
 try{
  if(starts(bytes,[255,254,0,0])||starts(bytes,[0,0,254,255]))throw new Error(ERROR);
  // An explicit BOM is authoritative; never fall back if its data is malformed.
  if(starts(bytes,[239,187,191]))return strict(bytes.subarray(3),"utf-8","UTF-8（BOM付き）");
  if(starts(bytes,[255,254]))return strict(bytes.subarray(2),"utf-16le","UTF-16 LE");
  if(starts(bytes,[254,255]))return strict(bytes.subarray(2),"utf-16be","UTF-16 BE");
  if(bytes.includes(0)){
   if(bytes.length%2)throw new Error(ERROR);
   let le=0,be=0;const delim=b=>b===44||b===9||b===59||b===13||b===10;
   for(let i=0;i<bytes.length;i+=2){
    if(delim(bytes[i])&&bytes[i+1]===0)le++;
    if(bytes[i]===0&&delim(bytes[i+1]))be++;
   }
   if(le>=2&&le>=3*be)return strict(bytes,"utf-16le","UTF-16 LE（BOMなし）");
   if(be>=2&&be>=3*le)return strict(bytes,"utf-16be","UTF-16 BE（BOMなし）");
   throw new Error(ERROR);
  }
  // UTF-8 priority for BOM-less strings valid in both encodings.
  let utf8;
  try{utf8=new TextDecoder("utf-8",{fatal:true}).decode(bytes)}catch{}
  if(utf8!==undefined)return validated(utf8,"UTF-8");
  return strict(bytes,"shift_jis","Shift-JIS（CP932）");
 }catch{throw new Error(ERROR)}
}
