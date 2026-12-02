import {LIMITS,TASKS,parseCSV,makeJob,setDecision,reviewColumn,getCellOutput,reviewCount,buildOutput,restore} from './core.js';
import {openWorkbook,readSheet} from './excel.js';
const $=id=>document.getElementById(id);
const main=$("main"),picker=$("pick"),add=$("add"),end=$("end"),composer=$("composer");
const SAMPLE="日付,取引先,品目,数量,単価,金額,担当者,備考,カード番号\n2026-11-01,架空みどり商事,試作品A,2,1250,2500,架空担当一,納品済,0000000000000000\n2026-11-02,架空みどり商事,試作品A,3,1250,3750,架空担当一,,0000000000000000\n2026-11-03,架空あお産業,試作品B,1,800,800,架空担当二,確認待ち,1111111111111111\n";
let state={stage:"idle",message:"",job:null,book:null,output:null,approved:null,page:0,selected:null,task:"summary",answer:"",result:null,sheetInfo:""};
let worker=null,timer=null,generation=0,installEvent=null;
const PAGE=20;
function el(tag,cls,text){const n=document.createElement(tag);if(cls)n.className=cls;if(text!==undefined)n.textContent=text;if(tag==="textarea"){n.spellcheck=false;n.autocomplete="off";n.setAttribute("autocapitalize","off")}return n}
function append(parent,...items){for(const x of items)if(x)parent.append(x);return parent}
function btn(text,fn,cls="",id=""){const b=el("button",cls,text);b.type="button";if(id)b.id=id;b.addEventListener("click",fn);return b}
function panel(title,cls=""){const p=el("section","panel "+cls);if(title)p.append(el("h2","",title));return p}
function msg(text,kind=""){return el("div","notice "+kind,text)}
function help(text){return el("p","muted",text)}
function setError(message){state.message=message;render()}
function stopRead(){generation++;if(timer){clearTimeout(timer);timer=null}if(worker){worker.terminate();worker=null}}
function clearWork(){stopRead();picker.value="";state={stage:"idle",message:"",job:null,book:null,output:null,approved:null,page:0,selected:null,task:"summary",answer:"",result:null,sheetInfo:""};main.replaceChildren()}
function hasWork(){return state.stage!=="idle"}
function clearConfirmed(){if(hasWork()&&!confirm("現在の作業と名称の対応表を消します。元の名称への復元はできなくなります。よろしいですか？"))return false;clearWork();return true}
function failImport(message){clearWork();state.message=message;render()}
function randomId(){return Array.from(crypto.getRandomValues(new Uint8Array(16)),v=>v.toString(16).padStart(2,"0")).join("").toUpperCase()}
function beginJob(table,info=""){try{state.job=makeJob(table,randomId());state.book=null;state.stage="review";state.sheetInfo=info;state.message="";state.page=0;state.selected=null;state.task="summary";render()}catch(e){failImport(e.message||"表を読み取れませんでした。")}}
function pickSheet(i){
 try{
  const book=state.book;
  const info="選択した表示シート1枚のみ処理"+(book.hidden?"／非表示シート "+book.hidden+"枚を除外":"")+(book.other?"／その他 "+book.other+"枚を除外":"");
  beginJob(readSheet(book,i),info);
 }catch(e){failImport(e.message||"シートを読み取れませんでした。")}
}
async function readFile(file){
 if(!file)return;
 if(hasWork()&&!clearConfirmed())return;
 clearWork();
 const ext=(file.name.split(".").pop()||"").toLowerCase();
 if(!["xlsx","csv"].includes(ext)){failImport("xlsxまたはCSVファイルを選んでください。");return}
 if(!file.size||file.size>LIMITS.file){failImport("5 MiB以内の空でないファイルを選んでください。");return}
 state.stage="loading";render();const stamp=++generation;
 try{
  const buffer=await file.arrayBuffer();if(stamp!==generation)return;
  worker=new Worker(new URL("./reader-worker.js",import.meta.url),{type:"module",name:"excel-mask-local-reader"});
  timer=setTimeout(()=>{if(stamp===generation)failImport("読み込み時間の上限を超えました。ファイルを小さく分けてください。")},LIMITS.ms);
  worker.onerror=()=>{if(stamp===generation)failImport("読み込みに失敗しました。書式またはブラウザを確認してください。")};
  worker.onmessage=({data})=>{
   if(stamp!==generation)return;stopRead();
   if(!data.ok){failImport(data.message||"読み込みに失敗しました。");return}
   if(data.format==="csv"){const t=data.table;beginJob(t,"CSVの表1件のみ処理／文字コード："+data.encoding+"／区切り："+t.delimiter+(t.adjustedRows?"／非標準の引用符等を補正した行："+t.adjustedRows+"件（該当明細の数値・日付は要確認）":""));return}
   try{state.book=openWorkbook(data.parts);state.stage="sheet";if(state.book.sheets.length===1)pickSheet(0);else render()}
   catch(e){failImport(e.message||"Excelの書式を確認してください。")}
  };
  worker.postMessage({buffer,format:ext},[buffer])
 }catch{if(stamp===generation)failImport("ファイルを読み取れませんでした。")}
}
function showIdle(){
 const section=el("section","welcome");
 append(section,el("div","welcome-mark","✓"),el("h1","","機密情報を伏せて、AIへ。"),el("p","","ExcelやCSVを追加してください。会社名や品目を仮名にし、確認したデータだけをChatGPTへ渡せます。"));
 const quick=el("div","quick");
 quick.append(btn("架空サンプルで試す",()=>beginJob(parseCSV(SAMPLE),"架空の納品・仕入明細"),"","sample"));
 quick.append(btn("対応する書式を見る",()=>{const p=panel("初期版の対応書式","soft");append(p,el("p","","1行目に「日付・取引先・品目・数量・金額」がある納品・仕入明細。単価・担当者・備考などは追加できます。"),help("xlsx、CSV（UTF-8・Shift-JIS／CP932・UTF-16）、5 MiBまで。CSVは文字コードとカンマ・タブ・セミコロン区切りを自動判別します。引用符の非標準表記は限定的に補正し、該当明細の数値・日付を要確認にします。表示された文字コードと原文を確認してください。合計行・結合セル・非表示行列・フィルター・写真・PDFは未対応です。現在は架空の書式で検証中です。"),btn("閉じる",()=>p.remove()));section.append(p)}));
 append(section,quick,el("p","fine","元データと名称の対応表は作業中のメモリだけで扱います。名前を伏せても数値や取引の特徴から情報を推測される可能性があります。"));
 main.append(section)
}
function showLoading(){const p=panel("ファイルを読み込んでいます");append(p,help("端末の中で処理しています。"),btn("取り消す",()=>{clearWork();render()},"","cancel-read"));main.append(p)}
function showSheets(){
 const p=panel("処理するシートを選ぶ");
 append(p,help("この端末で表示されているシート名です。選択した1枚だけを処理します。"));
 if(state.book.hidden||state.book.other)p.append(msg("非表示・ワークシート以外のシート "+(state.book.hidden+state.book.other)+"枚は処理しません。"));
 state.book.sheets.forEach((s,i)=>p.append(btn(s.name,()=>pickSheet(i),"wide")));
 main.append(p)
}
function nextReview(){
 const job=state.job;
 for(let r=0;r<job.data.length;r++)for(let c=0;c<job.cols.length;c++)if(job.data[r][c].decision==="review"){state.selected={r,c};state.page=Math.floor(r/PAGE);render();$("cell-detail")?.scrollIntoView({block:"nearest"});return}
}
function shortMask(token){const m=token?.match(/:([A-Z]+):(\d+)\]\]$/);return m?({ORG:"会社",ITEM:"商品",PERSON:"担当者",ID:"識別子",OTHER:"仮名"}[m[1]]||"仮名")+m[2]:token}
function showReview(){
 const job=state.job,count=reviewCount(job);
 const p=panel("加工したデータを確認");
 append(p,help(state.sheetInfo),el("p","","会社名・品目名などを自動で伏せました。赤い箇所は「伏せる・残す・除外」から選んでください。"));
 if(state.sheetInfo.includes("シート"))p.append(help("数値にはExcelに保存された値を使います。表示だけの小数点以下の丸めは反映しません。"));
 const counts=el("div","counts");append(counts,el("span","chip",job.data.length+"行"),el("span","chip",job.cols.length+"列"),el("span",count?"chip red":"chip","要確認 "+count+"件"));p.append(counts);
 if(count){
  p.append(btn("次の要確認へ",nextReview,"danger","next-review"));
  const list=el("div","review-list");
  job.cols.forEach(col=>{
   const n=job.data.reduce((sum,row)=>sum+(row[col.index].decision==="review"?1:0),0);if(!n)return;
   const row=el("div","review-row");row.append(el("span","grow",col.original+"： "+n+"件"));
   for(const [label,decision] of [["まとめて伏せる","mask"],["まとめて除外","omit"],["まとめて残す","keep"]]){
    const b=btn(label,()=>{if(decision==="keep"&&!confirm("この列の要確認値 "+n+"件を外部AIに渡せる形で残しますか？"))return;reviewColumn(job,col.index,decision);state.message="";render()},decision==="keep"?"danger":"");
    b.dataset.col=String(col.index);b.dataset.decision=decision;row.append(b)
   }
   list.append(row)
  });p.append(list)
 }else p.append(msg("要確認箇所の処理が済みました。最後にコピーする全文を確認してください。"));
 const wrap=el("div","table-wrap");wrap.tabIndex=0;wrap.setAttribute("aria-label","加工後の表");
 const table=el("table"),thead=el("thead"),hr=el("tr");hr.append(el("th","","行"));
 job.cols.forEach(col=>{const th=el("th","",col.original);th.scope="col";if(col.original!==col.label)th.append(el("div","muted","出力： "+col.label));hr.append(th)});thead.append(hr);table.append(thead);
 const body=el("tbody"),start=state.page*PAGE,stop=Math.min(job.data.length,start+PAGE);
 for(let r=start;r<stop;r++){const tr=el("tr");tr.append(el("td","",String(r+1)));
  job.data[r].forEach((c,i)=>{
   const td=el("td"),out=getCellOutput(job,c);
   const value=c.decision==="review"?("要確認："+(c.value||"（空欄）")):c.decision==="omit"?"除外":c.decision==="mask"?(shortMask(out)||"（空欄）"):(out||"（空欄）");
   const chosen=state.selected?.r===r&&state.selected?.c===i;
   const b=btn(value,()=>{state.selected={r,c:i};render();$("cell-detail")?.focus();$("cell-detail")?.scrollIntoView({block:"nearest"})},"cell "+(c.decision==="mask"?"masked":c.decision)+(chosen?" chosen":""));
   b.setAttribute("aria-label",(r+1)+"行 "+job.cols[i].original+" "+value);b.dataset.row=String(r);b.dataset.cell=String(i);td.append(b);tr.append(td)
  });body.append(tr)
 }
 table.append(body);wrap.append(table);p.append(wrap);
 p.append(help("表では仮名を短く表示しています。セルを押すと原文と処理方法を確認できます。"));
 if(job.data.length>PAGE){const nav=el("div","row between");const prev=btn("前へ",()=>{state.page--;render()});prev.disabled=state.page===0;const next=btn("次へ",()=>{state.page++;render()});next.disabled=stop===job.data.length;append(nav,prev,el("span","muted",(start+1)+"–"+stop+" / "+job.data.length+"行"),next);p.append(nav)}
 main.append(p);
 if(state.selected){
  const {r,c:i}=state.selected,cell=job.data[r][i],col=job.cols[i];
  const d=panel((r+1)+"行目・"+col.original,"soft");d.id="cell-detail";d.tabIndex=-1;
  append(d,help("端末内の元の値"+(cell.formula?"（保存済みの数式結果）":"")),el("div","detail-value",cell.value||"（空欄）"),help(cell.reason||"必要に応じて処理を変更できます。"));
  const actions=el("div","row");
  for(const [label,decision] of [["伏せる","mask"],["残す（外部に渡す）","keep"],["除外","omit"]]){
   const b=btn(label,()=>{if(decision==="keep"&&cell.decision!=="keep"&&!confirm("この値を加工せず外部AIに渡せる形に残しますか？"))return;setDecision(job,r,i,decision);state.message="";render();$("cell-detail")?.focus()},cell.decision===decision?"primary":"");
   actions.append(b)
  }
  append(actions,btn("閉じる",()=>{state.selected=null;render()}));d.append(actions);main.append(d)
 }
 const send=panel("ChatGPTへ渡す内容");
 const label=el("label","","分析したいこと");label.htmlFor="task";const select=el("select");select.id="task";
 TASKS.forEach(t=>{const o=el("option","",t.label);o.value=t.id;select.append(o)});select.value=state.task;select.addEventListener("change",()=>{state.task=select.value;render()});append(send,label,select);
 state.output=null;
 if(count){send.append(msg("要確認 "+count+"件が残っています。確認が済むまでコピーできません。","error"));const disabled=btn("承認してコピー",()=>{},"primary wide","approve");disabled.disabled=true;send.append(disabled);main.append(send);return}
 try{state.output=buildOutput(job,state.task)}catch(e){send.append(msg(e.message||"出力を作成できませんでした。","error"));main.append(send);return}
 append(send,help("この全文だけをコピーします。ファイル名・対応表は含みません。数値や取引の特徴も確認してください。"));
 const preview=el("textarea","preview");preview.id="preview";preview.readOnly=true;preview.rows=8;preview.value=state.output.text;preview.setAttribute("aria-label","実際にコピーされる全文");send.append(preview);
 const check=el("label","check"),checkbox=el("input");checkbox.type="checkbox";checkbox.id="approve-check";check.append(checkbox,el("span","","コピーする全文を確認しました。加工後のデータをChatGPTに渡してよいです。"));send.append(check);
 const approve=btn("承認してコピー",approveCopy,"primary wide","approve");approve.disabled=true;checkbox.addEventListener("change",()=>{approve.disabled=!checkbox.checked});send.append(approve);
 main.append(send)
}
async function clipboard(text){if(!navigator.clipboard?.writeText)throw Error("clipboard");await navigator.clipboard.writeText(text)}
async function approveCopy(){
 const snapshot=state.output;if(!snapshot||reviewCount(state.job)||!$("approve-check")?.checked)return;
 state.approved=snapshot;state.stage="copying";state.message="";
 let promise;try{promise=clipboard(snapshot.text)}catch{promise=Promise.reject(Error("clipboard"))}
 render();
 try{await promise;if(state.approved!==snapshot)return;state.stage="answer";state.message="";render()}
 catch{if(state.approved!==snapshot)return;state.stage="manual";state.message="自動コピーできませんでした。下の加工済みテキストを手動でコピーしてください。";render()}
}
function showCopying(){const p=panel("コピーしています");p.append(help("コピーが完了するまで画面を開いてください。"));main.append(p)}
function showManual(){
 const p=panel("手動でコピー","warning"),t=el("textarea","preview");t.readOnly=true;t.value=state.approved.text;t.id="manual-copy";t.rows=8;
 append(p,help("この欄は承認済みの加工データだけです。"),t,btn("全文を選択",()=>{t.focus();t.select()}),btn("手動でコピーできたので次へ",()=>{state.stage="answer";state.message="";render()},"primary wide","manual-done"));main.append(p)
}
function showAnswer(){
 const p=panel("ChatGPTで分析");
 append(p,msg("承認済みのデータをChatGPTに貼り付けてください。"),help("この画面を閉じずに残してください。再読み込み・端末のメモリ不足などで対応表を失うと、復元できません。"));
 const row=el("div","row");const link=el("a","link-button","ChatGPTを開く");link.href="https://chatgpt.com/";link.target="_blank";link.rel="noopener noreferrer";
 append(row,link,btn("加工データを再コピー",async()=>{const snap=state.approved;try{await clipboard(snap.text);if(state.approved===snap){state.message="加工データをコピーしました。";render()}}catch{if(state.approved===snap){state.stage="manual";state.message="コピーできませんでした。手動でコピーしてください。";render()}}}));p.append(row);main.append(p);
 const answerPanel=panel("AIの回答を貼り付け");
 const label=el("label","","ChatGPTの回答");label.htmlFor="answer";const text=el("textarea");text.id="answer";text.placeholder="ここに回答を貼り付けてください";text.rows=7;text.value=state.answer;
 const inputMessage=msg("","error");inputMessage.id="answer-error";inputMessage.hidden=true;inputMessage.setAttribute("role","alert");text.setAttribute("aria-describedby","answer-error");
 const lengthMessage="回答は25万文字までです。途中を省略せず、回答を分けて貼り付けてください。";
 const restoreButton=btn("名称を元に戻す",()=>{try{state.answer=text.value;state.result=restore(state.answer,state.approved.map);state.stage="result";state.message="";render();$("result-panel")?.scrollIntoView({block:"start"})}catch(e){setError(e.message||"復元できませんでした。")}},"primary wide","restore");
 function validateAnswer(){const over=text.value.length>LIMITS.answer;restoreButton.disabled=over||!text.value.trim();inputMessage.textContent=over?lengthMessage:"";inputMessage.hidden=!over;text.setAttribute("aria-invalid",String(over))}
 validateAnswer();
 text.addEventListener("paste",e=>{
  const incoming=e.clipboardData?.getData("text/plain");if(typeof incoming!=="string")return;
  const length=text.value.length-(text.selectionEnd-text.selectionStart)+incoming.replace(/\r\n?/g,"\n").length;
  if(length>LIMITS.answer){e.preventDefault();inputMessage.textContent="貼り付けを中止しました。"+lengthMessage;inputMessage.hidden=false}
 });
 text.addEventListener("input",()=>{state.answer=text.value;state.result=null;validateAnswer();$("result-panel")?.remove()});
 append(answerPanel,label,text,inputMessage,restoreButton);main.append(answerPanel);
 if(state.result)showResult()
}
function showResult(){
 const r=state.result,p=panel("復元した結果");p.id="result-panel";
 append(p,msg("名称の置換 "+r.restored+"件／検出できた不明な仮名 "+r.unknown+"件",r.unknown||!r.restored?"error":""),help("AIが仮名を消したり書き換えたりした部分は復元できない場合があります。AIの数値・結論の正しさは別途確認してください。"));
 const text=el("textarea");text.id="result";text.readOnly=true;text.rows=9;text.value=r.text;text.setAttribute("aria-label","実名を含む復元結果");p.append(text);
 append(p,help("以下の操作では実名を含む結果が端末のクリップボードまたは保存ファイルに残ります。"),btn("実名を含む結果をコピー",async()=>{const result=state.result;try{await clipboard(result.text);if(state.result===result){$("result-status").textContent="実名を含む結果をコピーしました。"}}catch{if(state.result===result){text.focus();text.select();$("result-status").textContent="自動コピーできませんでした。選択した結果を手動でコピーしてください。"}}},"","copy-result"),btn("実名を含む結果をテキスト保存",()=>{const url=URL.createObjectURL(new Blob([r.text],{type:"text/plain;charset=utf-8"}));const a=el("a");a.href=url;a.download="復元結果.txt";document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1000)},"","save-result"));
 const status=el("p","muted");status.id="result-status";status.setAttribute("role","status");p.append(status);main.append(p)
}
function render(){
 main.replaceChildren();
 const stage=state.stage;end.hidden=stage==="idle";composer.hidden=stage!=="idle";add.disabled=stage==="loading";
 for(const [i,id] of [[1,"step1"],[2,"step2"],[3,"step3"]])$(id).classList.toggle("active",i===(["idle","loading","sheet"].includes(stage)?1:["review","copying","manual"].includes(stage)?2:3));
 if(state.message)main.append(msg(state.message,stage==="answer"?"":"error"));
 if(stage==="idle")showIdle();else if(stage==="loading")showLoading();else if(stage==="sheet")showSheets();else if(stage==="review")showReview();else if(stage==="copying")showCopying();else if(stage==="manual")showManual();else showAnswer();
}
add.addEventListener("click",()=>{picker.value="";picker.click()});
picker.addEventListener("change",()=>{const file=picker.files?.[0];picker.value="";if(file)readFile(file)});
end.addEventListener("click",()=>{if(clearConfirmed())render()});
window.addEventListener("beforeunload",e=>{if(hasWork()){e.preventDefault();e.returnValue=""}});
window.addEventListener("pagehide",()=>{clearWork()});
window.addEventListener("pageshow",e=>{if(e.persisted){clearWork();render()}});
window.addEventListener("beforeinstallprompt",e=>{e.preventDefault();installEvent=e});
$("install").addEventListener("click",async()=>{
 if(installEvent){const prompt=installEvent;installEvent=null;try{await prompt.prompt();return}catch{}}
 const p=panel("アプリとして使う","soft");p.id="install-guide";
 if($("install-guide")){$("install-guide").remove();return}
 append(p,el("p","","Windows・Android：ChromeまたはEdgeのメニューで「アプリをインストール」または「ホーム画面に追加」を選びます。"),el("p","","iPhone：Safariで開き、共有メニューから「ホーム画面に追加」を選びます。LINE内のブラウザでは、先に通常のブラウザで開いてください。"),help("ブラウザによって表示される項目が異なります。インストールしなくても、このURLのまま使用できます。"),btn("閉じる",()=>p.remove()));
 main.prepend(p)
});
function updateNotice(){const n=$("update");n.hidden=false;n.textContent="新しい版があります。現在の作業を終え、すべてのExcelマスク画面を閉じて開き直すと更新されます。"}
if("serviceWorker" in navigator){
 navigator.serviceWorker.register("./sw.js",{scope:"./",updateViaCache:"none"}).then(reg=>{
  if(reg.waiting&&navigator.serviceWorker.controller)updateNotice();
  reg.addEventListener("updatefound",()=>{const w=reg.installing;if(w)w.addEventListener("statechange",()=>{if(w.state==="installed"&&navigator.serviceWorker.controller)updateNotice()})});
  reg.update().catch(()=>{});
 }).catch(()=>{const n=$("update");n.hidden=false;n.textContent="アプリのインストール・更新機能を利用できない環境です。通常のブラウザ画面で使用できます。"})
}
render();
