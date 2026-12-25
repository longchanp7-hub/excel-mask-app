import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {webcrypto} from 'node:crypto';

// Execute the production article's pure functions, never DOM or a real spreadsheet.
const html=readFileSync(new URL('../mobile/index.html',import.meta.url),'utf8');
const fields=html.match(/const FIELDS=\[[\s\S]*?\];/)[0];
const csvLiteral=html.match(/^function csvLiteral\(s\).*$/m)[0];
const core=html.slice(html.indexOf('function buildMask('),html.indexOf('const state={id:0,'));
const M=new Function('crypto',fields+'\n'+csvLiteral+'\n'+core+'\nreturn {recognizeHeader,buildMask,makeAudit,compareAudit,checkRanking};')(webcrypto);
const clone=rows=>rows.map(r=>r.slice());
function job(rows,flags){
  const header=M.recognizeHeader(rows[0]);
  const {result,mapping}=M.buildMask(rows,flags,header);
  const audit=M.makeAudit(rows,result,header,flags,mapping);
  return {rows,flags,header,out:result,map:mapping,audit};
}
const headings=['利用日','利用先','利用金額','カード番号（下4桁）','通貨','架空の非標準見出し'];
assert.deepEqual(M.recognizeHeader(headings),[...headings.slice(0,5),null]);
assert.equal(M.recognizeHeader(['2026-12-25','架空A','100','1234','JPY']),null);
assert.equal(M.recognizeHeader(['日付','card last4','金額'])[1],'card last4');
const card=job([headings,['2026-12-25','架空A','100','1234','JPY','確認用A'],['2026-12-26','架空B','50','5678','円','確認用B']],[false,true,false,true,false,false]);
assert.equal(card.out[0][3],'カード番号（下4桁）');
assert.ok(card.out[0][5].startsWith('MASK_'));
assert.notEqual(card.out[1][3],'1234');
assert.equal(card.out[1][2],'100');
const q=M.compareAudit(card.audit.output,card.audit,false,card.flags);
assert.deepEqual([q.blocked,q.tokensChecked,q.checked,q.visibleChecked],[false,4,2,6]);
const bodyMasked=job(card.rows,[false,true,true,true,false,false]);
const maskedQ=M.compareAudit(bodyMasked.audit.output,bodyMasked.audit,false,bodyMasked.flags);
assert.deepEqual([maskedQ.blocked,maskedQ.tokensChecked,maskedQ.checked,maskedQ.visibleChecked],[false,6,0,6]);
const legacy={...card.audit,tracked:card.audit.tracked.map(({headerProtected,...c})=>({...c,protectedCell:c.protectedCell||headerProtected,visible:c.visible&&!headerProtected}))};
const legacyQ=M.compareAudit(card.audit.output,legacy,false,card.flags);
assert.deepEqual([legacyQ.blocked,legacyQ.tokensChecked,legacyQ.checked,legacyQ.visibleChecked],[false,4,2,6]);
const returned=[card.audit.output[0].concat('分析'),card.audit.output[2].concat('B'),card.audit.output[1].concat('A')];
assert.equal(M.compareAudit(returned,card.audit,false,card.flags).blocked,false);
let damaged=clone(returned);damaged[1][damaged[1].length-1]=card.out[1][1];
assert.equal(M.compareAudit(damaged,card.audit,false,card.flags).blocked,true);
damaged=clone(returned);damaged[1][2]='51';
assert.equal(M.compareAudit(damaged,card.audit,false,card.flags).blocked,true);
damaged=clone(returned);damaged[1][6]=damaged[2][6];
assert.equal(M.compareAudit(damaged,card.audit,false,card.flags).blocked,true);
const head=['集計種別','対象','合計','順位','照合ID'];
const anchor=card.audit.byKey.keys().next().value;
const weekday=[head,['曜日別','金','100','1',anchor],['曜日別','土','50','2',anchor]];
assert.deepEqual(M.checkRanking(weekday,card).out.slice(1),[['曜日別','金曜日','100','1'],['曜日別','土曜日','50','2']]);
const merchant=[head,['取引先別',card.out[1][1],'100','1',anchor],['取引先別',card.out[2][1],'50','2',anchor]];
assert.equal(M.checkRanking(merchant,card).out[1][1],'架空A');
const checkCurrency=(values,extra=false)=>{
  const rows=clone(card.rows);
  rows[1][4]=values[0];rows[2][4]=values[1];
  if(extra){rows[0].push('決済通貨');rows[1].push('JPY');rows[2].push('JPY');}
  const j=job(rows,card.flags.concat(extra?[false]:[]));
  const id=j.audit.byKey.keys().next().value;
  const output=[head,['曜日別','金','100','1',id],['曜日別','土','50','2',id]];
  return ()=>M.checkRanking(output,j);
};
for(const values of [['JPY','USD'],['USD','USD'],['JPY',''],['JPY','EUR']])assert.throws(checkCurrency(values),/通貨/);
assert.throws(checkCurrency(['JPY','JPY'],true),/通貨列/);
const wrongTotal=clone(weekday);wrongTotal[1][2]='101';
assert.throws(()=>M.checkRanking(wrongTotal,card),/一致しません/);
console.log('Mobile financial headers, exclusive audit counts, legacy row IDs, mixed-currency refusal and rankings passed');
