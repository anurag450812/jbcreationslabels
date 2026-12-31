const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const source = fs.readFileSync(path.join(__dirname,'..','google-apps-script.js'),'utf8');
const marker='// Read-only POD buffer advice.';
const code=source.slice(source.lastIndexOf(marker));
const zone='Asia/Kolkata';
const dateKey=(date,timeZone)=>new Intl.DateTimeFormat('en-CA',{timeZone,year:'numeric',month:'2-digit',day:'2-digit'}).format(date);
const ctx={Utilities:{formatDate:dateKey},Logger:{log:()=>{}},Date,Number,Object,Array,String,Math,RegExp,isFinite,isNaN,console};
vm.createContext(ctx);
vm.runInContext(code,ctx);
const extra=ctx.podComputeExtra_;
for (const [counts,actual,expected] of [
 [[2,2,2,2],2,2],[[1,1,1,1],1,1],[[2,2,2,2],1,1],
 [[0,0,0,4],4,0],[[4,4,2,2],4,0],[[3,3,1,2],4,0],
 [[2,2,1,2],4,1],[[1,0,1,2],2,1],[[1,0,0,1],2,0],
 [[1,1,1,0],2,0],[[1,1,null,1],2,0],[[2,2,2],2,0]
]) assert.equal(extra(counts,actual),expected,JSON.stringify({counts,actual}));
const today=dateKey(new Date(),zone);
const days=[4,3,2,1].map(n=>new Date(new Date(today+'T00:00:00Z').getTime()-n*86400000));
function makeSheet(rows){return {getLastRow:()=>rows.length+1,getRange:(row,col,count,width)=>{assert.equal(col,1);assert.equal(width,9);return {getValues:()=>rows}}}}
let rows=[];
for(const d of days){for(let k=0;k<2;k++){rows.push(['jb-bd98',null,null,null,null,null,null,null,d]);rows.push(['jb-rk028',null,null,null,null,null,null,null,d]);}}
const ss={getSpreadsheetTimeZone:()=>zone,getSheetByName:name=>{assert.equal(name,'last 30 days data');return makeSheet(rows)}};
let plan=ctx.podBufferPlan_(ss,[{sku:'jb-bd98',quantity:4},{sku:'jb-rk28',quantity:1},{sku:'jb-dr27',quantity:1}]);
assert.equal(plan.complete,true);
assert.equal(JSON.stringify(plan.extras),JSON.stringify([{sku:'jb-bd98',extra:2},{sku:'jb-rk28',extra:1}]));
rows=rows.filter(r=>r[8]!==days[1]);
plan=ctx.podBufferPlan_(ss,[{sku:'jb-bd98',quantity:4}]);
assert.equal(plan.complete,false);assert.equal(plan.extras.length,0);
rows.push(['not-a-valid-sku',null,null,null,null,null,null,null,days[1]]);
plan=ctx.podBufferPlan_(ss,[{sku:'jb-bd98',quantity:4}]);
assert.equal(plan.complete,false);assert.equal(plan.extras.length,0);
console.log('PASS: 12 buffer scenarios; exact dates; alias RK028; missing/invalid day; read-only sheet mock');

