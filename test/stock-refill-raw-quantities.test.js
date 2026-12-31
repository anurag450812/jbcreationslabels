const assert=require('node:assert/strict');
const fs=require('node:fs');const vm=require('node:vm');
const source=fs.readFileSync(require('node:path').join(__dirname,'..','google-apps-script.js'),'utf8');
const start=source.indexOf('function handleGetStockAnalysisPrints(data)');
const end=source.indexOf('// Read-only POD buffer advice.',start);
const lines=[['Prints','Available','SKU'],['25','10','jb-hr40'],['0','10','jb-sv28'],['0','0','jb-bd57'],['','','jb-bd39']];
const raw=[[25.25],[-0.25],[0],['']];
const sheet={getDataRange:()=>({getDisplayValues:()=>lines}),getRange:(r,c,n,w)=>{assert.deepEqual([r,c,n,w],[2,1,4,1]);return{getValues:()=>raw}}};
const context={SpreadsheetApp:{getActiveSpreadsheet:()=>({getSheetByName:n=>{assert.equal(n,'STOCK ANALYSIS');return sheet;}})},Logger:{log:()=>{}},jsonResponse:x=>x,Math,Number,isFinite,String};
vm.createContext(context);vm.runInContext(source.slice(start,end),context);
let response=context.handleGetStockAnalysisPrints({});
assert.equal(response.success,true);
assert.equal(JSON.stringify(response.rows.map(x=>x.prints)),JSON.stringify(['26','-1','0','']));
console.log('PASS: raw fractional bulk print requirement 25.25 -> 26 (rounds to 50); negative surplus -0.25 -> -1 (skipped); real zero and blank unchanged; read-only.');

