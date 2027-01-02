const assert = require('node:assert/strict');
const fs = require('node:fs'), vm = require('node:vm'), path = require('node:path');
const src = fs.readFileSync(path.join(__dirname,'..','script.js'),'utf8');
const backend = fs.readFileSync(path.join(__dirname,'..','google-apps-script.js'),'utf8');
const html = fs.readFileSync(path.join(__dirname,'..','index.html'),'utf8');
function extract(source,start,end) { return source.slice(source.indexOf(start),source.indexOf(end,source.indexOf(start))); }
const button = () => ({ hidden: false, disabled: false, setAttribute(k,v){this[k]=v;}, classList:{toggle(){}}, addEventListener(){} });
const ctx = {
 skuDriveManufacturingTab:button(), skuDriveReplenishmentTab:button(), skuDriveStockRefillBtn:button(), skuDriveCopyBtn:button(), skuDrivePasteBtn:button(), skuDriveWorkflowHint:{},
 skuDriveState:{running:false,actionsBusy:false,expandedPdfs:[], movedCopyKeys:new Set(),moveBatches:[],copyCounter:0,undoStack:[],clipboard:[],selectedSubgroups:[],missingSkus:[],selectedCardIds:new Set(),selectedDroppedKeys:new Set()},
 skuDriveClosePreview(){},renderSkuDriveMissingSkus(){},skuDriveSetActionStatus(){},skuDrivePersistViewSettings(){},skuDriveSaveWorkspace(){},skuDriveStartPrefetch(){},skuDriveEnsureSelectionValid(){},skuDriveApplyDefaultSelection(){},
 matchSkuDrivePdfs(items){ ctx.skuDriveState.expandedPdfs=items.flatMap(item=>Array.from({length:item.quantity},(_,i)=>({sku:item.sku,key:item.sku+':'+i}))); },
 renderSkuDriveWorkspace(){ vm.runInContext('skuDriveUpdateWorkflowTabs()',ctx); }
};
vm.createContext(ctx);
vm.runInContext(extract(src,'const SKU_DRIVE_PRINT_REPLENISHMENT_ENABLED','if (skuDriveManufacturingTab) skuDriveManufacturingTab.addEventListener')+
extract(src,'function skuDriveNormalizeSkuKey','function skuDrivePickCopiesToMove')+
extract(src,'function skuDriveCloneWorkspaceState','function skuDrivePushUndoSnapshot')+
extract(backend,'function podComputeExtra_','function podBufferPlan_'),ctx);
const run = code=>vm.runInContext(code,ctx);
const scenarios = [
 [[1,1,1,1],1,2,2], [[1,1,1,1],2,2,2], [[1,1,1,1],3,3,3], [[1,1,1,1],4,4,4],
 [[2,2,2,2],1,2,2], [[2,2,2,2],2,4,4], [[2,2,2,2],4,6,6],
 [[0,0,0,1],1,1,2], [[4,4,2,2],4,4,4], [[2,2,2,2],2,2,2,false]
];
for(const [counts,actual,m,p,complete=true] of scenarios){
 ctx.counts=counts;ctx.actual=actual;ctx.complete=complete;
 const target=run("skuDriveBuildPodTargets([{sku:'jb-bd98',quantity:actual}],{version:1,complete,extras:[{sku:'jb-bd98',extra:podComputeExtra_(counts,actual)}]}).bd98");
 assert.deepEqual([target.actual,target.manufacturing,target.replenishment],[actual,m,p],JSON.stringify({counts,actual,complete}));
}
run("skuDrivePodTargets=skuDriveBuildPodTargets([{sku:'jb-bd98',quantity:2},{sku:'jb-hr28',quantity:1}],{version:1,complete:true,extras:[{sku:'jb-bd98',extra:1}]});matchSkuDrivePdfs(skuDrivePodItems(skuDrivePodTargets,'manufacturing'));skuDriveInitialiseWorkflows(skuDrivePodItems(skuDrivePodTargets,'replenishment'));skuDriveUpdateWorkflowTabs()");
assert.equal(ctx.skuDriveState.expandedPdfs.length,3);
assert.equal(ctx.skuDriveStockRefillBtn.hidden,true);
assert.equal(ctx.skuDriveReplenishmentTab.disabled,false);
assert.equal(ctx.skuDriveCopyBtn.hidden,true);assert.equal(ctx.skuDrivePasteBtn.hidden,true);
run("skuDriveState.movedCopyKeys.add('jb-bd98:0');skuDriveSwitchWorkflow('replenishment')");
assert.equal(ctx.skuDriveState.expandedPdfs.length,4);
assert.equal(ctx.skuDriveState.movedCopyKeys.size,0);
assert.equal(ctx.skuDriveStockRefillBtn.hidden,false);
run("skuDriveState.movedCopyKeys.add('jb-hr28:0');skuDriveSwitchWorkflow('manufacturing')");
assert.equal(ctx.skuDriveState.expandedPdfs.length,3);
assert.deepEqual([...ctx.skuDriveState.movedCopyKeys],['jb-bd98:0']);
assert.equal(ctx.skuDriveStockRefillBtn.hidden,true);
run("skuDriveSwitchWorkflow('replenishment')");
assert.deepEqual([...ctx.skuDriveState.movedCopyKeys],['jb-hr28:0']);
assert.equal(ctx.skuDriveStockRefillBtn.hidden,false);
run("skuDrivePodTargetPolicy=1;skuDriveUpdateWorkflowTabs()");
assert.match(ctx.skuDriveWorkflowHint.textContent,/Saved batch retains/);
assert.match(html,/script.js\?v=10/); assert.doesNotMatch(html,/Print Replenishment \(Paused\)/);
assert.match(src,/skuDriveActiveWorkflow !== \(SKU_DRIVE_PRINT_REPLENISHMENT_ENABLED \? 'replenishment' : 'manufacturing'\)/);
assert.match(src,/podTargetPolicy: skuDrivePodTargetPolicy/);
assert.match(run("skuDriveHistoryNote({complete:true,historyComplete:false,fallbackDates:['2027-01-01']})"),/FBF history is still pending/);
assert.match(run("skuDriveHistoryNote({complete:false,fallbackDates:[]})"),/no manufacturing buffers added/);
assert.equal(run("skuDriveHistoryNote({complete:true,historyComplete:true,fallbackDates:[]})"),'');
console.log('PASS: 10 quantity cases, actual-demand floor, prior backend safeguards, independent tab deletion state, only replenishment exports, no manual doubling, saved-batch warning.');

// JB-FR only, including case aliases and isolated one-order batches.
for (const [sku, actual, advised, expectM, expectP] of [
 ['jb-fr-hr54',1,2,1,1], ['JB-FR-HR55',2,2,2,2], ['jb-fr-hr56',4,1,4,4],
 ['jb-fr-hr57',1,0,1,1], ['jb-3fr-hr54',1,2,2,2], ['jb-4fr-hr54',1,0,1,2],
 ['jb-bd98',2,2,4,4]
]) {
 ctx.frSku=sku;ctx.frActual=actual;ctx.frAdvised=advised;
 const t=run("Object.values(skuDriveBuildPodTargets([{sku:frSku,quantity:frActual}],{version:1,complete:true,extras:[{sku:frSku,extra:frAdvised}]}))[0]");
 assert.deepEqual([t.actual,t.manufacturing,t.replenishment],[actual,expectM,expectP],sku);
}
const duplicate=run("skuDriveBuildPodTargets([{sku:'jb-fr-hr54',quantity:1},{sku:'JB-FR-HR54',quantity:2}],{version:1,complete:false})['fr-hr54']");
assert.deepEqual([duplicate.actual,duplicate.manufacturing,duplicate.replenishment],[3,3,3]);
const fr='jb-fr-hr54', other='jb-bd98';
const cp=(sku,key)=>({sku,key});
const snap=(copies,moved=[])=>({expandedPdfs:copies,movedCopyKeys:moved,moveBatches:moved.length?[{keys:moved,labels:[fr]}]:[],missingSkus:[]});
const data={activeWorkflow:'manufacturing',podTargets:{'fr-hr54':{sku:fr,actual:2,extra:2,manufacturing:4,replenishment:4},bd98:{sku:other,actual:2,extra:2,manufacturing:4,replenishment:4}},workflows:{
 manufacturing:snap([cp(fr,'fm1'),cp(fr,'fm2'),cp(fr,'fm3'),cp(other,'bm1')],['fm1']),
 replenishment:snap([cp(fr,'fp1'),cp(fr,'fp2'),cp(fr,'fp3'),cp(fr,'fp4'),cp(other,'bp1')],['fp1'])
}};
ctx.savedFr=data;
assert.equal(run('skuDriveCorrectSavedFrTargets(savedFr)'),true);
assert.deepEqual(Array.from(data.workflows.manufacturing.expandedPdfs,x=>x.key),['fm1','bm1']);
assert.deepEqual(Array.from(data.workflows.replenishment.expandedPdfs,x=>x.key),['fp1','fp2','bp1']);
assert.deepEqual(Array.from(data.workflows.manufacturing.movedCopyKeys),['fm1']);
assert.equal(data.podTargets['fr-hr54'].extra,0);
assert.equal(data.podTargets.bd98.replenishment,4);
assert.equal(run('skuDriveCorrectSavedFrTargets(savedFr)'),false,'idempotent');
console.log('PASS: JB-FR actual-only, case aliases, other families unchanged, saved-batch staff progress preserved.');
