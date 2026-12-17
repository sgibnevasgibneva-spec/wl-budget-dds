const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict');
const html=fs.readFileSync('Index.html','utf8'),ctx={wlBddsNormalize_:s=>s.toLowerCase(),bddsFactData:null};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync('FinTabloReport.js','utf8')+
 html.slice(html.indexOf('function bddsCheckSummary('),html.indexOf('function bddsFactIndicators('))+
 html.slice(html.indexOf('function bddsApplyFactSnapshot('),html.indexOf('function bddsRestoreSavedFacts(')),ctx);
const month='2026-11',dict={categories:['Офис'],incomeCategories:['Доход']};
const articles=[{id:'expense|офис',categoryId:11,category:'Офис',type:'expense',byMonth:{[month]:99}},
 {id:'expense|склад',categoryId:12,category:'Склад',type:'expense',byMonth:{[month]:100}}];
const sample=[
 {id:1,subs:[{categoryId:11},{categoryId:11}]},
 {id:2,subs:[{categoryId:12},{categoryId:12}]},
 {id:3,subs:[{categoryId:12},{}]},
 {id:4,categoryId:12}, {id:5}
];
let calls=0;
const report={operations(m,group,filter,offset){
 assert.equal(m,month);assert.deepEqual([...filter],group==='income'?[0]:[0,12]);calls++;
 const records=group==='income'?[]:sample;
 return {offset,total:records.length,items:records.slice(offset,offset+2).map(row=>({...row,group,isPlan:0}))};
}};
const check=()=>ctx.wlFtCheckCoverage_(report,month,articles,dict);
const coverage=check();
assert.equal(calls,4);assert.equal(coverage.excludedCount,4);assert.equal(coverage.withoutCategory,2);
assert.deepEqual(Object.keys(coverage).sort(),['excludedCount','missingIds','withoutCategory']);
assert.equal(ctx.bddsCheckSummary({coverage},articles,dict).count,4);
assert.equal(ctx.bddsCheckSummary({coverage},articles,{...dict,categories:['Офис','Склад']}).count,null);
assert.equal(ctx.bddsCheckSummary({},articles,dict).count,null);
assert.equal(ctx.bddsCheckSummary({legacy:[{id:1}]},[],dict).count,1);
sample[0].access='restricted';assert.equal(check(),null);delete sample[0].access;
sample[0].id=2;assert.equal(check(),null);sample[0].id=1;
const loadedAt='2026-12-01T22:30:00Z';
assert.match(ctx.factStamp(loadedAt),/02.12.26 01:30/);
ctx.bddsApplyFactSnapshot({year:'2026',month,articles,coverage,loadedAt});
ctx.bddsApplyFactSnapshot({year:'2026',month:'2026-10',articles:[]});
assert.equal(ctx.bddsFactData.sources[month].coverage.excludedCount,4);
ctx.bddsApplyFactSnapshot({year:'2026',month,articles:[],coverage:{excludedCount:0,missingIds:[]}});
assert.equal(ctx.bddsFactData.sources[month].coverage.excludedCount,0);
assert.equal(ctx.bddsFactData.articles[0].byMonth[month],undefined);
console.log('Coverage is per parent payment. Missing counts remain unknown. Moscow time and refresh verified.');
