const fs=require('fs'),vm=require('vm'),assert=require('assert');
const html=fs.readFileSync('Index.html','utf8');
const preview=html.slice(html.indexOf('function ftBudgetPreview(){'),html.indexOf('function ftBudgetSend(){'));
const handler=html.match(/\$\('ftBudgetMonth'\)\.onchange=\(\)=>\{([^}]+)\}/);
assert(handler,'Обработчик смены месяца не найден');
class Element {
 constructor(){this.value='';this.disabled=false;this.children=[];this.style={};this.textContent='';}
 set innerHTML(value){this._html=value;this.children=[];}
 appendChild(child){this.children.push(child);return child;}
}
const elements=Object.fromEntries(['ftBudgetMonth','ftBudgetSend','ftBudgetPreview','ftBudgetResult'].map(k=>[k,new Element()]));
const pending=[];
const ctx={document:{createElement:()=>new Element()},$:id=>elements[id],monthLabel:m=>m,money:String,alert:()=>{throw Error('Неожиданный alert');},call:(_name,month)=>new Promise((resolve,reject)=>pending.push({month,resolve,reject}))};
vm.createContext(ctx);
vm.runInContext('let ftBudgetState=null,ftBudgetPreviewRun=0;'+preview+';function changeMonth(){'+handler[1]+'};function currentState(){return ftBudgetState}',ctx);
const flush=()=>new Promise(resolve=>setImmediate(resolve));
(async()=>{
 elements.ftBudgetMonth.value='2027-01';ctx.ftBudgetPreview();assert.equal(pending[0].month,'2027-01');
 elements.ftBudgetMonth.value='2026-12';ctx.changeMonth();assert.match(elements.ftBudgetResult.textContent,/Месяц изменён/);assert(elements.ftBudgetSend.disabled);assert(!elements.ftBudgetPreview.disabled);
 ctx.ftBudgetPreview();assert.equal(pending[1].month,'2026-12');
 pending[0].resolve({rows:[{name:'Старая статья',type:'expense',amount:10,action:'create'}],warnings:[],remoteCount:0});await flush();
 assert(elements.ftBudgetPreview.disabled,'Старый ответ не должен разблокировать новую сверку');assert(elements.ftBudgetSend.disabled);assert.equal(ctx.currentState(),null);
 pending[1].resolve({rows:[],warnings:[],remoteCount:0});await flush();
 assert.match(elements.ftBudgetResult.children[0].textContent,/2026-12/);assert.match(elements.ftBudgetResult.children[1].textContent,/не найдено сумм/);assert(elements.ftBudgetSend.disabled);assert(!elements.ftBudgetPreview.disabled);
 ctx.ftBudgetPreview();pending[2].resolve({month:'2026-12',rows:[{name:'Статья',type:'expense',amount:10,action:'create',status:'Нет плана'}],warnings:[],remoteCount:0});await flush();
 assert(!elements.ftBudgetSend.disabled);assert.equal(ctx.currentState().month,'2026-12');
 elements.ftBudgetMonth.value='2027-01';ctx.changeMonth();assert(elements.ftBudgetSend.disabled);assert.equal(ctx.currentState(),null);
 console.log('Сверка привязана к месяцу; устаревшие ответы не активируют отправку; пустой план объяснён');
})().catch(err=>{console.error(err);process.exitCode=1;});
