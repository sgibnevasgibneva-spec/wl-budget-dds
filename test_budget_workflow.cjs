const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict');
const html=fs.readFileSync('Index.html','utf8');
const part=(start,end)=>html.slice(html.indexOf(start),html.indexOf(end,html.indexOf(start)));
const actions=[],alerts=[],files=[],states=[],row={id:'row',department:'HR'};
const context={boot:{user:{admin:false}},rows:[row],pending:new Map(),activeTab:'Отделы',dept:'HR',monthKey:'2027-01',
 loading:false,saving:false,saveRetries:0,saveError:false,loadVersion:0,queuedMonth:null,timer:null,
 status:s=>states.push(s),renderDeptSummary(){},refreshCurrentCachedMonth(){},alert:s=>alerts.push(s),
 call:(name,month,batch)=>new Promise((resolve,reject)=>actions.push({name,month,batch,resolve,reject})),
 $:()=>button,exportSavedDepartment:()=>files.push(context.monthKey),clearTimeout(){},setTimeout(fn){context.retry=fn;}};
const button={textContent:'Excel'},tick=()=>new Promise(resolve=>setImmediate(resolve));
vm.createContext(context);
vm.runInContext(part('const saveWaiters=', 'function loadMonth()')+part('async function downloadDepartmentBudget()', 'function exportSavedDepartment()')+
 part('function calendarReminder(', 'function showError('),context);
const rules={2026:{},2027:{}};
assert.equal(context.calendarReminder(rules,false,'2027-10','2027-10'),'');
assert.equal(context.calendarReminder(rules,true,'2027-08','2027-08'),'');
assert.match(context.calendarReminder(rules,true,'2027-09','2026-12'),/2028/);
assert.match(context.calendarReminder(rules,true,'2026-12','2027-09'),/2028/);
assert.equal(context.calendarReminder({...rules,2028:{}},true,'2027-09','2027-10'),'');
(async()=>{
 const edit=n=>context.queue(row,'amount',n,11);
 edit(1);context.flush();const first=context.downloadDepartmentBudget();
 edit(2);edit(3);await context.downloadDepartmentBudget();
 assert.equal(actions.length,1);actions.shift().resolve();await tick();
 assert.equal(files.length,0);assert.equal(actions[0].batch[0].value,3);
 actions.shift().reject(Error('SERVER_BUSY_RETRY'));await tick();
 assert.equal(files.length,0);context.retry();actions.shift().resolve();await first;
 assert.deepEqual(files,['2027-01']);assert.equal(button.disabled,false);
 edit(4);const stopped=context.downloadDepartmentBudget();actions.shift().reject(Error('network'));await stopped;
 assert.equal(context.saveError,true);assert.equal(context.pending.size,1);assert.equal(files.length,1);
 assert.match(alerts.pop(),/отменена/);context.flush();actions.shift().resolve();await tick();
 edit(5);const changed=context.downloadDepartmentBudget();context.dept='IT';actions.shift().resolve();await changed;
 assert.equal(files.length,1);assert.match(alerts.pop(),/отдел/);
 context.dept='HR';for(let i=0;i<151;i++)context.queue({...row,id:'id'+i},'amount',i,11);
 const many=context.downloadDepartmentBudget();assert.equal(actions[0].batch.length,150);
 actions.shift().resolve();await tick();assert.equal(actions[0].batch.length,1);assert.equal(files.length,1);
 actions.shift().resolve();await many;assert.equal(files.length,2);assert.equal(context.pending.size,0);
 console.log('Latest edit, busy retry, hard error, changed department, chunking and calendar reminder verified');
})().catch(e=>{console.error(e);process.exitCode=1;});
