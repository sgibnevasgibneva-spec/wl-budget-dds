/** The finished cash-flow report is the only source of monetary amounts.
 * A separate read-only check counts operations, without retaining their details. */
function wlFtReportClient_(token){
 const endpoint='https://my.fintablo.ru/mcp',base={Authorization:'Bearer '+token,Accept:'application/json, text/event-stream'};
 let session='';
 function send(body){
  const headers=Object.assign({},base);if(session)headers['Mcp-Session-Id']=session;
  return UrlFetchApp.fetch(endpoint,{method:'post',contentType:'application/json',headers,payload:JSON.stringify(body),muteHttpExceptions:true,followRedirects:false});
 }
 const init=send({jsonrpc:'2.0',id:1,method:'initialize',params:{protocolVersion:'2025-03-26',capabilities:{},clientInfo:{name:'wl-budget-dds',version:'1.0'}}});
 if(init.getResponseCode()!==200)throw Error('Не удалось подключить отчёт ФинТабло (HTTP '+init.getResponseCode()+')');
 const headers=init.getAllHeaders();session=headers['Mcp-Session-Id']||headers['mcp-session-id']||'';
 const ready=send({jsonrpc:'2.0',method:'notifications/initialized'});if(![200,202,204].includes(ready.getResponseCode()))throw Error('Не удалось подготовить чтение отчёта ФинТабло');
 function read(name,args){
  const response=send({jsonrpc:'2.0',id:2,method:'tools/call',params:{name,arguments:args}});
  if(response.getResponseCode()!==200)throw Error('ФинТабло не вернул отчёт (HTTP '+response.getResponseCode()+')');
  try{
   const envelope=JSON.parse(response.getContentText());
   if(envelope.error||!envelope.result||envelope.result.isError)throw Error();
   return JSON.parse(envelope.result.content[0].text);
  }catch(_){throw Error('Не удалось прочитать ответ ФинТабло');}
 }
 function period(month){
  const y=Number(month.slice(0,4)),m=Number(month.slice(5)),last=new Date(Date.UTC(y,m,0)).getUTCDate();
  return {fromDate:month+'-01',toDate:month+'-'+String(last).padStart(2,'0')};
 }
 function report(month,group,direction){
  const args={...period(month),group,dateGroup:'month'};
  if(direction!==undefined)args.direction=[direction];
  const data=read('dds_report',args);
  if(!data||data.fromDate!==args.fromDate||data.toDate!==args.toDate||!Array.isArray(data.periods)||data.periods.length!==1||!Array.isArray(data.periods[0].groups))throw Error('Отчёт ФинТабло вернул другой период или неизвестный формат');
  return data.periods[0].groups;
 }
 report.operations=(month,group,categoryId,offset)=>read('list_records',{
  entity_type:'dds_transaction',filters:{...period(month),isPlan:0,group,categoryId},offset,limit:100
 });
 return report;
}

function wlFtCheckCoverage_(report,month,articles,dict){
 const included=new Set([...dict.categories.map(v=>'expense|'+wlBddsNormalize_(v)),...dict.incomeCategories.map(v=>'income|'+wlBddsNormalize_(v))]);
 const missing=articles.filter(a=>!included.has(a.id)),missingIds=missing.map(a=>a.id).sort();
 const seen=new Set(),found=new Set(),started=Date.now();
 let excludedCount=0,withoutCategory=0;
 // Parent payments may have a blank category even when every split is assigned.
 // Count a payment once if any of its parts is outside the budget.
 for(const group of ['income','outcome']){
  const type=group==='income'?'income':'expense';
  const ids=new Set(missing.filter(a=>a.type===type).map(a=>Number(a.categoryId)));
  if([...ids].some(id=>!Number.isSafeInteger(id)||id<=0))return null;
  const filter=[0,...ids];
  let total,offset=0;
  do{
   if(offset>=2000||Date.now()-started>25000)return null;
   const page=report.operations(month,group,filter,offset);
   if(!page||!Array.isArray(page.items)||!Number.isSafeInteger(page.total)||page.total<0||
      page.offset!==offset||total!==undefined&&total!==page.total||offset+page.items.length>page.total||
      !page.items.length&&page.total!==offset)return null;
   total=page.total;
   for(const row of page.items){
    if(!row||!row.id||row.access==='restricted'||row.group!==group||row.isPlan!==0||seen.has(row.id)||row.parentId)return null;
    seen.add(row.id);
    if(row.subs!=null&&!Array.isArray(row.subs))return null;
    const parts=row.subs&&row.subs.length?row.subs:[row];
    let blank=false,excluded=false;
    for(const part of parts){
     if(!part||part.access==='restricted')return null;
     const category=Number(part.categoryId||0);
     if(!Number.isSafeInteger(category)||category<0)return null;
     if(!category)blank=true;
     else if(ids.has(category)){excluded=true;found.add(category);}
     else if(part===row)return null;
    }
    if(blank)withoutCategory++;
    if(blank||excluded)excludedCount++;
   }
   offset+=page.items.length;
  }while(offset<total);
 }
 if(missing.some(a=>Number(a.byMonth[month])&&!found.has(Number(a.categoryId))))return null;
 return {excludedCount,withoutCategory,missingIds};
}
function wlFtReportLeaves_(rows){
 const out=[];function visit(items,depth){if(depth>8)throw Error('Неизвестная структура отчёта ФинТабло');for(const row of items){if(!row||typeof row!=='object')throw Error('Некорректная строка отчёта');if(Array.isArray(row.items)&&row.items.length)visit(row.items,depth+1);else{if(!row.amount||typeof row.amount!=='object'||Object.keys(row.amount).some(c=>c!=='RUB'&&Number(row.amount[c])!==0)||!Number.isFinite(Number(row.amount.RUB)))throw Error('В отчёте есть суммы в другой или неизвестной валюте');out.push(row);}}}visit(rows,0);return out;
}
function wlFtReportArticles_(groups,candidates,month,grouping){
 const byId=new Map(candidates.map(c=>[String(c.id),c])),out=new Map(),ids=new Map();
 for(const row of wlFtReportLeaves_(groups)){
  const c=byId.get(String(row.id));if(!c||!['income','outcome'].includes(c.group))throw Error('Статья отчёта не найдена в справочнике ФинТабло: '+String(row.name||row.id));
  const type=c.group==='income'?'income':'expense',category=String(c.name||row.name||'').trim(),id=type+'|'+wlBddsNormalize_(category);
  if(ids.has(id)&&ids.get(id)!==String(row.id))throw Error('Одинаковые названия статей ФинТабло требуют сопоставления: '+category);
  ids.set(id,String(row.id));const meta=wlBddsMeta_(type,category,grouping),value=Number(row.amount.RUB)*(type==='expense'?-1:1);
  const item=out.get(id)||{id,categoryId:row.id,category,type,activity:meta.activity,group:meta.group,byMonth:{}};item.byMonth[month]=(item.byMonth[month]||0)+value;out.set(id,item);
 }
 return [...out.values()];
}
