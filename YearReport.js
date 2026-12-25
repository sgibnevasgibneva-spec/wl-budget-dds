/** Monthly CFO snapshots on one sheet per year. Existing Excel exports are untouched. */
const WL_YEAR_REPORT_FOLDER_='1pnQ686Fc6drD4au_muaUn2y7Tdo2tcLZ';
const WL_YEAR_REPORT_META_='_WL_месяцы';
function wlYearReportAuthorize_(month){
 month=wlKey_(month);const user=wlAdmin_(wlStore_());wlRequireTab_(user,'ЦФО',false);wlRequireBudgetYear_(user,month);return month;
}
function wlYearReportName_(month){return 'WL_БДДС_ЦФО_'+month.slice(0,4);}
function wlYearReportMonthLabel_(month){return ['Январь','Февраль','Март','Апрель','Май','Июнь','Июль','Август','Сентябрь','Октябрь','Ноябрь','Декабрь'][Number(month.slice(5,7))-1]+' '+month.slice(0,4);}
function wlYearReportFile_(month){
 const folder=DriveApp.getFolderById(WL_YEAR_REPORT_FOLDER_),matches=folder.getFilesByName(wlYearReportName_(month)),files=[];
 while(matches.hasNext())files.push(matches.next());
 if(files.length>1)throw Error('В общей папке найдено несколько годовых таблиц с одинаковым названием. Обратитесь к администратору.');
 if(files.length&&files[0].getMimeType()!=='application/vnd.google-apps.spreadsheet')throw Error('Имя годовой таблицы уже занято другим файлом.');
 return {folder,file:files[0]||null};
}
function wlYearReportRead_(file,month){
 if(!file)return {exists:false,monthExists:false,token:'new'};
 const book=SpreadsheetApp.openById(file.getId()),sheet=book.getSheetByName('БДДС ЦФО'),meta=book.getSheetByName(WL_YEAR_REPORT_META_);
 if(!sheet||!meta)throw Error('Структура годовой таблицы изменена. Сохранение остановлено, чтобы не затронуть данные.');
 const raw=meta.getLastRow()>1?meta.getRange(2,1,meta.getLastRow()-1,4).getValues():[],entries=raw.filter(r=>r[0]).map(r=>({month:String(r[0]),start:Number(r[1]),width:Number(r[2]),height:Number(r[3])})).sort((a,b)=>a.start-b.start);
 for(let i=0;i<entries.length;i++){
  const e=entries[i];if(!/^\d{4}-(0[1-9]|1[0-2])$/.test(e.month)||e.month.slice(0,4)!==month.slice(0,4)||!Number.isInteger(e.start)||e.start<1||!Number.isInteger(e.width)||e.width<1||!Number.isInteger(e.height)||e.height<1||(i&&e.start<entries[i-1].start+entries[i-1].width)||sheet.getRange(1,e.start).getValue()!=='БДДС ЦФО — '+e.month)throw Error('Расположение месяцев в годовой таблице изменено. Сохранение остановлено.');
 }
 if(new Set(entries.map(e=>e.month)).size!==entries.length||entries.some((e,i)=>i&&e.month<entries[i-1].month))throw Error('Порядок месяцев в годовой таблице изменён. Сохранение остановлено.');
 const entry=entries.find(e=>e.month===month),snapshot=entry?sheet.getRange(1,entry.start,entry.height,entry.width):null;
 const notes=snapshot?snapshot.getNotes():[];
 const token=wlFinTabloDigest_({file:file.getId(),entries,values:snapshot?snapshot.getValues():null,formulas:snapshot?snapshot.getFormulas():null,backgrounds:snapshot?snapshot.getBackgrounds():null,notes});
 return {exists:true,monthExists:!!entry,token,entries,book,sheet,meta,notes,url:book.getUrl()};
}
function wlYearReportStatus_(month){
 month=wlYearReportAuthorize_(month);const found=wlYearReportFile_(month),state=wlYearReportRead_(found.file,month);
 return {exists:state.exists,monthExists:state.monthExists,token:state.token,url:state.url||''};
}
function wlYearReportPayload_(rows){
 if(!Array.isArray(rows)||!rows.length||rows.length>3000)throw Error('Недопустимый размер отчёта.');
 const kinds=['normal','header','section','group','total','warning'],width=Math.max(...rows.map(r=>Array.isArray(r.values)?r.values.length:0));
 if(width<2||width>250||rows.length*width>400000)throw Error('Недопустимая ширина отчёта.');
 const clean=rows.map(r=>{
  if(!r||!Array.isArray(r.values)||!kinds.includes(r.kind)||r.values.length>width)throw Error('Некорректная строка отчёта.');
  const values=r.values.map(v=>{if(typeof v==='number'&&Number.isFinite(v))return v;if(typeof v==='string'&&v.length<=50000)return v;throw Error('Некорректное значение отчёта.');});
  const notes=r.notes===undefined?[]:r.notes;
  if(!Array.isArray(notes)||notes.length&&notes.length!==values.length||notes.some((n,i)=>typeof n!=='string'||n.length>50000||n&&(r.kind!=='normal'||i===0||typeof values[i]!=='number')))throw Error('Некорректное примечание к сумме.');
  return {kind:r.kind,values,notes};
 });
 return {rows:clean,width};
}
/** Update just the exported block of a cell note. User notes and Google comment threads are separate. */
function wlYearPaymentNote_(month,existing,details){
 const start='БДДС · '+wlYearReportMonthLabel_(month)+'\n',end='\n────────';
 let manual=existing||'';
 if(manual.startsWith(start)){
  const boundary=manual.lastIndexOf(end);
  if(boundary>=start.length)manual=manual.slice(boundary+end.length).replace(/^\n\n/,'');
 }
 const note=details?start+details+end+(manual?'\n\n'+manual:''):manual;
 if(note.length>50000)throw Error('В одной ячейке слишком много пояснений. Скачайте Excel или снимите галочку «Описания и комментарии у сумм».');
 return note;
}
function wlYearReportSave_(month,rows,expectedToken){
 month=wlYearReportAuthorize_(month);const payload=wlYearReportPayload_(rows);
 return wlLock_(()=>{
  const found=wlYearReportFile_(month);let state=wlYearReportRead_(found.file,month);
  if(state.token!==expectedToken)throw Error('Таблица изменилась после проверки. Повторите сохранение.');
  if(!state.exists){
   const book=SpreadsheetApp.create(wlYearReportName_(month));DriveApp.getFileById(book.getId()).moveTo(found.folder);
   const sheet=book.getSheets()[0];sheet.setName('БДДС ЦФО');sheet.setFrozenRows(2);const meta=book.insertSheet(WL_YEAR_REPORT_META_);meta.getRange(1,1,1,4).setValues([['Месяц','Столбец','Ширина','Высота']]);meta.hideSheet();
   state={book,sheet,meta,entries:[],url:book.getUrl()};
  }
  const entries=state.entries.map(e=>({...e})),previous=entries.find(e=>e.month===month),next=entries.find(e=>e.month>month);
  let start=previous?previous.start:next?next.start:Math.max(state.sheet.getLastColumn()?state.sheet.getLastColumn()+2:1,entries.length?entries[entries.length-1].start+entries[entries.length-1].width+1:1);
  const width=previous?Math.max(previous.width,payload.width):payload.width,height=1+payload.rows.length,needed=previous?Math.max(0,width-previous.width):next?width+1:0;
  const sheetId=state.sheet.getSheetId(),requests=[];
  if(state.sheet.getFrozenColumns()>1)throw Error('Закреплено несколько столбцов. Оставьте закреплённым только первый столбец и повторите выгрузку.');
  if(previous){
   const info=Sheets.Spreadsheets.get(state.book.getId(),{fields:'sheets(properties(sheetId),columnGroups)'}),current=(info.sheets||[]).find(s=>s.properties&&s.properties.sheetId===sheetId);
   if(!current)throw Error('Не удалось проверить группы столбцов.');
   const overlapping=(current.columnGroups||[]).filter(g=>g.range&&g.range.startIndex<previous.start-1+previous.width&&g.range.endIndex>previous.start-1);
   const oldStart=previous.start,oldEnd=previous.start+previous.width-2;
   if(overlapping.some(g=>g.depth!==1||g.range.startIndex!==oldStart||g.range.endIndex!==oldEnd)||overlapping.length>1)throw Error('Группы столбцов этого месяца изменены. Проверьте их перед обновлением.');
   if(overlapping.length)requests.push({deleteDimensionGroup:{range:{sheetId,dimension:'COLUMNS',startIndex:oldStart,endIndex:oldEnd}}});
  }
  if(needed){const insertAt=previous?previous.start+previous.width:next.start;requests.push({insertDimension:{range:{sheetId,dimension:'COLUMNS',startIndex:insertAt-1,endIndex:insertAt-1+needed},inheritFromBefore:false}});entries.forEach(e=>{if(e!==previous&&e.start>=insertAt)e.start+=needed;});}
  const totalCols=start+width-1+(next&&!previous?1:0);if(!needed&&state.sheet.getMaxColumns()<totalCols)requests.push({appendDimension:{sheetId:state.sheet.getSheetId(),dimension:'COLUMNS',length:totalCols-state.sheet.getMaxColumns()}});
  const oldHeight=previous?previous.height:0,writeHeight=Math.max(height,oldHeight);if(state.sheet.getMaxRows()<writeHeight)requests.push({appendDimension:{sheetId:state.sheet.getSheetId(),dimension:'ROWS',length:writeHeight-state.sheet.getMaxRows()}});
  const palette={title:'#27456c',header:'#27456c',section:'#e6eef9',group:'#f1f5fa',total:'#d7e5f5',warning:'#fff6df',normal:'#ffffff'};
  const rgb=hex=>({red:parseInt(hex.slice(1,3),16)/255,green:parseInt(hex.slice(3,5),16)/255,blue:parseInt(hex.slice(5,7),16)/255});
  const source=[{kind:'title',values:['БДДС ЦФО — '+month]},...payload.rows],data=Array.from({length:writeHeight},(_,ri)=>({values:Array.from({length:width},(_,ci)=>{
   const row=source[ri],dark=row&&(row.kind==='title'||row.kind==='header'),kind=row?row.kind:'normal';
   // A reused block can be wider than this export. Amount and note must move together.
   const indexFor=w=>ci===width-1?w-1:ci<w-1?ci:-1;
   const src=ri>0&&row&&row.values.length===payload.width?indexFor(payload.width):ci;
   const v=ri===0&&ci===width-1?wlYearReportMonthLabel_(month):row&&src>=0&&src<row.values.length?row.values[src]:'';
   const old=previous&&state.notes[ri]?state.notes[ri][indexFor(previous.width)]:'';
   const details=row&&row.notes&&row.notes[src];
   const cell={userEnteredValue:typeof v==='number'?{numberValue:v}:{stringValue:String(v)},userEnteredFormat:{backgroundColor:rgb(palette[kind]),textFormat:{bold:kind!=='normal',foregroundColor:rgb(dark?'#ffffff':'#173f70')},numberFormat:{type:'NUMBER',pattern:'#,##0.00;[Red]-#,##0.00'}}};
   if(old||details)cell.note=wlYearPaymentNote_(month,old,details);
   return cell;
  })}));
  requests.push({updateCells:{start:{sheetId:state.sheet.getSheetId(),rowIndex:0,columnIndex:start-1},rows:data,fields:'userEnteredValue,userEnteredFormat,note'}});
  requests.push({updateDimensionProperties:{range:{sheetId:state.sheet.getSheetId(),dimension:'COLUMNS',startIndex:start-1,endIndex:start},properties:{pixelSize:300},fields:'pixelSize'}});
  if(width>1)requests.push({updateDimensionProperties:{range:{sheetId:state.sheet.getSheetId(),dimension:'COLUMNS',startIndex:start,endIndex:start+width-1},properties:{pixelSize:140},fields:'pixelSize'}});
  if(width>2){const range={sheetId,dimension:'COLUMNS',startIndex:start,endIndex:start+width-2};requests.push({addDimensionGroup:{range}},{updateDimensionGroup:{dimensionGroup:{range,depth:1,collapsed:true},fields:'collapsed'}});}
  requests.push({updateDimensionProperties:{range:{sheetId,dimension:'COLUMNS',startIndex:start+width-2,endIndex:start+width-1},properties:{pixelSize:160,hiddenByUser:false},fields:'pixelSize,hiddenByUser'}});
  if(!state.sheet.getFrozenColumns())requests.push({updateSheetProperties:{properties:{sheetId,gridProperties:{frozenColumnCount:1}},fields:'gridProperties.frozenColumnCount'}});
  if(previous){previous.width=width;previous.height=height;}else entries.push({month,start,width,height});entries.sort((a,b)=>a.month.localeCompare(b.month));
  const metaRows=entries.map(e=>({values:[e.month,e.start,e.width,e.height].map(v=>({userEnteredValue:typeof v==='number'?{numberValue:v}:{stringValue:v}}))}));
  requests.push({updateCells:{start:{sheetId:state.meta.getSheetId(),rowIndex:1,columnIndex:0},rows:metaRows,fields:'userEnteredValue'}});
  Sheets.Spreadsheets.batchUpdate({requests},state.book.getId());
  return {url:state.url,name:wlYearReportName_(month),month,replaced:!!previous};
 });
}
