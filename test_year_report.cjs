const fs=require('fs'),vm=require('vm'),assert=require('assert'),crypto=require('crypto');
let nextId=1,admin=true;const books=new Map(),files=[];
class Sheet{
 constructor(name){this.name=name;this.id=nextId++;this.cells=[];this.notes=[];this.maxCols=26;this.maxRows=100;this.groups=[];this.frozenCols=0;}
 setName(v){this.name=v;return this} setFrozenRows(){} hideSheet(){} getSheetId(){return this.id} getMaxColumns(){return this.maxCols} getMaxRows(){return this.maxRows} getFrozenColumns(){return this.frozenCols}
 getLastRow(){let n=0;this.cells.forEach((r,i)=>{if(r&&r.some(v=>v!==undefined&&v!==''))n=i+1});return n}
 getLastColumn(){let n=0;for(const row of this.cells)if(row)row.forEach((v,i)=>{if(v!==undefined&&v!=='')n=Math.max(n,i+1)});return n}
 getRange(row,col,height=1,width=1){const s=this,values=()=>Array.from({length:height},(_,y)=>Array.from({length:width},(_,x)=>s.cells[row-1+y]?.[col-1+x]??''));return {getNotes:()=>values().map((r,y)=>r.map((_,x)=>s.notes[row-1+y]?.[col-1+x]||'')),getValue:()=>values()[0][0],getValues:values,getFormulas:()=>values().map(r=>r.map(()=>'')),getBackgrounds:()=>values().map(r=>r.map(()=>'#ffffff')),setValues:a=>{a.forEach((r,y)=>r.forEach((v,x)=>{s.cells[row-1+y]??=[];s.cells[row-1+y][col-1+x]=v}));return this}}}
}
class Book{
 constructor(name){this.id='book'+nextId++;this.name=name;this.sheets=[new Sheet('Sheet1')];books.set(this.id,this)}
 getId(){return this.id} getUrl(){return 'https://docs.google.com/spreadsheets/d/'+this.id} getSheets(){return this.sheets} getSheetByName(n){return this.sheets.find(s=>s.name===n)||null} insertSheet(n){const s=new Sheet(n);this.sheets.push(s);return s}
}
const folder={getFilesByName:name=>{const f=files.filter(x=>x.name===name);let i=0;return {hasNext:()=>i<f.length,next:()=>f[i++]}}};
const driveFile=book=>({name:book.name,getId:()=>book.id,getMimeType:()=>'application/vnd.google-apps.spreadsheet',moveTo:()=>{files.push(driveFile(book))}});
const ctx={wlKey_:m=>{if(!/^\d{4}-(0[1-9]|1[0-2])$/.test(m))throw Error('Месяц');return m},wlStore_:()=>({}),wlAdmin_:()=>{if(!admin)throw Error('admin');return {}},wlRequireTab_:()=>{},wlRequireBudgetYear_:()=>{},wlLock_:f=>f(),wlFinTabloDigest_:v=>crypto.createHash('sha256').update(JSON.stringify(v)).digest('hex'),DriveApp:{getFolderById:()=>folder,getFileById:id=>driveFile(books.get(id))},SpreadsheetApp:{create:n=>new Book(n),openById:id=>books.get(id)},Sheets:{Spreadsheets:{get:id=>({sheets:books.get(id).sheets.map(s=>({properties:{sheetId:s.id},columnGroups:s.groups}))}),batchUpdate:({requests},id)=>{
 const book=books.get(id),sheet=id=>book.sheets.find(s=>s.id===id);
 for(const r of requests){
  if(r.deleteDimensionGroup){const d=r.deleteDimensionGroup.range,s=sheet(d.sheetId);s.groups=s.groups.filter(g=>g.range.startIndex!==d.startIndex||g.range.endIndex!==d.endIndex);}
  if(r.insertDimension){const d=r.insertDimension.range,s=sheet(d.sheetId),count=d.endIndex-d.startIndex;for(const row of [...s.cells,...s.notes])if(row)row.splice(d.startIndex,0,...Array(count).fill(''));for(const g of s.groups){if(g.range.startIndex>=d.startIndex)g.range.startIndex+=count;if(g.range.endIndex>d.startIndex)g.range.endIndex+=count;}s.maxCols+=count;}
  if(r.appendDimension){const d=r.appendDimension,s=sheet(d.sheetId);if(d.dimension==='COLUMNS')s.maxCols+=d.length;else s.maxRows+=d.length;}
  if(r.updateCells){const u=r.updateCells,s=sheet(u.start.sheetId);u.rows.forEach((row,y)=>row.values.forEach((cell,x)=>{const a=u.start.rowIndex+y,b=u.start.columnIndex+x;s.cells[a]??=[];s.cells[a][b]=cell.userEnteredValue?.stringValue??cell.userEnteredValue?.numberValue??'';if(u.fields.includes('note')){s.notes[a]??=[];s.notes[a][b]=cell.note||'';}}));}
  if(r.addDimensionGroup){const d=r.addDimensionGroup.range,s=sheet(d.sheetId);s.groups.push({range:{...d},depth:1,collapsed:false});}
  if(r.updateDimensionGroup){const d=r.updateDimensionGroup.dimensionGroup,s=sheet(d.range.sheetId),g=s.groups.find(g=>g.range.startIndex===d.range.startIndex&&g.range.endIndex===d.range.endIndex);assert(g);g.collapsed=d.collapsed;}
  if(r.updateSheetProperties){const d=r.updateSheetProperties.properties;sheet(d.sheetId).frozenCols=d.gridProperties.frozenColumnCount;}
 }
}}}};
vm.createContext(ctx);vm.runInContext(fs.readFileSync('YearReport.js','utf8'),ctx);
const payload=(v,n=3)=>[{kind:'header',values:['Статья',...Array(n-2).fill('Отдел'),'Итого']},{kind:'normal',values:['Аренда',v,...Array(n-3).fill(0),v]}];
function save(month,v,n=3){const state=ctx.wlYearReportStatus_(month);return ctx.wlYearReportSave_(month,payload(v,n),state.token)}
assert.throws(()=>ctx.wlYearReportPayload_([{kind:'normal',values:[NaN,0]}]),/Некорректное/);
admin=false;assert.throws(()=>ctx.wlYearReportStatus_('2027-01'),/admin/);admin=true;
function saveNotes(month,v,label,n=3){
 const rows=payload(v,n);rows[1].notes=['',label,...Array(n-3).fill(''),label+' · итог'];
 ctx.wlYearReportSave_(month,rows,ctx.wlYearReportStatus_(month).token);
}
assert.throws(()=>ctx.wlYearReportPayload_([{kind:'normal',values:['Текст',1],notes:['Нельзя','']}]),/примечание/);
saveNotes('2027-01',100,'Зал');saveNotes('2027-03',300,'Мартовская оплата');save('2027-02',200);
let book=books.get(files[0].getId()),sheet=book.getSheetByName('БДДС ЦФО'),state=ctx.wlYearReportRead_(files[0],'2027-01');
assert.match(sheet.notes[2][1],/Зал/);assert.match(sheet.notes[2][2],/Зал · итог/);
assert.match(sheet.notes[2][state.entries[2].start],/Мартовская оплата/);
const beforeManual=ctx.wlYearReportStatus_('2027-01');
sheet.notes[2][1]+='\n\nРучная пометка';
assert.throws(()=>ctx.wlYearReportSave_('2027-01',payload(101),beforeManual.token),/изменилась/);
assert.deepEqual(Array.from(state.entries,e=>e.month),['2027-01','2027-02','2027-03']);
assert.equal(sheet.groups.length,3);assert(sheet.groups.every(g=>g.collapsed));assert.equal(sheet.frozenCols,1);assert.equal(sheet.getRange(1,state.entries[0].start+state.entries[0].width-1).getValue(),'Январь 2027');
for(const [i,n] of [100,200,300].entries())assert.equal(sheet.getRange(3,state.entries[i].start+1).getValue(),n);
const stale=ctx.wlYearReportStatus_('2027-01');sheet.getRange(3,2).setValues([[111]]);assert.throws(()=>ctx.wlYearReportSave_('2027-01',payload(101),stale.token),/изменилась/);
save('2027-01',101,5);state=ctx.wlYearReportRead_(files[0],'2027-01');
assert.equal(sheet.notes[2][1],'Ручная пометка');assert.equal(sheet.notes[2][4],'');
assert.match(sheet.notes[2][state.entries[2].start],/Мартовская оплата/);
assert.equal(sheet.groups.length,3);assert(sheet.groups.every(g=>g.collapsed));assert.equal(sheet.getRange(1,state.entries[0].start+state.entries[0].width-1).getValue(),'Январь 2027');
for(const [i,n] of [101,200,300].entries())assert.equal(sheet.getRange(3,state.entries[i].start+1).getValue(),n);
saveNotes('2027-01',102,'Новая сумма',3);state=ctx.wlYearReportRead_(files[0],'2027-01');assert.equal(sheet.getRange(3,state.entries[0].start+state.entries[0].width-1).getValue(),102);assert.equal(sheet.getRange(2,state.entries[0].start+state.entries[0].width-1).getValue(),'Итого');assert.equal(sheet.groups.length,3);
assert.match(sheet.notes[2][1],/Новая сумма/);assert.match(sheet.notes[2][1],/Ручная пометка/);
assert.equal(sheet.notes[2][2],'');assert.match(sheet.notes[2][4],/Новая сумма · итог/);
assert.match(sheet.notes[2][state.entries[2].start],/Мартовская оплата/);
save('2028-01',400);assert.equal(files.length,2);assert.notEqual(files[0].getId(),files[1].getId());
assert.throws(()=>ctx.wlYearReportSave_('2028-02',payload(1),'new'),/изменилась/);
sheet.groups.push({range:{sheetId:sheet.id,dimension:'COLUMNS',startIndex:1,endIndex:2},depth:2,collapsed:false});const guarded=ctx.wlYearReportStatus_('2027-01');assert.throws(()=>ctx.wlYearReportSave_('2027-01',payload(8),guarded.token),/Группы столбцов/);sheet.groups.pop();
const marker=state.entries[1].start;sheet.getRange(1,marker).setValues([['Изменённый заголовок']]);assert.throws(()=>ctx.wlYearReportStatus_('2027-02'),/изменено/);
assert.equal(books.get(files[1].getId()).getSheetByName('БДДС ЦФО').getRange(3,2).getValue(),400);
console.log('Годовые таблицы раздельны, месяцы упорядочены, обновление сохраняет соседей и блокирует устаревшие данные');
