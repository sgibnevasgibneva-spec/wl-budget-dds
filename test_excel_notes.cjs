const assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm');
const page=fs.readFileSync('Index.html','utf8'),server=fs.readFileSync('Code.js','utf8');
const month='2027-01',category='Аренда',id='expense|аренда';
const rows=[
 {id:'a',department:'HR',category,cashFlowType:'expense',description:'Зал & <свет>',
  amounts:{1:125.5,31:50},notes:{1:{messages:[{by:'Автор',text:'Заявка',at:'2027-01-01T09:20:00Z'},{by:'Отдел',text:'Оплачено'}]},8:'Сумма уточняется'}},
 {id:'b',department:'IT',category,cashFlowType:'expense',amounts:{4:25},notes:{4:[{by:'Другой автор',text:'Проектор'}]}},
 {id:'c',department:'HR',category,cashFlowType:'income',amounts:{5:10},notes:{5:{text:'Возврат'}}},
 {id:'d',department:'X',category,cashFlowType:'expense',amounts:{1:1},notes:{1:'Закрытый отдел'}}
];
let download;
const c={TextEncoder,Blob,rows,dept:'HR',monthKey:month,cashFlowType:r=>r.cashFlowType,fnv1a:()=>'',money:String,
 monthLabel:()=> 'Январь 2027',rowSum:r=>Object.values(r.amounts).reduce((a,b)=>a+b,0),
 startFileDownload:b=>{download=b;}};
vm.createContext(c);
function load(src,start,end){
 const i=src.indexOf('function '+start+'('),j=src.indexOf('function '+end+'(',i);
 assert(i>=0&&j>i);vm.runInContext(src.slice(i,j),c);
}
load(server,'wlExportPaymentNotes_','wlReportExportData_');
load(page,'xmlSafe','reportTimer');
load(page,'factStamp','bddsFactIndicators');
load(page,'exportSavedDepartment','updateAmountNoteMarker');
load(page,'bddsCommentsForCell','bddsCombineTables');
async function files(blob){
 const zip=Buffer.from(await blob.arrayBuffer()),out={};
 for(let p=0;zip.readUInt32LE(p)===0x04034b50;){
  assert.equal(zip.readUInt16LE(p+8),0);
  const size=zip.readUInt32LE(p+18),nameEnd=p+30+zip.readUInt16LE(p+26),start=nameEnd+zip.readUInt16LE(p+28);
  out[zip.toString('utf8',p+30,nameEnd)]=zip.toString('utf8',start,start+size);p=start+size;
 }
 return out;
}
const sheet='xl/worksheets/sheet1.xml',comments='xl/comments1.xml',drawing='xl/drawings/vmlDrawing1.vml';
(async()=>{
 c.exportSavedDepartment();
 const dept=await files(download);
 assert.match(dept[sheet],/<c r="G2" s="1"><v>125.5<\/v>/);
 assert.match(dept[sheet],/<f>SUM\(G2:AK2\)<\/f><v>175.5<\/v>/);
 assert.deepEqual(Array.from(dept[comments].matchAll(/ref="(\w+)"/g),m=>m[1]),['G2','N2','AK2','K3']);
 assert.match(dept[comments],/Зал &amp; &lt;свет&gt;\nАвтор · 01.01.27 12:20 МСК\nЗаявка\nОтдел\nОплачено/);
 assert.doesNotMatch(dept[comments],/Проектор|Закрытый/);
 assert.match(dept['xl/worksheets/sheet2.xml'],/Оплачено/);
 assert.match(dept[drawing],/<x:Row>1<\/x:Row><x:Column>36<\/x:Column>/);
 assert.match(dept[sheet],/legacyDrawing/);
 c.downloadExcelTemplate();assert(!(comments in await files(download)));

 const source=rows.map(row=>({...row,paymentNotes:c.wlExportPaymentNotes_(row,month)}));
 source[0].paymentNotes.push({month:'2027-02',department:'HR',messages:['Февраль']});
 assert.equal(c.wlExportPaymentNotes_({description:'Нет платежа',amounts:{1:0,2:''},notes:{4:{text:' '}}},month).length,0);
 const table=[['Статья','IT','HR','Итого'],['Группа',25,175.5,200.5],[category,25,175.5,200.5],[category,0,10,10]];
 table.headerRows=1;
 const body={rows:[undefined,'expense|'+category,'income|'+category].map((cfoArticle,sectionRowIndex)=>({dataset:{cfoArticle},sectionRowIndex}))};
 c.annotateCfoAmounts(table,body,source,['IT','HR'],month);
 const exported=table.map(c.yearReportRow);
 assert.equal(exported[1].notes,undefined);assert.equal(exported[2].values[3],200.5);
 const notes=exported[2].notes;
 assert.match(notes[1],/IT · 04.01.2027 · 25 ₽\nДругой автор\nПроектор/);
 assert.doesNotMatch(notes[2],/Проектор|Возврат/);
 assert.match(notes[3],/01.01.2027[\s\S]*Оплачено[\s\S]*Проектор[\s\S]*31.01.2027 · 50 ₽\nЗал/);
 assert.doesNotMatch(notes[3],/Февраль|Закрытый|Возврат/);
 assert.match(exported[3].notes[3],/Возврат/);
 const cfo=await files(c.reportXlsx(table,'cfo',month));
 assert.match(cfo[comments],/ref="D4"/);assert.doesNotMatch(cfo[comments],/ref="D3"/);
 assert.match(cfo[sheet],/<c r="D4" s="1"><v>200.5<\/v>/);
 assert.match(cfo['xl/worksheets/_rels/sheet1.xml.rels'],/Target="..\/comments1.xml"/);
 assert.match(cfo['[Content_Types].xml'],/vmlDrawing/);

 c.bddsData={articles:[{id,paymentNotes:{[month]:source[0].paymentNotes}}],comments:{
  [month+'|'+id]:[{text:'Первая запись'},{kind:'hint',text:'Подсказка'},{text:'Вторая запись'}]}};
 c.bddsHistoryData={commentSources:{}};
 const plan=[[],[],[category,175.5,100,75.5,43,'Вторая запись']];plan.headerRows=2;
 const cells=Array.from({length:6},(_,cellIndex)=>({cellIndex,
  classList:{contains:s=>s===(cellIndex===1?'bdds-month-start':cellIndex===5?'bdds-comment-cell':'')},
  querySelector:()=>({dataset:{commentKey:encodeURIComponent(id),commentMonth:month}})}));
 const planBody={rows:[{sectionRowIndex:0,cells}]};
 c.annotatePlanAmounts(plan,planBody,true);
 const pf=c.yearReportRow(plan[2]);assert.match(pf.notes[1],/Оплачено/);
 assert.doesNotMatch(pf.notes[1],/Февраль|Первая/);
 assert.match(pf.notes[2],/Первая запись\nВторая запись/);assert.doesNotMatch(pf.notes[2],/Подсказка/);
 plan[2]=plan[2].slice();plan[2][2]='';c.annotatePlanAmounts(plan,planBody,true);
 assert.match(c.yearReportRow(plan[2]).notes[1],/Вторая запись/);
 plan[2]=plan[2].slice();c.annotatePlanAmounts(plan,planBody,false);
 assert.equal(plan[2][5],'');assert(!(comments in await files(c.reportXlsx(plan,'planfact','2027'))));
 const long=['Статья',3];c.addCellNote(long,1,['Я'.repeat(33000)+'Конец']);
 const overflow=await files(c.reportXlsx([long],'cfo',month));
 assert.match(overflow[comments],/Длинные примечания/);assert.match(overflow['xl/worksheets/sheet2.xml'],/Конец/);
 console.log('Numeric XLSX cells, native notes, payment and discussion mapping, annual rows and opt-out verified');
})().catch(e=>{console.error(e);process.exitCode=1;});
