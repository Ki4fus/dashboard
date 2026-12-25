const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const ts = require('typescript');
const ExcelJS = require('exceljs');
const {readDashboard: desktopReader} = require('../electron/excel.cjs');
async function loadTs(file) {
 const source=await fs.readFile(file,'utf8');
 const code=ts.transpileModule(source,{compilerOptions:{target:ts.ScriptTarget.ES2022,module:ts.ModuleKind.CommonJS,esModuleInterop:true}}).outputText;
 const exports={};new Function('require','exports',code)(require,exports);return exports;
}
(async()=>{
 const {dailyPnl,periodPnl,dailyPerformance}=await loadTs('src/dailyPnl.ts');
 const point=(date,total,fxPnl,issue=null,fxIssue=null)=>({date,total,fxPnl,issue,fxIssue});
 const periodRows=[point('2026-11-01',100,20),point('2026-11-02',null,5,'Missing'),point('2026-11-03',30,null,null,'Missing'),point('2026-11-04',999,999),point(null,800,800)];
 assert.deepEqual(periodPnl(periodRows,'2026-11-01','2026-11-03'),{fx:25,combined:155,days:3},'Inclusive selected range, independent missing components and ambiguous dates');
 assert.deepEqual(periodPnl(periodRows,'2026-11-02','2026-11-02'),{fx:5,combined:5,days:1});
 assert.deepEqual(periodPnl(periodRows,'2026-11-03','2026-11-03'),{fx:null,combined:30,days:1});
 assert.deepEqual(periodPnl(periodRows,'2026-12-01','2026-12-02'),{fx:null,combined:0,days:0});
 assert.deepEqual(periodPnl([point('2026-11-01',10,0),point('2026-11-01',20,5)],'',''),{fx:5,combined:35,days:1},'Multiple totals on a day and numeric zero');
 const performanceRows=[
  {...point('2026-11-02',120,30),fixedUsdAmount:300,fixedIssue:null},
  {...point('2026-11-02',10,5),fixedUsdAmount:30,fixedIssue:null},
  {...point('2026-11-01',20,-5),fixedUsdAmount:100,fixedIssue:null},
  {...point('2026-11-03',10,0),fixedUsdAmount:0,fixedIssue:null},
  {...point('2026-11-04',null,25,'Missing'),fixedUsdAmount:100,fixedIssue:null},
  {...point('2026-11-05',10,5),fixedUsdAmount:null,fixedIssue:'Missing'},
  {...point(null,999,999),fixedUsdAmount:100,fixedIssue:null},
 ];
 assert.deepEqual(dailyPerformance(performanceRows,'2026-11-01','2026-11-05').map(row=>[row.date,row.percentage]),[['2026-11-01',15],['2026-11-02',50],['2026-11-03',null],['2026-11-04',25],['2026-11-05',null]],'One ratio per date, summed daily components, missing component as zero, zero denominator gap and excluded ambiguous dates');
 const dailyChanges=dailyPerformance(performanceRows,'2026-11-01','2026-11-05');
 assert.equal(dailyChanges[0].pnlChange,null);
 assert.deepEqual(dailyChanges.map(row=>row.combined),[15,165,10,25,15]);
 assert.equal(dailyChanges[1].pnlChange,1000,'Compare totals from distinct dates, including multiple TOTAL rows on one day');
 assert.equal(dailyChanges[4].pnlChange,-40,'A day with FX alone can be the baseline');
 assert.equal(dailyPerformance(performanceRows,'2026-11-02','2026-11-02').length,1,'Date filter is inclusive');
 assert.equal(dailyPerformance([{...point('2026-11-01',-10,0),fixedUsdAmount:100,fixedIssue:null}],'','')[0].percentage,-10,'Negative daily return is preserved');
 const {readDashboard:webReader}=await loadTs('src/excel.ts');
 const workbook=new ExcelJS.Workbook();const sheet=workbook.addWorksheet('RUB Deals Rates');
 sheet.getCell('A1').value='DATE FIXED';
 sheet.getCell('A2').value=new Date('2026-11-01T00:00:00Z');sheet.getCell('A3').value='TOTAL';sheet.getCell('Y3').value=999;sheet.getCell('T3').value=888;
 sheet.getCell('A4').value=new Date('2026-11-02T00:00:00Z');sheet.getCell('A5').value='TOTAL';sheet.getCell('Y5').value={formula:'SUM(Y4:Y4)',result:120.25};sheet.getCell('T5').value={formula:'SUM(T4:T4)',result:30.5};
 const dir=await fs.mkdtemp('/private/tmp/netting-pnl-');const file=dir+'/fixture.xlsx';await workbook.xlsx.writeFile(file);
 const desktop=await desktopReader(file);const bytes=await fs.readFile(file);const web=await webReader(bytes.buffer.slice(bytes.byteOffset,bytes.byteOffset+bytes.byteLength),'fixture.xlsx');
 assert.deepEqual(desktop.points,web.points,'Desktop and web readers agree');
 assert.deepEqual(dailyPnl(desktop.points,'2026-11-02'),{our:120.25,fx:30.5,combined:150.75});
 assert.deepEqual(dailyPnl(desktop.points,'2026-11-03'),{our:null,fx:null,combined:0});
 sheet.getCell('T5').value={formula:'SUM(T4:T4)',result:0};await workbook.xlsx.writeFile(file);
 assert.deepEqual(dailyPnl((await desktopReader(file)).points,'2026-11-02'),{our:120.25,fx:0,combined:120.25});
 sheet.getCell('T5').value={formula:'1/0',result:{error:'#DIV/0!'}};await workbook.xlsx.writeFile(file);
 const invalid=await desktopReader(file);assert.equal(invalid.points[1].fxIssue,'Excel error: #DIV/0!');assert.deepEqual(dailyPnl(invalid.points,'2026-11-02'),{our:120.25,fx:null,combined:120.25});
 sheet.getCell('T5').value=null;await workbook.xlsx.writeFile(file);assert.equal(dailyPnl((await desktopReader(file)).points,'2026-11-02').combined,120.25);
 sheet.getCell('T5').value='—';await workbook.xlsx.writeFile(file);assert.deepEqual(dailyPnl((await desktopReader(file)).points,'2026-11-02'),{our:120.25,fx:null,combined:120.25});
 sheet.getCell('Y5').value=null;sheet.getCell('T5').value=30.5;await workbook.xlsx.writeFile(file);assert.deepEqual(dailyPnl((await desktopReader(file)).points,'2026-11-02'),{our:null,fx:30.5,combined:30.5});
 sheet.getCell('T5').value=null;await workbook.xlsx.writeFile(file);assert.deepEqual(dailyPnl((await desktopReader(file)).points,'2026-11-02'),{our:null,fx:null,combined:0});
 sheet.getCell('Y5').value=120.25;
 sheet.getCell('A6').value=new Date('2026-11-02T00:00:00Z');sheet.getCell('A7').value='TOTAL';sheet.getCell('Y7').value=10;sheet.getCell('T7').value=5;sheet.getCell('T5').value=0;await workbook.xlsx.writeFile(file);
 assert.deepEqual(dailyPnl((await desktopReader(file)).points,'2026-11-02'),{our:130.25,fx:5,combined:135.25});
 sheet.getCell('A8').value=new Date('2026-11-02T00:00:00Z');sheet.getCell('A9').value=new Date('2026-11-03T00:00:00Z');sheet.getCell('A10').value='TOTAL';sheet.getCell('Y10').value=800;sheet.getCell('T10').value=900;await workbook.xlsx.writeFile(file);assert.deepEqual(dailyPnl((await desktopReader(file)).points,'2026-11-02'),{our:130.25,fx:5,combined:135.25},'Ambiguous dates cannot contribute to today');
 const current='2026-12-22',previous='2026-12-21',earlier='2026-12-20';
 const cases=[
  {dates:[current,current,previous,current],expected:current},
  {dates:[previous,current,current],expected:current},
  {dates:[current,previous],expected:null},
  {dates:[current,current,current,previous,previous],expected:null},
  {dates:[current,current,current,previous,earlier],expected:null},
  {dates:[],expected:null},
 ];
 let row=11;
 for(const {dates} of cases){
  for(const date of dates)sheet.getCell('A'+row++).value=new Date(date+'T00:00:00Z');
  sheet.getCell('A'+row).value='TOTAL';
  sheet.getCell('Y'+row).value=100;
  sheet.getCell('T'+row).value=25;
  sheet.getCell('U'+row).value=250;
  row++;
 }
 await workbook.xlsx.writeFile(file);
 const correctedDesktop=await desktopReader(file);
 const correctedBytes=await fs.readFile(file);
 const correctedWeb=await webReader(correctedBytes.buffer.slice(correctedBytes.byteOffset,correctedBytes.byteOffset+correctedBytes.byteLength),'fixture.xlsx');
 assert.deepEqual(correctedWeb.points,correctedDesktop.points);
 assert.deepEqual(correctedWeb.points.slice(-cases.length).map(point=>point.date),cases.map(test=>test.expected));
 assert.deepEqual(dailyPnl(correctedWeb.points,current),{our:200,fx:50,combined:250});
 assert.equal(dailyPerformance(correctedWeb.points,current,current)[0].fixed,500);

 await fs.rm(dir,{recursive:true,force:true});
 console.log('Daily P&L checks passed: desktop/web parsing, one conflicting date, date isolation, Y+T, missing values, formula zero, errors and multiple daily totals.');
})().catch(error=>{console.error(error);process.exitCode=1;});
