const assert=require('node:assert/strict');
const fs=require('node:fs/promises');
const ExcelJS=require('exceljs');
const ts=require('typescript');
const {readDashboard:desktop}=require('../electron/excel.cjs');
(async()=>{
 const source=await fs.readFile('src/excel.ts','utf8');const exports={};
 new Function('require','exports',ts.transpileModule(source,{compilerOptions:{target:ts.ScriptTarget.ES2022,module:ts.ModuleKind.CommonJS,esModuleInterop:true}}).outputText)(require,exports);
 const book=new ExcelJS.Workbook(),sheet=book.addWorksheet('RUB Deals Rates');
 sheet.getCell('A1').value=new Date('2026-12-14T00:00:00Z');sheet.getCell('A2').value='TOTAL';sheet.getCell('Y2').value=0;
 const cases=[
  ['1 234,56',1234.56],['1\u202f234.56',1234.56],['1,234.56',1234.56],['1.234,56',1234.56],['1,234',1234],['-45,67',-45.67],['(1,234.50)',-1234.5],['$ 1,234.50',1234.5],
  [{formula:'TEXT(1234.5,"0.00")',result:'1234.50'},1234.5],[{formula:'1-1',result:0},0],[{richText:[{text:'2 500,25'}]},2500.25],['hello',null],['1,2,3',null],[{error:'#VALUE!'},null],[{formula:'SUM(A1)'},null],['—',0]
 ];
 for(const [index,[value]] of cases.entries()){const row=6988+index;sheet.getCell(`W${row}`).value=new Date('2026-12-14T00:00:00Z');sheet.getCell(`AC${row}`).value=value;}
 sheet.getCell('W6987').value=new Date('2026-12-14T00:00:00Z');sheet.getCell('AC6987').value=999;
 const directory=await fs.mkdtemp('/private/tmp/netting-liquidity-');
 try {
  const file=directory+'/fixture.xlsx';await book.xlsx.writeFile(file);const buffer=await fs.readFile(file);
  const web=await exports.readDashboard(buffer.buffer.slice(buffer.byteOffset,buffer.byteOffset+buffer.byteLength),'fixture.xlsx');const local=await desktop(file);
  assert.deepEqual(web.liquidity,local.liquidity,'Browser and desktop agree');
  assert.deepEqual(web.liquidity.map(row=>row.value),cases.map(([,expected])=>expected));
  assert.ok(web.liquidity.filter(row=>row.value===null).every(row=>row.issue),'Unavailable cells have diagnostic issues');
  assert.equal(web.liquidity[0].row,6988,'Rows before 6988 are excluded');
  const blocks=new ExcelJS.Workbook(),block=blocks.addWorksheet('RUB Deals Rates');
  block.getCell('A1').value=new Date('2026-12-14T00:00:00Z');block.getCell('A2').value='TOTAL';block.getCell('Y2').value=0;
  block.getCell('W6987').value=new Date('2026-12-13T00:00:00Z');block.getCell('AC6987').value=999;
  block.getCell('W6988').value=4444.44;block.getCell('AC6988').value=10;
  block.mergeCells('W7006:Z7006');block.getCell('W7006').value=new Date('2026-12-14T00:00:00Z');
  block.getCell('W7014').value=3333333.33;block.getCell('AC7014').value='PNL - USD';block.getCell('AA7014').value=80;
  block.getCell('W7017').value=12345.67;block.getCell('AB7017').value=8000;block.getCell('AC7017').value={formula:'AB7017/AA7014',result:100};
  block.getCell('W7018').value=98765.43;block.getCell('AC7018').value={formula:'AB7018/AA7014',result:245.75};
  block.getCell('W7021').value=new Date('2026-12-15T00:00:00Z');block.getCell('W7022').value=12345.67;block.getCell('AC7022').value=25;
  block.getCell('W7023').value='31/02/2026';block.getCell('AC7023').value=888;
  await blocks.xlsx.writeFile(file);const blockBuffer=await fs.readFile(file);
  const blockWeb=await exports.readDashboard(blockBuffer.buffer.slice(blockBuffer.byteOffset,blockBuffer.byteOffset+blockBuffer.byteLength),'blocks.xlsx');
  assert.deepEqual(blockWeb.liquidity,(await desktop(file)).liquidity);
  assert.deepEqual(blockWeb.liquidity.map(row=>[row.row,row.date,row.value]),[[6988,'2026-12-13',10],[7017,'2026-12-14',100],[7018,'2026-12-14',245.75],[7022,'2026-12-15',25]]);
  assert.equal(blockWeb.liquidity.filter(row=>row.date==='2026-12-14').reduce((sum,row)=>sum+row.value,0),345.75,'Screenshot regression: AC7017 + AC7018 belongs to W7006');
  console.log('Block-date checks passed: merged W7006 header, AC7017 + AC7018 = 345.75, monetary W cells ignored, date changes and start-row boundary.');
  console.log('LIQ checks passed: localized numeric text, cached text formulas, zero, negatives, rich text, invalid cells and desktop/browser parity.');
 } finally {await fs.rm(directory,{recursive:true,force:true});}
})().catch(error=>{console.error(error);process.exitCode=1;});
