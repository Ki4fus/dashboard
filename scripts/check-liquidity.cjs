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
  [{formula:'TEXT(1234.5,"0.00")',result:'1234.50'},1234.5],[{formula:'1-1',result:0},0],[{richText:[{text:'2 500,25'}]},2500.25],['hello',null],['1,2,3',null],[{error:'#VALUE!'},null],[{formula:'SUM(A1)'},null],['—',0],[null,0]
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
  console.log('LIQ checks passed: localized numeric text, cached text formulas, zero, negatives, rich text, invalid cells and desktop/browser parity.');
 } finally {await fs.rm(directory,{recursive:true,force:true});}
})().catch(error=>{console.error(error);process.exitCode=1;});
