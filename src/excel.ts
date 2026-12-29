import ExcelJS from 'exceljs';
import type {Data} from './data';
function scalar(value: any): any {
  if (value && typeof value === 'object' && !(value instanceof Date)) {
    if ('formula' in value || 'sharedFormula' in value) return scalar(value.result);
    if ('richText' in value) return value.richText.map((t: {text: string}) => t.text).join('');
  }
  return value;
}
function liquidityDate(value: any, date1904: boolean) : string | null {
  if (value instanceof Date) return Number.isFinite(value.getTime()) ? value.toISOString().slice(0,10) : null;
  if (typeof value === 'number' && Number.isFinite(value) && value>=1 && value<=2958465) {
    const date=new Date(Date.UTC(1899,11,30)+Math.floor(value+(date1904?1462:0))*86400000);
    return Number.isFinite(date.getTime()) ? date.toISOString().slice(0,10) : null;
  }
  if (typeof value !== 'string') return null;
  const text=value.trim();
  const iso=/^(\d{4})-(\d{2})-(\d{2})(?:T.*)?$/.exec(text);
  const local=/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/.exec(text);
  const key=iso?`${iso[1]}-${iso[2]}-${iso[3]}`:local?`${local[3]}-${local[2].padStart(2,'0')}-${local[1].padStart(2,'0')}`:null;
  if(!key)return null;
  const date=new Date(key+'T00:00:00Z');return Number.isFinite(date.getTime()) && date.toISOString().slice(0,10)===key ? key:null;
}
function numericCell(cell: ExcelJS.Cell) {
  const value = cell.type === ExcelJS.ValueType.Formula ? scalar(cell.model.result) : scalar(cell.value);
  const valid = typeof value === 'number' && Number.isFinite(value);
  return {value: valid ? value : null, issue: valid ? null : value && typeof value === 'object' && 'error' in value ? `Excel error: ${value.error}` : 'No saved numeric total'};
}
function liquidityAmount(cell: ExcelJS.Cell, column='AB') {
  const raw=cell.type===ExcelJS.ValueType.Formula?scalar(cell.model.result):scalar(cell.value);
  if(typeof raw!=='string')return numericCell(cell);
  let text=raw.trim().replace(/[\s\u00a0\u202f]/g,'').replace(/−/g,'-');
  if(!text || /^[-–—]$/.test(text))return {value:0,issue:null};
  text=text.replace(/^(?:USD|\$)/i,'').replace(/(?:USD|\$)$/i,'');
  if(/^\(.*\)$/.test(text))text='-'+text.slice(1,-1);
  if(text.includes(',') && text.includes('.')){
    const decimal=text.lastIndexOf(',')>text.lastIndexOf('.')?',':'.';
    const group=decimal===','?'.':',';
    const parts=text.split(decimal);
    if(parts.length!==2 || !/^\d+$/.test(parts[1]))return {value:null,issue:`Invalid numeric text in ${column}`};
    const groups=parts[0].replace(/^[+-]/,'').split(group);
    if(groups.length>1 && (!/^\d{1,3}$/.test(groups[0]) || groups.slice(1).some(part=>!/^\d{3}$/.test(part))))return {value:null,issue:`Invalid numeric text in ${column}`};
    text=parts[0].split(group).join('')+'.'+parts[1];
  }else if(text.includes(',')){
    text=/^[+-]?\d{1,3}(?:,\d{3})+$/.test(text)?text.replace(/,/g,''):text.replace(',','.');
  }
  const value=/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(text)?Number(text):NaN;
  return Number.isFinite(value)?{value,issue:null}:{value:null,issue:`No saved numeric value in ${column}`};
}
export async function readDashboard(buffer: ArrayBuffer, name: string): Promise<Data> {
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(buffer);
  const sheet = book.getWorksheet('RUB Deals Rates');
  if (!sheet) throw new Error('Sheet RUB Deals Rates was not found.');
  const points: Data['points'] = [];
  const operations: Data['operations'] = [];
  const liquidity: NonNullable<Data['liquidity']> = [];
  // Keep dated blocks without AB details for the daily averages only.
  const emptyLiquidityDays = new Set<string>();
  let liquidityDay: string | null = null;
  const dates = new Map<string, number>();
  let datedRows = 0;
  sheet.eachRow(row => {
    // W contains a date header for the whole block; its detail rows contain RUB amounts.
    const wCell=row.getCell('W'),wValue=scalar(wCell.value);
    const dateFormat=(wCell.numFmt ?? '').replace(/"[^"]*"|\[[^\]]*\]/g,'');
    const dateHeader=wValue instanceof Date || (typeof wValue==='string' && /^(?:\d{4}-\d{2}-\d{2}|\d{1,2}[./-]\d{1,2}[./-]\d{4})(?:T.*)?$/.test(wValue.trim())) || (typeof wValue==='number' && /[dy]/i.test(dateFormat));
    if(dateHeader)liquidityDay=liquidityDate(wValue,Boolean(book.properties.date1904));
    if(dateHeader && row.number>=6450 && liquidityDay)emptyLiquidityDays.add(liquidityDay);
    if(row.number>=6450 && liquidityDay){
      const cell=row.getCell('AB'),raw=scalar(cell.value);
      const header=typeof raw==='string' && /^(?:PNL|P&L)\s*[-·]?\s*(?:USD|RUB)$/i.test(raw.trim());
      const blank=raw==null && cell.type!==ExcelJS.ValueType.Formula;
      if(!blank && !header && (!cell.isMerged || cell.master.address===cell.address)){
        const amount=liquidityAmount(cell);
        const fxAmount=dateHeader?{value:null,issue:'W contains a date header'}:liquidityAmount(wCell,'W');
        const fxAmountBlank=!dateHeader && wValue==null && wCell.type!==ExcelJS.ValueType.Formula;
        liquidity.push({date:liquidityDay,value:amount.value,issue:amount.issue,row:row.number,fxAmount:fxAmount.value,fxAmountIssue:fxAmount.issue,fxAmountBlank});
      }
    }
    const a = scalar(row.getCell('A').value);
    if (a instanceof Date && Number.isFinite(a.getTime())) {
      const date = a.toISOString().slice(0, 10);
      dates.set(date, (dates.get(date) ?? 0) + 1);
      datedRows++;
      const currency = scalar(row.getCell('L').value);
      const rate = numericCell(row.getCell('E')).value;
      const amount = numericCell(row.getCell('B')).value;
      const fixedUsdAmount = numericCell(row.getCell('U')).value;
      if (rate !== null || (amount !== null && amount !== 0) || (fixedUsdAmount !== null && fixedUsdAmount !== 0)) operations.push({date, row: row.number, currency: typeof currency === 'string' ? currency.trim().toUpperCase() : '', rate, fixedUsdAmount, hasAmount: amount !== null && amount !== 0});
    }
    if (typeof a !== 'string' || a.trim().toUpperCase() !== 'TOTAL') return;
    const y = numericCell(row.getCell('Y'));
    const t = numericCell(row.getCell('T'));
    const u = numericCell(row.getCell('U'));
    // A single conflicting row is allowed when at least two other rows agree.
    const date = [...dates].find(([, count]) => count === datedRows || (count >= 2 && count === datedRows - 1))?.[0] ?? null;
    const dateIssue = date === null ? 'The block date is missing or ambiguous' : null;
    points.push({date, total: y.value, fxPnl: t.value, fixedUsdAmount: u.value, row: row.number,
      issue: dateIssue || y.issue, fxIssue: dateIssue || t.issue, fixedIssue: dateIssue || u.issue});
    dates.clear();
    datedRows = 0;
  });
  if (!points.length) throw new Error('No TOTAL rows found.');
  for(const row of liquidity)emptyLiquidityDays.delete(row.date);
  return {sheet: sheet.name, points, operations, emptyLiquidityDays:[...emptyLiquidityDays], liquidity, name, updated: new Date().toISOString()};
}

