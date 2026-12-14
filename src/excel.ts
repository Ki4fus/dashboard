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
export async function readDashboard(buffer: ArrayBuffer, name: string): Promise<Data> {
  const book = new ExcelJS.Workbook();
  await book.xlsx.load(buffer);
  const sheet = book.getWorksheet('RUB Deals Rates');
  if (!sheet) throw new Error('Sheet RUB Deals Rates was not found.');
  const points: Data['points'] = [];
  const operations: Data['operations'] = [];
  const liquidity: NonNullable<Data['liquidity']> = [];
  let dates = new Set<string>();
  sheet.eachRow(row => {
    if(row.number>=6988){
      const date=liquidityDate(scalar(row.getCell('W').value),Boolean(book.properties.date1904));
      if(date){
        const cell=row.getCell('AC');const raw=scalar(cell.value);const amount=numericCell(cell);
        const empty=(raw==null && cell.type!==ExcelJS.ValueType.Formula) || (typeof raw==='string' && /^(?:\s*|\s*[-–—]\s*)$/.test(raw));
        liquidity.push({date,value:empty?0:amount.value,issue:empty?null:amount.issue,row:row.number});
      }
    }
    const a = scalar(row.getCell('A').value);
    if (a instanceof Date && Number.isFinite(a.getTime())) {
      const date = a.toISOString().slice(0, 10);
      dates.add(date);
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
    const dateIssue = dates.size !== 1 ? 'The block date is missing or ambiguous' : null;
    points.push({date: dates.size === 1 ? [...dates][0] : null, total: y.value, fxPnl: t.value, fixedUsdAmount: u.value, row: row.number,
      issue: dateIssue || y.issue, fxIssue: dateIssue || t.issue, fixedIssue: dateIssue || u.issue});
    dates = new Set<string>();
  });
  if (!points.length) throw new Error('No TOTAL rows found.');
  return {sheet: sheet.name, points, operations, liquidity, name, updated: new Date().toISOString()};
}

