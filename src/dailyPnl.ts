import type {Point} from './data';

function summarizeDay(rows: Point[]) {
  const sum = (field: 'total' | 'fxPnl', issue: 'issue' | 'fxIssue') => {
    if (!rows.length || rows.some(point => point[issue] || typeof point[field] !== 'number' || !Number.isFinite(point[field]))) return null;
    return rows.reduce((total, point) => total + point[field]!, 0);
  };
  const our = sum('total', 'issue');
  const fx = sum('fxPnl', 'fxIssue');
  return {our, fx, combined: (our ?? 0) + (fx ?? 0)};
}

export function dailyPnl(points: Point[], today: string) {
  return summarizeDay(points.filter(point => point.date === today));
}

export function periodPnl(points: Point[], from: string, to: string) {
  const days = new Map<string, Point[]>();
  for (const point of points) {
    if (!point.date || (from && point.date < from) || (to && point.date > to)) continue;
    const rows = days.get(point.date) ?? [];
    rows.push(point);
    days.set(point.date, rows);
  }
  // Sum the same combined daily result displayed by the Today card for each day.
  const combined = [...days.values()].reduce((sum, rows) => sum + summarizeDay(rows).combined, 0);
  const fxValues = [...days.values()].map(rows => summarizeDay(rows).fx).filter((value): value is number => value !== null);
  const fx = fxValues.length ? fxValues.reduce((sum, value) => sum + value, 0) : null;
  return {fx, combined, days: days.size};
}

export function dailyPerformance(points:Point[],from:string,to:string) {
  const days=new Map<string,Point[]>();
  for(const point of points){
    if(!point.date || (from && point.date<from) || (to && point.date>to))continue;
    const rows=days.get(point.date) ?? [];rows.push(point);days.set(point.date,rows);
  }
  const totals = [...days].sort(([a],[b])=>a.localeCompare(b)).map(([date,rows])=>{
    const pnl=summarizeDay(rows);
    // Match the Fixed Amt card: include saved, valid U totals and retain numeric zero.
    const fixedRows=rows.filter(row=>typeof row.fixedUsdAmount==='number' && Number.isFinite(row.fixedUsdAmount) && !row.fixedIssue);
    const fixed=fixedRows.length?fixedRows.reduce((sum,row)=>sum+row.fixedUsdAmount!,0):null;
    const ratio=fixed!==null && fixed!==0?pnl.combined/fixed*100:null;
    return {date,our:pnl.our,combined:pnl.combined,fixed,percentage:ratio!==null && Number.isFinite(ratio)?ratio:null};
  });
  return totals.map((day, index) => {
    const previous = totals[index - 1];
    const pnlChange = day.our !== null && previous?.our != null && previous.our !== 0
      ? (day.our - previous.our) / Math.abs(previous.our) * 100
      : null;
    return {...day, pnlChange: pnlChange !== null && Number.isFinite(pnlChange) ? pnlChange : null};
  });
}
