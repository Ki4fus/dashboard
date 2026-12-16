import {Chart} from '@gravity-ui/charts';
import {useId} from 'react';
import type {Point} from './data';
import {dailyPerformance} from './dailyPnl';

const number=(value:unknown)=>typeof value==='number'?value.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2}):'—';
const day=(date:string)=>date.split('-').reverse().join('/');
export function DailyTrend({points,from,to,dark}:{points:Point[];from:string;to:string;dark:boolean}) {
 const labelId=useId();
 const rows=dailyPerformance(points,from,to);
 const last=rows.at(-1);
 const categories=rows.map(row=>day(row.date));
 const percentColor=dark?'#7fd5d7':'#0f8991';
 if(!rows.length)return <div className="empty"><span className="chart-icon">▥</span><h3>No numeric totals in the selected period</h3><p>Load an Excel workbook or change the date range.</p></div>;
 return <div className="daily-trend" aria-label="Separate daily P&L and percentage charts">
  <section className="trend-panel" data-trend="usd" aria-labelledby={`${labelId}-usd`}>
   <div className="trend-panel-heading"><h3 id={`${labelId}-usd`}><span className="trend-swatch" aria-hidden="true"/>P&amp;L · USD</h3><div className="trend-latest"><strong>{number(last?.our)} <span>USD</span></strong><small>{last && day(last.date)}</small></div></div>
   {rows.some(row=>row.our!==null)?<div className="trend-plot"><Chart data={{
    chart:{margin:{left:4,right:12,top:12,bottom:0}},legend:{enabled:false},
    yAxis:[{labels:{numberFormat:{precision:2,showRankDelimiter:true,lang:'en',unit:'auto'}},plotLines:[{value:0,color:dark?'#68646e':'#9ca8af',width:1}]}],
    xAxis:{type:'category',categories},
    series:{data:[{type:'line',name:'P&L (USD)',color:'#3585f5',nullMode:'skip',marker:{enabled:true,radius:3},tooltip:{valueFormat:{type:'custom',formatter:({value})=>number(value)+' USD'}},data:rows.map((row,index)=>({x:index,y:row.our}))}]},
   }}/></div>:<div className="trend-no-data">No P&amp;L values in the selected period.</div>}
  </section>
  <section className="trend-panel trend-panel--percent" data-trend="percent" aria-labelledby={`${labelId}-percent`}>
   <div className="trend-panel-heading"><h3 id={`${labelId}-percent`}><span className="trend-swatch" aria-hidden="true"/>P&amp;L+FX / Fixed Amt · %</h3><div className="trend-latest"><strong>{number(last?.percentage)}<span>%</span></strong><small>{last && day(last.date)}</small></div></div>
   {rows.some(row=>row.percentage!==null)?<div className="trend-plot"><Chart data={{
    chart:{margin:{left:4,right:12,top:12,bottom:0}},legend:{enabled:false},
    yAxis:[{labels:{numberFormat:{precision:2,lang:'en',unit:null,postfix:'%'}},plotLines:[{value:0,color:dark?'#68646e':'#9ca8af',width:1}]}],
    xAxis:{type:'category',categories},
    series:{data:[{type:'line',name:'P&L+FX / Fixed Amt (%)',color:percentColor,nullMode:'skip',marker:{enabled:true,radius:3},tooltip:{valueFormat:{type:'custom',formatter:({value})=>number(value)+'%'}},data:rows.map((row,index)=>({x:index,y:row.percentage}))}]},
   }}/></div>:<div className="trend-no-data">No ratio values: Fixed Amt is missing or zero.</div>}
  </section>
 </div>;
}
