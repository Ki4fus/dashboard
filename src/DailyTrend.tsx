import {Chart} from '@gravity-ui/charts';
import {useId} from 'react';
import type {dailyPerformance} from './dailyPnl';

const number=(value:unknown)=>typeof value==='number'?value.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2}):'—';
const day=(date:string)=>date.split('-').reverse().join('/');
const dailyChange=(value:number|null)=>value===null?'—':`${value>0?'+':''}${number(value)}%`;
const minimumReturnPercent = 0.4;
const marginTitle = 'Daily margin · %';
export function DailyTrend({rows,dark}:{rows:ReturnType<typeof dailyPerformance>;dark:boolean}) {
 const labelId=useId();
 const last=rows.at(-1);
 const categories=rows.map(row=>day(row.date));
 const fixedColor=dark?'#b5a2ff':'#7354cd';
 const usdAxis=[{labels:{numberFormat:{precision:2,showRankDelimiter:true,lang:'en' as const,unit:'auto' as const}},plotLines:[{value:0,color:dark?'#68646e':'#9ca8af',width:1}]}];
 const percentColor=dark?'#7fd5d7':'#0f8991';
 const minimumColor = dark ? '#ff858e' : '#c63846';
 const percentages = rows.flatMap(row => row.percentage === null ? [] : [row.percentage]);
 const lowestPercent = Math.min(...percentages);
 const highestPercent = Math.max(...percentages);
 // Leave space around the reference line when it falls outside the data range.
 const referencePadding = Math.max(0.02, (Math.max(highestPercent, minimumReturnPercent) - Math.min(lowestPercent, minimumReturnPercent)) * 0.05);
 if(!rows.length)return <div className="empty"><span className="chart-icon">▥</span><h3>No numeric totals in the selected period</h3><p>Load an Excel workbook or change the date range.</p></div>;
 return <div className="daily-trend" aria-label="Daily P&L, fixed amount and margin">
  <section className="trend-panel" data-trend="usd" aria-labelledby={`${labelId}-usd`}>
   <div className="trend-panel-heading"><h3 id={`${labelId}-usd`}><span className="trend-swatch" aria-hidden="true"/>P&amp;L · USD</h3><div className="trend-latest"><strong>{number(last?.our)} <span>USD</span></strong><small>{last && day(last.date)}{last?.pnlChange != null && ` · ${dailyChange(last.pnlChange)} vs previous day`}</small></div></div>
   {rows.some(row=>row.our!==null)?<div className="trend-plot"><Chart data={{
    chart:{margin:{left:4,right:12,top:12,bottom:0}},legend:{enabled:false},
    yAxis:usdAxis,
    xAxis:{type:'category',categories},
    tooltip:{rows:[
     {cells:[{id:'name',source:'series.name'},{id:'value',source:'data.y',align:'end'}]},
     {cells:[{id:'name',source:()=> 'Change vs previous day'},{id:'change',source:'data.custom.change',align:'end'}]},
    ]},
    series:{data:[{type:'line',name:'P&L (USD)',color:'#3585f5',nullMode:'skip',marker:{enabled:true,radius:3},tooltip:{valueFormat:{type:'custom',formatter:({value})=>number(value)+' USD'}},data:rows.map((row,index)=>({x:index,y:row.our,custom:{change:dailyChange(row.pnlChange)}}))}]},
   }}/></div>:<div className="trend-no-data">No P&amp;L values in the selected period.</div>}
  </section>
  <section className="trend-panel trend-panel--fixed" data-trend="fixed" aria-labelledby={`${labelId}-fixed`}>
   <div className="trend-panel-heading">
    <h3 id={`${labelId}-fixed`}><span className="trend-swatch" style={{background:fixedColor}} aria-hidden="true"/>Fixed Amt · USD</h3>
    <div className="trend-latest"><strong style={{color:fixedColor}}>{number(last?.fixed)} <span>USD</span></strong><small>{last && day(last.date)}</small></div>
   </div>
   {rows.some(row=>row.fixed!==null) ? <div className="trend-plot"><Chart data={{
    chart:{margin:{left:4,right:12,top:12,bottom:0}},legend:{enabled:false},
    yAxis:usdAxis,
    xAxis:{type:'category',categories},
    series:{data:[{
     type:'bar-x',name:'Fixed Amt (USD)',color:fixedColor,
     tooltip:{valueFormat:{type:'custom',formatter:({value})=>number(value)+' USD'}},
     data:rows.map((row,index)=>({x:index,y:row.fixed})),
    }]},
   }}/></div> : <div className="trend-no-data">No Fixed Amt values in the selected period.</div>}
  </section>
  <section className="trend-panel trend-panel--percent" data-trend="percent" aria-labelledby={`${labelId}-percent`}>
   <div className="trend-panel-heading"><h3 id={`${labelId}-percent`}><span className="trend-swatch" aria-hidden="true"/>{marginTitle}</h3><div className="trend-latest"><strong>{number(last?.percentage)}<span>%</span></strong><small>{last && day(last.date)}</small></div></div>
   {percentages.length > 0 ? <>
    <p className="trend-reference"><span className="trend-reference-swatch" style={{color:minimumColor}} aria-hidden="true"/>Min margin · {minimumReturnPercent}%</p>
    <div className="trend-plot"><Chart data={{
    chart:{margin:{left:4,right:12,top:12,bottom:0}},legend:{enabled:false},
    yAxis:[{
     min: lowestPercent >= minimumReturnPercent ? minimumReturnPercent - referencePadding : undefined,
     max: highestPercent <= minimumReturnPercent ? minimumReturnPercent + referencePadding : undefined,
     labels:{numberFormat:{precision:2,lang:'en',unit:null,postfix:'%'}},
     plotLines:[
      {value:0,color:dark?'#68646e':'#9ca8af',width:1},
      {value:minimumReturnPercent,color:minimumColor,width:2,dashStyle:'Dash'},
     ],
    }],
    xAxis:{type:'category',categories},
    series:{data:[{type:'line',name:marginTitle,color:percentColor,nullMode:'skip',marker:{enabled:true,radius:3},tooltip:{valueFormat:{type:'custom',formatter:({value})=>number(value)+'%'}},data:rows.map((row,index)=>({x:index,y:row.percentage}))}]},
   }}/></div></> : <div className="trend-no-data">No ratio values: Fixed Amt is missing or zero.</div>}
  </section>
 </div>;
}
