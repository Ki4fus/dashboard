import {Chart} from '@gravity-ui/charts';
import {useId} from 'react';
import type {dailyPerformance} from './dailyPnl';

const number=(value:unknown)=>typeof value==='number'?value.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2}):'—';
const day=(date:string)=>date.split('-').reverse().join('/');
const dailyChange=(value:number|null)=>value===null?'—':`${value>0?'+':''}${number(value)}%`;
const marginTitle = 'Daily margin · %';
export function DailyTrend({rows,fixedLiq,averageMargin,dark}:{averageMargin:number|null;rows:ReturnType<typeof dailyPerformance>;fixedLiq:Map<string,number>;dark:boolean}) {
 const labelId=useId();
 const last=rows.at(-1);
 const categories=rows.map(row=>day(row.date));
 const fixedColor=dark?'#b5a2ff':'#7354cd';
 const amounts=new Map(rows.map(row=>[row.date,row.fixed]));
 // Liquidity can be recorded on days without a deals TOTAL.
 const dates=[...new Set([...amounts.keys(),...fixedLiq.keys()])].sort();
 const latestDate=dates.at(-1);
 const bars=[
  {label:'Fixed Amt',color:fixedColor,values:amounts},
  {label:'Fixed LIQ',color:dark?'#68d9c0':'#087e69',values:fixedLiq},
 ];
 const latestAmounts=bars.map(({values})=>latestDate && values.get(latestDate)).filter(value=>typeof value==='number');
 const total=latestAmounts.length ? latestAmounts.reduce((sum,value)=>sum+value,0) : null;
 const usdAxis=[{labels:{numberFormat:{precision:2,showRankDelimiter:true,lang:'en' as const,unit:'auto' as const}},plotLines:[{value:0,color:dark?'#68646e':'#9ca8af',width:1}]}];
 const percentColor=dark?'#7fd5d7':'#0f8991';
 const averageColor = dark ? '#ffca70' : '#b56708';
 const percentages = rows.flatMap(row => row.percentage === null ? [] : [row.percentage]);
 const reference = averageMargin !== null && Number.isFinite(averageMargin) ? averageMargin : null;
 const referenceLabel = reference === null ? '' : number(reference)+'%';
 const badgeWidth = Math.ceil(referenceLabel.length * 7.5) + 14;
 const lowestPercent = Math.min(...percentages, reference ?? Infinity);
 const highestPercent = Math.max(...percentages, reference ?? -Infinity);
 const referencePadding = Math.max(0.02, (highestPercent - lowestPercent) * 0.05);
 if(!dates.length)return <div className="empty"><span className="chart-icon">▥</span><h3>No numeric totals in the selected period</h3><p>Load an Excel workbook or change the date range.</p></div>;
 return <div className="daily-trend" aria-label="Daily P&L, fixed amount, fixed liquidity and margin">
  {rows.length>0 && <section className="trend-panel" data-trend="usd" aria-labelledby={`${labelId}-usd`}>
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
  </section>}
  <section className="trend-panel trend-panel--fixed" data-trend="fixed" aria-labelledby={`${labelId}-fixed`}>
   <div className="trend-panel-heading">
    <h3 id={`${labelId}-fixed`}>Fixed Amt &amp; Fixed LIQ · USD</h3>
    <small>{latestDate && day(latestDate)}</small>
   </div>
   <div className="fixed-legend">
    {bars.map(({label,color,values})=><div className="trend-latest" key={label}>
     <span><span className="trend-swatch" style={{background:color}} aria-hidden="true"/>{label}</span>
     <strong style={{color}}>{number(latestDate && values.get(latestDate))} <span>USD</span></strong>
    </div>)}
    <div className="trend-latest fixed-total">
     <span>Total</span>
     <strong>{number(total)} <span>USD</span></strong>
    </div>
   </div>
   {fixedLiq.size || rows.some(row=>row.fixed!==null) ? <div className="trend-plot"><Chart data={{
    chart:{margin:{left:4,right:12,top:12,bottom:0}},legend:{enabled:false},
    yAxis:usdAxis,
    xAxis:{type:'category',categories:dates.map(day)},
    series:{data:bars.map(({label,color,values})=>({
     type:'bar-x' as const,name:label+' (USD)',color,
     tooltip:{valueFormat:{type:'custom',formatter:({value}:{value:unknown})=>number(value)+' USD'}},
     data:dates.map((date,index)=>({x:index,y:values.get(date) ?? null})),
    }))},
   }}/></div> : <div className="trend-no-data">No Fixed Amt or Fixed LIQ values in the selected period.</div>}
  </section>
  {rows.length>0 && <section className="trend-panel trend-panel--percent" data-trend="percent" aria-labelledby={`${labelId}-percent`}>
   <div className="trend-panel-heading"><h3 id={`${labelId}-percent`}><span className="trend-swatch" aria-hidden="true"/>{marginTitle}</h3><div className="trend-latest"><strong>{number(last?.percentage)}<span>%</span></strong><small>{last && day(last.date)}</small></div></div>
   {percentages.length > 0 ? <>
    {reference !== null && <p className="trend-reference"><span className="trend-reference-swatch" style={{color:averageColor}} aria-hidden="true"/>Avg margin · {referenceLabel}</p>}
    <div className="trend-plot"><Chart data={{
    chart:{margin:{left:4,right:reference === null ? 12 : badgeWidth + 10,top:12,bottom:0}},legend:{enabled:false},
    yAxis:[{
     min: lowestPercent === reference ? reference - referencePadding : undefined,
     max: highestPercent === reference ? reference + referencePadding : undefined,
     labels:{numberFormat:{precision:2,lang:'en',unit:null,postfix:'%'}},
     // Keep the value at the line endpoint, outside the daily data area.
     plotShapes:reference === null ? [] : [{
      value:reference,layerPlacement:'after',
      renderer:({plotWidth})=>`<g transform="translate(${plotWidth+5},0)" data-qa="avg-margin-label" pointer-events="none">
       <rect y="-10" width="${badgeWidth}" height="20" rx="5" fill="${averageColor}"/>
       <text x="${badgeWidth/2}" y="4" text-anchor="middle" font-size="12" font-weight="600" fill="${dark?'#31220b':'#fff'}">${referenceLabel}</text>
      </g>`,
     }],
     plotLines:[
      {value:0,color:dark?'#68646e':'#9ca8af',width:1},
      ...(reference === null ? [] : [{value:reference,color:averageColor,width:2,dashStyle:'Dash' as const}]),
     ],
    }],
    xAxis:{type:'category',categories},
    series:{data:[{type:'line',name:marginTitle,color:percentColor,nullMode:'skip',marker:{enabled:true,radius:3},tooltip:{valueFormat:{type:'custom',formatter:({value})=>number(value)+'%'}},data:rows.map((row,index)=>({x:index,y:row.percentage}))}]},
   }}/></div></> : <div className="trend-no-data">No ratio values: Fixed Amt is missing or zero.</div>}
  </section>}
 </div>;
}
