import {Chart} from '@gravity-ui/charts';
import {useId} from 'react';
import type {dailyPerformance} from './dailyPnl';

const number=(value:unknown)=>typeof value==='number'?value.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2}):'—';
const day=(date:string)=>date.split('-').reverse().join('/');
const dailyChange=(value:number|null)=>value===null?'—':`${value>0?'+':''}${number(value)}%`;
const marginTitle = 'Daily margin · %';
function averageLine(values:number[],average:number|null,suffix:string,qa:string,dark:boolean,color=dark?'#ffca70':'#b56708',offset=0) {
 const value=average!==null && Number.isFinite(average) ? average : null;
 const label=value===null?'':number(value)+suffix;
 const width=Math.ceil(label.length*7.5)+14;
 const low=Math.min(...values,value ?? Infinity);
 const high=Math.max(...values,value ?? -Infinity);
 const padding=Math.max(0.02,(high-low)*0.05);
 return {
  label,color,right:value===null?12:width+10,
  axis:{
   min:low===value?value-padding:undefined,
   max:high===value?value+padding:undefined,
   plotShapes:value===null?[]:[{
    value,layerPlacement:'after' as const,
    renderer:({plotWidth}:{plotWidth:number})=>`<g transform="translate(${plotWidth+5},${offset})" data-qa="${qa}" pointer-events="none">
     <rect y="-10" width="${width}" height="20" rx="5" fill="${color}"/>
     <text x="${width/2}" y="4" text-anchor="middle" font-size="12" font-weight="600" fill="${dark?'#14212a':'#fff'}">${label}</text>
    </g>`,
   }],
   plotLines:[
    {value:0,color:dark?'#68646e':'#9ca8af',width:1},
    ...(value===null?[]:[{value,color,width:2,dashStyle:'Dash' as const}]),
   ],
  },
 };
}

export function DailyTrend({rows,fixedLiq,averageMargin,combinedDailyAverage,fixedAverage,liqAverage,dark}:{fixedAverage:number|null;liqAverage:number|null;combinedDailyAverage:number|null;averageMargin:number|null;rows:ReturnType<typeof dailyPerformance>;fixedLiq:Map<string,number>;dark:boolean}) {
 const labelId=useId();
 const last=rows.at(-1);
 const categories=rows.map(row=>day(row.date));
 const fixedColor=dark?'#b5a2ff':'#7354cd';
 const liqColor=dark?'#68d9c0':'#087e69';
 const amounts=new Map(rows.map(row=>[row.date,row.fixed]));
 // Liquidity can be recorded on days without a deals TOTAL.
 const dates=[...new Set([...amounts.keys(),...fixedLiq.keys()])].sort();
 const latestDate=dates.at(-1);
 const bars=[
  {label:'Fixed Amt',color:fixedColor,values:amounts},
  {label:'Fixed LIQ',color:liqColor,values:fixedLiq},
 ];
 const latestAmounts=bars.map(({values})=>latestDate && values.get(latestDate)).filter(value=>typeof value==='number');
 const total=latestAmounts.length ? latestAmounts.reduce((sum,value)=>sum+value,0) : null;
 const usdAxis=[{labels:{numberFormat:{precision:2,showRankDelimiter:true,lang:'en' as const,unit:'auto' as const}},plotLines:[{value:0,color:dark?'#68646e':'#9ca8af',width:1}]}];
 // Place the upper label above its line and the lower one below, even for equal means.
 const both=fixedAverage!==null && liqAverage!==null;
 const amtOffset=both ? (fixedAverage>=liqAverage ? -11 : 11) : 0;
 const fixedValues=rows.flatMap(row=>row.fixed===null?[]:[row.fixed]);
 const amtLine=averageLine(fixedValues,fixedAverage,'','avg-fixed-label',dark,fixedColor,amtOffset);
 const liqLine=averageLine([...fixedLiq.values()],liqAverage,'','avg-liq-label',dark,liqColor,-amtOffset);
 const fixedLow=Math.min(0,...fixedValues,...fixedLiq.values());
 const fixedHigh=Math.max(0,...fixedValues,...fixedLiq.values());
 const fixedPadding=Math.max(0.02,(fixedHigh-fixedLow)*0.15);
 const means=[fixedAverage,liqAverage].filter(value=>value!==null);
 const percentColor=dark?'#7fd5d7':'#0f8991';
 const percentages = rows.flatMap(row => row.percentage === null ? [] : [row.percentage]);
 const marginLine=averageLine(percentages,averageMargin,'%','avg-margin-label',dark);
 const pnlLine=averageLine(rows.map(row=>row.combined),combinedDailyAverage,'','avg-pnl-label',dark);
 if(!dates.length)return <div className="empty"><span className="chart-icon">▥</span><h3>No numeric totals in the selected period</h3><p>Load an Excel workbook or change the date range.</p></div>;
 return <div className="daily-trend" aria-label="Daily P&L+FX, fixed amount, fixed liquidity and margin">
  {rows.length>0 && <section className="trend-panel" data-trend="usd" aria-labelledby={`${labelId}-usd`}>
   <div className="trend-panel-heading"><h3 id={`${labelId}-usd`}><span className="trend-swatch" aria-hidden="true"/>P&amp;L+FX · USD</h3><div className="trend-latest"><strong>{number(last?.combined)} <span>USD</span></strong><small>{last && day(last.date)}{last?.pnlChange != null && ` · ${dailyChange(last.pnlChange)} vs previous day`}</small></div></div>
   {pnlLine.label && <p className="trend-reference"><span className="trend-reference-swatch" style={{color:pnlLine.color}} aria-hidden="true"/>P&amp;L+FX · Daily Average (USD) · {pnlLine.label}</p>}
   <div className="trend-plot"><Chart data={{
    chart:{margin:{left:4,right:pnlLine.right,top:12,bottom:0}},legend:{enabled:false},
    yAxis:[{...usdAxis[0],...pnlLine.axis}],
    xAxis:{type:'category',categories},
    tooltip:{rows:[
     {cells:[{id:'name',source:'series.name'},{id:'value',source:'data.y',align:'end'}]},
     {cells:[{id:'name',source:()=> 'Change vs previous day'},{id:'change',source:'data.custom.change',align:'end'}]},
    ]},
    series:{data:[{type:'line',name:'P&L+FX (USD)',color:'#3585f5',nullMode:'skip',marker:{enabled:true,radius:3},tooltip:{valueFormat:{type:'custom',formatter:({value})=>number(value)+' USD'}},data:rows.map((row,index)=>({x:index,y:row.combined,custom:{change:dailyChange(row.pnlChange)}}))}]},
   }}/></div>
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
   <div className="fixed-averages">
    {amtLine.label && <p className="trend-reference"><span className="trend-reference-swatch" style={{color:amtLine.color}} aria-hidden="true"/>Avg Fixed Amt · {amtLine.label} USD</p>}
    {liqLine.label && <p className="trend-reference"><span className="trend-reference-swatch" style={{color:liqLine.color}} aria-hidden="true"/>Avg Fixed LIQ · {liqLine.label} USD</p>}
   </div>
   {means.length>0 ? <div className="trend-plot"><Chart data={{
    chart:{margin:{left:4,right:Math.max(amtLine.right,liqLine.right),top:12,bottom:0}},legend:{enabled:false},
    yAxis:[{
     ...usdAxis[0],
     min: Math.min(...means)-fixedLow<fixedPadding ? fixedLow-fixedPadding : undefined,
     max: fixedHigh-Math.max(...means)<fixedPadding ? fixedHigh+fixedPadding : undefined,
     plotLines:[...amtLine.axis.plotLines,...liqLine.axis.plotLines.slice(1)],
     plotShapes:[...amtLine.axis.plotShapes,...liqLine.axis.plotShapes],
    }],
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
    {marginLine.label && <p className="trend-reference"><span className="trend-reference-swatch" style={{color:marginLine.color}} aria-hidden="true"/>Avg margin · {marginLine.label}</p>}
    <div className="trend-plot"><Chart data={{
    chart:{margin:{left:4,right:marginLine.right,top:12,bottom:0}},legend:{enabled:false},
    yAxis:[{
     ...marginLine.axis,
     labels:{numberFormat:{precision:2,lang:'en',unit:null,postfix:'%'}},
    }],
    xAxis:{type:'category',categories},
    series:{data:[{type:'line',name:marginTitle,color:percentColor,nullMode:'skip',marker:{enabled:true,radius:3},tooltip:{valueFormat:{type:'custom',formatter:({value})=>number(value)+'%'}},data:rows.map((row,index)=>({x:index,y:row.percentage}))}]},
   }}/></div></> : <div className="trend-no-data">No ratio values: Fixed Amt is missing or zero.</div>}
  </section>}
 </div>;
}
