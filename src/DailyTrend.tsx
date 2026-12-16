import {Chart} from '@gravity-ui/charts';
import type {Point} from './data';
import {dailyPerformance} from './dailyPnl';

const number=(value:unknown)=>typeof value==='number'?value.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2}):'—';
export function DailyTrend({points,from,to,dark}:{points:Point[];from:string;to:string;dark:boolean}) {
 const rows=dailyPerformance(points,from,to);
 const percentColor=dark?'#7fd5d7':'#0f8991';
 if(!rows.some(row=>row.our!==null || row.percentage!==null))return <div className="empty"><span className="chart-icon">▥</span><h3>No numeric totals in the selected period</h3><p>Load an Excel workbook or change the date range.</p></div>;
 return <div className="daily-trend" style={{height:340}} aria-label="Daily P&L and P&L plus FX as a percentage of Fixed Amount">
  <Chart data={{
   legend:{enabled:true},
   yAxis:[
    {title:{text:'USD'},labels:{numberFormat:{precision:2,showRankDelimiter:true,lang:'en',unit:null},style:{fontColor:'#3585f5'}}},
    {position:'right',title:{text:'%'},grid:{enabled:false},labels:{numberFormat:{precision:2,lang:'en',unit:null,postfix:'%'},style:{fontColor:percentColor}}},
   ],
   xAxis:{type:'category',categories:rows.map(row=>row.date.split('-').reverse().join('/'))},
   series:{data:[
    {type:'line',name:'P&L (USD)',color:'#3585f5',yAxis:0,nullMode:'skip',marker:{enabled:true,radius:3},tooltip:{valueFormat:{type:'custom',formatter:({value})=>number(value)+' USD'}},data:rows.map((row,index)=>({x:index,y:row.our}))},
    {type:'line',name:'P&L+FX / Fixed Amt (%)',color:percentColor,yAxis:1,nullMode:'skip',marker:{enabled:true,radius:3},tooltip:{valueFormat:{type:'custom',formatter:({value})=>number(value)+'%'}},data:rows.map((row,index)=>({x:index,y:row.percentage}))},
   ]},
  }}/>
 </div>;
}
