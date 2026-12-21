import React from 'react';

const colors = ['#159c9f','#578fce','#7b78b7','#d5a35b','#6daba0','#a5819e','#8396ae','#b2b879'];
const amount = (value:number) => value.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});
export function CurrencyBreakdown({currencies,fixedLiq}:{currencies:{name:string;value:number}[];fixedLiq:number|null}) {
 const [selected,setSelected]=React.useState<string|null>(null);
 const entries=currencies.map((item,index)=>({...item,color:colors[index%colors.length]}));
 if(fixedLiq!==null)entries.push({name:'Fixed LIQ',value:fixedLiq,color:'#ba7746'});
 const total=entries.reduce((sum,item)=>sum+item.value,0);
 const active=entries.find(item=>item.name===selected);
 const share=(value:number)=>total>0?value/total*100:0;
 const summary=fixedLiq!==null?'incl. Fixed LIQ':`${currencies.length} ${currencies.length===1?'currency':'currencies'}`;
 if(!entries.length)return <div className="empty"><h3>No transactions in the selected period</h3></div>;
 if(entries.some(item=>item.value<0))return <div className="empty">
  <h3>Negative totals</h3><p>A donut chart requires non-negative values.</p>
  {fixedLiq!==null && <p>Fixed LIQ · {amount(fixedLiq)} USD</p>}
  <p>Total fixed amount · {amount(total)} USD</p>
 </div>;
 let offset=0;
 return <div className="currency-layout">
  <div className="currency-chart currency-donut">
   <svg viewBox="0 0 300 300" role="img" aria-label={`Currency breakdown. Total ${amount(total)} USD. ${entries.map(item=>`${item.name} ${amount(share(item.value))}%`).join(', ')}`}>
    <circle className="donut-track" cx="150" cy="150" r="113" fill="none" strokeWidth="30"/>
    {entries.filter(item=>item.value>0).map(item=>{
     const percent=share(item.value);const start=offset;offset+=percent;
     return <circle key={item.name} cx="150" cy="150" r="113" pathLength="100" fill="none" stroke={item.color} strokeWidth={active?.name===item.name?36:30} strokeDasharray={`${percent} ${100-percent}`} strokeDashoffset={-start} transform="rotate(-90 150 150)" className={`donut-segment ${active && active.name!==item.name?'is-muted':''}`} onMouseEnter={()=>setSelected(item.name)} onMouseLeave={()=>setSelected(null)}>
      <title>{item.name}: {amount(item.value)} USD · {amount(percent)}%</title>
     </circle>;
    })}
   </svg>
   <div className="donut-center" aria-hidden="true"><span>{active?.name ?? 'Total fixed amount'}</span><strong title={amount(active?.value ?? total)}>{(active?.value ?? total).toLocaleString('en-US',{notation:'compact',maximumFractionDigits:2})}</strong><small>USD · {active ? `${amount(share(active.value))}%` : summary}</small></div>
  </div>
  <div className="currency-legend">{entries.map(item=><button type="button" className={`currency-entry ${active?.name===item.name?'is-selected':''}`} key={item.name} aria-pressed={active?.name===item.name} onClick={()=>setSelected(selected===item.name?null:item.name)} style={{'--currency-color':item.color} as React.CSSProperties}>
   <span className="currency-entry-heading"><span className="currency-name"><span className="currency-dot"/>{item.name}</span><span className="currency-share">{amount(share(item.value))}%</span></span>
   <span className="numeric-value currency-amount">{amount(item.value)} <small>USD</small></span>
   <span className="currency-bar" aria-hidden="true">{item.value>0 && <span style={{width:`${share(item.value)}%`}}/>}</span>
  </button>)}{fixedLiq!==null && <div className="currency-total"><span>Total</span><b>{amount(total)} USD</b></div>}</div>
 </div>;
}
