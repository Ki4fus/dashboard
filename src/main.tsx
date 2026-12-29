import {MarketQuotes} from './MarketQuotes';
import {CurrencyBreakdown} from './CurrencyBreakdown';
import React from 'react';
import {createRoot} from 'react-dom/client';
import {Button, ThemeProvider, configure, DropdownMenu} from '@gravity-ui/uikit';
import {DailyTrend} from './DailyTrend';
import '@fontsource-variable/inter';
import '@gravity-ui/uikit/styles/styles.css';
import './styles.css';
import {useCardTitles} from './useCardTitles';
import {AppIcon} from './Icons';
import {DateFilter} from './DateFilter';
import {DashboardGrid, type DashboardCard} from './DashboardGrid';
import {dailyPerformance,dailyPnl,periodPnl} from './dailyPnl';
import {analytics} from './analytics';
import type {Data} from './data';
configure({lang:'en'});
const OneDriveSource = React.lazy(() => import('./OneDriveSource').then(module => ({default: module.OneDriveSource})));
const desktop = Boolean(window.dashboard);
const todayDate = () => new Intl.DateTimeFormat('en-CA', {timeZone:'Asia/Dubai',year:'numeric',month:'2-digit',day:'2-digit'}).format(new Date());
declare global {interface Window {dashboard?: {restore(): Promise<Data | null>; open(): Promise<Data | null>; refresh(): Promise<Data>}}}
const number = (n: number | null | undefined) => n == null ? '—' : new Intl.NumberFormat('en-US', {minimumFractionDigits: 2, maximumFractionDigits: 2}).format(n);
const counted = (value:number,unit:string) => `${value} ${unit}${value===1?'':'s'}`;
const changeColor = (value: number | null) => value === null || value === 0 ? 'change-neutral' : value < 0 ? 'change-negative' : 'change-positive';
type Section = 'overview' | 'total' | 'fixed' | 'rates';
const sections: {id:Section;label:string;cardIds?:string[]}[] = [
  {id:'overview',label:'Overview'},
  {id:'total',label:'P&L',cardIds:[
    'total-combined-today','total-latest','total-fx-today','total-liq-today',
    'total-combined-period','total-period','total-fx-period','total-liq-period',
    'total-average','total-margin-average','total-chart','daily-table','date-issues',
  ]},
  {id:'fixed',label:'Fixed Amount',cardIds:[
    'fixed-today','total-liq-amount-today','fixed-period','total-liq-amount-period',
    'fixed-average','currencies','daily-table','date-issues',
  ]},
  {id:'rates',label:'Rates',cardIds:['rate-today','rate-period','rate-change']},
];
const day = (d: string) => d.split('-').reverse().join('/');
function App() {
  const {titles,rename}=useCardTitles();
  const [signedIn,setSignedIn] = React.useState(desktop);
  const [toolsElement,setToolsElement] = React.useState<HTMLDivElement|null>(null);
  const [layoutEditing,setLayoutEditing] = React.useState(false);
  React.useEffect(()=>{if(!signedIn)setLayoutEditing(false);},[signedIn]);
  const [section,setSection] = React.useState<Section>('overview');
  const [theme, setTheme] = React.useState<'light' | 'dark'>(()=>{try{return localStorage.getItem('netting-theme')==='dark'?'dark':'light';}catch{return 'light';}});
  const [data, setData] = React.useState<Data | null>(null);
  const [error, setError] = React.useState('');
  const [busy, setBusy] = React.useState(true);
  const [filterReset,setFilterReset] = React.useState(0);
  const [today,setToday] = React.useState(todayDate);
  const [from, setFrom] = React.useState(() => todayDate().slice(0, 7) + '-01');
  const [to, setTo] = React.useState(() => new Intl.DateTimeFormat('en-CA', {timeZone: 'Asia/Dubai', year: 'numeric', month: '2-digit', day: '2-digit'}).format(new Date()));
  React.useEffect(()=>{try{localStorage.setItem('netting-theme',theme);}catch{/* Theme remains available without storage. */}},[theme]);
  React.useEffect(()=>{
    let previous=todayDate();
    const check=()=>{
      const next=todayDate();if(next===previous)return;
      const old=previous;previous=next;setToday(next);
      setTo(value=>value===old?next:value);
      setFrom(value=>value===old.slice(0,7)+'-01'?next.slice(0,7)+'-01':value);
    };
    const timer=setInterval(check,30000);
    window.addEventListener('focus',check);window.addEventListener('pageshow',check);document.addEventListener('visibilitychange',check);
    return()=>{clearInterval(timer);window.removeEventListener('focus',check);window.removeEventListener('pageshow',check);document.removeEventListener('visibilitychange',check);};
  },[]);
  const busyRef = React.useRef(false);
  const load = React.useCallback(async (refresh: boolean | 'restore' = false) => {
    if (busyRef.current) return;
    if (!window.dashboard) {setError('Open the desktop app to load a local Excel file.'); return;}
    busyRef.current = true; setBusy(true);
    try {const result = await window.dashboard[refresh === 'restore' ? 'restore' : refresh ? 'refresh' : 'open'](); if (result) {setData(result); setError('');}}
    catch (e) {setError(e instanceof Error ? e.message : 'Could not read the Excel workbook.');}
    finally {busyRef.current = false; setBusy(false);}
  }, []);
  React.useEffect(() => {if (desktop) void load('restore'); else setBusy(false);}, [load]);
  React.useEffect(() => {if (!desktop || !data) return; const timer = setInterval(() => void load(true), 60000); return () => clearInterval(timer);}, [Boolean(data), load]);
  const visible = (data?.points ?? []).filter(p => p.date && (!from || p.date >= from) && (!to || p.date <= to)).sort((a,b) => a.date!.localeCompare(b.date!));
  const valid = visible.filter(p => p.total !== null && !p.issue);
  const fixedValid = visible.filter(p => p.fixedUsdAmount !== null && !p.fixedIssue);
  const fixedSum = fixedValid.reduce((s,p) => s + p.fixedUsdAmount!, 0);
  const sum = valid.reduce((s,p) => s + p.total!, 0);
  const performance = dailyPerformance(visible, '', '');
  const fixedDays = performance.flatMap(row => row.fixed === null ? [] : [row.fixed]);
  const fixedDailyAverage = fixedDays.length ? fixedDays.reduce((total, value) => total + value, 0) / fixedDays.length : null;
  const issues = (data?.points ?? []).filter(p => p.issue);

  const rates = analytics(data?.operations ?? [], today, from, to);
  const fixedToday = (data?.points ?? []).filter(p => p.date === today && p.fixedUsdAmount !== null && !p.fixedIssue);
  const fixedTodaySum = fixedToday.length ? fixedToday.reduce((sum,p)=>sum+p.fixedUsdAmount!,0) : null;
  const pnlToday = dailyPnl(data?.points ?? [], today);
  const pnlPeriod = periodPnl(data?.points ?? [],from,to);
  const combinedDailyAverage = pnlPeriod.days ? pnlPeriod.combined / pnlPeriod.days : null;
  const averageMargin = combinedDailyAverage !== null && fixedDailyAverage !== null && fixedDailyAverage !== 0
    ? combinedDailyAverage / fixedDailyAverage * 100
    : null;
  const liqSummary=(start:string,end:string)=>{
    const rows=(data?.liquidity ?? []).filter(row=>(!start || row.date>=start) && (!end || row.date<=end));
    const valid=rows.filter(row=>row.value!==null && !row.issue);
    const invalid=rows.filter(row=>row.value===null || row.issue);
    return {value:valid.length?valid.reduce((sum,row)=>sum+row.value!,0):null,
      hint:!rows.length?'No AB values under matching W date headers':invalid.length?`Excluded AB values: ${invalid.slice(0,5).map(row=>'AB'+row.row).join(', ')}${invalid.length>5?'…':''}`:'column AB'};
  };
  const liqToday=liqSummary(today,today),liqPeriod=liqSummary(from,to);
  const liqFxSummary=(start:string,end:string)=>{
    const rows=(data?.liquidity ?? []).filter(row=>(!start || row.date>=start) && (!end || row.date<=end) && row.value!==null && !row.issue);
    const valid=rows.filter(row=>typeof row.fxAmount==='number' && !row.fxAmountIssue);
    const missing=rows.filter(row=>typeof row.fxAmount!=='number' || row.fxAmountIssue);
    const byDate=new Map<string,number>();
    for(const row of valid)byDate.set(row.date,(byDate.get(row.date) ?? 0)+row.fxAmount!);
    return {byDate,value:valid.length?valid.reduce((sum,row)=>sum+row.fxAmount!,0):null,
      hint:missing.length?`Excluded W values: ${missing.slice(0,5).map(row=>'W'+row.row).join(', ')}`:'column W · matching AB rows'};
  };
  const liqFxToday=liqFxSummary(today,today),liqFxPeriod=liqFxSummary(from,to);
  const cards: DashboardCard[] = [
    {id:'fixed-average',title:'Fixed Amt · Daily Average (USD)',kind:'metric',content:<><div>Fixed Amt · Daily Average (USD)</div><strong>{number(fixedDailyAverage)}</strong><small>{counted(fixedDays.length,'day')} with numeric Fixed Amt</small></>},
    {id:'total-margin-average',title:'Margin · Daily Average (%)',kind:'metric',content:<><div>Margin · Daily Average (%)</div><strong className={changeColor(averageMargin)}>{averageMargin === null ? '—' : `${number(averageMargin)}%`}</strong><small>Daily averages · P&amp;L+FX / Fixed Amt</small></>},
    ...[
      {id:'total-period',title:'P&L · Period (USD)',value:valid.length ? sum : null,detail:`${counted(valid.length,'day')} with numeric totals`},
      {id:'total-latest',title:'P&L (USD)',value:pnlToday.our,detail:day(today)},
      {id:'total-average',title:'P&L+FX · Daily Average (USD)',value:combinedDailyAverage,detail:`${counted(pnlPeriod.days,'day')} in selected period · Y + T`},
      {id:'fixed-period',title:'Fixed Amt · Period (USD)',value:fixedValid.length ? fixedSum : null,detail:`Period · ${counted(fixedValid.length,'day')} · column U`},
      {id:'fixed-today',title:'Fixed Amt (USD)',value:fixedTodaySum,detail:day(today)},
    ].map(({id,title,value,detail})=>({id,title,kind:'metric' as const,content:<><div>{title}</div><strong>{number(value)}</strong><small>{detail}</small></>})),
    {id:'total-liq-today',title:'LIQ FX P&L (USD)',kind:'metric',content:<><div>LIQ FX P&L (USD)</div><strong>{number(liqToday.value)}</strong><small>{day(today)} · {liqToday.hint}</small></>},
    {id:'total-liq-amount-today',title:'Fixed LIQ (USD)',kind:'metric',content:<><div>Fixed LIQ (USD)</div><strong>{number(liqFxToday.value)}</strong><small>{day(today)} · {liqFxToday.hint}</small></>},
    {id:'total-liq-amount-period',title:'Fixed LIQ · Period (USD)',kind:'metric',content:<><div>Fixed LIQ · Period (USD)</div><strong>{number(liqFxPeriod.value)}</strong><small>Selected period · {liqFxPeriod.hint}</small></>},
    {id:'total-liq-period',title:'LIQ FX P&L · Period (USD)',kind:'metric',content:<><div>LIQ FX P&L · Period (USD)</div><strong>{number(liqPeriod.value)}</strong><small>Selected period · {liqPeriod.hint}</small></>},
    {id:'total-fx-period',title:'FX P&L · Period (USD)',kind:'metric',content:<><div>FX P&L · Period (USD)</div><strong>{number(pnlPeriod.fx)}</strong><small>Selected period · column T</small></>},
    {id:'total-combined-period',title:'P&L+FX· Period (USD)',kind:'metric',content:<><div>P&L+FX· Period (USD)</div><strong>{number(pnlPeriod.combined)}</strong><small>Selected period · Y + T</small></>},
    {id:'total-fx-today',title:'FX P&L (USD)',kind:'metric',content:<><div>FX P&L (USD)</div><strong>{number(pnlToday.fx)}</strong><small>{day(today)} · column T</small></>},
    {id:'total-combined-today',title:'P&L+FX (USD)',kind:'metric',content:<><div>P&L+FX (USD)</div><strong>{number(pnlToday.combined)}</strong><small>{day(today)} · Y + T</small></>},
    {id:'rate-today',title:"Avg. Rate · Today",kind:'metric',content:<><div>Avg. Rate · Today</div><strong>{number(rates.current.value)}</strong><small>{day(today)} · {rates.current.count} values in E</small></>},
    {id:'rate-period',title:"Avg. Rate · Period",kind:'metric',content:<><div>Avg. Rate · Period</div><strong>{number(rates.period.value)}</strong><small>Simple average of E · {rates.period.count} values</small></>},
    {id:'rate-change',title:"Rate · Daily Change (%)",kind:'metric',content:<><div>Rate · Daily Change (%)</div><strong className={changeColor(rates.change)}>{rates.change === null ? '—' : number(rates.change) + '%'}</strong><small>{rates.previousDate ? 'Compared with ' + day(rates.previousDate) : 'No earlier day with a rate'}</small></>},
    {id:'currencies',title:"Currency breakdown / Fixed Amt",kind:'panel',content:<><h2>Currency breakdown / Fixed Amt</h2><p>Fixed Amount by currency and Fixed LIQ for the selected period</p><CurrencyBreakdown currencies={rates.currencies} fixedLiq={liqFxPeriod.value}/></>},
    {id:'total-chart',title:"Daily performance",kind:'panel',content:<><h2>Daily performance</h2><p>Selected period · Daily P&amp;L+FX, Fixed Amt, Fixed LIQ and margin</p><DailyTrend rows={performance} combinedDailyAverage={combinedDailyAverage} averageMargin={averageMargin} fixedLiq={liqFxPeriod.byDate} dark={theme==='dark'}/></>},
    {id:'daily-table',title:"Daily data",kind:'panel',content:<><h2>Daily data</h2><div className="table-scroll"><table><thead><tr><th>Date</th><th>P&L (USD)</th><th>Fixed Amount (USD)</th><th>Excel row</th><th>Status</th></tr></thead><tbody>{visible.length ? [...visible].reverse().map(p=><tr key={p.row}><td>{day(p.date!)}</td><td className="numeric-value">{number(p.total)}</td><td className="numeric-value" title={p.fixedIssue ?? undefined}>{number(p.fixedUsdAmount)}</td><td>{p.row}</td><td>{p.issue ?? 'Saved Excel total'}</td></tr>) : <tr><td colSpan={5} className="empty-row">No data loaded or no data in this period</td></tr>}</tbody></table></div></>},
    {id:'date-issues',title:"Check Excel dates",kind:'panel',content:<><h2>Check Excel dates</h2><p>These blocks have missing or unresolved dates. Their totals are excluded from dated calculations.</p>{issues.filter(p=>!p.date).map(p=><p key={p.row}>Row {p.row}: {p.issue}</p>)}</>},
  ];
  const currentSection = sections.find(item=>item.id===section)!;
  const {cardIds} = currentSection;
  const sectionCards = cardIds ? cards.filter(card=>cardIds.includes(card.id)) : cards;
  return <ThemeProvider theme={theme}><div className={signedIn?'shell':'auth-shell'}>

    <main className={signedIn?'dashboard-main':'auth-main'}>{!signedIn && <div className="auth-brand"><img src="./netting-logo.svg" width="36" height="36" alt=""/><span>Netting Dashboard</span></div>}{signedIn && <header><div><div className="eyebrow">EXECUTIVE DASHBOARD</div><h1 className="dashboard-title"><img src="./netting-logo.svg" width="32" height="32" alt=""/><span>Netting Dashboard</span></h1><p>{currentSection.label} · RUB Deals Rates</p></div><div className="header-right"><div className="powered-by">Powered by LSD</div><div className="actions header-actions">{desktop && <><Button size="l" view="action" loading={busy} onClick={() => void load()}>Open Excel</Button><Button size="l" disabled={!data || busy} onClick={() => void load(true)}>Refresh</Button></>}<Button view="flat" size="l" className="icon-button" title={theme==='light'?'Dark theme':'Light theme'} aria-label={theme==='light'?'Dark theme':'Light theme'} onClick={()=>setTheme(theme==='light'?'dark':'light')}><AppIcon name={theme==='light'?'moon':'sun'}/></Button><Button view={layoutEditing?'outlined-info':'flat'} size="l" className="icon-button layout-toggle" disabled={!data || busy} title={layoutEditing?'Finish arranging cards':'Arrange cards'} aria-label="Arrange cards" selected={layoutEditing} onClick={()=>setLayoutEditing(value=>!value)}><AppIcon name="layout"/></Button><div ref={setToolsElement} className="header-menu-slot">{desktop && <DropdownMenu size="l" icon={<AppIcon name="menu"/>} defaultSwitcherClassName="icon-button" defaultSwitcherProps={{view:'flat','aria-label':'Open menu',title:'Menu'}} popupProps={{placement:'bottom-end'}} items={sections.map(item=>({text:item.label,selected:section===item.id,action:()=>setSection(item.id)}))}/>}</div></div></div></header>}
    {!desktop && <React.Suspense fallback={<p role="status">Preparing sign-in…</p>}><OneDriveSource onData={setData} onBusy={setBusy} onSessionChange={setSignedIn} toolsElement={toolsElement} navigation={sections} section={section} onSection={id=>setSection(id as Section)}/></React.Suspense>}
    {error && <div role="alert" className="notice">{error} {data && 'Showing data from the last successful load.'}</div>}
    {(desktop || data) && <>

    <div className="filters"><DateFilter key={`from-${filterReset}`} label="From" value={from} onChange={setFrom}/><DateFilter key={`to-${filterReset}`} label="To" value={to} onChange={setTo}/><Button onClick={()=>{setFrom('');setTo('');setFilterReset(value=>value+1);}}>All dates</Button></div>
    {from && to && from > to && <p role="alert">The start date is after the end date.</p>}
    {signedIn && !desktop && <MarketQuotes active={section==='rates'}/>}
    {signedIn && !desktop && section==='rates' && <section className="investing-rates">
      <details>
        <summary>Investing.com · Live currency cross rates</summary>
        <iframe title="Investing.com live currency cross rates" loading="lazy" width="100%" height="600"
          src="https://www.widgets.investing.com/live-currency-cross-rates?theme=darkTheme&cols=bid,ask,low,change,changePerc,time&pairs=1,9289,9298,9530,2111,160,962711"
          referrerPolicy="strict-origin-when-cross-origin"/>
      </details>
      <div className="investing-footer">
        <span>Powered by <a href="https://www.investing.com?utm_source=WMT&amp;utm_medium=referral&amp;utm_campaign=LIVE_CURRENCY_X_RATES&amp;utm_content=Footer%20Link" target="_blank" rel="nofollow noopener">Investing.com</a></span>
        <a href="https://www.investing.com/currencies/live-currency-cross-rates" target="_blank" rel="noopener noreferrer">Open rates on Investing.com ↗</a>
      </div>
    </section>}
    {signedIn && !desktop && section==='rates' && <section className="tradingview-rates" aria-labelledby="tradingview-heading">
      <div className="quotes-header">
        <h2 id="tradingview-heading">TradingView · Market overview</h2>
        <a href="./tradingview.html" target="_blank" rel="noopener noreferrer">Open quotes in a new tab ↗</a>
      </div>
      <iframe title="TradingView · FOREX and CRYPTO" src="./tradingview.html" width="100%" height="540"
        sandbox="allow-scripts allow-popups allow-popups-to-escape-sandbox" referrerPolicy="no-referrer"/>
    </section>}
    <DashboardGrid key={`${section}-${layoutEditing}`} rearrange={layoutEditing} cards={sectionCards} loading={busy} layoutId={section} titles={titles} onRename={rename}/>
    {section==='rates' && <section className="currency-widget" aria-label="Live currency cross rates">
      <iframe
        title="Live currency cross rates by Investing.com"
        src="https://www.widgets.investing.com/live-currency-cross-rates?theme=darkTheme&cols=bid,ask,change,changePerc,time&pairs=1,9281,9289,9298,1691,2111,160,962711"
        width="100%" height="600" referrerPolicy="no-referrer"
      />
      <div className="poweredBy">Powered by <a href="https://www.investing.com?utm_source=WMT&amp;utm_medium=referral&amp;utm_campaign=LIVE_CURRENCY_X_RATES&amp;utm_content=Footer%20Link" target="_blank" rel="nofollow noopener noreferrer">Investing.com</a></div>
    </section>}
    </>}
    </main></div></ThemeProvider>;
}
createRoot(document.getElementById('root')!).render(<App/>);
