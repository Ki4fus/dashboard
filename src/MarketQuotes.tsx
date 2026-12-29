import {useEffect,useState} from 'react';
import {Button,TextInput} from '@gravity-ui/uikit';

const pairs=['USD/RUB','EUR/RUB','CNH/RUB'];
const endpoint='https://portal-east-prod.ntprog.com/rates/quotes/';
const intervalMs=10_000;
const amount=(n:unknown)=>typeof n==='number' && Number.isFinite(n) ? n : null;
const price=(n:number|null)=>n===null?'—':n.toFixed(4);
const clock=new Intl.DateTimeFormat('en-GB',{timeZone:'Asia/Dubai',day:'2-digit',month:'2-digit',hour:'2-digit',minute:'2-digit',second:'2-digit'});

type Quote={name:string;bid:number|null;offer:number|null;time:string};
function parseQuotes(body:unknown,instruments:string[]):Quote[] {
  if(!body || typeof body!=='object' || ('status' in body && body.status!=='ok') || !('data' in body) || !Array.isArray(body.data)){
    throw new Error('Invalid quote response');
  }
  const entries=body.data;
  return instruments.map(name=>{
    const item=entries.find(row=>row?.name===name);
    const timestamp=typeof item?.creationDateTime==='string' ? Date.parse(item.creationDateTime.replace(' ','T')) : NaN;
    return {name,bid:amount(item?.bid),offer:amount(item?.offer),time:Number.isFinite(timestamp)?clock.format(timestamp):'—'};
  });
}

export function MarketQuotes({active}:{active:boolean}) {
  const [key,setKey]=useState('');
  const [tom,setTom]=useState(false);
  const [quotes,setQuotes]=useState<Quote[]>([]);
  const [failed,setFailed]=useState(false);
  const [message,setMessage]=useState('');
  useEffect(()=>{
    if(!active || !key)return;
    const instruments=pairs.map(pair=>tom?pair+'_TOM':pair);
    const url=new URL(endpoint);
    for(const name of instruments)url.searchParams.append('instrument',name);
    let pending:AbortController|undefined;
    let stopped=false;
    async function check(){
      if(stopped || pending || document.hidden)return;
      const request=new AbortController();
      pending=request;
      const timeout=setTimeout(()=>request.abort(),8000);
      try{
        const response=await fetch(url,{
          headers:{'x-api-key':key},credentials:'omit',cache:'no-store',redirect:'error',
          referrerPolicy:'no-referrer',signal:request.signal,
        });
        if(stopped)return;
        if([400,401,403,429].includes(response.status)){
          stopped=true;
          setKey('');
          setQuotes([]);
          setMessage(response.status===429?'Request limit reached. Reconnect later.':response.status===400?'Check the instrument names and reconnect.':'Access denied. Check your personal API key and permissions.');
          return;
        }
        if(!response.ok)throw new Error('Request failed');
        const next=parseQuotes(await response.json(),instruments);
        if(stopped)return;
        setFailed(false);
        setQuotes(next);
        const missing=next.filter(q=>q.bid===null && q.offer===null);
        setMessage(missing.length ? 'No quotes for '+missing.map(q=>q.name).join(', ')+'. Check instrument names and trading hours.' : '');
      }catch{
        if(!stopped){setFailed(true);setMessage('Quotes unavailable. Retrying every 10 seconds.');}
      }finally{
        clearTimeout(timeout);
        pending=undefined;
      }
    }
    void check();
    const timer=setInterval(check,intervalMs);
    document.addEventListener('visibilitychange',check);
    return ()=>{
      stopped=true;
      clearInterval(timer);
      document.removeEventListener('visibilitychange',check);
      pending?.abort();
    };
  },[active,key,tom]);
  if(!active)return null;
  return <section className="market-quotes" aria-labelledby="quotes-heading">
    <div className="quotes-header">
      <h2 id="quotes-heading">Market quotes</h2>
      {key && <Button onClick={()=>{setKey('');setQuotes([]);setMessage('');}}>Disconnect</Button>}
    </div>
    <p>Index&amp;Currency API · {pairs.join(' · ')} · {tom?'TOM':'Standard'} · Every 10 seconds while Rates is visible</p>
    {!key && <form onSubmit={event=>{
      event.preventDefault();
      const token=String(new FormData(event.currentTarget).get('quotesKey') ?? '').trim();
      if(!/^[!-~]+$/.test(token)){setMessage('Enter your personal API key.');return;}
      setMessage('');
      setFailed(false);
      setKey(token);
    }}>
      <TextInput size="l" type="password" placeholder="Personal API key" name="quotesKey" controlProps={{'aria-label':'Personal API key',autoComplete:'off'}}/>
      <label><input type="checkbox" checked={tom} onChange={event=>setTom(event.target.checked)}/> Use _TOM</label>
      <Button type="submit" size="l" view="action">Connect</Button>
      <small>Use your own key. It stays in memory until reload, disconnect or sign-out.</small>
    </form>}
    {message && <p role="status">{message}{quotes.length>0 && failed && ' Showing last received quotes.'}</p>}
    {key && !quotes.length && !message && <p role="status">Loading quotes…</p>}
    {quotes.length>0 && <div className="quote-list">{quotes.map(({name,bid,offer,time})=>
      <article key={name}>
        <h3>{name}</h3>
        <dl>{[['Bid',price(bid)],['Ask',price(offer)],['Spread',price(bid!==null && offer!==null?offer-bid:null)]].map(([label,value])=>
          <div key={label}><dt>{label}</dt><dd>{value}</dd></div>)}</dl>
        <small>Quote time · Dubai · {time}</small>
      </article>
    )}</div>}
  </section>;
}
