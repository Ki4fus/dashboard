const {chromium} = require('playwright');
const ExcelJS = require('exceljs');
const assert = require('node:assert/strict');
const fs = require('node:fs/promises');
const {readDashboard} = require('../electron/excel.cjs');
(async()=>{
 const book=new ExcelJS.Workbook(),sheet=book.addWorksheet('RUB Deals Rates');
 const day=new Intl.DateTimeFormat('en-CA',{timeZone:'Asia/Dubai',year:'numeric',month:'2-digit',day:'2-digit'}).format(new Date());
 sheet.getCell('A1').value=new Date(day+'T00:00:00Z');sheet.getCell('E1').value=80;sheet.getCell('L1').value='USD';sheet.getCell('U1').value=200;
 sheet.getCell('A2').value='TOTAL';sheet.getCell('Y2').value={formula:'100+23',result:123};sheet.getCell('T2').value=50;sheet.getCell('U2').value={formula:'100+100',result:200};
 sheet.getCell('A3').value='TOTAL'; // An ambiguous block exercises removal of the old warning summary.
 sheet.spliceRows(2,0,[],[]);
 for(const [row,currency,value] of [[2,'EUR',100],[3,'GBP',50]]){sheet.getCell(`A${row}`).value=new Date(day+'T00:00:00Z');sheet.getCell(`L${row}`).value=currency;sheet.getCell(`U${row}`).value=value;}
 const previousLiqDay=new Date(new Date(day+'T00:00:00Z').getTime()-86400000);
 for(const [row,date,value] of [[6449,new Date(day+'T00:00:00Z'),900],[6450,previousLiqDay,{formula:'10+2.5',result:12.5}],[6989,previousLiqDay,5.25],[6990,previousLiqDay,7],[6991,previousLiqDay,'—'],[6993,previousLiqDay,{error:'#DIV/0!'}]]){sheet.getCell(`W${row}`).value=date;sheet.getCell(`AB${row}`).value=value;}
 sheet.getCell('W6992').value='31/02/2026';sheet.getCell('AB6992').value=999;
 sheet.mergeCells('W7006:Z7006');sheet.getCell('W7006').value=new Date(day+'T00:00:00Z');
 sheet.getCell('AB7014').value='PNL - RUB';sheet.getCell('W7017').value=12345.67;sheet.getCell('W7018').value=98765.43;
 sheet.getCell('AB7017').value={formula:'AD7017/AA7014',result:100};sheet.getCell('AB7018').value={formula:'AD7018/AA7014',result:245.75};
 sheet.getCell('W6449').value=previousLiqDay;sheet.getCell('W6450').value=10.25;
 const bytes=Buffer.from(await book.xlsx.writeBuffer());
 const fixture='/private/tmp/netting-web-fixture.xlsx';await fs.writeFile(fixture,bytes);
 const expected=await readDashboard(fixture);
 const browser=await chromium.launch({executablePath:'/Applications/Google Chrome.app/Contents/MacOS/Google Chrome',headless:true});
 try {
 const page=await browser.newPage({hasTouch:true});const errors=[];page.on('pageerror',e=>errors.push(e.message));
 let tag='version-1',downloads=0,forbidden=false,invalid=false,pages=0,sharedReads=0,missingDownload=false,remoteFull=false;
 const authMock=`export class InteractionRequiredAuthError extends Error {};
 export const BrowserCacheLocation={SessionStorage:'sessionStorage'};
 export class PublicClientApplication {
 constructor(){this.account=sessionStorage.getItem('test-login')?{username:'user@example.com',homeAccountId:'test-user'}:null;}
 async initialize(){} async handleRedirectPromise(){return null;} getActiveAccount(){return this.account;} setActiveAccount(a){this.account=a;} getAllAccounts(){return this.account?[this.account]:[];}
 async loginRedirect(){sessionStorage.setItem('test-login','1');location.reload();} async acquireTokenSilent(request){const remaining=Number(sessionStorage.getItem('test-token-failures')||0);if(remaining){sessionStorage.setItem('test-token-failures',String(remaining-1));throw Object.assign(new Error('timed_out'),{errorCode:'timed_out'});}sessionStorage.setItem('test-force-refresh',String(Boolean(request.forceRefresh)));return {accessToken:'test-token'};} async acquireTokenRedirect(){sessionStorage.setItem('test-reconnect','yes');}
 async logoutRedirect(){sessionStorage.removeItem('test-login');location.reload();}
 }`;
 await page.route(/\/[^/?]*azure[^/?]*msal[^/?]*\.js(?:\?|$)/,r=>r.fulfill({contentType:'application/javascript',body:authMock}));
 await page.route('https://graph.microsoft.com/**',async route=>{
  assert.equal(route.request().headers().authorization,'Bearer test-token');
  const url=new URL(route.request().url());let body;
  if(forbidden)return route.fulfill({status:403,body:'{}'});
  if(url.pathname.endsWith('/search/query')) {assert.equal(route.request().method(),'POST');const request=route.request().postDataJSON().requests[0];assert.deepEqual(request.entityTypes,['driveItem']);assert.ok(request.query.queryString.includes('filetype:xlsx'));body={value:[{hitsContainers:[{moreResultsAvailable:false,hits:[{hitId:'book',resource:{id:'book',name:'RUB RATES LOG.xlsx',webUrl:'https://example.sharepoint.com/personal/colleague/Documents/RUB%20RATES%20LOG.xlsx',parentReference:{driveId:'colleague-drive'},file:{}}}]}]}]};}
  else if(url.pathname.endsWith('/root/children'))body={value:[{id:'folder',name:'Reports',folder:{}}]};
  else if(url.pathname.endsWith('/folder/children')) {pages++;body=url.searchParams.has('page')?{value:[{id:'book',name:'Report.xlsx',file:{}}]}:{value:[], '@odata.nextLink':'https://graph.microsoft.com/v1.0/me/drive/items/folder/children?page=2'};}
  else {const shared=url.pathname.includes('/drives/colleague-drive/');if(shared)sharedReads++;body={id:'book',name:url.pathname.includes('/drives/')?'RUB RATES LOG.xlsx':'Report.xlsx',cTag:tag,'@microsoft.graph.downloadUrl':'https://download.example.com/book.xlsx'};if(missingDownload || (shared && url.searchParams.has('$select')))delete body['@microsoft.graph.downloadUrl'];if(shared && remoteFull && !url.searchParams.has('$select')){delete body['@microsoft.graph.downloadUrl'];body.remoteItem={id:'actual',parentReference:{driveId:'origin-drive'}};}}
  await route.fulfill({contentType:'application/json',body:JSON.stringify(body)});
 });
 await page.route('https://download.example.com/**',async route=>{downloads++;assert.equal(route.request().headers().authorization,undefined);await route.fulfill({body:invalid?Buffer.from('invalid excel'):bytes});});
 const menuAction=async name=>{await page.getByRole('button',{name:'Open menu',exact:true}).click();await page.getByRole('menuitem',{name,exact:true}).click();};
 await page.addInitScript(()=>window===window.top && localStorage.setItem('netting.dashboard.card-order.v1',JSON.stringify(['rate-change','fixed-today','total-period','total-latest'])));
 await page.addInitScript(()=>{if(window!==window.top)return;if(!localStorage.getItem('netting.dashboard.card-order.v2.grouped'))localStorage.setItem('netting.dashboard.card-order.v2.grouped',JSON.stringify(['total-combined-today','fixed-today','total-latest','total-fx-today','total-liq-today','total-liq-amount-today']));});
 await page.addInitScript(()=>window===window.top && localStorage.setItem('netting.dashboard.card-order.v3.daily-order',JSON.stringify(['currencies','total-chart','fixed-today','total-combined-today','total-latest','total-fx-today'])));
 await page.goto('http://localhost:5173/');
 await page.getByRole('button',{name:'Sign in with Microsoft',exact:true}).waitFor();
 for(const width of [390,768,1440]) {
  await page.setViewportSize({width,height:900});await page.evaluate(()=>document.fonts.ready);
  assert.equal(await page.locator('#dashboard-sidebar').count(),0,'No sidebar before authentication');
  assert.equal(await page.locator('.header-actions').count(),0,'No theme or menu before authentication');
  assert.equal(await page.getByRole('button').count(),1,'Only sign-in action is shown');
  assert.ok(await page.locator('.welcome').evaluate(e=>{const r=e.getBoundingClientRect();return Math.abs(r.x+r.width/2-innerWidth/2)<2&&Math.abs(r.y+r.height/2-innerHeight/2)<2;}),'Login card centered in viewport');
  await page.screenshot({path:`/private/tmp/netting-auth-${width}.png`});
 }
 await page.getByRole('button',{name:'Sign in with Microsoft',exact:true}).click();
 await menuAction('My OneDrive');
 await page.getByRole('button',{name:/Reports/}).click();await page.getByRole('button',{name:/Report.xlsx/}).click();
 await page.getByRole('heading',{name:'Daily data',exact:true}).waitFor();
 assert.equal(pages,2);assert.equal(downloads,1);assert.equal(await page.locator('aside,#dashboard-sidebar').count(),0,'No sidebar after sign-in');assert.equal(await page.locator('body').evaluate(e=>/[А-Яа-яЁё]/.test(e.innerText)),false,'Dashboard labels are in English');
 assert.ok((await page.locator('[data-card-id="total-combined-today"]').textContent()).includes('173.00'));
 assert.equal(await page.locator('[data-card-id="total-fx-period"] strong').textContent(),'50.00');
 assert.equal(await page.locator('[data-card-id="total-combined-period"] strong').textContent(),'173.00');
 assert.equal(await page.locator('[data-card-id="total-period"] strong').textContent(),'123.00','P&L period retains column Y');
 const currency=page.locator('[data-card-id="currencies"]');
 assert.equal(await currency.locator('.card-heading > span').innerText(),'CURRENCY BREAKDOWN / FIXED AMT');
 const fixedLiq=111111.10+(previousLiqDay.toISOString().slice(0,7)===day.slice(0,7)?10.25:0);
 const combinedFixedAmount=fixedLiq+350;
 const usdAmount=value=>value.toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2});
 assert.equal(await currency.locator('.donut-segment').count(),4);
 const liquidity=currency.getByRole('button',{name:/Fixed LIQ/});
 assert.equal(await liquidity.locator('.currency-amount').textContent(),`${usdAmount(fixedLiq)} USD`);
 assert.equal(await liquidity.locator('.currency-share').textContent(),`${usdAmount(fixedLiq/combinedFixedAmount*100)}%`);
 assert.equal(await currency.locator('.currency-total b').textContent(),`${usdAmount(combinedFixedAmount)} USD`);

 const eur=page.locator('button.currency-entry').filter({has:page.locator('.currency-name',{hasText:'EUR'})});
 await eur.click();assert.equal(await eur.getAttribute('aria-pressed'),'true');assert.equal(await page.locator('.donut-center>span').textContent(),'EUR');assert.equal(await currency.locator('.donut-segment.is-muted').count(),3);await eur.click();
 assert.equal(await currency.locator('.donut-center strong').getAttribute('title'),usdAmount(combinedFixedAmount));
 await page.locator('.metric-groups').screenshot({path:'/private/tmp/netting-depth-light.png'});
 await page.locator('[data-card-id="currencies"]').screenshot({path:'/private/tmp/netting-donut-light.png'});
 assert.equal(await page.locator('[data-card-id="total-liq-today"] strong').textContent(),'345.75','LIQ today assigns AB7017 and AB7018 to the W7006 date header');
 const expectedLiqPeriod=345.75+(previousLiqDay.toISOString().slice(0,7)===day.slice(0,7)?24.75:0);
 assert.equal(await page.locator('[data-card-id="total-liq-period"] strong').textContent(),expectedLiqPeriod.toFixed(2));
 assert.equal(await page.locator('[data-card-id="total-liq-amount-today"] strong').textContent(),'111,111.10','W is summed only on rows corresponding to valid AB amounts');
 assert.equal(await page.getByRole('heading',{name:/^today's deals$/i}).count(),1);
 assert.equal(await page.getByRole('heading',{name:/^today's liquidity$/i}).count(),1);
 assert.equal(await page.locator('[data-group-id="today-fixed"]').count(),0);
 assert.equal(await page.locator('[data-card-id="total-liq-amount-period"] strong').textContent(),(111111.1+(previousLiqDay.toISOString().slice(0,7)===day.slice(0,7)?10.25:0)).toLocaleString('en-US',{minimumFractionDigits:2,maximumFractionDigits:2}));
 assert.equal(await page.locator('[data-group-id="today-pnl"] .card-heading,[data-group-id="today-liq"] .card-heading').evaluateAll(nodes=>nodes.some(node=>node.textContent.includes('Today'))),false,'Daily block card names omit Today');
 assert.equal(await page.getByRole('button',{name:'Rename: Fixed LIQ (USD)',exact:true}).count(),1);
 const startField=page.getByRole('textbox',{name:'From',exact:true}),endField=page.getByRole('textbox',{name:'To',exact:true});
 const initialStart=await startField.inputValue(),initialEnd=await endField.inputValue();
 await startField.fill('');await endField.fill(new Intl.DateTimeFormat('en-GB',{timeZone:'UTC'}).format(previousLiqDay));await endField.blur();
 assert.equal(await page.locator('[data-card-id="total-liq-amount-period"] strong').textContent(),'10.25','Fixed LIQ period follows the selected date range');
 assert.equal(await currency.locator('.donut-segment').count(),1,'Liquidity can be the only slice');
 assert.equal(await liquidity.locator('.currency-share').textContent(),'100.00%');
 assert.equal(await currency.locator('.currency-total b').textContent(),'10.25 USD');
 assert.equal(await page.locator('[data-card-id="total-liq-amount-today"] strong').textContent(),'111,111.10','Daily Fixed LIQ ignores the period filter');
 const fixedTrend=page.locator('[data-trend="fixed"]');
 await fixedTrend.locator('svg').waitFor();
 assert.deepEqual(await fixedTrend.locator('.trend-latest strong').allTextContents(),['— USD','10.25 USD','10.25 USD']);
 await startField.fill(initialStart);await endField.fill(initialEnd);await endField.blur();
 const trend=page.locator('[data-card-id="total-chart"]');
 assert.equal(await trend.locator('.card-heading > span').innerText(),'DAILY PERFORMANCE');
 await trend.getByRole('heading',{name:'Daily margin · %',exact:true}).waitFor();
 await fixedTrend.getByRole('heading',{name:'Fixed Amt & Fixed LIQ · USD',exact:true}).waitFor();
 await fixedTrend.locator('svg').waitFor();
 assert.deepEqual(await fixedTrend.locator('.trend-latest strong').allTextContents(),['200.00 USD','111,111.10 USD','111,311.10 USD']);
 assert.equal(await trend.locator('.trend-panel').count(),3,'Each daily metric has its own chart');
 assert.equal(await trend.locator('[data-trend="usd"] svg').count(),1);assert.equal(await trend.locator('[data-trend="percent"] svg').count(),1);
 assert.ok((await trend.locator('[data-trend="percent"] .trend-latest').textContent()).includes('86.50%'));
 const usdTrend=trend.locator('[data-trend="usd"]');
 await usdTrend.getByRole('heading',{name:'P&L+FX · USD',exact:true}).waitFor();
 assert.equal(await usdTrend.locator('.trend-latest strong').textContent(),'173.00 USD');
 assert.equal(await usdTrend.locator('.trend-reference').textContent(),'P&L+FX · Daily Average (USD) · 173.00');
 await usdTrend.locator('[data-qa="avg-pnl-label"] text').waitFor();
 assert.equal(await usdTrend.locator('[data-qa="avg-pnl-label"] text').textContent(),await page.locator('[data-card-id="total-average"] strong').textContent());
 const axisDates=await trend.locator('.trend-panel').evaluateAll(panels=>panels.map(panel=>[...panel.querySelectorAll('svg text')].map(e=>e.textContent).filter(text=>/\d{2}\/\d{2}\/\d{4}/.test(text))));assert.deepEqual(axisDates[0],axisDates[2]);
 assert.ok((await trend.locator('svg text').allTextContents()).some(text=>text.includes('%')),'Percentage panel displays percentage units');
 await trend.screenshot({path:'/private/tmp/netting-percent-chart-light.png'});
 const expectedGroups=[['fixed-today','total-combined-today','total-latest','total-fx-today'],['total-liq-amount-today','total-liq-today'],['total-period','fixed-period','total-fx-period','total-combined-period','total-liq-period','total-liq-amount-period'],['total-average','fixed-average','total-margin-average'],['rate-today','rate-period','rate-change']];
 assert.equal(await page.locator('[data-card-id="total-change"]').count(),0);
 assert.equal(await trend.locator('[data-trend="percent"] .trend-reference').textContent(),'Avg margin · 86.50%');
 assert.equal(await page.locator('[data-card-id="total-margin-average"] strong').textContent(),'86.50%');
 assert.equal(await page.locator('[data-card-id="fixed-average"] strong').textContent(),'200.00');
 assert.equal(await page.locator('[data-subgroup-id="period-deals"] .dashboard-card').count(),4);
 assert.equal(await page.locator('[data-subgroup-id="period-liquidity"] .dashboard-card').count(),2);
 const groupCards=()=>page.locator('.metric-group').evaluateAll(groups=>groups.map(group=>[...group.querySelectorAll('.dashboard-card')].map(card=>card.dataset.cardId)));
 assert.deepEqual(await groupCards(),expectedGroups,'Five metric blocks follow the requested hierarchy');
 assert.equal(await page.locator('.notice').count(),0,'No filename/Loaded-at/error-count summary, including with invalid totals');
 const calendar=page.getByRole('button',{name:'Choose date: From',exact:true});
 await calendar.click();await page.getByRole('dialog',{name:'Calendar: From'}).waitFor();await calendar.click();await page.getByRole('dialog',{name:'Calendar: From'}).waitFor({state:'hidden'});
 await calendar.click();await page.getByRole('heading',{name:'Netting Dashboard',exact:true}).click();await page.getByRole('dialog',{name:'Calendar: From'}).waitFor({state:'hidden'});
 await calendar.click();await page.keyboard.press('Escape');await page.getByRole('dialog',{name:'Calendar: From'}).waitFor({state:'hidden'});
 await calendar.click();await page.getByRole('button',{name:day.split('-').reverse().join('/'),exact:true}).click();await page.getByRole('dialog',{name:'Calendar: From'}).waitFor({state:'hidden'});assert.equal(await page.getByRole('textbox',{name:'From',exact:true}).inputValue(),day.split('-').reverse().join('/'));
 assert.equal(await page.locator('.drag-handle').count(),0,'No per-card move buttons');assert.equal(await page.locator('.is-rearrangeable').count(),0,'Layout is locked by default');assert.equal(await page.getByRole('button',{name:'Arrange cards',exact:true}).getAttribute('aria-pressed'),'false');
 await page.getByRole('button',{name:'Dark theme',exact:true}).click();assert.equal(await page.getByRole('button',{name:'Light theme',exact:true}).count(),1);await page.locator('.metric-groups').screenshot({path:'/private/tmp/netting-depth-dark.png'});await page.locator('[data-card-id="currencies"]').screenshot({path:'/private/tmp/netting-donut-dark.png'});await page.locator('[data-card-id="total-chart"]').screenshot({path:'/private/tmp/netting-percent-chart-dark.png'});
 await page.getByRole('button',{name:'Open menu',exact:true}).click();await page.keyboard.press('Escape');await page.getByRole('menuitem',{name:'Sign out',exact:true}).waitFor({state:'hidden'});
 await page.evaluate(()=>document.fonts.ready);assert.equal(await page.evaluate(()=>document.fonts.check('14px "Inter Variable"','Dashboard')),true,'Local English font loaded');
 const parsed=await page.evaluate(async base64=>{const {readDashboard}=await import('/src/excel.ts');return readDashboard(Uint8Array.from(atob(base64),c=>c.charCodeAt(0)).buffer,'Report.xlsx');},bytes.toString('base64'));
 assert.deepEqual({sheet:parsed.sheet,points:parsed.points,operations:parsed.operations,liquidity:parsed.liquidity},expected,'Browser parser matches desktop including cached formulas');
 await page.getByRole('button',{name:'Refresh',exact:true}).click();await page.waitForFunction(()=>!document.querySelector('[aria-busy="true"]'));assert.equal(downloads,1,'Unchanged version is not downloaded again');
 tag='version-2';await page.getByRole('button',{name:'Refresh',exact:true}).click();await page.waitForFunction(()=>!document.querySelector('[aria-busy="true"]'));assert.equal(downloads,2);
 forbidden=true;await page.getByRole('button',{name:'Refresh',exact:true}).click();await page.getByRole('alert').waitFor();assert.ok((await page.getByRole('alert').textContent()).includes('Showing data from the last successful'));assert.equal(await page.locator('.dashboard-card').count(),22);forbidden=false;await page.getByRole('button',{name:'Refresh',exact:true}).click();await page.waitForFunction(()=>!document.querySelector('[aria-busy="true"]'));
 for(const width of [390,768,1440]){
 await page.setViewportSize({width,height:900});await page.waitForFunction(()=>document.documentElement.scrollWidth<=innerWidth,{},{timeout:5000}).catch(async error=>{console.log(await page.evaluate(()=>[...document.querySelectorAll('body *')].filter(e=>e.getBoundingClientRect().right>innerWidth+1).map(e=>({tag:e.tagName,cls:e.className,right:e.getBoundingClientRect().right})).slice(0,25)));await page.screenshot({path:'/private/tmp/netting-ui-overflow.png',fullPage:true});throw error;});
 const overflow=await page.evaluate(()=>[...document.querySelectorAll('body *')].filter(e=>e.getBoundingClientRect().right>innerWidth+1 && getComputedStyle(e).position!=='absolute').map(e=>[e.tagName,e.className,e.getBoundingClientRect().right]).slice(0,20)); if(await page.evaluate(()=>document.documentElement.scrollWidth>innerWidth))console.log('Overflow',overflow);
 assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth>innerWidth),false,`No page overflow at ${width}`);
 const firstCards=await page.locator('.dashboard-card').evaluateAll(cards=>cards.slice(0,3).map(card=>card.dataset.cardId));
 assert.deepEqual(firstCards,['total-chart','currencies','fixed-today']);
 assert.ok(await trend.evaluate(el=>el.getBoundingClientRect().bottom<=document.querySelector('[data-card-id="currencies"]').getBoundingClientRect().top));
 assert.ok(await currency.evaluate(el=>el.getBoundingClientRect().bottom<=document.querySelector('.metric-groups').getBoundingClientRect().top));
 const badge=trend.locator('[data-qa="avg-margin-label"]');
 await badge.waitFor();
 assert.equal(await badge.locator('text').textContent(),'86.50%');
 assert.ok(await badge.evaluate(el=>{
  const rect=el.getBoundingClientRect(),panel=el.closest('.trend-plot').getBoundingClientRect();
  return rect.right<=panel.right && rect.left>=panel.left && rect.top>=panel.top && rect.bottom<=panel.bottom;
 }),'Average label fits inside the chart');
 const topButtons=page.locator('.header-actions button');
 const sourceToggle=page.getByRole('button',{name:'Report.xlsx',exact:true});
 const sourceDetails=page.locator('.source-details');
 assert.equal(await sourceToggle.getAttribute('aria-expanded'),'false');
 assert.equal(await sourceDetails.isVisible(),false);
 if(width===390)await sourceToggle.tap();else await sourceToggle.click();
 assert.equal(await sourceToggle.getAttribute('aria-expanded'),'true');
 await sourceDetails.getByText('Excel from OneDrive',{exact:true}).waitFor();
 await sourceDetails.getByText('Microsoft 365',{exact:true}).waitFor();
 await sourceDetails.getByText(/^Checked at \d{2}:\d{2}:\d{2}$/).waitFor();
 await sourceDetails.getByText('Checks for changes every minute',{exact:true}).waitFor();
 assert.ok(await sourceDetails.evaluate(element=>{const rect=element.getBoundingClientRect();return rect.left>=0&&rect.right<=innerWidth;}),'OneDrive details fit the viewport');
 if(width===390)await sourceToggle.tap();
 else if(width===768)await page.getByRole('heading',{name:'Netting Dashboard',exact:true}).click();
 else await page.keyboard.press('Escape');
 await sourceDetails.waitFor({state:'hidden'});
 assert.equal(await topButtons.count(),3);
 const topBoxes=await topButtons.evaluateAll(nodes=>nodes.map(e=>{const r=e.getBoundingClientRect();return {x:r.x,y:r.y,w:r.width,h:r.height};}));
 assert.ok(Math.abs(topBoxes[0].y-topBoxes[1].y)<1&&Math.abs(topBoxes[0].h-topBoxes[1].h)<1,'Theme and menu share a baseline and height');
 for(const button of await page.locator('button.icon-button,button.calendar-button,button.drag-handle,button.card-rename').all()) {
  if(!await button.isVisible())continue;await button.hover();
  assert.ok(await button.evaluate(e=>{const icon=e.querySelector('svg');if(!icon)return true;const a=e.getBoundingClientRect(),b=icon.getBoundingClientRect();return Math.abs(a.x+a.width/2-b.x-b.width/2)<1&&Math.abs(a.y+a.height/2-b.y-b.height/2)<1;}),'Button icon centered on hover');
 }
 for(const button of await page.locator('button.g-button:not(.icon-button)').all()) {
  if(!await button.isVisible())continue;
  assert.ok(await button.evaluate(e=>{const text=e.querySelector('.g-button__text');if(!text)return true;const a=e.getBoundingClientRect(),b=text.getBoundingClientRect();return Math.abs(a.x+a.width/2-b.x-b.width/2)<1&&Math.abs(a.y+a.height/2-b.y-b.height/2)<1;}),'Button text wrapper centered');
 }
 const columns=await page.locator('[data-group-id="rates"] .group-grid').evaluate(e=>getComputedStyle(e).gridTemplateColumns.split(' ').length);assert.equal(columns,width===390?1:width===768?2:3);assert.deepEqual(await groupCards(),expectedGroups);
 const periodColumns=await page.locator('[data-group-id="period"] .group-grid').evaluateAll(grids=>grids.map(e=>getComputedStyle(e).gridTemplateColumns.split(' ').length));assert.deepEqual(periodColumns,width===390?[1,1]:[2,2]);
 if(width===390){await page.getByRole('button',{name:/^Rename:/}).first().tap();await page.getByRole('dialog',{name:'Card name',exact:true}).waitFor();await page.getByRole('button',{name:'Cancel',exact:true}).tap();await page.getByRole('dialog',{name:'Card name',exact:true}).waitFor({state:'hidden'});await calendar.tap();await page.getByRole('dialog',{name:'Calendar: From'}).waitFor();await calendar.tap();await page.getByRole('dialog',{name:'Calendar: From'}).waitFor({state:'hidden'});await calendar.tap();await page.getByRole('heading',{name:'Netting Dashboard',exact:true}).tap();await page.getByRole('dialog',{name:'Calendar: From'}).waitFor({state:'hidden'});}
 await page.screenshot({path:`/private/tmp/netting-web-${width}.png`,fullPage:true});
 }
 await menuAction('P&L');
 assert.equal(await page.locator('.dashboard-card').count(),13);
 assert.equal(await trend.count(),1);
 assert.equal(await page.locator('[data-card-id="total-liq-amount-today"]').count(),0);
 await menuAction('Fixed Amount');
 assert.equal(await page.locator('.dashboard-card').count(),8);
 assert.equal(await currency.count(),1);
 assert.equal(await page.locator('[data-card-id="total-liq-amount-period"]').count(),1);
 assert.equal(await trend.count(),0);
 await page.route('https://widgets.tradingview-widget.com/**',route=>route.fulfill({headers:{"Access-Control-Allow-Origin":"*"},contentType:'application/javascript',body:`
  customElements.define('tv-market-overview',class extends HTMLElement{
    connectedCallback(){this.textContent=JSON.parse(this.getAttribute('symbol-sectors')).map(group=>group.sectionName).join(' · ');}
  });
 `}));
 await page.route('https://www.widgets.investing.com/**',route=>route.fulfill({contentType:'text/html',body:new URL(route.request().url()).searchParams.get('cols').includes('low')?'<p>Test cross rates</p>':'<p>Quotes</p>'}));
 const quoteRequests=[];
 await page.route('https://portal-east-prod.ntprog.com/rates/quotes/**',async route=>{
  const request=route.request();
  const names=new URL(request.url()).searchParams.getAll('instrument');
  quoteRequests.push({names,key:request.headers()['x-api-key']});
  if(quoteRequests.length===3)return route.fulfill({status:401,body:'Unauthorized'});
  const data=names.slice(0,2).reverse().map(name=>({name,bid:name.startsWith('USD')?80.15:null,offer:80.25,creationDateTime:'2026-12-29 12:30:00+00:00'}));
  await route.fulfill({json:{status:'ok',data}});
 });
 await menuAction('Rates');
 const crossRates=page.locator('.currency-widget iframe');
 await crossRates.contentFrame().getByText('Quotes').waitFor();
 assert.equal(await crossRates.getAttribute('height'),'600');
 assert.equal(await page.locator('.currency-widget a').textContent(),'Investing.com');
 assert.deepEqual(await page.locator('.dashboard-card').evaluateAll(cards=>cards.map(card=>card.dataset.cardId)),['rate-today','rate-period','rate-change']);
 const tradingView=page.locator('.tradingview-rates');
 assert.equal(await tradingView.getByRole('link',{name:/Open quotes/}).getAttribute('href'),'./tradingview.html');
 const frame=tradingView.frameLocator('iframe');
 assert.equal(await frame.locator('script[type="module"]').getAttribute('src'),'https://widgets.tradingview-widget.com/w/en/tv-market-overview.js');
 const market=frame.locator('tv-market-overview');
 await frame.getByText('FOREX · CRYPTO',{exact:true}).waitFor({timeout:6000});
 assert.deepEqual(JSON.parse(await market.getAttribute('symbol-sectors')),[
  {sectionName:'FOREX',symbols:['FX_IDC:USDRUB','FX_IDC:CNYRUB','FX_IDC:USDCNY','FX_IDC:AEDRUB','FX_IDC:AEDINR','FX_IDC:USDINR']},
  {sectionName:'CRYPTO',symbols:['BITSTAMP:BTCUSD']},
 ]);
 assert.deepEqual(await market.evaluate(el=>['time-frame','item-size','chart-size'].map(name=>el.getAttribute(name))),['3M','compact','compact']);
 assert.equal(await market.evaluate(()=>self.origin==='null'),true);
 const widget=page.locator('.investing-rates');
 await widget.locator('summary').click();
 await widget.frameLocator('iframe').getByText('Test cross rates').waitFor({timeout:5000});
 assert.equal(await widget.locator('iframe').getAttribute('src'),'https://www.widgets.investing.com/live-currency-cross-rates?theme=darkTheme&cols=bid,ask,low,change,changePerc,time&pairs=1,9289,9298,9530,2111,160,962711');
 assert.equal(await widget.getByRole('link',{name:'Investing.com',exact:true}).count(),1);
 assert.equal(await widget.getByRole('link',{name:/Open rates/}).getAttribute('href'),'https://www.investing.com/currencies/live-currency-cross-rates');
 const quotes=page.locator('.market-quotes');
 const tokenField=quotes.getByRole('textbox').or(quotes.locator('input[type="password"]'));
 const connect=quotes.getByRole('button',{name:'Connect',exact:true});
 await tokenField.fill('test-personal-token');
 await connect.click();
 await quotes.getByText('0.1000',{exact:true}).waitFor({timeout:5000});
 assert.deepEqual(quoteRequests[0],{names:['USD/RUB','EUR/RUB','CNH/RUB'],key:'test-personal-token'});
 assert.deepEqual(await quotes.locator('article dd').allTextContents(),['80.1500','80.2500','0.1000','—','80.2500','—','—','—','—']);
 assert.ok((await quotes.locator('article small').first().textContent()).includes('16:30:00'));
 assert.equal(await page.evaluate(()=>JSON.stringify([localStorage,sessionStorage]).includes('test-personal-token')),false);
 await page.setViewportSize({width:390,height:900});
 assert.ok(await quotes.evaluate(el=>el.scrollWidth<=el.clientWidth));
 assert.ok(await tradingView.evaluate(el=>el.scrollWidth<=el.clientWidth && el.querySelector('iframe').clientWidth>240));
 assert.ok(await crossRates.evaluate(el=>el.scrollWidth<=el.clientWidth && el.clientHeight===600));
 await page.setViewportSize({width:1440,height:900});
 await page.waitForRequest(req=>req.url().includes('/rates/quotes/'),{timeout:13000});
 await quotes.getByRole('button',{name:'Disconnect'}).click();
 await quotes.getByLabel('Use _TOM').check();
 await tokenField.fill('test-denied');
 await connect.click();
 await quotes.getByText(/^Access denied/).waitFor({timeout:5000});
 assert.deepEqual(quoteRequests[2].names,['USD/RUB_TOM','EUR/RUB_TOM','CNH/RUB_TOM']);
 assert.equal(await tokenField.inputValue(),'');
 await menuAction('Overview');
 assert.equal(await tradingView.count(),0);
 assert.equal(await widget.count(),0);
 assert.equal(await page.getByRole('button',{name:/^Rename:/}).count(),22,'Every card can be renamed');
 const metricTitle='P&L · Period (USD)',customMetric='Period profit';
 const chartTitle='Daily performance',customChart='Daily results';
 await page.getByRole('button',{name:`Rename: ${metricTitle}`,exact:true}).click();
 const renameDialog=page.getByRole('dialog',{name:'Card name',exact:true});await renameDialog.waitFor();
 const nameInput=renameDialog.getByRole('textbox',{name:'Card name',exact:true});
 await nameInput.fill('   ');await renameDialog.getByRole('button',{name:'Save',exact:true}).click();await renameDialog.getByText('Enter a card name.',{exact:true}).waitFor();
 await nameInput.fill(customMetric);await nameInput.press('Enter');await renameDialog.waitFor({state:'hidden'});
 await menuAction('P&L');assert.equal(await page.getByRole('button',{name:`Rename: ${customMetric}`,exact:true}).count(),1,'Name is shared across sections');
 await menuAction('Overview');
 await page.getByRole('button',{name:`Rename: ${chartTitle}`,exact:true}).click();await renameDialog.getByRole('textbox',{name:'Card name',exact:true}).fill(customChart);await renameDialog.getByRole('button',{name:'Save',exact:true}).click();await renameDialog.waitFor({state:'hidden'});
 assert.equal(await page.getByRole('heading',{name:customChart,exact:true}).count(),1,'Panel heading uses custom title');
 const saved=await page.evaluate(()=>Object.fromEntries(Object.entries(localStorage).filter(([k])=>k.startsWith('netting-source:'))));assert.deepEqual(JSON.parse(Object.values(saved)[0]),{id:'book',name:'Report.xlsx'});
 await page.reload();await page.getByRole('heading',{name:'Daily data',exact:true}).waitFor();assert.equal(downloads,3,'Reload restores source and reloads data into memory');
 assert.equal(await page.getByRole('heading',{name:customChart,exact:true}).count(),1,'Panel name survives reload');
 assert.equal(await page.getByRole('button',{name:`How it is calculated: ${customMetric}`,exact:true}).count(),1,'Tooltip remains available under renamed title');
 await page.getByRole('button',{name:`Rename: ${customMetric}`,exact:true}).click();await renameDialog.getByRole('textbox',{name:'Card name',exact:true}).fill('Do not save');await page.keyboard.press('Escape');await renameDialog.waitFor({state:'hidden'});assert.equal(await page.getByRole('button',{name:`Rename: ${customMetric}`,exact:true}).count(),1,'Cancel leaves previous name intact');
 for(const title of [customMetric,customChart]){await page.getByRole('button',{name:`Rename: ${title}`,exact:true}).click();await renameDialog.getByRole('button',{name:'Restore default name',exact:true}).click();await renameDialog.waitFor({state:'hidden'});}
 assert.equal(await trend.getByRole('heading',{name:chartTitle,exact:true}).count(),1,'Original panel title restored');
 await menuAction('Shared files');
 await page.getByRole('button',{name:/OneDrive · colleague/}).click();await page.getByRole('button',{name:'Documents',exact:true}).click();await page.getByRole('button',{name:'Back',exact:true}).click();await page.getByRole('button',{name:'Documents',exact:true}).click();
 await page.getByRole('button',{name:/RUB RATES LOG.xlsx/}).click();await page.waitForFunction(()=>!document.querySelector('[aria-busy="true"]'));assert.equal(sharedReads,2,'Missing selected annotation triggers full metadata retry');assert.equal(downloads,4,'Same item id in another drive must not reuse own-drive cache');
 const sharedSaved=await page.evaluate(()=>JSON.parse(localStorage.getItem('netting-source:test-user')));assert.deepEqual(sharedSaved,{id:'book',name:'RUB RATES LOG.xlsx',driveId:'colleague-drive'});
 await page.reload();await page.getByRole('heading',{name:'Daily data',exact:true}).waitFor();assert.equal(downloads,5);assert.equal(sharedReads,4,'Restored shared source retries full metadata in colleague drive');
 const rateGroup=page.locator('[data-group-id="rates"]');
 const beforeRates=await rateGroup.locator('.dashboard-card').evaluateAll(nodes=>nodes.map(e=>e.dataset.cardId));
 const beforeGroups=await groupCards();
 await page.getByRole('button',{name:'Arrange cards',exact:true}).click();assert.equal(await page.getByRole('button',{name:'Arrange cards',exact:true}).getAttribute('aria-pressed'),'true');assert.equal(await page.locator('.is-rearrangeable').count(),22);
 await rateGroup.locator('.dashboard-card').first().scrollIntoViewIfNeeded();await page.evaluate(()=>new Promise(resolve=>requestAnimationFrame(()=>requestAnimationFrame(resolve))));await rateGroup.locator('.dashboard-card').first().focus();await page.waitForFunction(()=>!document.querySelector('[aria-busy="true"]'));await page.keyboard.press('Space');await page.locator('.is-dragging').waitFor();await page.waitForTimeout(100);await page.keyboard.press('ArrowRight');await page.waitForTimeout(300);await page.waitForFunction(previous=>JSON.stringify([...document.querySelectorAll('[data-group-id="rates"] .dashboard-card')].map(e=>e.dataset.cardId))!==JSON.stringify(previous),beforeRates);await page.keyboard.press('Space');
 const movedRates=await rateGroup.locator('.dashboard-card').evaluateAll(nodes=>nodes.map(e=>e.dataset.cardId));assert.notDeepEqual(movedRates,beforeRates,'Cards can reorder inside a block');assert.deepEqual((await groupCards()).slice(0,4),beforeGroups.slice(0,4),'Other blocks keep their order');
 await page.getByRole('button',{name:'Arrange cards',exact:true}).click();assert.equal(await page.locator('.is-rearrangeable').count(),0,'Switching off locks every card');
 await page.reload();await page.getByRole('heading',{name:'Daily data',exact:true}).waitFor();assert.deepEqual(await rateGroup.locator('.dashboard-card').evaluateAll(nodes=>nodes.map(e=>e.dataset.cardId)),movedRates,'Block layout survives reload');
 invalid=true;tag='version-3';await page.getByRole('button',{name:'Refresh',exact:true}).click();await page.getByRole('alert').waitFor();assert.equal(await page.locator('.dashboard-card').count(),22);
 missingDownload=true;invalid=false;tag='version-4';await page.getByRole('button',{name:'Refresh',exact:true}).click();await page.getByText(/without a download URL/).waitFor();assert.equal(await page.getByRole('button',{name:'Sign in again',exact:true}).count(),0,'Missing download URL is not an authentication failure');
 missingDownload=false;remoteFull=true;await page.getByRole('button',{name:'Retry download',exact:true}).click();await page.waitForFunction(()=>!document.querySelector('[aria-busy="true"]'));assert.equal(await page.getByRole('alert').count(),0,'Retry resolves remoteItem against origin drive');
 await page.evaluate(()=>sessionStorage.setItem('test-token-failures','1'));
 await page.getByRole('button',{name:'Refresh',exact:true}).click();await page.waitForFunction(()=>!document.querySelector('[aria-busy="true"]'));
 assert.equal(await page.getByRole('alert').count(),0,'Transient token timeout recovers without logout');
 await page.evaluate(()=>sessionStorage.setItem('test-token-failures','2'));await menuAction('Shared files');await page.getByRole('alert').waitFor();
 assert.equal(await page.evaluate(()=>sessionStorage.getItem('test-reconnect')),'yes','Expired session reconnects without logout');
 assert.equal(await page.getByText('No workbooks found.',{exact:false}).count(),0,'Failed search never claims that workbooks were not found');
 await page.getByRole('button',{name:'Close file picker',exact:true}).click();await page.getByRole('button',{name:'Refresh',exact:true}).click();await page.waitForFunction(()=>!document.querySelector('[aria-busy="true"]'));
 const oldTo=await page.getByRole('textbox',{name:'To',exact:true}).inputValue();
 const [oldDay,oldMonth,oldYear]=oldTo.split('/');const nextDate=new Date(`${oldYear}-${oldMonth}-${oldDay}T20:01:00Z`);
 await page.clock.install({time:nextDate});await page.evaluate(()=>window.dispatchEvent(new Event('focus')));
 const nextLabel=new Intl.DateTimeFormat('en-GB',{timeZone:'Asia/Dubai'}).format(nextDate);
 await page.waitForFunction(label=>document.querySelector('input[aria-label="To"]').value===label,nextLabel);
 assert.equal(await page.locator('[data-card-id="total-latest"] strong').textContent(),'—','Today switches to new day without logout');
 await page.getByRole('textbox',{name:'To',exact:true}).fill('01/01/2020');await page.getByRole('textbox',{name:'To',exact:true}).blur();
 await page.clock.setSystemTime(new Date(nextDate.getTime()+86400000));await page.evaluate(()=>window.dispatchEvent(new Event('focus')));
 assert.equal(await page.getByRole('textbox',{name:'To',exact:true}).inputValue(),'01/01/2020','Historical date filters remain unchanged');
 await page.clock.setSystemTime(new Date());await page.reload();await page.getByRole('heading',{name:'Daily data',exact:true}).waitFor();await page.waitForFunction(()=>!document.querySelector('[aria-busy="true"]'));
 console.log('Session regression checks passed: transient timeout retry, reconnect without logout, failed-search message and day rollover.');
 await menuAction('Sign out');await page.getByRole('dialog',{name:'Sign out of the dashboard?'}).waitFor();await page.getByRole('button',{name:'Stay signed in',exact:true}).click();assert.equal(await page.locator('.dashboard-card').count(),22,'Cancel logout preserves data');
 await menuAction('Sign out');await page.getByRole('dialog',{name:'Sign out of the dashboard?'}).waitFor();await page.keyboard.press('Escape');await page.getByRole('dialog',{name:'Sign out of the dashboard?'}).waitFor({state:'hidden'});assert.equal(await page.locator('.dashboard-card').count(),22);
 await menuAction('Sign out');await page.getByRole('button',{name:'Sign out',exact:true}).click();await page.getByRole('button',{name:'Sign in with Microsoft',exact:true}).waitFor();assert.equal(await page.locator('.dashboard-card').count(),0);
 assert.deepEqual(errors,[]);console.log('Web checks passed: five ordered metric blocks, within-block keyboard reorder and persistence, removed summary banner, card rename/validation/cancellation/reset/persistence across sections and reload, centered sign-in-only screen, aligned header and all icon/text buttons, mouse/touch calendar dismissal, menu, logout confirmation and cancellation, folder catalog, local font, centered grip, 390/768/1440 layouts, Excel parsing, loading and refresh. Microsoft authentication is mocked.');
 } finally {await browser.close();await fs.unlink(fixture);}
})().catch(e=>{console.error(e);process.exitCode=1;});
