import {PublicClientApplication, InteractionRequiredAuthError, BrowserCacheLocation} from '@azure/msal-browser';
import {readDashboard} from './excel';
import type {Data} from './data';

const scopes = ['Files.Read.All'];
const redirectUri = new URL('./', window.location.href).href;
export const auth = new PublicClientApplication({
  auth: {clientId: '1c879ee5-215f-44d5-b3bf-db4c8431a21e', authority: 'https://login.microsoftonline.com/63c53981-5871-490a-8cf5-c6495a69d62c', redirectUri, postLogoutRedirectUri: redirectUri},
  cache: {cacheLocation: BrowserCacheLocation.SessionStorage},
});
export const initialized = (async () => {
  await auth.initialize();
  const result = await auth.handleRedirectPromise();
  if (result?.account) auth.setActiveAccount(result.account);
  else if (!auth.getActiveAccount()) auth.setActiveAccount(auth.getAllAccounts()[0] ?? null);
})();
export async function signIn() {
  await initialized;
  await auth.loginRedirect({scopes, account: auth.getActiveAccount() ?? undefined});
}
export function sourceKey() {return `netting-source:${auth.getActiveAccount()?.homeAccountId ?? ''}`;}
export type Item = {id: string; name: string; driveId?: string; webUrl?: string; folder?: object; file?: object; eTag?: string; cTag?: string; size?: number; '@microsoft.graph.downloadUrl'?: string};
export function restoreSource(): Item | null {
  try {const item = JSON.parse(localStorage.getItem(sourceKey()) ?? 'null'); return item && typeof item.id === 'string' && typeof item.name === 'string' ? {id:item.id,name:item.name,...(typeof item.driveId === 'string' ? {driveId:item.driveId} : {})} : null;} catch {return null;}
}
export function saveSource(item: Item) {try {localStorage.setItem(sourceKey(), JSON.stringify({id:item.id,name:item.name,...(item.driveId ? {driveId:item.driveId} : {})}));} catch {/* Storage is optional. */}}
export class OneDriveError extends Error {
  constructor(message: string, public requiresSignIn = false) {super(message);this.name='OneDriveError';}
}
const recoveryKey='netting-auth-recovery';
const authFailure=(error:unknown)=>error instanceof InteractionRequiredAuthError || /timed_out|monitor_window_timeout|iframe_closed_prematurely|token_refresh_required|invalid_grant/.test(String((error as {errorCode?:string})?.errorCode ?? error));
async function accessToken(forceRefresh=false) {
  await initialized;
  const account=auth.getActiveAccount();
  if(!account)throw new OneDriveError('Sign in with Microsoft.',true);
  try {
    let result;
    try {result=await auth.acquireTokenSilent({scopes,account,forceRefresh});}
    catch(error){
      if(!authFailure(error))throw error;
      // A suspended tab can leave an expired token or a failed iframe request.
      result=await auth.acquireTokenSilent({scopes,account,forceRefresh:true});
    }
    try{sessionStorage.removeItem(recoveryKey);}catch{/* Storage is optional. */}
    return result;
  } catch(error) {
    if(!authFailure(error))throw error;
    let recover=false;
    try {
      const last=Number(sessionStorage.getItem(recoveryKey) ?? 0);
      recover=Date.now()-last>10*60*1000 && document.visibilityState==='visible' && navigator.onLine;
      if(recover)sessionStorage.setItem(recoveryKey,String(Date.now()));
    }catch{/* Fall back to the explicit reconnect button if storage is unavailable. */}
    if(recover)await auth.acquireTokenRedirect({scopes,account,loginHint:account.username});
    throw new OneDriveError('Microsoft could not renew the connection. Reconnect to continue; signing out is not required.',true);
  }
}
export async function graph<T>(path: string, body?: unknown): Promise<T> {
  let token=await accessToken();
  const url = new URL(path.startsWith('https:') ? path : `https://graph.microsoft.com/v1.0${path}`);
  if (url.origin !== 'https://graph.microsoft.com' || !url.pathname.startsWith('/v1.0/')) throw new Error('Invalid Microsoft Graph URL.');
  const request = () => fetch(url, {method: body ? 'POST' : 'GET',headers:{Authorization:`Bearer ${token.accessToken}`,...(body ? {'Content-Type':'application/json'} : {Prefer:'odata.include-annotations="*"'})},...(body ? {body:JSON.stringify(body)} : {}),cache:'no-store',signal:AbortSignal.timeout(30000)});
  let response=await request();
  if(response.status===401){token=await accessToken(true);response=await request();}
  if (!response.ok) {
    if (response.status === 401) throw new OneDriveError('Microsoft sign-in needs confirmation. Select Sign in again.',true);
    if (response.status === 403) throw new Error('Microsoft denied read access. Check the delegated Files.Read.All permission and your organization\'s consent.');
    if (response.status === 404) throw new Error('The file or folder is unavailable. Check workbook access or select it again.');
    if (response.status === 429) throw new Error('Microsoft temporarily limited requests. Try refreshing later.');
    throw new Error(`Could not read OneDrive (${response.status}).`);
  }
  return response.json();
}
export async function listItems(folder?: string): Promise<Item[]> {
  let path: string | undefined = `/me/drive/${folder ? `items/${encodeURIComponent(folder)}` : 'root'}/children?$select=id,name,folder,file&$top=200`;
  const items: Item[] = [];
  while (path) {
    const result: {value: Item[]; '@odata.nextLink'?: string} = await graph(path);
    items.push(...result.value); path = result['@odata.nextLink'];
  }
  return items.filter(item=>item.folder || (item.file && /\.xlsx$/i.test(item.name))).sort((a,b)=>Number(Boolean(b.folder))-Number(Boolean(a.folder)) || a.name.localeCompare(b.name));
}
export function itemKey(item: Item) {return `${item.driveId ?? 'me'}:${item.id}`;}
export async function loadItem(item: Item, cached?: {tag: string; data: Data}): Promise<{tag:string;data:Data;changed:boolean}> {
  let meta = await graph<Item>(`${item.driveId ? `/drives/${encodeURIComponent(item.driveId)}` : '/me/drive'}/items/${encodeURIComponent(item.id)}?$select=id,name,eTag,cTag,size,file,folder,remoteItem,@microsoft.graph.downloadUrl`);
  const tag = meta.cTag ?? meta.eTag ?? '';
  if (cached && tag && tag === cached.tag) return {...cached,changed:false};
  // Retry without $select when the download annotation is missing.
  // Do not assume missing metadata means that the user must sign in again.
  const path = `${item.driveId ? `/drives/${encodeURIComponent(item.driveId)}` : '/me/drive'}/items/${encodeURIComponent(item.id)}`;
  if (!meta['@microsoft.graph.downloadUrl']) meta = await graph<Item>(path);
  const remote = (meta as Item & {remoteItem?:{id?:string;parentReference?:{driveId?:string}}}).remoteItem;
  if (!meta['@microsoft.graph.downloadUrl'] && remote?.id && remote.parentReference?.driveId) {
    meta = await graph<Item>(`/drives/${encodeURIComponent(remote.parentReference.driveId)}/items/${encodeURIComponent(remote.id)}`);
  }
  const download = meta['@microsoft.graph.downloadUrl'];
  let validDownload = false;
  try {validDownload = typeof download === 'string' && new URL(download).protocol === 'https:';} catch {/* Invalid URLs must never be requested. */}
  if (!validDownload || !download) throw new OneDriveError('Microsoft returned workbook details without a download URL. Retry the download. If this persists, check whether downloading is allowed by OneDrive and your organization\'s policies.');
  const response = await fetch(download, {cache:'no-store',credentials:'omit',referrerPolicy:'no-referrer',signal:AbortSignal.timeout(60000)});
  if (!response.ok) throw new Error('Could not download the workbook. Try refreshing again.');
  const data = await readDashboard(await response.arrayBuffer(), meta.name);
  return {tag,data,changed:true};
}

// Search is delegated and security-trimmed by Microsoft to files the signed-in user can read.
export async function searchSharedFiles(query: string, from = 0): Promise<{items:Item[];more:boolean}> {
  const phrase = query.trim().replace(/["\\\r\n]/g, ' ').slice(0,200);
  type Resource = Partial<Item> & {parentReference?:{driveId?:string;sharepointIds?:{listItemUniqueId?:string}}};
  type Container = {hits?:{hitId:string;resource:Resource}[];moreResultsAvailable?:boolean};
  const result = await graph<{value:{hitsContainers?:Container[]}[]}>('/search/query', {requests:[{entityTypes:['driveItem'],query:{queryString:`filetype:xlsx${phrase ? ` AND "${phrase}"` : ''}`},from,size:100,fields:['id','name','webUrl','parentReference','file']}]});
  const containers = result.value.flatMap(value=>value.hitsContainers ?? []);
  const items:Item[] = [];
  for (const hit of containers.flatMap(container=>container.hits ?? [])) {
    const resource = hit.resource;
    const id = resource.id ?? resource.parentReference?.sharepointIds?.listItemUniqueId ?? hit.hitId;
    const driveId = resource.parentReference?.driveId;
    if (!id || !driveId || !resource.name || !/\.xlsx$/i.test(resource.name)) continue;
    items.push({id,name:resource.name,driveId,webUrl:resource.webUrl,file:{}});
  }
  return {items:[...new Map(items.map(item=>[itemKey(item),item])).values()],more:containers.some(container=>container.moreResultsAvailable)};
}
