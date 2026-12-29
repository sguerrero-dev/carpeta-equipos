// Base de datos en SharePoint (Microsoft 365 de Salva Energy).
// Listas "Carpeta Equipos" (fichas) y "Carpeta Equipos Carpetas"; biblioteca "Carpeta Equipos Archivos" (adjuntos).
{
const MS={clientId:'ff443cac-00cd-456c-a1de-faa98b027d9a',tenant:'ef96ce33-bf4b-40b7-9954-1838a49c0f36',scopes:['Sites.ReadWrite.All']};
// Dirección de retorno ya registrada en Microsoft Entra. Si se borra el repo generador-preventas, registrar otra y cambiarla aquí.
const VUELTA=location.origin+'/generador-preventas/auth.html';
const SITIO='/sites/salvaenergy-my.sharepoint.com:/personal/sguerrero_salva-energy_com';
const LISTA={items:'8633583a-1233-4108-b43f-8c01873c45e0',folders:'7dff3e1c-e7a5-4338-9e6e-a4f4f04a0519',archivos:'52fef74f-50a8-4f40-ad1a-8f73205f7af8'};
let motivo='',app=null,cuenta=null,sitio=null,datos=null,huella='',cola=Promise.resolve(),reloj=0;
const oyentes=[];
const falla=(status,msg)=>Object.assign(new Error(msg||'Error '+status),{status,code:status===403||status===401?'forbidden':status===412?'conflict':'http_'+status});

function lib(){return window.msal?Promise.resolve():new Promise((ok,no)=>{const s=document.createElement('script');s.src='https://cdn.jsdelivr.net/npm/@azure/msal-browser@2.38.3/lib/msal-browser.min.js';s.onload=ok;s.onerror=()=>no(new Error('No cargó el inicio de sesión'));document.head.append(s)})}
async function sesion(){
  if(!app){await lib();app=new msal.PublicClientApplication({auth:{clientId:MS.clientId,authority:'https://login.microsoftonline.com/'+MS.tenant,redirectUri:VUELTA},cache:{cacheLocation:'localStorage'}});
    await app.handleRedirectPromise().catch(()=>{})}
  cuenta=app.getAllAccounts().find(c=>c.tenantId===MS.tenant)||null;
  try{await callado();return true}catch(e){motivo=e?.errorCode||'';return false}}
// Entra sin preguntar, con la sesión de Microsoft que ya está abierta en el navegador.
async function callado(){
  if(cuenta)try{return(await app.acquireTokenSilent({scopes:MS.scopes,account:cuenta})).accessToken}catch(e){}
  const r=await app.ssoSilent({scopes:MS.scopes,...(cuenta?{loginHint:cuenta.username}:{domainHint:'salva-energy.com'})});
  cuenta=r.account;return r.accessToken}
async function entrar(){cuenta=(await app.loginPopup({scopes:MS.scopes,prompt:'select_account'})).account}
async function token(){
  try{return await callado()}
  catch(e){
    // Sin un clic reciente el navegador bloquea la ventana: se pide entrar de nuevo con el botón.
    if(!navigator.userActivation?.isActive)throw e;
    const r=await app.acquireTokenPopup({scopes:MS.scopes,account:cuenta});cuenta=r.account;return r.accessToken}}
async function graph(path,opt={}){
  const r=await fetch(path.startsWith('https://')?path:'https://graph.microsoft.com/v1.0'+encodeURI(path),{cache:'no-store',...opt,headers:{Authorization:'Bearer '+await token(),...opt.headers}});
  if(!r.ok){let m='';try{m=(await r.json()).error.message}catch(e){}throw falla(r.status,m)}
  return r.status===204?null:r.json()}

async function lista(n){sitio??=(await graph(SITIO)).id;return'/sites/'+sitio+'/lists/'+LISTA[n]}

// Cada fila de SharePoint <-> objeto que usa la app
const json=t=>{try{const v=JSON.parse(t);return Array.isArray(v)?v:[]}catch(e){return[]}};
const ruta=id=>{const f=datos.folders.get(id)?.v,p=f?.parent&&datos.folders.get(f.parent)?.v;return f?(p?p.name+' / ':'')+f.name:''};
const FORMA={
  items:{lee:(f,r)=>({name:f.Title||'',folder:f.Carpeta||'',brand:f.Marca||'',ref:f.Referencia||'',note:f.Notas||'',link:f.Enlace||'',files:json(f.Archivos),created:Date.parse(r.createdDateTime)||0,updated:Date.parse(r.lastModifiedDateTime)||0}),
    escribe:v=>({Title:v.name,Carpeta:v.folder,Ruta:ruta(v.folder),Marca:v.brand||'',Referencia:v.ref||'',Notas:v.note||'',Enlace:v.link||'',Archivos:JSON.stringify(v.files||[])})},
  folders:{lee:f=>({name:f.Title||'',parent:f.Padre||'',hidden:!!f.Oculta}),
    escribe:v=>({Title:v.name,Padre:v.parent||'',Oculta:!!v.hidden})}};

async function filas(n){
  const m=new Map();
  let u=await lista(n)+'/items?$expand=fields&$top=500';
  while(u){const r=await graph(u);for(const i of r.value)if(i.fields?.Clave)m.set(i.fields.Clave,{fila:i.id,etag:i.eTag,v:FORMA[n].lee(i.fields,i)});u=r['@odata.nextLink']}
  return m}
const foto=c=>({metadata:{fromCache:false},docs:[...datos[c]].map(([id,x])=>({id,data:()=>x.v}))});
const avisar=()=>oyentes.slice().forEach(o=>o.ok(foto(o.c)));
const enFila=f=>{const p=cola.then(f);cola=p.catch(()=>{});return p};
async function traer(){
  const folders=await filas('folders'),items=await filas('items');
  const h=JSON.stringify([...folders,...items].map(([k,x])=>[k,x.etag])),cambio=!datos||h!==huella;
  datos={folders,items};huella=h;if(cambio)avisar()}
const refrescar=()=>enFila(traer);

// If-Match evita pisar lo que otra persona cambió en la misma ficha.
const guardar=(c,id,v)=>enFila(async()=>{
  if(!datos)await traer();
  const x=datos[c].get(id),campos=FORMA[c].escribe(v),h={'Content-Type':'application/json'};
  try{
    if(x)await graph(await lista(c)+'/items/'+x.fila+'/fields',{method:'PATCH',headers:{...h,...(x.etag?{'If-Match':x.etag}:{})},body:JSON.stringify(campos)});
    else await graph(await lista(c)+'/items',{method:'POST',headers:h,body:JSON.stringify({fields:{Clave:id,...campos}})})
  }catch(e){if(e.status===412)await traer();throw e}
  await traer();
  let tocadas=0;
  if(c==='folders')for(const y of datos.items.values()){ // al renombrar una carpeta, su nombre se actualiza en las fichas
    const f=y.v.folder;if(f===id||datos.folders.get(f)?.v.parent===id)tocadas++,await graph(await lista('items')+'/items/'+y.fila+'/fields',{method:'PATCH',headers:h,body:JSON.stringify({Ruta:ruta(f)})})}
  if(tocadas)await traer()});
const borrar=(c,id)=>enFila(async()=>{
  const x=datos?.[c].get(id);
  if(x)await graph(await lista(c)+'/items/'+x.fila,{method:'DELETE'}).catch(e=>{if(e.status!==404)throw e});
  await traer()});

const db={
  doc(p){const[c,id]=p.split('/');return{set:v=>guardar(c,id,v),delete:()=>borrar(c,id)}},
  collection:c=>({onSnapshot(ok,mal){
    const o={c,ok};oyentes.push(o);
    if(datos)ok(foto(c));else refrescar().catch(e=>{oyentes.splice(oyentes.indexOf(o),1);mal(e)});
    if(!reloj){const ver=()=>document.hidden||refrescar().catch(()=>{});reloj=setInterval(ver,60000);addEventListener('focus',ver)}}})};
const assets={
  async upload(f){
    const nombre=f.name.replace(/["*:<>?/\\|#%]/g,'-').replace(/^[~.\s]+|[.\s]+$/g,'')||'archivo';
    const r=await graph(await lista('archivos')+'/drive/root:/'+nombre+':/content?@microsoft.graph.conflictBehavior=rename',{method:'PUT',headers:{'Content-Type':f.type||'application/octet-stream'},body:f});
    return{id:r.id,url:r.webUrl,contentType:f.type,sizeBytes:r.size}},
  delete:async id=>graph(await lista('archivos')+'/drive/items/'+id,{method:'DELETE'})};
window.almacen={porAprobar:()=>motivo==='consent_required',sesion,entrar,use:async n=>({db,assets})[n]||null};
}
