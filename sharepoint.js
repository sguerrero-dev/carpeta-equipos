// Almacenamiento en SharePoint (Microsoft 365 de Salva Energy).
// Fichas: Documentos/Carpeta de equipos/datos.json. Archivos: Documentos/Carpeta de equipos/Archivos.
{
const MS={clientId:'ff443cac-00cd-456c-a1de-faa98b027d9a',tenant:'ef96ce33-bf4b-40b7-9954-1838a49c0f36',scopes:['Sites.ReadWrite.All']};
// Dirección de retorno ya registrada en Microsoft Entra. Si se borra el repo generador-preventas, registrar otra y cambiarla aquí.
const VUELTA=location.origin+'/generador-preventas/auth.html';
const RAIZ='/sites/root/drive/root:/Carpeta de equipos/',DATOS=RAIZ+'datos.json';
let app=null,cuenta=null,etag=null,datos=null,cola=Promise.resolve(),reloj=0;
const oyentes=[];
const falla=(status,msg)=>Object.assign(new Error(msg||'Error '+status),{status,code:status===403||status===401?'forbidden':'http_'+status});

function lib(){return window.msal?Promise.resolve():new Promise((ok,no)=>{const s=document.createElement('script');s.src='https://cdn.jsdelivr.net/npm/@azure/msal-browser@2.38.3/lib/msal-browser.min.js';s.onload=ok;s.onerror=()=>no(new Error('No cargó el inicio de sesión'));document.head.append(s)})}
async function sesion(){
  if(!app){await lib();app=new msal.PublicClientApplication({auth:{clientId:MS.clientId,authority:'https://login.microsoftonline.com/'+MS.tenant,redirectUri:VUELTA},cache:{cacheLocation:'localStorage'}});
    await app.handleRedirectPromise().catch(()=>{})}
  cuenta=app.getAllAccounts().find(c=>c.tenantId===MS.tenant)||null;
  return!!cuenta}
async function entrar(){cuenta=(await app.loginPopup({scopes:MS.scopes,prompt:'select_account'})).account}
async function token(){
  try{return(await app.acquireTokenSilent({scopes:MS.scopes,account:cuenta})).accessToken}
  catch(e){
    // Sin un clic reciente el navegador bloquea la ventana: se pide entrar de nuevo con el botón.
    if(!navigator.userActivation?.isActive)throw e;
    const r=await app.acquireTokenPopup({scopes:MS.scopes,account:cuenta});cuenta=r.account;return r.accessToken}}
async function graph(path,opt={}){
  const r=await fetch('https://graph.microsoft.com/v1.0'+encodeURI(path).replace(/#/g,'%23'),{cache:'no-store',...opt,headers:{Authorization:'Bearer '+await token(),...opt.headers}});
  if(!r.ok){let m='';try{m=(await r.json()).error.message}catch(e){}throw falla(r.status,m)}
  return r.status===204?null:r.json()}

async function leer(){
  let m;
  try{m=await graph(DATOS)}catch(e){if(e.status===404)return{etag:null,datos:{items:{},folders:{}}};throw e}
  if(datos&&m.eTag===etag)return{etag,datos};
  const r=await fetch(m['@microsoft.graph.downloadUrl'],{cache:'no-store'});
  if(!r.ok)throw falla(r.status);
  const d=await r.json();
  return{etag:m.eTag,datos:{items:d.items||{},folders:d.folders||{}}}}
const foto=c=>({metadata:{fromCache:false},docs:Object.entries(datos[c]||{}).map(([id,v])=>({id,data:()=>v}))});
const avisar=()=>oyentes.forEach(o=>o.ok(foto(o.c)));
const enFila=f=>{const p=cola.then(f);cola=p.catch(()=>{});return p};
const refrescar=()=>enFila(async()=>{const n=await leer();const cambio=!datos||n.etag!==etag;({etag,datos}=n);if(cambio)avisar()});

// Relee antes de guardar y usa If-Match, para no pisar lo que otra persona acaba de guardar.
const cambiar=f=>enFila(async()=>{
  for(let i=0;;i++){
    const n=await leer(),d=structuredClone(n.datos);f(d);
    try{
      const r=await graph(DATOS+':/content'+(n.etag?'':'?@microsoft.graph.conflictBehavior=fail'),{method:'PUT',headers:{'Content-Type':'application/json',...(n.etag?{'If-Match':n.etag}:{})},body:JSON.stringify(d)});
      etag=r.eTag;datos=d;avisar();return}
    catch(e){if(![409,412,423].includes(e.status)||i>4)throw e;await new Promise(r=>setTimeout(r,300*(i+1)))}}});

const db={
  doc(p){const[c,id]=p.split('/');return{set:v=>cambiar(d=>{d[c][id]=v}),delete:()=>cambiar(d=>{delete d[c][id]})}},
  collection:c=>({onSnapshot(ok,mal){
    const o={c,ok};oyentes.push(o);
    if(datos)ok(foto(c));else refrescar().catch(e=>{oyentes.splice(oyentes.indexOf(o),1);mal(e)});
    if(!reloj){const ver=()=>document.hidden||refrescar().catch(()=>{});reloj=setInterval(ver,60000);addEventListener('focus',ver)}}})};
const assets={
  async upload(f){
    const nombre=f.name.replace(/["*:<>?/\\|#%]/g,'-').replace(/^[~.\s]+|[.\s]+$/g,'')||'archivo';
    const r=await graph(RAIZ+'Archivos/'+nombre+':/content?@microsoft.graph.conflictBehavior=rename',{method:'PUT',headers:{'Content-Type':f.type||'application/octet-stream'},body:f});
    return{id:r.id,url:r.webUrl,contentType:f.type,sizeBytes:r.size}},
  delete:id=>graph('/sites/root/drive/items/'+id,{method:'DELETE'})};
window.almacen={sesion,entrar,use:async n=>({db,assets})[n]||null};
}
