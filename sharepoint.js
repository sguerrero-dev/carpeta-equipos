// Conexión con SharePoint (Microsoft 365 de Salva Energy).
// Biblioteca "Carpeta Equipos Archivos": los archivos, en carpetas reales.
// Lista "Carpeta Equipos": palabras de cada archivo para el buscador (una fila por archivo).
{
const MS={clientId:'ff443cac-00cd-456c-a1de-faa98b027d9a',tenant:'ef96ce33-bf4b-40b7-9954-1838a49c0f36',scopes:['Sites.ReadWrite.All']};
// Dirección de retorno ya registrada en Microsoft Entra. Si se borra el repo generador-preventas, registrar otra y cambiarla aquí.
const VUELTA=location.origin+'/generador-preventas/auth.html';
const SITIO='/sites/salvaenergy-my.sharepoint.com:/personal/sguerrero_salva-energy_com';
const BIB='52fef74f-50a8-4f40-ad1a-8f73205f7af8',IND='8633583a-1233-4108-b43f-8c01873c45e0';
let app=null,cuenta=null,sitio=null,motivo='';
const CDN='https://cdn.jsdelivr.net/npm/';
const libs={};
const lib=u=>libs[u]??=new Promise((ok,no)=>{const s=document.createElement('script');s.src=CDN+u;s.onload=ok;s.onerror=()=>{delete libs[u];no(new Error('No cargó '+u))};document.head.append(s)});

// Entra sin preguntar, con la sesión de Microsoft que ya está abierta en el navegador.
async function callado(){
  if(cuenta)try{return(await app.acquireTokenSilent({scopes:MS.scopes,account:cuenta})).accessToken}catch(e){}
  const r=await app.ssoSilent({scopes:MS.scopes,...(cuenta?{loginHint:cuenta.username}:{domainHint:'salva-energy.com'})});
  cuenta=r.account;return r.accessToken}
async function sesion(){
  if(!app){await lib('@azure/msal-browser@2.38.3/lib/msal-browser.min.js');
    app=new msal.PublicClientApplication({auth:{clientId:MS.clientId,authority:'https://login.microsoftonline.com/'+MS.tenant,redirectUri:VUELTA},cache:{cacheLocation:'localStorage'}});
    await app.handleRedirectPromise().catch(()=>{})}
  cuenta=app.getAllAccounts().find(c=>c.tenantId===MS.tenant)||null;
  try{await callado();return true}catch(e){motivo=e?.errorCode||'';return false}}
async function entrar(){cuenta=(await app.loginPopup({scopes:MS.scopes,prompt:'select_account'})).account}
async function token(){
  try{return await callado()}
  catch(e){if(!navigator.userActivation?.isActive)throw e;
    const r=await app.acquireTokenPopup({scopes:MS.scopes,account:cuenta});cuenta=r.account;return r.accessToken}}
async function graph(path,opt={}){
  const r=await fetch(path.startsWith('https://')?path:'https://graph.microsoft.com/v1.0'+path,{cache:'no-store',...opt,headers:{Authorization:'Bearer '+await token(),...opt.headers}});
  if(!r.ok){let m='';try{m=(await r.json()).error.message}catch(e){}throw Object.assign(new Error(m||'Error '+r.status),{status:r.status})}
  return r.status===204?null:r.json()}
async function lista(id){sitio??=(await graph(SITIO)).id;return'/sites/'+sitio+'/lists/'+id}
async function todo(u){const l=[];while(u){const r=await graph(u);l.push(...r.value);u=r['@odata.nextLink']}return l}

async function archivos(){
  const l=await todo(await lista(BIB)+'/drive/root/delta'),m=new Map();
  for(const i of l)m.set(i.id,i); // en delta manda la última aparición
  const ruta=i=>{const r=[];let p=m.get(i.parentReference?.id);while(p&&!p.root){r.unshift(p.name);p=m.get(p.parentReference?.id)}return r};
  const vivos=[...m.values()].filter(i=>!i.deleted&&!i.root);
  return{carpetas:vivos.filter(i=>i.folder).map(i=>[...ruta(i),i.name]),
    archivos:vivos.filter(i=>i.file).map(i=>({id:i.id,nombre:i.name,ruta:ruta(i),url:i.webUrl,v:i.cTag||i.eTag||''}))}}
async function indice(){
  const m=new Map();
  for(const i of await todo(await lista(IND)+'/items?$expand=fields($select=Clave,Carpeta,Notas)&$top=200')){
    let p=[];try{p=JSON.parse(i.fields.Notas)||[]}catch(e){}
    m.set(i.fields.Clave,{fila:i.id,v:i.fields.Carpeta||'',p})}
  return m}

/* ---- leer el contenido ---- */
function palabras(t){
  t=t.normalize('NFKD').toLowerCase().replace(/[\u0300-\u036f\u00ad]/g,'').replace(/([a-z0-9])-\n\s*([a-z0-9])/g,'$1$2');
  const p=t.match(/[a-z0-9]+(?:[.,/-][a-z0-9]+)*/g)||[];
  for(const x of t.matchAll(/(\d+(?:[.,]\d+)?)\s+(kwp|kwh|kw|wp|wh|w|kva|va|kv|v|ma|ah|a|mm2|mm|awg|hz|kg)\b/g))p.push(x[1]+x[2]);
  return p.filter(w=>w.length>1&&w.length<41)}
let ocrW=null;
async function ocr(img){
  ocrW??=(async()=>{await lib('tesseract.js@5.1.1/dist/tesseract.min.js');return Tesseract.createWorker(['spa','eng'])})();
  try{return(await(await ocrW).recognize(img)).data.text}catch(e){ocrW=null;return''}}
async function leer(nombre,blob){
  const ext=nombre.split('.').pop().toLowerCase();
  if(ext==='pdf'){
    await lib('pdfjs-dist@3.11.174/build/pdf.min.js');
    pdfjsLib.GlobalWorkerOptions.workerSrc=CDN+'pdfjs-dist@3.11.174/build/pdf.worker.min.js';
    const d=await pdfjsLib.getDocument({data:await blob.arrayBuffer(),isEvalSupported:false}).promise,r=[];let fotos=0;
    for(let n=1;n<=d.numPages;n++){
      const g=await d.getPage(n);let t=(await g.getTextContent()).items.map(i=>i.str+(i.hasEOL?'\n':' ')).join('');
      if(t.replace(/\W/g,'').length<25&&fotos++<15){ // página escaneada: se lee la imagen
        const w=g.getViewport({scale:2}),c=document.createElement('canvas');c.width=w.width;c.height=w.height;
        await g.render({canvasContext:c.getContext('2d'),viewport:w}).promise;t+=' '+await ocr(c)}
      r.push(t);g.cleanup()}
    d.destroy();return r}
  if(['docx','xlsx','pptx'].includes(ext)){
    await lib('jszip@3.10.1/dist/jszip.min.js');
    const z=await JSZip.loadAsync(blob);let t='';
    for(const n of Object.keys(z.files))if(/^(word\/document|xl\/sharedStrings|ppt\/slides\/slide\d+)\.xml$/.test(n)){
      const x=(await z.file(n).async('string')).replace(/<\/(w:p|a:p|si)>/g,' $&');
      t+=' '+new DOMParser().parseFromString(x,'text/xml').documentElement.textContent}
    return[t]}
  if(['txt','csv','md'].includes(ext))return[await blob.text()];
  if(['png','jpg','jpeg','webp'].includes(ext))return[await ocr(blob)];
  return[]}
async function indexar(a,fila,blob){
  if(!blob){const i=await graph(await lista(BIB)+'/drive/items/'+a.id);const r=await fetch(i['@microsoft.graph.downloadUrl']);if(!r.ok)throw new Error('descarga');blob=await r.blob()}
  let pags=[];try{pags=await leer(a.nombre,blob)}catch(e){console.warn('No se pudo leer',a.nombre,e?.message)}
  const ya=new Set(),p=pags.map(t=>[...new Set(palabras(t))].filter(w=>!ya.has(w)&&ya.add(w)).join(' '));
  const f={Title:a.nombre.slice(0,250),Carpeta:a.v.slice(0,250),Ruta:a.ruta.join(' / ').slice(0,250),Notas:JSON.stringify(p)},h={'Content-Type':'application/json'};
  try{if(fila)await graph(await lista(IND)+'/items/'+fila+'/fields',{method:'PATCH',headers:h,body:JSON.stringify(f)})
    ;else fila=(await graph(await lista(IND)+'/items',{method:'POST',headers:h,body:JSON.stringify({fields:{Clave:a.id,...f}})})).id}
  catch(e){console.warn('No se guardó el índice de',a.nombre,e?.message)} // otra persona pudo guardarlo a la vez
  return{p,fila}}
async function subir(ruta,f){
  const n=f.name.normalize('NFC').replace(/["*:<>?/\\|#%]/g,'-').replace(/^[~.\s]+|[.\s]+$/g,'')||'archivo';
  const i=await graph(await lista(BIB)+'/drive/root:/'+[...ruta,n].map(encodeURIComponent).join('/')+':/content?@microsoft.graph.conflictBehavior=rename',{method:'PUT',headers:{'Content-Type':f.type||'application/octet-stream'},body:f});
  return{id:i.id,nombre:i.name,ruta,url:i.webUrl,v:i.cTag||i.eTag||''}}
async function borrar(id,fila){
  await graph(await lista(BIB)+'/drive/items/'+id,{method:'DELETE'});
  if(fila)await graph(await lista(IND)+'/items/'+fila,{method:'DELETE'}).catch(()=>{})}
window.almacen={sesion,entrar,archivos,indice,indexar,subir,borrar,porAprobar:()=>motivo==='consent_required'};
}
