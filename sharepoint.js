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

const marca=i=>'5|'+(i.cTag||i.eTag||'').slice(0,200);
const nodo=i=>({id:i.id,padre:i.parentReference?.id||'',nombre:i.name,carpeta:!!i.folder,url:i.webUrl||'',tam:i.size||0,fecha:i.fileSystemInfo?.lastModifiedDateTime||i.lastModifiedDateTime||'',por:i.lastModifiedBy?.user?.displayName||'',v:marca(i)});
async function arbol(){
  const m=new Map();let raiz='';
  for(const i of await todo(await lista(BIB)+'/drive/root/delta')){if(i.root)raiz=i.id;m.set(i.id,i)} // en delta manda la última aparición
  return{raiz,nodos:[...m.values()].filter(i=>!i.deleted&&!i.root&&(i.folder||i.file)).map(nodo)}}
const JS={'Content-Type':'application/json'},it=async id=>await lista(BIB)+'/drive/items/'+id;
const crearCarpeta=async(padre,name)=>nodo(await graph(await it(padre)+'/children',{method:'POST',headers:JS,body:JSON.stringify({name,folder:{},'@microsoft.graph.conflictBehavior':'fail'})}));
const cambiar=async(id,c)=>nodo(await graph(await it(id),{method:'PATCH',headers:JS,body:JSON.stringify(c)}));
const renombrar=(id,name)=>cambiar(id,{name}),mover=(id,padre)=>cambiar(id,{parentReference:{id:padre}});
const enlace=async id=>(await graph(await it(id)))['@microsoft.graph.downloadUrl'];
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
  return p.filter(w=>w.length<41)}
// Varios lectores a la vez, según el equipo. La confianza que da el lector no sirve para filtrar: pone 0 a muchas referencias bien leídas.
let ocrS=null;const HILOS=Math.max(1,Math.min(3,(navigator.hardwareConcurrency||2)>>1));
async function ocr(img){
  ocrS??=(async()=>{await lib('tesseract.js@5.1.1/dist/tesseract.min.js');const q=Tesseract.createScheduler();
    for(let i=0;i<HILOS;i++)q.addWorker(await Tesseract.createWorker(['spa','eng']));return q})();
  let q;try{q=await ocrS}catch(e){ocrS=null;throw e}
  try{const d=(await q.addJob('recognize',img)).data;const t=(d.words||[]).map(w=>w.text).join(' ');
    // Las referencias suelen salir partidas ("GW 50K"): se guardan también unidas
    return t+' '+[...t.matchAll(/([a-z]{2,})[ -]+(?=(\d+[a-z0-9-]*))/gi)].map(x=>x[1]+x[2]).join(' ')}catch(e){return''}}
async function abrirPdf(blob){
  await lib('pdfjs-dist@3.11.174/build/pdf.min.js');
  pdfjsLib.GlobalWorkerOptions.workerSrc=CDN+'pdfjs-dist@3.11.174/build/pdf.worker.min.js';
  return pdfjsLib.getDocument({data:await blob.arrayBuffer(),isEvalSupported:false}).promise}
const textoPag=async g=>(await g.getTextContent()).items.map(i=>i.str+(i.hasEOL?'\n':' ')).join('');
// ¿La página es un escaneo o trae imágenes grandes que puedan tener texto? (los logos repetidos no cuentan)
async function conImagen(g,t){
  if(t.replace(/\W/g,'').length<25)return true;
  const o=await g.getOperatorList(),F=pdfjsLib.OPS;let px=0;
  o.fnArray.forEach((f,i)=>{const x=o.argsArray[i];
    if(f===F.paintImageXObject){if(!String(x[0]).startsWith('g_'))px+=x[1]*x[2]}
    else if(f===F.paintInlineImageXObject||f===F.paintImageMaskXObject)px+=(x[0].width||0)*(x[0].height||0)});
  return px>150000}
// Formatos de Office de antes de 2007 (binarios, dentro de un contenedor OLE)
const w1252=new TextDecoder('windows-1252'),u16=new TextDecoder('utf-16le');
async function antiguo(u,ext){
  if(u[0]!==0xd0){ // en realidad es RTF, HTML o texto con otra extensión
    return w1252.decode(u).replace(/\\'([0-9a-f]{2})/gi,(_,h)=>String.fromCharCode(parseInt(h,16))).replace(/\\[a-z]+-?\d* ?|[{}]/gi,' ').replace(/<[^>]+>/g,' ')}
  await lib('cfb@1.2.2/dist/cfb.min.js');
  const o=CFB.read(u,{type:'array'}),parte=(...n)=>{for(const x of n){const e=CFB.find(o,x);if(e?.content?.length)return Uint8Array.from(e.content)}return new Uint8Array()};
  const vista=b=>new DataView(b.buffer,b.byteOffset,b.byteLength);
  if(ext[0]==='d')return doc(parte('WordDocument'),parte,vista);
  return ext[0]==='x'?xls(parte('Workbook','Book'),vista):ppt(parte('PowerPoint Document'),vista)}
function doc(b,parte,vista){
  const v=vista(b),t=parte(v.getUint16(10,true)&0x200?'1Table':'0Table'),x=vista(t);let i=v.getUint32(0x1a2,true),r='';
  while(t[i]===1)i+=3+x.getUint16(i+1,true);
  if(t[i]!==2)return'';
  const n=(x.getUint32(i+1,true)-4)/12,cp=i+5;
  for(let k=0;k<n;k++){const lon=x.getUint32(cp+4*k+4,true)-x.getUint32(cp+4*k,true),fc=x.getUint32(cp+4*(n+1)+8*k+2,true),en=fc&0x3fffffff;
    r+=fc&0x40000000?w1252.decode(b.subarray(en/2,en/2+lon)):u16.decode(b.subarray(en,en+lon*2))}
  return r.replace(/[\x00-\x1f]/g,' ')}
function xls(b,vista){
  const v=vista(b),r=[];let k=0;const num=x=>{if(k++<5000)r.push(String(+x.toFixed(4)))};
  const rk=o=>{const c=v.getInt32(o,true);let x;if(c&2)x=c>>2;else{const d=new DataView(new ArrayBuffer(8));d.setInt32(4,c&~3,true);x=d.getFloat64(0,true)}num(c&1?x/100:x)};
  const cad=(o,n,alto)=>alto?u16.decode(b.subarray(o,o+2*n)):w1252.decode(b.subarray(o,o+n));
  for(let i=0;i+4<=b.length;){
    const id=v.getUint16(i,true),l=v.getUint16(i+2,true),d=i+4;let sig=d+l;
    if(id===0x203)num(v.getFloat64(d+6,true));else if(id===0x27e)rk(d+6);
    else if(id===0xbd)for(let j=d+6;j<d+l-2;j+=6)rk(j);
    else if(id===0x85)r.push(cad(d+8,b[d+6],b[d+7]&1));
    else if(id===0x204||id===0x207){const h=id===0x204?6:0;r.push(cad(d+h+3,v.getUint16(d+h,true),b[d+h+2]&1))}
    else if(id===0xfc){ // tabla de textos: puede seguir en registros CONTINUE
      const seg=[[d,d+l]];while(sig+4<=b.length&&v.getUint16(sig,true)===0x3c){const m=v.getUint16(sig+2,true);seg.push([sig+4,sig+4+m]);sig+=4+m}
      let g=0,q=d+8;const salta=n=>{while(n>0&&g<seg.length){const c=Math.min(n,seg[g][1]-q);q+=c;n-=c;if(q>=seg[g][1]&&n>0){if(++g<seg.length)q=seg[g][0];else return}}};
      for(let t=v.getUint32(d+4,true);t>0;t--){
        if(q>=seg[g][1]){if(++g>=seg.length)break;q=seg[g][0]}
        let n=v.getUint16(q,true),f=b[q+2];q+=3;let cola=0;if(f&8){cola+=4*v.getUint16(q,true);q+=2}if(f&4){cola+=v.getUint32(q,true);q+=4}
        let tx='',alto=f&1;
        while(n>0){const hay=(seg[g][1]-q)>>(alto?1:0),c=Math.min(n,hay);tx+=cad(q,c,alto);q+=alto?c*2:c;n-=c;if(n>0){if(++g>=seg.length)break;q=seg[g][0];alto=b[q++]&1}}
        r.push(tx);if(g>=seg.length)break;salta(cola)}}
    i=sig}
  return r.join(' ')}
function ppt(b,vista){
  const v=vista(b),r=[];
  for(let i=0;i+8<=b.length;){const t=v.getUint16(i+2,true),l=v.getUint32(i+4,true),d=i+8;
    if((b[i]&15)===15){i=d;continue}
    if(t===0xfa0||t===0xfba)r.push(u16.decode(b.subarray(d,d+l)));else if(t===0xfa8)r.push(w1252.decode(b.subarray(d,d+l)));
    i=d+l}
  return r.join(' ')}
async function leer(nombre,blob){
  const ext=nombre.split('.').pop().toLowerCase();
  if(ext==='pdf'){
    const d=await abrirPdf(blob),r=[];
    for(let n=1;n<=d.numPages;n++){const g=await d.getPage(n);r.push(await textoPag(g));g.cleanup()}
    d.destroy();return r}
  if(/^(doc|xls|ppt)[xm]$|^dotx$|^xltx$/.test(ext)){
    await lib('jszip@3.10.1/dist/jszip.min.js');
    const z=await JSZip.loadAsync(blob),n=Object.keys(z.files),xml=async f=>new DOMParser().parseFromString((await z.file(f).async('string')).replace(/<\/(w:p|a:p|si|is|c|row)>|<w:(tab|br|cr)\b[^>]*\/>/g,' $&'),'text/xml');
    let t='';
    // Word (cuerpo, encabezados, pies y notas), PowerPoint, comentarios, gráficos y textos de Excel
    for(const f of n)if(/^(word\/(document|header\d*|footer\d*|footnotes|endnotes|comments)|xl\/(sharedStrings|comments\d+|drawings\/drawing\d+)|ppt\/(slides\/slide|notesSlides\/notesSlide)\d+)\.xml$/.test(f))t+=' '+(await xml(f)).documentElement.textContent;
    // Excel: nombres de las hojas, textos escritos en la celda y números
    if(n.includes('xl/workbook.xml'))for(const h of(await xml('xl/workbook.xml')).getElementsByTagNameNS('*','sheet'))t+=' '+h.getAttribute('name');
    for(const f of n)if(/^xl\/worksheets\/sheet\d+\.xml$/.test(f)){
      let k=0;for(const c of(await xml(f)).getElementsByTagNameNS('*','c')){const q=c.getAttribute('t');if(q==='s')continue;
        const v=c.getElementsByTagNameNS('*',q==='inlineStr'?'t':'v')[0]?.textContent;
        if(v&&(q||(v.length<9&&k++<5000)))t+=' '+v}}
    // Imágenes pegadas en el documento (una ficha escaneada dentro de un Word, por ejemplo)
    for(const f of n.filter(f=>/^(word|xl|ppt)\/media\/.+\.(png|jpe?g)$/i.test(f)).slice(0,10)){
      const i=await z.file(f).async('blob');if(i.size>15000)t+=' '+await ocr(i)}
    return[t]}
  if(/^(doc|xls|ppt|dot|xlt)$/.test(ext))return[await antiguo(new Uint8Array(await blob.arrayBuffer()),ext)];
  if(['txt','csv','md'].includes(ext))return[await blob.text()];
  if(['png','jpg','jpeg','webp'].includes(ext))return[await ocr(blob)];
  return[]}
async function bajar(a){
  const i=await graph(await lista(BIB)+'/drive/items/'+a.id),r=await fetch(i['@microsoft.graph.downloadUrl']);
  if(!r.ok)throw new Error('descarga');return r.blob()}
async function guardar(a,fila,v,p){
  const f={Title:a.nombre.slice(0,250),Carpeta:v,Ruta:a.ruta.join(' / ').slice(0,250),Notas:JSON.stringify(p)},h={'Content-Type':'application/json'};
  try{if(fila)await graph(await lista(IND)+'/items/'+fila+'/fields',{method:'PATCH',headers:h,body:JSON.stringify(f)})
    ;else fila=(await graph(await lista(IND)+'/items',{method:'POST',headers:h,body:JSON.stringify({fields:{Clave:a.id,...f}})})).id}
  catch(e){console.warn('No se guardó el índice de',a.nombre,e?.message)} // otra persona pudo guardarlo a la vez
  return fila}
// Estado de cada archivo: v = leído completo; v|oN = falta revisar imágenes desde la página N+1; otra cosa = sin leer
const falta=(a,r)=>r?.v===a.v?'':r?.v?.startsWith(a.v+'|o')?'imagenes':'texto';
const sumar=(p,n,ya,t)=>{const w=[...new Set(palabras(t))].filter(w=>!ya.has(w)&&ya.add(w));if(w.length)p[n]=((p[n]||'')+' '+w.join(' ')).trim();else p[n]??=''};
// Primero el texto, que es rápido
async function indexar(a,r){
  let pags=[],bien=true;try{pags=await leer(a.nombre,await bajar(a))}catch(e){if(e.message==='descarga'||e.status)throw e;bien=false;console.warn('No se pudo leer',a.nombre,e?.message)}
  const p=[],ya=new Set();pags.forEach((t,n)=>sumar(p,n,ya,t));
  const v=bien&&/\.pdf$/i.test(a.nombre)?a.v+'|o0':a.v;
  return{p,v,fila:await guardar(a,r?.fila,v,p)}}
// Después las imágenes y páginas escaneadas de los PDF, sin límite de páginas. Guarda el avance por si se cierra la app.
async function imagenes(a,r,avisa){
  const d=await abrirPdf(await bajar(a)),p=[...r.p],ya=new Set(p.join(' ').split(' '));
  let hecho=+r.v.split('|o').pop()||0,fila=r.fila,ult=Date.now(),cambio=false;
  while(hecho<d.numPages){
    const n0=hecho+1,n1=Math.min(d.numPages,hecho+HILOS);avisa(n0,d.numPages,{p,v:a.v+'|o'+hecho,fila});
    await Promise.all(Array.from({length:n1-n0+1},async(_,k)=>{
      const g=await d.getPage(n0+k);
      if(await conImagen(g,await textoPag(g))){
        const b=g.getViewport({scale:1}),w=g.getViewport({scale:Math.min(3,2600/Math.max(b.width,b.height))}),c=document.createElement('canvas');
        c.width=w.width;c.height=w.height;await g.render({canvasContext:c.getContext('2d'),viewport:w}).promise;
        sumar(p,n0+k-1,ya,await ocr(c));cambio=true;c.width=c.height=0}
      g.cleanup()}));
    hecho=n1;
    if(cambio&&hecho<d.numPages&&Date.now()-ult>30000){fila=await guardar(a,fila,a.v+'|o'+hecho,p);ult=Date.now();cambio=false}}
  d.destroy();return{p,v:a.v,fila:await guardar(a,fila,a.v,p)}}
// Renombrar o mover no cambia el contenido: se conserva lo leído
async function reetiquetar(a,r){if(!r||r.v===a.v)return r;const v=a.v+(r.v.match(/\|o\d+$/)?.[0]||'');return{...r,v,fila:await guardar(a,r.fila,v,r.p)}}
// dentro: carpetas intermedias al subir una carpeta completa (SharePoint las crea solas)
async function subir(padre,dentro,f){
  const n=f.name.normalize('NFC').replace(/["*:<>?/\\|]/g,'-').replace(/^[~.\s]+|[.\s]+$/g,'')||'archivo';
  return nodo(await graph(await it(padre)+':/'+[...dentro,n].map(encodeURIComponent).join('/')+':/content?@microsoft.graph.conflictBehavior=rename',{method:'PUT',headers:{'Content-Type':f.type||'application/octet-stream'},body:f}))}
async function borrar(id){await graph(await it(id),{method:'DELETE'})}
const olvidar=async fila=>{if(fila)await graph(await lista(IND)+'/items/'+fila,{method:'DELETE'}).catch(()=>{})};
window.almacen={sesion,entrar,arbol,indice,falta,indexar,imagenes,crearCarpeta,renombrar,mover,enlace,reetiquetar,subir,borrar,olvidar,porAprobar:()=>motivo==='consent_required',
  papelera:'https://salvaenergy-my.sharepoint.com/personal/sguerrero_salva-energy_com/_layouts/15/RecycleBin.aspx'};
}
