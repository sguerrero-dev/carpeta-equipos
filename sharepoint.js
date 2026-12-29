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

const marca=i=>'3|'+(i.cTag||i.eTag||'');
async function archivos(){
  const l=await todo(await lista(BIB)+'/drive/root/delta'),m=new Map();
  for(const i of l)m.set(i.id,i); // en delta manda la última aparición
  const ruta=i=>{const r=[];let p=m.get(i.parentReference?.id);while(p&&!p.root){r.unshift(p.name);p=m.get(p.parentReference?.id)}return r};
  const vivos=[...m.values()].filter(i=>!i.deleted&&!i.root);
  return{carpetas:vivos.filter(i=>i.folder).map(i=>[...ruta(i),i.name]),
    archivos:vivos.filter(i=>i.file).map(i=>({id:i.id,nombre:i.name,ruta:ruta(i),url:i.webUrl,v:marca(i)}))}}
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
let ocrW=null;
async function ocr(img){
  ocrW??=(async()=>{await lib('tesseract.js@5.1.1/dist/tesseract.min.js');return Tesseract.createWorker(['spa','eng'])})();
  try{return(await(await ocrW).recognize(img)).data.text}catch(e){ocrW=null;return''}}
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
  return{id:i.id,nombre:i.name,ruta,url:i.webUrl,v:marca(i)}}
async function borrar(id,fila){
  await graph(await lista(BIB)+'/drive/items/'+id,{method:'DELETE'});
  if(fila)await graph(await lista(IND)+'/items/'+fila,{method:'DELETE'}).catch(()=>{})}
window.almacen={sesion,entrar,archivos,indice,indexar,subir,borrar,porAprobar:()=>motivo==='consent_required'};
}
