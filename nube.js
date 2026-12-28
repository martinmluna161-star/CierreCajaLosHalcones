"use strict";
/* Guardado en línea. Los datos viven en el Sheet; acá solo queda, si se corta internet, lo que falta enviar.
   El estado S se parte en claves chicas (ventas de un día, cierre de un día, etc.) para que dos
   computadoras puedan trabajar a la vez sin pisarse. */
const R={};                     /* lo último que se sabe del Sheet: clave -> {v: versión, j: contenido en JSON o null} */
const sucias=new Set();         /* claves con cambios sin enviar */
let version=0, sesion=sessionStorage.getItem('sesion'), dentro=false, base=null, cola=Promise.resolve(true), reintento=null, avisado=false;

/* ---- S <-> claves ---- */
const porId=a=>a.sort((x,y)=>x.id<y.id?-1:1);
function partir(ks){
  const out={},quiere=k=>!ks||ks.includes(k),pon=(k,o)=>{if(quiere(k))out[k]=JSON.stringify(o)};
  if(!ks||ks.some(k=>k.startsWith('docs:'))){const D={};for(const d of Object.values(S.docs))(D[d.f]??=[]).push(d);for(const f in D)pon('docs:'+f,D[f].sort((a,b)=>a.id-b.id))}
  for(const f in S.cierres)pon('cierre:'+f,S.cierres[f]);
  for(const f in S.borr)pon('borr:'+f,S.borr[f]);
  if(S.mp){if(!ks||ks.some(k=>k.startsWith('mp:'))){const P={};for(const p of Object.values(S.mp.pagos))(P[p.f]??=[]).push(p);for(const f in P)pon('mp:'+f,porId(P[f]))}
    if(S.mp.per.length)pon('mpper',S.mp.per);if(S.mp.marca)pon('marca',S.mp.marca)}
  if(S.resp)pon('resp',S.resp);
  return out}
function poner(k,j){
  const [t,f]=k.split(':'),o=j===null?null:JSON.parse(j);
  if(t==='docs'){for(const id in S.docs)if(S.docs[id].f===f)delete S.docs[id];for(const d of o||[])S.docs[d.id]=d}
  else if(t==='cierre'){if(o)S.cierres[f]=o;else delete S.cierres[f]}
  else if(t==='borr'){if(o)S.borr[f]=o;else delete S.borr[f]}
  else if(t==='resp')S.resp=o||undefined;
  else{S.mp??={pagos:{},per:[]};
    if(t==='mp'){for(const id in S.mp.pagos)if(S.mp.pagos[id].f===f)delete S.mp.pagos[id];for(const p of o||[])S.mp.pagos[p.id]=p}
    else if(t==='mpper')S.mp.per=o||[];else S.mp.marca=o||{}}}

/* ---- comprimir ---- */
async function empacar(t){const b=new Uint8Array(await new Response(new Blob([t]).stream().pipeThrough(new CompressionStream('gzip'))).arrayBuffer());let s='';for(let i=0;i<b.length;i+=8192)s+=String.fromCharCode(...b.subarray(i,i+8192));return 'z'+btoa(s)}
async function abrir(z){const s=atob(z.slice(1)),b=Uint8Array.from(s,c=>c.charCodeAt(0));return new Response(new Blob([b]).stream().pipeThrough(new DecompressionStream('gzip'))).text()}

/* ---- pedidos ---- */
const FALLA={clave:'La clave no es correcta.',bloqueado:'Hubo demasiados intentos con una clave equivocada. Esperá 15 minutos y probá de nuevo.',sinclave:'Todavía no se definió la clave en el Sheet. Avisale a Martin.',
  ocupado:'El Sheet está ocupado con otra computadora. Probá de nuevo en un momento.',interno:'El Sheet respondió con un error. Probá de nuevo y, si sigue, avisale a Martin.',red:'No se pudo conectar. Revisá internet y probá de nuevo.',
  grande:'Hay demasiadas ventas en un solo día para guardarlas.',pedido:'La página y el Sheet no son de la misma versión. Avisale a Martin.'};
async function pedir(o){
  const c=new AbortController(),t=setTimeout(()=>c.abort(),90000);
  /* se manda como texto simple para que el navegador no haga una consulta previa, que Google no contesta */
  try{const r=await fetch(window.API_URL,{method:'POST',body:JSON.stringify(o),signal:c.signal,credentials:'omit',redirect:'follow'});return JSON.parse(await r.text())}
  catch{return{error:'red'}}finally{clearTimeout(t)}}

/* ---- guardar ---- */
function estado(){const e=$('#est'),n=sucias.size;
  if(!dentro)return;
  if(reintento){e.className='mal';e.textContent='Sin conexión. Hay cambios sin enviar'}
  else if(n){e.className='esp';e.textContent='Guardando…'}else{e.className='';e.textContent='Guardado'}}
/* con lista de claves revisa solo esas; sin lista, todo */
function save(ks){
  const a=partir(ks);
  for(const k of new Set([...Object.keys(a),...(ks||Object.keys(R)),...(ks?[]:sucias)]))((a[k]??null)===(R[k]?.j??null)?sucias.delete(k):sucias.add(k));
  guardarPend();estado();
  return cola=cola.then(()=>enviar(!ks))}
async function enviar(avisar){
  clearTimeout(reintento);reintento=null;
  for(let vuelta=0;sucias.size&&vuelta<8;vuelta++){
    estado();
    const ks=[...sucias],a=partir(ks),cambios=await Promise.all(ks.map(async k=>({k,base:R[k]?.v||0,d:a[k]===undefined?null:await empacar(a[k]),...renglon(k)})));
    const r=await pedir({op:'guardar',sesion,desde:version,cambios,diferencias:ks.some(k=>/^(docs|mp|marca)/.test(k))?difSheet():undefined});
    if(r.error==='conflicto'){await recibir(r);continue}
    if(r.error==='sesion'){msg('');pedirClave('Pasaron varias horas desde que entraste. Escribí la clave de nuevo para seguir. No se perdió nada.');return false}
    if(r.error){reintento=setTimeout(()=>{cola=cola.then(()=>enviar())},15000);estado();
      if(avisar)avisado=true;if(avisar)msg(FALLA[r.error]==null||r.error==='red'?'No hay conexión con el Sheet. Lo que cargaste quedó en esta computadora y se manda solo cuando vuelva internet. No cierres la página hasta que arriba diga "Guardado".':FALLA[r.error],1);return false}
    const ahora=partir(ks);
    for(const k of ks){R[k]={v:r.version,j:a[k]??null};if((ahora[k]??null)===R[k].j)sucias.delete(k)}
    await recibir(r);guardarPend()}
  if(sucias.size){setTimeout(()=>{cola=cola.then(()=>enviar())},2000);return false}
  if(avisado){avisado=false;msg('Volvió la conexión. Todo quedó guardado.')}
  estado();return true}

/* ---- recibir lo que cambió en otra computadora ---- */
const igual=(a,b)=>JSON.stringify(a)===JSON.stringify(b),esObj=o=>o&&typeof o==='object'&&!Array.isArray(o);
function unirCampos(b,m,r,perd){const o={};
  for(const k of new Set([...Object.keys(r),...Object.keys(m)])){const y=m[k],z=r[k],x=b?.[k]??(y===''||z===''?'':undefined);let v;   /* un campo que nadie cargó vale vacío */
    if(igual(y,z)||igual(x,y))v=z;else if(igual(x,z))v=y;else if(esObj(y)&&esObj(z))v=unirCampos(x,y,z,perd);else{v=z;perd.push(k)}
    if(v!==undefined)o[k]=v}
  return o}
/* b: lo que había; m: lo de acá; r: lo que llegó. Devuelve lo que queda y, si se descarta algo de acá, un aviso */
function resolver(k,b,m,r){
  if(m===r||m===b)return[r];
  if(r===b)return[m];
  const [t,f]=k.split(':'),J=x=>x==null?null:JSON.parse(x);
  if(t==='docs'||t==='mp')return[m];                          /* vale la última importación */
  if(t==='resp')return[(J(m)||'')>(J(r)||'')?m:r];
  if(t==='mpper')return[JSON.stringify([...new Map([...(J(r)||[]),...(J(m)||[])].map(p=>[p+'',p])).values()])];
  if(t==='cierre')return[r,r===null?`Otra computadora reabrió la caja del ${fd(f)}. Se muestra esa versión: controlala y volvé a cerrarla.`:`La caja del ${fd(f)} ya la cerró otra computadora. Se muestra ese cierre, y lo que cargaste acá no se guardó.`];
  if(m===null)return[t==='borr'&&S.cierres[f]?null:r];
  if(r===null)return[t==='borr'?null:m];
  const p=[],o=unirCampos(J(b),J(m),J(r),p);
  return[JSON.stringify(o),p.length?(t==='borr'?`Otra computadora está completando la caja del ${fd(f)}. Donde los dos cargaron algo distinto quedó lo de la otra. Revisá los importes.`:'Otra computadora marcó los mismos cobros de MercadoPago. Quedó lo que cargó la otra.'):null]}
async function recibir(r){
  const llega=await Promise.all((r.cambios||[]).map(async c=>[c.k,c.v,c.d?await abrir(c.d):null]));
  /* los cierres primero: de ellos depende qué pasa con los borradores */
  llega.sort((a,b)=>b[0].startsWith('cierre')-a[0].startsWith('cierre'));
  const av=[],cambio=[];
  for(const [k,v,j]of llega){if(R[k]&&R[k].v>=v)continue;
    const m=partir([k])[k]??null,[q,a]=resolver(k,R[k]?.j??null,m,j);if(a)av.push(a);
    R[k]={v,j};if(q!==m){poner(k,q);cambio.push(k)}
    q===j?sucias.delete(k):sucias.add(k)}
  if(r.version>version)version=r.version;
  if(cambio.length&&dentro)redibujar(cambio);
  if(av.length)msg(av.join('\n'),1);
  estado()}
/* vuelve a dibujar sin sacar a la persona de donde está escribiendo */
function redibujar(ks){
  if(ks.every(k=>k==='resp'||(k.startsWith('borr:')&&(tab!=='dia'||k!=='borr:'+dia))))return;
  const e=document.activeElement,s=e&&e.closest('main')&&e.dataset.k?`main [data-k="${CSS.escape(e.dataset.k)}"]`+(e.dataset.g?`[data-g="${e.dataset.g}"]`:':not([data-g])'):null,a=s&&e.selectionStart,y=scrollY,
    ab=[...document.querySelectorAll('main details[open] summary')].map(x=>x.textContent.split(/[:,]/)[0]);
  if(tab==='mp'&&e&&e.closest('main')&&(e.dataset.mc||e.dataset.mt)){e.addEventListener('blur',()=>setTimeout(()=>redibujar(ks),50),{once:true});return}
  render();document.querySelectorAll('main details').forEach(d=>{if(ab.includes(d.querySelector('summary').textContent.split(/[:,]/)[0]))d.open=true});
  if(s){const n=$(s);if(n&&!n.disabled){n.focus();try{n.setSelectionRange(a,a)}catch{}}}scrollTo(0,y)}
async function mirar(){if(!dentro||document.hidden||!version)return;
  cola=cola.then(async()=>{if(sucias.size)return enviar();const r=await pedir({op:'leer',sesion,desde:version});
    if(r.error==='sesion')pedirClave('Pasaron varias horas desde que entraste. Escribí la clave de nuevo para seguir.');else if(!r.error){await recibir(r);if(sucias.size)return enviar()}return true})}

/* ---- lo que falta enviar se guarda en el navegador hasta que sale ---- */
const pend=(modo,f)=>new Promise(ok=>{if(!base)return ok();const t=base.transaction('p',modo),q=f(t.objectStore('p'));t.oncomplete=()=>ok(q?.result);t.onerror=t.onabort=()=>ok()});
function guardarPend(){const a=partir([...sucias]),o=[...sucias].map(k=>[k,a[k]??null,R[k]?.j??null]);return pend('readwrite',s=>o.length?s.put(o,'p'):s.delete('p'))}
async function traerPend(){for(const [k,m,b]of await pend('readonly',s=>s.get('p'))||[]){
    const r=R[k]?.j??null,[q,a]=resolver(k,b,m,r);if(a)msg(a,1);poner(k,q);if(q!==r)sucias.add(k)}}

/* ---- renglones para leer en el Sheet ---- */
function renglon(k){const [t,f]=k.split(':'),x=n=>n===''||n==null?'':n,hh=h=>h?h.slice(0,5):'';
  if(t==='cierre'){const c=S.cierres[f],a=c||S.borr[f];if(!a?.cuando&&!a?.hist)return{};const z=c||a.hist?.at(-1)||a,ms=['EFEC','MP','QR MODO','TDEB','TCRE'];
    return{tabla:'Cierres',fila:[f,c?'Cerrada':'Reabierta, sin cerrar',x(z.esp),x(z.total),x(z.dif),...ms.map(m=>x(z.cont?.[m])===''?'':man(z.cont[m])),...ms.map(m=>x(z.difs?.[m])),man(z.fondo),man(z.salidas),x(z.entrega),x(z.recibe),x(z.obs),z.cuando?fh(z.cuando):'',(a.hist||[]).length]}}
  if(t==='docs'){const c=calc(f),n=m=>c.M[m]?.neto||0,ms=['EFEC','MP','QR MODO','TDEB','TCRE'];
    return{renglones:{Comprobantes:del(f).map(d=>[f,hh(d.h),COD[d.cod]||d.cod,String(d.num),d.nom,d.med.map(medN).join(' + '),sg(d),d.cc?'Sí':'No',d.saldo,NOVENTA.includes(d.cod)?'No':'Sí']),
      'Productos vendidos':del(f).filter(d=>!NOVENTA.includes(d.cod)).flatMap(d=>d.it.map(i=>[f,hh(d.h),d.cod+' '+d.num,d.nom,i[0],i[1],RESTA(d.cod)?-i[2]:i[2],i[3],RESTA(d.cod)?-i[4]:i[4]]))},
      tabla:'Ventas por día',fila:[f,c.v.length,c.neto,c.contado,c.cta,...ms.map(n),r2(Object.keys(c.M).filter(m=>m!=='CTACTE'&&!ms.includes(m)).reduce((a,m)=>a+n(m),0)),c.comb,c.sin]}}
  if(t==='mp')return{renglones:{'Cobros MercadoPago':Object.values(S.mp?.pagos||{}).filter(p=>p.f===f).map(p=>[f,hh(p.h),p.mc,p.mp,p.g,p.reem,p.fee,p.id])}};
  return{}}
function difSheet(){cacheMP=null;const X=S.mp&&cruce();if(!X)return[];
  return difMP(X).map(([t,p,d,dif,cli])=>[(p||d).f,t,p?.h.slice(0,5),p?.mc,p?.mp,p?.id,p?p.q:'',d?.h,d?d.cod+' '+d.num:'',d?.nom||cli,d?.med.map(medN).join(' + '),d?d.tot:'',dif].map(x=>x??'')).sort((a,b)=>a[0]<b[0]?1:a[0]>b[0]?-1:0)}

/* ---- ingreso ---- */
const lmsg=(t,e)=>{$('#lmsg').className=e?'esp':'';$('#lmsg').textContent=t||''};
function pedirClave(t){sesion=null;sessionStorage.removeItem('sesion');document.body.classList.add('fuera');lmsg(t,!!t);$('#clave').value='';$('#clave').focus()}
async function entro(r){
  if(r.sesion){sesion=r.sesion;sessionStorage.setItem('sesion',sesion)}
  if(!dentro){await recibir(r);await traerPend();dentro=true;if(!S.borr)S.borr={};document.body.classList.remove('fuera');lmsg('');render();estado();
    if(sucias.size)cola=cola.then(()=>enviar());setInterval(mirar,60000);addEventListener('focus',mirar);document.addEventListener('visibilitychange',mirar);addEventListener('online',mirar)}
  else{document.body.classList.remove('fuera');lmsg('');await recibir(r);cola=cola.then(()=>enviar())}}
async function ingresar(clave){
  const b=$('#entrar');b.disabled=true;lmsg('Entrando…',1);
  const r=await pedir({op:'entrar',clave});
  if(r.error){b.disabled=false;lmsg(FALLA[r.error]||FALLA.interno);$('#clave').select();return}
  $('#clave').value='';await entro(r);b.disabled=false}
async function salir(){
  if(sucias.size){msg('Todavía hay cambios sin enviar. Esperá a que arriba diga "Guardado" y volvé a tocar Salir.',1);return}
  sessionStorage.removeItem('sesion');dentro=false;location.reload()}
addEventListener('beforeunload',e=>{if(sucias.size)e.preventDefault()});
async function arrancar(){
  if(!/^https:\/\/script\.google\.com\/macros\/s\/[\w-]+\/exec$/.test(window.API_URL||'')){lmsg('Falta conectar esta página con el Sheet.');$('#entrar').disabled=true;return}
  if(typeof CompressionStream==='undefined'){lmsg('Este navegador es muy viejo. Abrí la página con Chrome o Edge actualizados.');$('#entrar').disabled=true;return}
  base=await new Promise(ok=>{try{const q=indexedDB.open('cierre-pendientes',1);q.onupgradeneeded=()=>q.result.createObjectStore('p');q.onsuccess=()=>ok(q.result);q.onerror=()=>ok(null)}catch{ok(null)}});
  if(sesion){$('#entrar').disabled=true;lmsg('Abriendo…',1);const r=await pedir({op:'leer',sesion,desde:0});$('#entrar').disabled=false;
    if(!r.error)return entro(r);if(r.error!=='sesion'){lmsg(FALLA[r.error]||FALLA.interno);return}sessionStorage.removeItem('sesion');lmsg('')}
  $('#clave').focus()}
