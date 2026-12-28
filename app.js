"use strict";
const $=s=>document.querySelector(s), esc=s=>String(s??'').replace(/[&<>"']/g,c=>'&#'+c.charCodeAt(0)+';');
const nf=new Intl.NumberFormat('es-AR',{minimumFractionDigits:2,maximumFractionDigits:2});
const $$=n=>(n<0?'-':'')+'$ '+nf.format(Math.abs(n)), r2=n=>Math.round(n*100)/100||0;
const fd=f=>f.split('-').reverse().join('/');
const fh=x=>new Date(x).toLocaleString('es-AR',{day:'2-digit',month:'2-digit',year:'numeric',hour:'2-digit',minute:'2-digit',hourCycle:'h23'});
const MED={EFEC:'Efectivo',MP:'MercadoPago','QR MODO':'MODO QR',TDEB:'Tarjeta de débito',TCRE:'Tarjeta de crédito',CTACTE:'Cuenta corriente'};
const COD={FVA:'Factura A',FVB:'Factura B',ORV:'Orden de venta',NCVA:'Nota de crédito A',NCVB:'Nota de crédito B',DEVP:'Devolución',PRESUP:'Presupuesto',REMV:'Remito'};
const NOVENTA=['PRESUP','REMV'], RESTA=c=>/^(NC|DEV)/.test(c), sg=d=>RESTA(d.cod)?-d.tot:d.tot;
const medN=m=>MED[m]||m;
let S={docs:{},cierres:{},borr:{}}, tab='dia', dia=null, filtro='', vista='comp';

function msg(t,e){$('#msg').innerHTML=t?`<div class="${e?'e':''}"><span>${esc(t)}</span><button>Cerrar aviso</button></div>`:'';const b=$('#msg button');if(b)b.onclick=()=>msg('')}

/* ---- lectura de los reportes ---- */
function num(x){if(typeof x==='number')return x;x=String(x??'').trim();if(!x)return 0;
  if(/,\d{1,2}$/.test(x))x=x.replace(/\./g,'').replace(',','.');else x=x.replace(/,/g,'');return parseFloat(x)||0}
/* importes tipeados a mano, a la argentina: 1.500 es mil quinientos */
function man(x){x=String(x??'').replace(/[\s$]/g,'');if(!x.includes(',')&&/^-?\d{1,3}(\.\d{3})+$/.test(x))x=x.replace(/\./g,'');return num(x)}
const pl=(n,a,b)=>n+' '+(n===1?a:b);
const ent=x=>parseInt(String(x).replace(/[.,]/g,''),10);
function fecha(x){if(typeof x==='number'){const d=new Date(Math.round((x-25569)*864e5));return [d.toISOString().slice(0,10),d.toISOString().slice(11,16)]}
  const m=/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2}:\d{2}))?/.exec(String(x).trim());if(!m)throw Error('Fecha que no se entiende: '+x);
  return [m[3]+'-'+m[2].padStart(2,'0')+'-'+m[1].padStart(2,'0'),(m[4]||'').padStart(m[4]?5:0,'0')]}
function tipoDe(rows){const h=Object.keys(rows[0]||{});return h.includes('alias_valor')?'medios':h.includes('descripcion')&&h.includes('id_comp')?'items':h.includes('fecha impresa')&&h.includes('cta_cte')?'ventas':null}
async function leer(files){
  const R={};
  for(const f of files){let rows;try{const wb=XLSX.read(await f.arrayBuffer(),{type:'array'});rows=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:''})}catch(e){throw Error('No se pudo leer '+f.name)}
    const t=tipoDe(rows);if(!t)throw Error(f.name+' no tiene las columnas de ninguno de los tres reportes.');if(R[t])throw Error('Hay dos archivos del mismo reporte ('+f.name+').');R[t]=rows}
  const falta=[['ventas','comprobantes de venta'],['items','detalle de productos'],['medios','medios de pago']].filter(x=>!R[x[0]]).map(x=>x[1]);
  if(falta.length)throw Error('Elegí los tres reportes juntos. Falta: '+falta.join(', ')+'.');
  return unir(R)}
function unir({ventas,items,medios}){
  const D={};
  for(const r of ventas){const [f]=fecha(r.fecha),h=fecha(r['fecha impresa'])[1],id=ent(r.id);
    D[id]={id,f,h,cod:r.codigo,pv:String(r.pv),num:ent(r.numero),ent:String(r.entidad),nom:String(r.nombre).trim(),tot:num(r.total),cc:r.cta_cte==='Cliente',saldo:num(r.saldo),med:[],it:[]}}
  for(const r of items){const id=ent(r.id_comp);
    if(!D[id])D[id]={id,f:fecha(r.fecha)[0],h:'',cod:r.codigo,pv:String(r.pv),num:ent(r.numero),ent:String(r.entidad),nom:String(r.nombre).trim(),tot:num(r.total_comp),cc:false,saldo:0,med:[],it:[],soloItems:true};
    D[id].it.push([String(r.cod_alt),String(r.descripcion).trim(),num(r.cantidad),num(r.total_unit_item),num(r.total_item)])}
  /* El reporte de medios no trae fecha ni número: se alinea en orden por cliente + importe (subsecuencia común más larga) */
  const A=Object.values(D).filter(d=>!NOVENTA.includes(d.cod)).sort((a,b)=>a.id-b.id),B=medios.map(r=>({e:String(r.entidad),t:num(r.total),m:r.alias_valor,cbu:r.numero_cbu_tercero_movimiento_banco,est:r.mp_estado_pago}));
  const n=A.length,k=B.length,w=k+1,L=new Uint16Array((n+1)*w),eq=(a,b)=>a.ent===b.e&&Math.abs(a.tot-b.t)<.006;
  for(let i=n-1;i>=0;i--)for(let j=k-1;j>=0;j--)L[i*w+j]=eq(A[i],B[j])?L[(i+1)*w+j+1]+1:Math.max(L[(i+1)*w+j],L[i*w+j+1]);
  let i=0,j=0,sueltos=[],ult=null;
  const extra=b=>{if(ult&&eq(ult,b))ult.med.push(b.m);else sueltos.push(b)};
  while(j<k){if(i<n&&eq(A[i],B[j])){A[i].med.push(B[j].m);ult=A[i];i++;j++}
    else if(i<n&&L[(i+1)*w+j]>=L[i*w+j+1])i++;else{extra(B[j]);j++}}
  return {D,sueltos,sin:A.filter(d=>!d.med.length),nc:A.length}}
async function cargar(files){
  if(!files.length)return;msg('Leyendo los reportes…');await new Promise(r=>setTimeout(r,30));
  const pdfs=[...files].filter(f=>/\.pdf$/i.test(f.name));files=[...files].filter(f=>!pdfs.includes(f));
  if(pdfs.length){try{for(const f of pdfs){const x=await leerMP(f);S.mp??={pagos:{},per:[]};Object.assign(S.mp.pagos,x.pagos);for(const [id,m]of x.reem)if(S.mp.pagos[id])S.mp.pagos[id].reem=m;if(!S.mp.per.some(p=>p+''===x.per+''))S.mp.per.push(x.per);
      if(!files.length)tab='mp'}
    msg('Guardando…');const ok=await save();if(ok)msg('Resumen de MercadoPago cargado.')}catch(e){msg(e.message,1);render();return}
    if(!files.length){render();return}}
  try{const {D,sueltos,sin,nc}=await leer([...files]),dias=[...new Set(Object.values(D).map(d=>d.f))].sort();
    if(sueltos.length>nc*.05||sin.length>nc*.05)throw Error(`Los reportes no coinciden entre sí (${sueltos.length} cobros sin comprobante y ${sin.length} comprobantes sin medio de pago). Exportá los tres con el mismo rango de fechas y sin reordenar las filas. No se cambió nada.`);
    for(const id in S.docs)if(dias.includes(S.docs[id].f))delete S.docs[id];
    Object.assign(S.docs,D);dia=dias.at(-1);msg('Guardando…');const ok=await save();
    const cam=dias.filter(f=>S.cierres[f]&&cambio(f));
    if(ok)msg(`Listo: ${Object.keys(D).length} comprobantes, del ${fd(dias[0])} al ${fd(dias.at(-1))}.`+(sueltos.length?`\n${sueltos.length} cobros no tienen comprobante, por ${$$(sueltos.reduce((a,b)=>a+b.t,0))}, y no están sumados.`:'')+(sin.length?`\n${sin.length} comprobantes no tienen medio de pago.`:'')+(cam.length?`\nCambiaron días ya cerrados: ${cam.map(fd).join(', ')}. Ver Registro de cierres.`:''),sueltos.length||sin.length||cam.length);
  }catch(e){msg(e.message,1)}
  render()}

/* ---- cálculos ---- */
const dias=()=>[...new Set(Object.values(S.docs).map(d=>d.f))].sort();
const del=f=>Object.values(S.docs).filter(d=>d.f===f).sort((a,b)=>a.id-b.id);
function calc(f){const all=del(f),v=all.filter(d=>!NOVENTA.includes(d.cod)),M={},c={v,all,M,bruto:0,resta:0,comb:0,sin:0,combD:[],pend:0,pendN:0};
  for(const d of v){if(RESTA(d.cod))c.resta+=d.tot;else c.bruto+=d.tot;
    if(!d.med.length){c.sin+=sg(d);continue}
    if(new Set(d.med).size>1){c.comb+=sg(d);c.combD.push(d);continue}
    const m=d.med[0],x=M[m]??={n:0,ent:0,sal:0};x.n++;if(RESTA(d.cod))x.sal+=d.tot;else x.ent+=d.tot;
    if(m==='EFEC'&&d.cc&&d.saldo>.01){c.pend+=d.saldo;c.pendN++}}
  for(const m in M){M[m].ent=r2(M[m].ent);M[m].sal=r2(M[m].sal);M[m].neto=r2(M[m].ent-M[m].sal)}
  c.neto=r2(c.bruto-c.resta);c.comb=r2(c.comb);c.sin=r2(c.sin);c.cta=M.CTACTE?.neto||0;c.contado=r2(c.neto-c.cta-c.sin);
  c.no=all.filter(d=>NOVENTA.includes(d.cod));return c}
const mediosDe=c=>[...new Set(['EFEC','MP','QR MODO','TDEB','TCRE',...Object.keys(c.M)])].filter(m=>m!=='CTACTE');
const foto=c=>Object.fromEntries([['_neto',c.neto],['_comb',c.comb],['_sin',c.sin],...Object.keys(c.M).map(m=>[m,c.M[m].neto])]);
function cambio(f){const a=S.cierres[f].foto,b=foto(calc(f));return [...new Set([...Object.keys(a),...Object.keys(b)])].some(k=>Math.abs((a[k]||0)-(b[k]||0))>.01)}
function arqueo(c,b){const rows=mediosDe(c).map(m=>{const sis=c.M[m]?.neto||0,cob=man(b.cob?.[m]),otros=m==='EFEC'?man(b.fondo)-man(b.salidas):0,esp=r2(sis+cob+otros),t=b.cont?.[m],cont=t===undefined||t===''?null:man(t);
    return{m,sis,cob,esp,cont,dif:cont===null?null:r2(cont-esp)}});
  const todo=rows.every(r=>r.cont!==null||r.esp===0),alg=rows.some(r=>r.cont!==null);
  const esp=r2(rows.reduce((a,r)=>a+r.esp,0)+c.comb),cont=r2(rows.reduce((a,r)=>a+(r.cont||0),0));
  return{rows,esp,cont,todo:todo&&alg,alg,dif:r2(cont-esp)}}
function avisos(f){const c=calc(f),out=[],et=d=>`${d.h||'s/h'} · ${d.cod} ${d.num} · ${d.nom} · ${$$(d.tot)}`;
  const p=c.v.filter(d=>d.med[0]==='EFEC'&&d.cc&&d.saldo>.01);
  if(p.length)out.push([`${pl(p.length,'venta en efectivo figura impaga','ventas en efectivo figuran impagas')} en cuenta corriente, por ${$$(c.pend)}`,'Cuántico las muestra con medio Efectivo y, a la vez, con todo el saldo pendiente. Confirmar si la plata entró a la caja.',p.map(et)]);
  if(c.combD.length)out.push([`${pl(c.combD.length,'pago combinado','pagos combinados')}, por ${$$(c.comb)}`,'El reporte repite el total en cada medio y no dice cuánto fue con cada uno. Va en un renglón aparte para no sumarlo dos veces.',c.combD.map(d=>et(d)+' · '+d.med.map(medN).join(' + '))]);
  const s=c.v.filter(d=>!d.med.length);if(s.length)out.push([`${pl(s.length,'comprobante','comprobantes')} sin medio de pago, por ${$$(c.sin)}`,'',s.map(et)]);
  /* repetidos: mismos productos e importe el mismo día, sin nota de crédito o devolución que anule uno */
  const g={};for(const d of c.v)if(d.it.length){const k=d.tot+'|'+d.it.map(i=>i[0]+'x'+i[2]).sort().join();(g[k]??=[]).push(d)}
  const rep=[];for(const k in g){const a=g[k].filter(d=>!RESTA(d.cod)),n=g[k].length-a.length;if(a.length-n>1)rep.push(a.map(d=>`${d.h||'s/h'} ${d.cod} ${d.num} (${d.med.map(medN).join(' + ')||'sin medio'})`).join('  y  ')+' · '+$$(a[0].tot))}
  if(rep.length)out.push([`${rep.length} ${rep.length>1?'ventas posiblemente cargadas':'venta posiblemente cargada'} dos veces`,'Mismos productos y mismo importe en el día, sin nota de crédito que anule una. Pueden ser ventas distintas.',rep]);
  const it=c.v.filter(d=>d.it.length&&Math.abs(d.tot-d.it.reduce((a,i)=>a+i[4],0))>.5);if(it.length)out.push([`${pl(it.length,'comprobante','comprobantes')} con diferencia entre el total y sus productos`,'Diferencias de redondeo.',it.map(d=>et(d)+' · productos '+$$(r2(d.it.reduce((a,i)=>a+i[4],0))))]);
  const l=c.v.filter(d=>d.soloItems);if(l.length)out.push([`${pl(l.length,'comprobante que falta','comprobantes que faltan')} en el reporte de ventas`,'Está en productos y en medios de pago. Suele pasar cuando se vende algo entre una exportación y la otra.',l.map(et)]);
  return out}

/* ---- cruce con MercadoPago ---- */
const hm=h=>h?+h.slice(0,2)*60+ +h.slice(3,5):null;
function cruzarMP(pagos,docs,cubre){
  const V0=docs.filter(d=>!NOVENTA.includes(d.cod)&&d.med.length&&d.med[0]!=='CTACTE'&&cubre(d.f)),nd={},conV=new Set();V0.forEach(d=>nd[d.f]=(nd[d.f]||0)+1);for(const f in nd)if(nd[f]>=10)conV.add(f); /* con menos de 10 ventas el día es de prueba */
  /* ventas anuladas por nota de crédito o devolución del mismo importe */
  const anul=new Map(),V=V0.filter(d=>!RESTA(d.cod)&&conV.has(d.f)),parc=[];
  for(const q of V0.filter(d=>RESTA(d.cod)).sort((a,b)=>a.id-b.id)){const c=V.filter(d=>d.id<q.id&&!anul.has(d.id)&&Math.abs(d.tot-q.tot)<.01).sort((a,b)=>(a.med[0]===q.med[0])-(b.med[0]===q.med[0])||a.id-b.id).at(-1);if(c)anul.set(c.id,q);else parc.push(q)}
  const G=[],usP=new Set(),usV=new Set(),P=pagos.filter(p=>conV.has(p.f)).map(p=>({...p,q:r2(p.g-p.reem)})),
    vv=V.filter(d=>!anul.has(d.id)),tm=(p,d)=>d.h?Math.abs(hm(p.h)-hm(d.h)):60,
    add=(tipo,ps,ds)=>{ps.forEach(p=>usP.add(p.id));ds.forEach(d=>usV.add(d.id));G.push({tipo,ps,ds,dif:r2(ps.reduce((a,p)=>a+p.q,0)-ds.reduce((a,d)=>a+d.tot,0))})};
  for(const p of P)if(p.q<.01)add('reembolsado',[p],[]);
  const electro=d=>['MP','TDEB','TCRE'].includes(d.med[0])&&new Set(d.med).size===1;
  const par=(tipo,cand,tol,min)=>{const C=[];for(const p of P)if(!usP.has(p.id))for(const d of cand)if(!usV.has(d.id)&&d.f===p.f){const x=Math.abs(p.q-d.tot),t=tm(p,d);if(x<=tol(d)&&t<=min)C.push([x*8+t,p,d])}
    C.sort((a,b)=>a[0]-b[0]);for(const[,p,d]of C)if(!usP.has(p.id)&&!usV.has(d.id))add(tipo,[p],[d])};
  const uno=()=>1.01;
  par('ok',vv.filter(electro),uno,20);
  /* un cobro por varias ventas, o una venta en varios cobros */
  const sub=(items,obj,val,tol)=>{let best=null;const n=items.length;for(let i=0;i<n;i++)for(let j=i+1;j<n;j++){const s=val(items[i])+val(items[j]);if(Math.abs(s-obj)<=tol&&!best)best=[items[i],items[j]];if(!best)for(let k=j+1;k<n;k++)if(Math.abs(s+val(items[k])-obj)<=tol){best=[items[i],items[j],items[k]];break}}return best};
  const cent=x=>Math.abs(x-Math.round(x))>.005;
  for(const p of P)if(!usP.has(p.id)){const b=sub(vv.filter(d=>electro(d)&&!usV.has(d.id)&&d.f===p.f&&tm(p,d)<=25),p.q,d=>d.tot,1.01);if(b&&b.some(d=>cent(d.tot)))add('varias',[p],b)}
  for(const d of vv)if(electro(d)&&!usV.has(d.id)&&cent(d.tot)){const b=sub(P.filter(p=>!usP.has(p.id)&&p.f===d.f&&tm(p,d)<=25),d.tot,p=>p.q,1.01);if(b)add('partido',b,[d])}
  par('ok',vv.filter(electro),uno,180);
  par('efec',vv.filter(d=>d.med[0]==='EFEC'),uno,15);
  /* pago parcial: lo que falta es un importe redondo, pagado con otro medio */
  for(const p of P)if(!usP.has(p.id)&&p.q>=5000){const d=vv.filter(d=>!usV.has(d.id)&&d.f===p.f&&tm(p,d)<=15&&d.tot>p.q+400&&cent(d.tot)&&(d.tot-p.q)%500<=1.01).sort((a,b)=>tm(p,a)-tm(p,b))[0];if(d)add('parcial',[p],[d])}
  par('importe',vv.filter(electro),d=>Math.min(1000,d.tot*.035),15);
  par('anulada',V.filter(d=>anul.has(d.id)),uno,30);
  const soloP=P.filter(p=>!usP.has(p.id)),soloV=vv.filter(d=>d.med[0]==='MP'&&!usV.has(d.id));
  return{G,soloP,soloV,P,conV,parc,anul,otros:vv.filter(d=>!usV.has(d.id)&&['TDEB','TCRE','QR MODO'].includes(d.med[0]))}}

/* ---- resumen de ventas de MercadoPago (PDF) ---- */
pdfjsLib.GlobalWorkerOptions.workerSrc='lib/pdf.worker.min.js';
async function leerMP(file){
  let d;try{d=await pdfjsLib.getDocument({data:new Uint8Array(await file.arrayBuffer()),isEvalSupported:false,verbosity:0}).promise}catch{throw Error('No se pudo leer '+file.name)}
  let T='';for(let i=1;i<=d.numPages;i++)T+=' '+(await (await d.getPage(i)).getTextContent()).items.map(x=>x.str.trim()).filter(Boolean).join(' ');
  const imp=x=>num(x.replace('$','')),ME={ene:1,feb:2,mar:3,abr:4,may:5,jun:6,jul:7,ago:8,sep:9,set:9,oct:10,nov:11,dic:12};
  const per=/(\d\d)\/([a-záéíóú]{3})[a-z]*\.?\/(\d{4}) a las \S+ hs al (\d\d)\/([a-z]{3})[a-z]*\.?\/(\d{4})/i.exec(T),bru=/Ventas totales brutas:\s*(\$-?[\d.]+,\d\d)/.exec(T);
  if(!per||!bru)throw Error(file.name+' no es el "Resumen de ventas" de MercadoPago.');
  const iso=(d,m,a)=>`${a}-${String(ME[m.toLowerCase()]).padStart(2,'0')}-${d}`,pagos={},reem=[];
  for(const b of T.split(/(?<!\d\d:\d\d:\d\d )(?=\d\d-\d\d-\d{4} \d\d:\d\d:\d\d )/).slice(1)){
    const f=/^(\d\d)-(\d\d)-(\d{4}) (\d\d:\d\d:\d\d)/.exec(b),id=/ID:\s*(\d+)/.exec(b),m=(b.match(/\$-?[\d.]+,\d\d/g)||[]).map(imp);if(!f||!id||m.length<2)throw Error('Hay un movimiento de MercadoPago que no se pudo leer: '+b.slice(0,80));
    const g=m[0];if(/ Reembolso /.test(b)||g<0){reem.push([id[1],Math.abs(g)]);continue}
    const mp=/Dinero disponible|Transferencia|Tarjeta de crédito|Tarjeta de débito/.exec(b)?.[0]||(/consumer_credits/.test(b)?'Crédito de MercadoPago':'Tarjeta');
    pagos[id[1]]={id:id[1],f:`${f[3]}-${f[2]}-${f[1]}`,h:f[4],g,fee:Math.min(...m.slice(1)),mc:/Point/.test(b)?'Point':/Código QR/.test(b)?'QR':'Otro',mp,reem:0}}
  const suma=r2(Object.values(pagos).reduce((a,p)=>a+p.g,0));if(Math.abs(suma-imp(bru[1]))>.05)throw Error(`La lectura del PDF no cierra: el resumen dice ${bru[1]} y se leyeron ${$$(suma)}. No se cambió nada.`);
  return{pagos,reem,per:[iso(per[1],per[2],per[3]),iso(per[4],per[5],per[6])]}}
const cubreMP=f=>S.mp.per.some(p=>f>=p[0]&&f<=p[1]);
let cacheMP=null;
const cruce=()=>cacheMP??=S.mp?cruzarMP(Object.values(S.mp.pagos),Object.values(S.docs),cubreMP):null;
const sumP=a=>r2(a.reduce((x,p)=>x+p.q,0)),sumV=a=>r2(a.reduce((x,d)=>x+d.tot,0));
const GR={ok:['Coinciden','',0],
  efec:['Cobradas por MercadoPago, cargadas como Efectivo','El cobro coincide en importe y hora con una venta que en Cuántico dice Efectivo. Hay que corregir el medio de pago, porque infla el efectivo de la caja.',1],
  importe:['Importe distinto','El cobro y la venta son del mismo momento, pero el importe no es igual. Se muestran primero las diferencias más grandes.',1],
  parcial:['Pagadas en parte por MercadoPago','El cobro cubre una parte y lo que falta es un importe redondo, seguramente pagado con otro medio.',1],
  anulada:['Venta anulada y cobro sin reembolso','La venta tiene nota de crédito o devolución, y MercadoPago no muestra que se haya devuelto la plata.',1],
  varias:['Un cobro por varias ventas','La suma coincide.',0],partido:['Una venta en varios cobros','La suma coincide.',0],reembolsado:['Cobros devueltos por completo','',0]};
const tP=p=>`${fd(p.f)} ${p.h.slice(0,5)} · ${p.mc} · ${p.mp}`,tV=d=>`${fd(d.f)} ${d.h||'s/h'} · ${d.cod} ${d.num} · ${d.nom} · ${d.med.map(medN).join(' + ')}`;
function filasMP(X,tipo){const g=X.G.filter(x=>x.tipo===tipo);return tipo==='importe'?g.sort((a,b)=>Math.abs(b.dif)-Math.abs(a.dif)):g.sort((a,b)=>(a.ps[0].f+a.ps[0].h).localeCompare(b.ps[0].f+b.ps[0].h))}
/* clasificación a mano de los cobros sin venta */
const TIPOS={cc:'Pago de cuenta corriente',sena:'Seña o anticipo',otro:'Otro ingreso'},marcaMP=id=>S.mp.marca?.[id]||{};
const ccDia=f=>{const X=S.mp&&cubreMP(f)?cruce():null;return X?sumP(X.soloP.filter(p=>p.f===f&&marcaMP(p.id).t==='cc')):0};
const cliCC=()=>[...new Set(Object.values(S.docs).filter(d=>d.cc&&d.ent!=='1').map(d=>d.nom))].sort();
/* facturas de cuenta corriente, de clientes con nombre, que coinciden con el cobro por el total o por lo ya pagado */
const sugCC=p=>Object.values(S.docs).filter(d=>d.cc&&d.ent!=='1'&&d.med[0]==='CTACTE'&&!RESTA(d.cod)&&d.f<=p.f&&(Math.abs(d.tot-p.q)<=1.01||(d.tot-d.saldo>.02&&Math.abs(d.tot-d.saldo-p.q)<=1.01)));
/* cada diferencia: tipo, cobro, venta, importe y cliente marcado a mano */
function difMP(X){const o=[];
  for(const t of ['efec','importe','parcial','anulada'])for(const x of filasMP(X,t))o.push([GR[t][0],x.ps[0],x.ds[0],x.dif]);
  for(const p of [...X.soloP].sort((a,b)=>b.q-a.q)){const m=marcaMP(p.id);o.push([TIPOS[m.t]||'Cobro sin venta, sin identificar',p,null,m.t?0:p.q,m.cli])}
  for(const d of [...X.soloV].sort((a,b)=>b.tot-a.tot))o.push(['Venta sin cobro',null,d,-d.tot]);
  return o}
function pMP(){const X=cruce();
  if(!X||!X.conV.size){$('main').innerHTML=`<section class="card"><h2>${X?'No hay días en común':'Todavía no hay un resumen de MercadoPago'}</h2><p>${X?'El resumen de MercadoPago y las ventas de Cuántico son de fechas distintas.':'En MercadoPago bajá el "Resumen de ventas" en PDF y cargalo con "Cargar reportes".'}</p></section>`;return}
  const ds=[...X.conV].sort(),g=t=>X.G.filter(x=>x.tipo===t),P=t=>g(t).flatMap(x=>x.ps),bien=['ok','varias','partido','reembolsado'].flatMap(P),fee=r2(X.P.reduce((a,p)=>a+p.fee,0)),fuera=Object.values(S.mp.pagos).filter(p=>!X.conV.has(p.f));
  const tabla=(ps,ds,n)=>`<div class="tw"><table class="den"><thead><tr>${ps?'<th>Cobro en MercadoPago</th><th class="r">Cobrado</th>':''}${ds?'<th>Venta en Cuántico</th><th class="r">Vendido</th>':''}${ps&&ds?'<th class="r">Diferencia</th>':''}</tr></thead><tbody>${n}</tbody></table></div>`;
  const filas=t=>tabla(1,1,filasMP(X,t).map(x=>`<tr><td>${x.ps.map(p=>esc(tP(p))).join('<br>')}</td><td class="r">${x.ps.map(p=>$$(p.q)).join('<br>')}</td><td>${x.ds.map(d=>esc(tV(d))).join('<br>')}</td><td class="r">${x.ds.map(d=>$$(d.tot)).join('<br>')}</td><td class="r ${Math.abs(x.dif)<=1.01*x.ds.length?'':x.dif<0?'neg':'pos'}">${$$(x.dif)}</td></tr>`).join(''));
  const blo=(tit,txt,cuerpo,w)=>`<details class="${w?'av':'av bien'}"><summary>${esc(tit)}</summary><p class="sm">${esc(txt)}</p>${cuerpo}</details>`;
  const todos=[...X.soloP].sort((a,b)=>b.q-a.q),sp=todos.filter(p=>!marcaMP(p.id).t),mc=t=>todos.filter(p=>marcaMP(p.id).t===t),
    filaP=p=>{const m=marcaMP(p.id),s=sugCC(p);return `<tr><td>${esc(tP(p))}<br><span class="mut sm">ID ${esc(p.id)}</span>${s.length&&!m.t?`<br><span class="pill w">Coincide con ${esc(s.slice(0,2).map(d=>d.cod+' '+d.num+' de '+d.nom).join(' o '))}</span>`:''}</td><td class="r">${$$(p.q)}</td><td><select data-mt="${esc(p.id)}" aria-label="Qué es este cobro"><option value="">Sin identificar</option>${['cc','sena','otro'].map(k=>`<option value="${k}" ${m.t===k?'selected':''}>${TIPOS[k]}</option>`).join('')}</select></td><td><input data-mc="${esc(p.id)}" list="clicc" placeholder="Cliente" aria-label="Cliente" value="${esc(m.cli)}"></td></tr>`},
    tabP=l=>`<div class="tw"><table class="den"><thead><tr><th>Cobro en MercadoPago</th><th class="r">Cobrado</th><th>Qué es</th><th>Cliente</th></tr></thead><tbody>${l.map(filaP).join('')}</tbody></table></div>`,sv=[...X.soloV].sort((a,b)=>b.tot-a.tot),dia1=(t,f)=>sumP(P(t).filter(p=>p.f===f));
  const cols=[['Cobrado en MercadoPago',f=>sumP(X.P.filter(p=>p.f===f))],['Coincide',f=>sumP(bien.filter(p=>p.f===f))],['Cargado como Efectivo',f=>dia1('efec',f)],['Importe distinto o parcial',f=>r2(dia1('importe',f)+dia1('parcial',f)+dia1('anulada',f))],['Pago de cuenta corriente',f=>ccDia(f)],['Cobro sin venta',f=>r2(sumP(X.soloP.filter(p=>p.f===f))-ccDia(f))],['Venta sin cobro',f=>sumV(X.soloV.filter(d=>d.f===f))]];
  $('main').innerHTML=`<h2 style="margin-bottom:10px">MercadoPago contra Cuántico, del ${fd(ds[0])} al ${fd(ds.at(-1))}</h2>
  <div class="kpis"><div class="kpi"><span>Cobrado en MercadoPago</span><b>${$$(sumP(X.P))}</b><span>${X.P.length} cobros, sin lo reembolsado</span></div>
  <div class="kpi"><span>Coincide con una venta</span><b>${$$(sumP(bien))}</b><span>${nf.format(sumP(bien)/sumP(X.P)*100)} % de lo cobrado</span></div>
  <div class="kpi"><span>Cobros sin venta</span><b>${$$(sumP(sp))}</b><span>${pl(sp.length,'cobro','cobros')} sin identificar</span></div>
  <div class="kpi"><span>Pagos de cuenta corriente</span><b>${$$(sumP(mc('cc')))}</b><span>${pl(mc('cc').length,'cobro identificado','cobros identificados')}</span></div>
  <div class="kpi"><span>Ventas MercadoPago sin cobro</span><b>${$$(sumV(X.soloV))}</b><span>${X.soloV.length} ventas</span></div>
  <div class="kpi"><span>Tasas que descontó MercadoPago</span><b>${$$(fee)}</b><span>${nf.format(-fee/X.P.reduce((a,p)=>a+p.g,0)*100)} % de lo cobrado</span></div></div>
  <section class="card"><h2>Diferencias para revisar</h2><p class="sm mut">El cruce es por fecha, hora e importe, porque ninguno de los dos sistemas guarda el número del otro. Se acepta hasta $ 1 de redondeo.</p>
  ${['efec','importe','parcial','anulada'].filter(t=>g(t).length).map(t=>blo(`${GR[t][0]}: ${g(t).length}, por ${$$(sumP(P(t)))}`,GR[t][1],filas(t),1)).join('')}
  ${sp.length?blo(`Cobros sin venta, sin identificar: ${sp.length}, por ${$$(sumP(sp))}`,'Entró la plata y no hay una venta de ese importe cerca de esa hora. Elegí qué es cada uno: los pagos de cuenta corriente salen de las diferencias.',tabP(sp),1).replace('<details','<details id="bsp"'):''}
  ${['cc','sena','otro'].filter(k=>mc(k).length).map(k=>blo(`${{cc:'Pagos de cuenta corriente',sena:'Señas o anticipos',otro:'Otros ingresos'}[k]}: ${mc(k).length}, por ${$$(sumP(mc(k)))}`,k==='cc'?'Identificados a mano. No son una diferencia, pero cada uno tiene que tener su recibo en Cuántico.':'Identificados a mano.',tabP(mc(k)),0).replace('<details',`<details id="b${k}"`)).join('')}
  <datalist id="clicc">${cliCC().map(n=>`<option value="${esc(n)}">`).join('')}</datalist>
  ${sv.length?blo(`Ventas marcadas MercadoPago sin cobro: ${sv.length}, por ${$$(sumV(sv))}`,'El resumen solo trae cobros con Point y código QR. Si el cliente transfirió al alias o CVU, no figura acá: hay que buscarlo en los movimientos de la cuenta.',tabla(0,1,sv.map(d=>`<tr><td>${esc(tV(d))}</td><td class="r">${$$(d.tot)}</td></tr>`).join('')),1):''}
  ${X.otros.length?blo(`Tarjetas y MODO que no pasaron por MercadoPago: ${X.otros.length}, por ${$$(sumV(X.otros))}`,'No es una diferencia de MercadoPago. Hay que controlarlas con el resumen de la otra terminal.',tabla(0,1,X.otros.map(d=>`<tr><td>${esc(tV(d))}</td><td class="r">${$$(d.tot)}</td></tr>`).join('')),0):''}
  ${['varias','partido'].filter(t=>g(t).length).map(t=>blo(`${GR[t][0]}: ${g(t).length}, por ${$$(sumP(P(t)))}`,GR[t][1],filas(t),0)).join('')}
  <div class="bar" style="margin:14px 0 0"><button id="xm">Descargar diferencias en Excel</button></div></section>
  <section class="card"><h2>Por día</h2><div class="tw"><table class="den"><thead><tr><th>Día</th>${cols.map(c=>`<th class="r">${c[0]}</th>`).join('')}</tr></thead><tbody>${ds.map(f=>`<tr class="clk" tabindex="0" data-f="${f}"><td>${fd(f)}</td>${cols.map(c=>`<td class="r">${nf.format(c[1](f))}</td>`).join('')}</tr>`).join('')}<tr class="tot"><td>Total</td>${cols.map(c=>`<td class="r">${nf.format(r2(ds.reduce((a,f)=>a+c[1](f),0)))}</td>`).join('')}</tr></tbody></table></div>
  ${fuera.length?`<p class="sm mut" style="margin-top:10px">No se compararon ${fuera.length} cobros, por ${$$(r2(fuera.reduce((a,p)=>a+p.g-p.reem,0)))}, de días con menos de 10 ventas en Cuántico.</p>`:''}</section>`;
  document.querySelectorAll('tr.clk').forEach(r=>{const go=()=>{dia=r.dataset.f;tab='dia';render();scrollTo(0,0)};r.onclick=go;r.onkeydown=e=>{if(e.key==='Enter')go()}});
  const guardaM=(id,o)=>{S.mp.marca??={};S.mp.marca[id]={...marcaMP(id),...o};save(['marca'])};
  document.querySelectorAll('[data-mt]').forEach(e=>e.onchange=()=>{const ab=[...document.querySelectorAll('main details[open]')].map(d=>d.id).filter(Boolean),y=scrollY;
    guardaM(e.dataset.mt,{t:e.value,cli:$(`[data-mc="${e.dataset.mt}"]`).value.trim()});render();ab.forEach(i=>{const x=document.getElementById(i);if(x)x.open=true});scrollTo(0,y)});
  document.querySelectorAll('[data-mc]').forEach(e=>e.onchange=()=>guardaM(e.dataset.mc,{cli:e.value.trim()}));
  $('#xm').onclick=()=>{const fv=d=>d?[fd(d.f),d.h,d.cod+' '+d.num,d.nom,d.med.map(medN).join(' + '),d.tot]:['','','','','',''],fp=p=>p?[fd(p.f),p.h,p.mc,p.mp,p.id,p.q]:['','','','','',''],R=[['Tipo de diferencia','Fecha cobro','Hora cobro','Medio de cobro','Medio de pago','ID MercadoPago','Cobrado','Fecha venta','Hora venta','Comprobante','Cliente','Medio en Cuántico','Vendido','Diferencia']];
    for(const [t,p,d,dif,cli]of difMP(X)){const v=fv(d);if(!d)v[3]=cli||'';R.push([t,...fp(p),...v,dif])}excel(R,'Diferencias','diferencias-mercadopago.xlsx')}}

/* ---- pantallas ---- */
const TABS=[['dia','Cierre del día'],['res','Resumen por día'],['mp','MercadoPago'],['reg','Registro de cierres'],['ayu','Cómo se usa']];
function render(){cacheMP=null;$('nav').innerHTML=TABS.map(t=>`<button role="tab" data-t="${t[0]}" aria-selected="${t[0]===tab}">${t[1]}</button>`).join('');
  document.querySelectorAll('nav button').forEach(b=>b.onclick=()=>{tab=b.dataset.t;render()});
  const ds=dias();if(!ds.includes(dia))dia=ds.at(-1);
  if(tab!=='reg'&&tab!=='ayu'&&!ds.length){$('main').innerHTML='<section class="card"><h2>Todavía no hay ventas cargadas</h2><p>Usá "Cargar reportes" y elegí los tres archivos de Cuántico juntos.</p></section>';return}
  ({dia:pDia,res:pRes,mp:pMP,reg:pReg,ayu:pAyu})[tab]()}
const RESP=()=>S.resp?'Último respaldo: '+new Date(S.resp).toLocaleDateString('es-AR'):'Todavía no se bajó ningún respaldo';
function pAyu(){const P=[['Exportá los reportes','Al terminar el día, bajá de Cuántico los tres reportes de ventas con las mismas fechas y, de MercadoPago, el "Resumen de ventas" en PDF.'],
  ['Cargalos juntos','Tocá "Cargar reportes" y seleccioná todos los archivos a la vez. No cambies el orden de las filas.'],
  ['Elegí el día','En "Cierre del día" buscá la fecha que vas a cerrar.'],
  ['Cargá el fondo y los gastos','El efectivo con el que abrió la caja y lo que salió durante el día.'],
  ['Completá lo contado','En efectivo, lo que contaste. En los demás medios, el total de cada resumen. Si no hubo nada, poné 0.'],
  ['Revisá el resultado','La página te dice si coincide, falta o sobra. Mirá "Para revisar" y escribí el motivo en Observaciones.'],
  ['Cerrá la caja','Completá quién entrega y quién recibe, y tocá "Cerrar la caja del día". Después podés imprimirla.'],
  ['Esperá el "Guardado" y salí','Cuando arriba a la derecha dice "Guardado", el cierre ya se ve en cualquier computadora. Si la computadora es compartida, tocá "Salir".']];
  $('main').innerHTML=`<section class="card"><h2>Cómo se usa</h2><p class="mut">Ocho pasos para cerrar la caja de cada día.</p><ol class="ayu">${P.map((p,i)=>`<li><i>${i+1}</i><span><b>${p[0]}</b>${p[1]}</span></li>`).join('')}</ol></section>`}
function pDia(){const c=calc(dia),ce=S.cierres[dia],b=ce||S.borr[dia]||{},ds=dias(),dis=ce?'disabled':'',av=avisos(dia),i=ds.indexOf(dia);
  const X=S.mp&&cubreMP(dia)?cruce():null,ef=X?X.G.filter(x=>x.tipo==='efec'&&x.ds[0].f===dia):[],tag={},ccD=ccDia(dia),mpD=X?sumP(X.P.filter(p=>p.f===dia)):0;if(X){for(const g of X.G)for(const d of g.ds)tag[d.id]=g.tipo;for(const d of X.soloV)tag[d.id]='sin'}
  const ult=c.v.map(d=>d.h).filter(Boolean).sort().at(-1);
  $('main').innerHTML=`<div class="bar nop"><button id="ant" ${i?'':'disabled'}>Día anterior</button><select id="sel" aria-label="Día">${ds.map(f=>`<option value="${f}" ${f===dia?'selected':''}>${fd(f)}${S.cierres[f]?' · cerrado':''}</option>`).join('')}</select><button id="sig" ${i<ds.length-1?'':'disabled'}>Día siguiente</button><span class="mut sm">Último comprobante con hora: ${ult||'sin hora'}</span></div>
  <h2 style="margin-bottom:10px">${fd(dia)} ${ce?'<span class="pill">Caja cerrada</span>':'<span class="pill w">Sin cerrar</span>'}</h2>
  <div class="kpis"><div class="kpi"><span>Venta neta del día</span><b>${$$(c.neto)}</b><span>Ventas ${$$(r2(c.bruto))}, devoluciones ${$$(r2(c.resta))}</span></div>
  <div class="kpi"><span>Cobrado en el momento</span><b>${$$(c.contado)}</b><span>Efectivo, tarjetas, MercadoPago y MODO</span></div>
  <div class="kpi"><span>A cuenta corriente</span><b>${$$(c.cta)}</b><span>No entra en la caja del día</span></div>
  <div class="kpi"><span>Comprobantes</span><b>${c.v.length}</b><span>${c.no.length} presupuestos y remitos no suman</span></div></div>
  <section class="card"><h2>Control de la caja</h2><div class="paso"><i>1</i>Fondo y gastos</div><p class="mut sm nop">El efectivo con el que abrió la caja y lo que salió durante el día.</p>
  <div class="f" style="max-width:520px"><label>Fondo inicial en efectivo<input class="n" data-k="fondo" inputmode="decimal" value="${esc(b.fondo)}" ${dis}></label><label>Gastos y retiros en efectivo<input class="n" data-k="salidas" inputmode="decimal" value="${esc(b.salidas)}" ${dis}></label></div>
  <div class="paso"><i>2</i>Lo contado en cada medio</div><p class="mut sm nop">En Contado, poné el efectivo que contaste y el total del resumen de cada medio. Si no hubo nada, poné 0. En Cobranzas, lo que pagaron los clientes de cuenta corriente.</p>
  <div class="tw"><table><thead><tr><th>Medio de pago</th><th class="r">Ventas</th><th class="r">Devoluciones</th><th class="r">Cobranzas cta. cte.</th><th class="r">Tiene que haber</th><th class="r">Contado</th><th class="r">Diferencia</th></tr></thead><tbody>
  ${mediosDe(c).map(m=>{const x=c.M[m]||{n:0,ent:0,sal:0},p=m==='EFEC'&&(c.pendN||ef.length);return `<tr class="${p||(m==='MP'&&(ccD||(mpD&&!ce)))?'nb':''}"><td>${esc(medN(m))} <span class="mut sm">(${x.n})</span></td><td class="r">${$$(x.ent)}</td><td class="r">${$$(-x.sal)}</td><td class="r"><input class="n" data-g="cob" data-k="${esc(m)}" aria-label="Cobranzas ${esc(medN(m))}" inputmode="decimal" value="${esc(b.cob?.[m])}" ${dis}></td><td class="r" data-e="${esc(m)}"></td><td class="r"><input class="n" data-g="cont" data-k="${esc(m)}" aria-label="Contado ${esc(medN(m))}" inputmode="decimal" value="${esc(b.cont?.[m])}" ${dis}></td><td class="r" data-d="${esc(m)}"></td></tr>${p&&c.pendN?`<tr class="sub ${ef.length?'nb':''}"><td colspan="7">De este efectivo, ${$$(r2(c.pend))} (${pl(c.pendN,'venta','ventas')}) también figura impago en cuenta corriente. A confirmar.</td></tr>`:''}${p&&ef.length?`<tr class="sub"><td colspan="7">De este efectivo, ${$$(sumV(ef.flatMap(x=>x.ds)))} (${pl(ef.length,'venta','ventas')}) se cobró por MercadoPago según su resumen. Va a faltar en efectivo.</td></tr>`:''}${m==='MP'&&mpD&&!ce?`<tr class="sub nop ${ccD?'nb':''}"><td colspan="7">El resumen de MercadoPago de este día suma ${$$(mpD)}. <button id="ump" class="lnk">Usar ese total en Contado</button></td></tr>`:''}${m==='MP'&&ccD?`<tr class="sub"><td colspan="7">Hay ${$$(ccD)} de pagos de cuenta corriente identificados en MercadoPago. ${ce?'':'<button id="ucc" class="sm">Cargar en cobranzas</button>'}</td></tr>`:''}`}).join('')}
  ${c.comb?`<tr><td>Pago combinado sin repartir <span class="mut sm">(${c.combD.length})</span></td><td class="r">${$$(c.comb)}</td><td></td><td></td><td class="r">${$$(c.comb)}</td><td colspan="2" class="sm mut">Va a aparecer como sobrante en los medios con que se pagó. El total lo compensa.</td></tr>`:''}
  <tr class="tot"><td>Total</td><td class="r">${$$(r2(mediosDe(c).reduce((a,m)=>a+(c.M[m]?.ent||0),0)+c.comb))}</td><td class="r">${$$(-r2(mediosDe(c).reduce((a,m)=>a+(c.M[m]?.sal||0),0)))}</td><td></td><td class="r" id="te"></td><td class="r" id="tc"></td><td class="r" id="td"></td></tr></tbody></table></div>
  <div class="paso"><i>3</i>Resultado</div><div id="res" role="status"></div>${av.length?`<p class="sm nop">Hay ${pl(av.length,'aviso','avisos')} de este día en <button class="lnk" id="irav">Para revisar</button></p>`:''}
  <div class="paso"><i>4</i>Quién entrega y quién recibe</div>
  <div class="f"><label>Entrega la caja<input data-k="entrega" value="${esc(b.entrega)}" ${dis}></label><label>Recibe<input data-k="recibe" value="${esc(b.recibe??'Fátima')}" ${dis}></label></div>
  <label class="sm mut">Observaciones<textarea data-k="obs" ${dis}>${esc(b.obs)}</textarea></label>
  <div class="bar nop" style="margin:12px 0 0">${ce?'<button id="reabrir">Reabrir la caja</button>':'<button class="pri" id="cerrar">Cerrar la caja del día</button>'}<button id="imp">Imprimir</button><span class="mut sm">${ce?'Cerrada el '+fh(ce.cuando):''}</span></div>
  ${ce&&cambio(dia)?'<div class="av">Las ventas de este día cambiaron en Cuántico después del cierre. Reabrila para volver a controlar.</div>':''}
  <div class="firma"><div>Entrega</div><div>Recibe</div></div></section>
  ${av.length?`<section class="card nop" id="avs"><h2>Para revisar</h2>${av.map(a=>`<details class="av"><summary>${esc(a[0])}</summary><p class="sm">${esc(a[1])}</p><ul class="sm">${a[2].map(x=>`<li>${esc(x)}</li>`).join('')}</ul></details>`).join('')}</section>`:''}
  <section class="card nop"><h2>Detalle de lo vendido</h2><div class="bar" style="margin-top:10px"><select id="vista" aria-label="Agrupar"><option value="comp">Por comprobante</option><option value="prod" ${vista==='prod'?'selected':''}>Por producto</option></select>
  <select id="fil" aria-label="Medio de pago"><option value="">Todos los medios</option>${[...new Set(c.v.flatMap(d=>d.med))].map(m=>`<option value="${esc(m)}" ${m===filtro?'selected':''}>${esc(medN(m))}</option>`).join('')}</select></div><div class="tw" id="det"></div></section>`;
  const cur=()=>{const o={cob:{},cont:{}};document.querySelectorAll('main [data-k]').forEach(e=>{if(e.dataset.g)o[e.dataset.g][e.dataset.k]=e.value.trim();else o[e.dataset.k]=e.value.trim()});return o};
  const dif=n=>n===null?'':`<span class="${n<0?'neg':n>0?'pos':'ok'}">${n===0?'Coincide':(n<0?'Falta ':'Sobra ')+$$(Math.abs(n))}</span>`;
  const upd=()=>{const a=arqueo(c,cur());a.rows.forEach(r=>{$(`[data-e="${CSS.escape(r.m)}"]`).textContent=$$(r.esp);$(`[data-d="${CSS.escape(r.m)}"]`).innerHTML=dif(r.dif)});$('#te').textContent=$$(a.esp);$('#tc').textContent=a.alg?$$(a.cont):'';$('#td').innerHTML=a.todo?dif(a.dif):'';
    const f=a.rows.filter(r=>r.cont===null&&(r.esp||!a.alg)).map(r=>medN(r.m)),R=$('#res'),pd=a.rows.filter(r=>r.dif).map(r=>`${medN(r.m)}: ${r.dif<0?'falta':'sobra'} ${$$(Math.abs(r.dif))}`).join('. ');
    if(!a.todo){R.className='';R.innerHTML=`<b>Falta completar</b>${esc(f.join(', '))}`}
    else if(a.dif===0){R.className='ok';R.innerHTML='<b>La caja coincide</b>'+(pd?`Hay diferencias entre medios que se compensan. ${esc(pd)}`:`Total contado: ${$$(a.cont)}`)}
    else{R.className=a.dif<0?'mal':'';R.innerHTML=`<b>${a.dif<0?'Faltan':'Sobran'} ${$$(Math.abs(a.dif))}</b>${esc(pd)}`}};
  if($('#irav'))$('#irav').onclick=()=>$('#avs').scrollIntoView({behavior:'smooth'});
  if($('#ump'))$('#ump').onclick=()=>{const e=$('[data-g=cont][data-k=MP]');e.value=nf.format(mpD);e.oninput()};
  upd();if($('#ucc'))$('#ucc').onclick=()=>{const e=$('[data-g=cob][data-k=MP]');e.value=nf.format(ccD);e.oninput()};let t;document.querySelectorAll('main [data-k]').forEach(e=>e.oninput=()=>{upd();const d=dia,hist=S.borr[d]?.hist;S.borr[d]=hist?{...cur(),hist}:cur();clearTimeout(t);t=setTimeout(()=>save(['borr:'+d]),700)});
  const ir=f=>{dia=f;filtro='';render()};$('#sel').onchange=e=>ir(e.target.value);$('#ant').onclick=()=>ir(ds[i-1]);$('#sig').onclick=()=>ir(ds[i+1]);$('#imp').onclick=()=>print();
  if(ce)$('#reabrir').onclick=async()=>{const {hist=[],...v}=ce;S.borr[dia]={...v,hist:[...hist,v]};delete S.cierres[dia];render();save()};
  else $('#cerrar').onclick=async()=>{const o=cur(),a=arqueo(c,o);if(!a.todo){msg('Falta completar lo contado en: '+a.rows.filter(r=>r.cont===null&&(r.esp||!a.alg)).map(r=>medN(r.m)).join(', ')+'. Si no hubo nada, poné 0.',1);return}
    const cu=new Date().toISOString();S.cierres[dia]={...o,cuando:cu,foto:foto(c),esp:a.esp,total:a.cont,dif:a.dif,difs:Object.fromEntries(a.rows.map(r=>[r.m,r.dif])),hist:S.borr[dia]?.hist||[]};delete S.borr[dia];const d=dia;render();msg('Guardando el cierre…');const ok=await save();if(ok&&S.cierres[d]?.cuando===cu)msg('Caja del '+fd(d)+' cerrada y guardada en el registro.')};
  const det=()=>{const v=c.v.filter(d=>!filtro||d.med.includes(filtro));let h;
    if(vista==='prod'){const P={};for(const d of v)for(const x of d.it){const q=P[x[0]+x[1]]??={c:x[0],d:x[1],n:0,t:0},s=RESTA(d.cod)?-1:1;q.n+=s*x[2];q.t+=s*x[4]}
      const l=Object.values(P).sort((a,b)=>b.t-a.t);h=`<table><thead><tr><th>Código</th><th>Producto</th><th class="r">Cantidad</th><th class="r">Importe</th></tr></thead><tbody>${l.map(q=>`<tr><td>${esc(q.c)}</td><td>${esc(q.d)}</td><td class="r">${nf.format(q.n)}</td><td class="r">${$$(r2(q.t))}</td></tr>`).join('')}<tr class="tot"><td colspan="3">Total de ${l.length} productos</td><td class="r">${$$(r2(l.reduce((a,q)=>a+q.t,0)))}</td></tr></tbody></table>`}
    else h=`<p class="sm mut">Tocá un comprobante para ver sus productos.</p><table><thead><tr><th>Hora</th><th>Comprobante</th><th>Cliente</th><th>Medio de pago</th><th class="r">Importe</th></tr></thead><tbody>${v.map(d=>`<tr class="clk" tabindex="0" data-id="${d.id}"><td>${d.h}</td><td>${esc(COD[d.cod]||d.cod)} ${d.num}</td><td>${esc(d.nom)}</td><td>${esc(d.med.map(medN).join(' + ')||'Sin medio')}${d.med[0]==='EFEC'&&d.cc&&d.saldo>.01?' <span class="pill w">figura impago</span>':''}${{efec:' <span class="pill w">se cobró por MercadoPago</span>',importe:' <span class="pill w">importe distinto en MercadoPago</span>',parcial:' <span class="pill w">parte por MercadoPago</span>',anulada:' <span class="pill w">anulada sin reembolso</span>',sin:' <span class="pill w">sin cobro en MercadoPago</span>'}[tag[d.id]]||''}</td><td class="r ${sg(d)<0?'neg':''}">${$$(sg(d))}</td></tr>`).join('')}<tr class="tot"><td colspan="4">Total de ${v.length} comprobantes</td><td class="r">${$$(r2(v.reduce((a,d)=>a+sg(d),0)))}</td></tr></tbody></table>`;
    $('#det').innerHTML=h;document.querySelectorAll('tr.clk').forEach(r=>{const tg=()=>{let n=r.nextElementSibling,ab=false;while(n&&n.classList.contains('it')){ab=true;const q=n.nextElementSibling;n.remove();n=q}
      if(!ab)r.insertAdjacentHTML('afterend',S.docs[r.dataset.id].it.map(x=>`<tr class="it"><td></td><td>${esc(x[0])}</td><td>${esc(x[1])}</td><td>${nf.format(x[2])} × ${$$(x[3])}</td><td class="r">${$$(x[4])}</td></tr>`).join(''))};r.onclick=tg;r.onkeydown=e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();tg()}}})};
  det();$('#vista').onchange=e=>{vista=e.target.value;det()};$('#fil').onchange=e=>{filtro=e.target.value;det()}}
function resumen(){const ds=dias(),C=ds.map(f=>[f,calc(f)]),ms=[...new Set(['EFEC','MP','QR MODO','TDEB','TCRE',...C.flatMap(x=>Object.keys(x[1].M))])].filter(m=>m!=='CTACTE');
  const cols=[...ms.map(m=>[medN(m),c=>c.M[m]?.neto||0]),['Combinado',c=>c.comb],['Cobrado en el momento',c=>c.contado],['Cuenta corriente',c=>c.cta],['Sin medio',c=>c.sin],['Venta neta',c=>c.neto]].filter(k=>['Cobrado en el momento','Venta neta'].includes(k[0])||C.some(x=>k[1](x[1])));
  return{C,cols}}
function pRes(){const {C,cols}=resumen();$('main').innerHTML=`<section class="card"><h2>Resumen por día</h2><p class="mut sm">Importes netos de notas de crédito y devoluciones. Tocá un día para abrirlo.</p><div class="tw"><table class="den"><thead><tr><th>Día</th>${cols.map(k=>`<th class="r">${esc(k[0])}</th>`).join('')}<th>Caja</th></tr></thead><tbody>${C.map(([f,c])=>`<tr class="clk" tabindex="0" data-f="${f}"><td>${fd(f)}</td>${cols.map(k=>`<td class="r">${nf.format(k[1](c))}</td>`).join('')}<td>${S.cierres[f]?'<span class="pill">Cerrada</span>':'<span class="pill w">Sin cerrar</span>'}</td></tr>`).join('')}<tr class="tot"><td>Total</td>${cols.map(k=>`<td class="r">${nf.format(r2(C.reduce((a,x)=>a+k[1](x[1]),0)))}</td>`).join('')}<td></td></tr></tbody></table></div><div class="bar nop" style="margin:14px 0 0"><button id="xr">Descargar en Excel</button></div></section>`;
  document.querySelectorAll('tr.clk').forEach(r=>{const go=()=>{dia=r.dataset.f;tab='dia';render();scrollTo(0,0)};r.onclick=go;r.onkeydown=e=>{if(e.key==='Enter')go()}});
  $('#xr').onclick=()=>excel([['Día',...cols.map(k=>k[0])],...C.map(([f,c])=>[fd(f),...cols.map(k=>k[1](c))])],'Resumen','resumen-por-dia.xlsx')}
function excel(aoa,h,n){const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(aoa),h);XLSX.writeFile(wb,n)}
function pReg(){const fs=Object.keys(S.cierres).sort().reverse(),falt=dias().filter(f=>!S.cierres[f]);
  $('main').innerHTML=`<section class="card"><h2>Registro de cierres</h2><p class="mut sm">Los cierres se guardan en línea y se ven desde cualquier computadora. Una vez por mes, bajá un respaldo como copia extra. <b>${RESP()}.</b></p>
  <div class="bar"><button id="xe" ${fs.length?'':'disabled'}>Descargar en Excel</button><button id="bk">Bajar respaldo</button><button id="rs">Restaurar respaldo</button><input type="file" id="rf" accept=".json" hidden></div>
  ${fs.length?`<div class="tw"><table><thead><tr><th>Día</th><th class="r">Tenía que haber</th><th class="r">Contado</th><th class="r">Diferencia</th><th>Entregó</th><th>Recibió</th><th>Observaciones</th><th>Cerrada el</th></tr></thead><tbody>${fs.map(f=>{const c=S.cierres[f];return `<tr class="clk" tabindex="0" data-f="${f}"><td>${fd(f)}${S.docs&&dias().includes(f)&&cambio(f)?'<br><span class="pill w">Cambió después del cierre</span>':''}${c.hist?.length?`<br><span class="sm mut">Reabierta ${c.hist.length} ${c.hist.length>1?'veces':'vez'}</span>`:''}</td><td class="r">${$$(c.esp)}</td><td class="r">${$$(c.total)}</td><td class="r ${c.dif<0?'neg':c.dif>0?'pos':'ok'}">${c.dif?$$(c.dif):'Coincide'}</td><td>${esc(c.entrega)}</td><td>${esc(c.recibe)}</td><td>${esc(c.obs)}</td><td class="sm">${fh(c.cuando)}</td></tr>`}).join('')}</tbody></table></div>`:'<p>Todavía no hay cajas cerradas.</p>'}
  ${falt.length?`<p class="sm mut" style="margin-top:12px">Días con ventas y sin cerrar: ${falt.map(fd).join(', ')}</p>`:''}</section>`;
  document.querySelectorAll('tr.clk').forEach(r=>{const go=()=>{if(dias().includes(r.dataset.f)){dia=r.dataset.f;tab='dia';render()}};r.onclick=go;r.onkeydown=e=>{if(e.key==='Enter')go()}});
  $('#xe').onclick=()=>{const ms=[...new Set(fs.flatMap(f=>Object.keys(S.cierres[f].difs)))];excel([['Día','Tenía que haber','Contado','Diferencia',...ms.map(m=>'Contado '+medN(m)),...ms.map(m=>'Diferencia '+medN(m)),'Fondo inicial','Gastos y retiros','Entregó','Recibió','Observaciones','Cerrada el'],...fs.map(f=>{const c=S.cierres[f];return[fd(f),c.esp,c.total,c.dif,...ms.map(m=>man(c.cont[m])),...ms.map(m=>c.difs[m]??''),man(c.fondo),man(c.salidas),c.entrega,c.recibe,c.obs,fh(c.cuando)]})],'Cierres','registro-de-cierres.xlsx')};
  $('#bk').onclick=async()=>{S.resp=new Date().toISOString();save(['resp']);setTimeout(render,300);const a=document.createElement('a');a.href=URL.createObjectURL(new Blob([JSON.stringify(S)],{type:'application/json'}));a.download='respaldo-cierres.json';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),5e3)};
  $('#rs').onclick=()=>$('#rf').click();$('#rf').onchange=async e=>{try{const x=JSON.parse(await e.target.files[0].text());if(!x.docs||!x.cierres)throw 0;
      /* suma el respaldo a lo que ya hay: no pisa cierres existentes */
      S.docs={...x.docs,...S.docs};S.cierres={...x.cierres,...S.cierres};S.borr={...x.borr,...S.borr};if(x.mp){S.mp??={pagos:{},per:[]};S.mp.pagos={...x.mp.pagos,...S.mp.pagos};S.mp.marca={...x.mp.marca,...S.mp.marca};for(const p of x.mp.per)if(!S.mp.per.some(q=>q+''===p+''))S.mp.per.push(p)}if(x.resp>(S.resp||''))S.resp=x.resp;render();msg('Guardando…');const ok=await save();if(ok)msg('Respaldo restaurado. Los cierres que ya estaban guardados se mantuvieron.')}catch{msg('Ese archivo no es un respaldo de cierres.',1)}}}
/* ---- ingreso y arranque ---- */
$('#load').onclick=()=>$('#files').click();$('#files').onchange=async e=>{await cargar(e.target.files);e.target.value=''};
document.addEventListener('dragover',e=>e.preventDefault());document.addEventListener('drop',e=>{e.preventDefault();if(!document.body.classList.contains('fuera'))cargar(e.dataTransfer.files)});
$('#ver').onclick=()=>{const v=$('#clave').type==='password';$('#clave').type=v?'text':'password';$('#ver').textContent=v?'Ocultar':'Mostrar';$('#ver').setAttribute('aria-pressed',v)};
$('#login form').onsubmit=e=>{e.preventDefault();ingresar($('#clave').value.trim())};
$('#salir').onclick=salir;
arrancar();
