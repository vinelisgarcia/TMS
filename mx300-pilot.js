(function(root){
 'use strict';
 const WH='MX300', MK='MX', dayMs=86400000;
 const ctx={rows:[],exportDate:'',focus:'',queueLimit:18,queueSearch:'',imports:[],transit:[],transitStatus:null,importStatus:null,status:null};
 const revisions={routes:null,imports:null,transit:null};
 const states={routes:'idle',imports:'idle',transit:'idle'};
 const resources={routes:['rows','status'],imports:['imports','importStatus'],transit:['transit','transitStatus']};
 let granted=false, identity='', gateSeq=0, accessEpoch=0, gateBusy=false, subscribed=false;
 const profile=()=>typeof APP==='object'?APP.currentUserProfile:null;
 const profileKey=()=>{const p=profile();return p?.activo===true&&p?.rol==='Admin'&&String(p.email||'').trim().toLowerCase()==='vinelis.garcia@hbyalvarez.com'?String(p.authUserId||p.auth_user_id||''):'';};
 const client=()=>typeof SB!=='undefined'?SB:null;
 const endpoint=()=>client()?.rpc;
 const params=(dataset)=>({p_country:MK,p_dataset:dataset,p_warehouse:WH});
 function publicError(error,fallback){
   const msg=String(error?.message||'').toLowerCase(), code=error?.code;
   if(code==='42501')return 'Tu sesión no tiene acceso a MX300.';
   if(code==='40001'||msg.includes('revision')||msg.includes('revisión'))return 'Otro cambio actualizó MX300. Recarga la vista y vuelve a intentarlo.';
   if(code==='23505'||msg.includes('duplic'))return 'Este documento o línea ya existe. No se guardó una copia.';
   return fallback;
 }
 async function rpc(name,args){
   if(!endpoint())throw Error('No se pudo conectar con el TMS.');
   const x=await client().rpc(name,args);if(x.error)throw x.error;return x.data;
 }
 function revoke(){
  gateSeq++;accessEpoch++;gateBusy=false;
  const had=granted;granted=false;identity='';loading=false;drag=null;
  for(const [k,[field,s]] of Object.entries(resources)){ctx[field]=[];ctx[s]=null;states[k]='idle';revisions[k]=null;}
  ctx.exportDate='';ctx.focus='';ctx.queueLimit=18;ctx.queueSearch='';
  if(had)root.dispatchEvent(new Event('tms-mx-access-changed'));
 }
 async function checkAccess(){
  if(!subscribed&&client()?.auth?.onAuthStateChange){
   subscribed=true;
   client().auth.onAuthStateChange((event)=>{if(event==='SIGNED_OUT')revoke();else if(event==='SIGNED_IN'||event==='TOKEN_REFRESHED')setTimeout(checkAccess,0);});
  }
  const id=profileKey();
  if(!id){if(identity||granted)revoke();return;}
  if(identity!==id){revoke();identity=id;}
  if(gateBusy||!endpoint())return;
  gateBusy=true;const seq=++gateSeq;
  try{
   const grant=await rpc('tms_mx_warehouses');
   if(seq!==gateSeq||profileKey()!==id)return;
   const ok=Array.isArray(grant)&&grant.some(r=>(typeof r==='string'?r:r?.warehouse||r?.code)===WH);
   if(ok!==granted){if(!ok){revoke();return;}granted=ok;root.dispatchEvent(new Event('tms-mx-access-changed'));}
  }catch(error){if(seq===gateSeq&&granted)revoke();}
  finally{if(seq===gateSeq)gateBusy=false;}
 }
 async function read(dataset,{quiet=false}={}){
  if(!canAccess())return false;
  const id=identity, epoch=accessEpoch, [field,statusKey]=resources[dataset];
  states[dataset]='loading';if(!quiet)refresh();
  try{
   const r=await rpc('tms_mx_read',params(dataset));
   if(!same(id,epoch))return false;
   if(r?.country!==MK||r.warehouse!==WH||!Number.isSafeInteger(r.revision)||!Array.isArray(r.rows)||!r.rows.every(known))throw Error('Respuesta fuera de MX300');
   ctx[field]=r.rows;revisions[dataset]=r.revision;states[dataset]='ready';
   if(dataset==='routes'){
    const dates=[...new Set(r.rows.map(x=>x.sourceExportDate).filter(dateOK))];
    ctx.exportDate=dates.length===1?dates[0]:'';if(!ctx.focus){const earliest=r.rows.map(x=>x.date).filter(dateOK).sort()[0];if(earliest)ctx.focus=earliest;}
   }
   return true;
  }catch(error){
   if(!same(id,epoch))return false;
   if(error?.code==='42501'){revoke();return false;}
   if(same(id,epoch)){states[dataset]='error';revisions[dataset]=null;ctx[field]=[];ctx[statusKey]=publicError(error,'No se pudo consultar MX300. Usa «Actualizar vista» para reintentar.');}
   return false;
  }finally{refresh();}
 }
 async function append(dataset,rows){
  if(!canAccess()||states[dataset]!=='ready'||!Number.isSafeInteger(revisions[dataset])||!rows?.length||!rows.every(known))throw Error('No se verificó el alcance de MX300.');
  const id=identity, epoch=accessEpoch;
  const r=await rpc('tms_mx_append',{...params(dataset),p_expected_revision:revisions[dataset],p_rows:rows});
  if(!same(id,epoch))throw Error('La sesión de MX300 cambió.');
  return r;
 }
 const refreshButton=(...datasets)=>btn('Actualizar vista',()=>{if(!loading)for(const k of datasets)void read(k);});
 const mounted=new Map();
 let loading=false, drag=null;
 const canAccess=()=>granted&&!!identity&&profileKey()===identity;
 const same=(id,epoch)=>canAccess()&&identity===id&&accessEpoch===epoch;
 const n=(tag,txt,cn)=>{const i=document.createElement(tag);if(txt!=null)i.textContent=txt;if(cn)i.className=cn;return i;};
 const btn=(txt,action,cn)=>{const b=n('button',txt,cn);b.type='button';b.addEventListener('click',action);return b;};
 const status=(p)=>{const e=n('p',p||'', 'mx-note');e.setAttribute('role','status');return e;};
 const getData=()=>root.TMSMX300Data;
 const dateOK=s=>/^\d{4}-\d{2}-\d{2}$/.test(s||'')&&!Number.isNaN(Date.parse(s+'T12:00Z'))&&new Date(s+'T12:00Z').toISOString().slice(0,10)===s;
 const iso=d=>d.toISOString().slice(0,10);
 const shift=(s,d)=>iso(new Date(Date.parse(s+'T12:00Z')+d*dayMs));
 const monday=s=>shift(s,-((new Date(s+'T12:00Z').getUTCDay()+6)%7));
 const known=r=>r?.country===MK&&r.warehouse===WH;
 const notScheduled=r=>!r.date;
 const dateFormat=d=>d?d.split('-').reverse().join('/'):'Sin fecha';
 const dateField=(label,value,callback)=>{const l=n('label',label),p=n('input');p.type='date';p.value=value||'';if(callback)p.addEventListener('change',()=>callback(p.value));l.append(p);return [l,p];};
 const inputFile=(label,accept,callback)=>{const l=n('label',label),f=n('input');f.type='file';f.accept=accept;f.disabled=loading;f.addEventListener('change',()=>{const file=f.files?.[0];if(file)callback(file);});l.append(f);return l;};
 function table(headers,rows) {
   const wrap=n('div',null,'mx-table'),t=n('table'),h=n('thead'),top=n('tr'),b=n('tbody');
   for(const v of headers){const th=n('th',v);th.scope='col';top.append(th);}
   h.append(top);for(const record of rows){const tr=n('tr');for(const v of record)tr.append(n('td',v??'Sin confirmar'));b.append(tr);}
   t.append(h,b);wrap.append(t);return wrap;
 }
 const cards=(rows=ctx.rows)=>getData()?.cards(rows.filter(known))||[];
 const hasDraft=()=>loading;
 function refresh(){for(const [host,view] of [...mounted]) if(host.isConnected)render(host,view);else mounted.delete(host);}
 function makePanel(title,value,note){
   const pan=n('section',null,'mx-panel');pan.append(n('h3',title));
   if(value!=null)pan.append(n('strong',value));
   if(note)pan.append(n('p',note,'mx-note'));return pan;
 }
 function heading(title){
  const bar=n('header',null,'mx-bar');bar.append(n('h2',title),n('span','México · MX300','mx-badge'));return bar;
 }
 function renderHoy(panel){
   panel.append(heading('Resumen operativo'));
   panel.append(n('p','La hora local de MX300 aún no está configurada.', 'mx-note'));
   const roll=n('div',null,'mx-panels'), q=cards(ctx.rows.filter(notScheduled));
   const pendingOrders=new Set(q.flatMap(x=>x.orders));
   roll.append(makePanel('Por programar',ctx.rows.length?pendingOrders.size+' pedidos':null,ctx.rows.length?q.length+' fichas por cliente de MX300.':'Aún no se ha cargado un reporte de México.'),
      makePanel('Despachos del día',null,'Pendiente de zona horaria. Consulta fechas concretas en Calendario.'),
      makePanel('Importaciones',ctx.imports.length?ctx.imports.length+' embarques revisados':null,ctx.imports.length?'Embarques registrados para México.':'Sin listado documentado de México.'));
   panel.append(roll,refreshButton('routes','imports'));
   const p=makePanel('Pendientes de despacho',null,ctx.rows.length?'Fuente: reporte SAP '+dateFormat(ctx.exportDate)+'. Sin fechas de salida en el archivo.':'Carga un reporte para ver sus pendientes por cliente.');
   if(q.length){
    const clients=new Map();
    for(const c of q){
     const key=c.customerId.toUpperCase(), row=clients.get(key)||{name:c.customer,cents:0};
     if(Number.isSafeInteger(c.confirmedPendingMxnCents)&&c.confirmedPendingMxnCents>0)row.cents+=c.confirmedPendingMxnCents;
     clients.set(key,row);
    }
    const rank=[...clients.values()].filter(x=>Number.isSafeInteger(x.cents)&&x.cents>0).sort((a,b)=>b.cents-a.cents).slice(0,10);
    if(rank.length){
     p.append(n('p','Top 10 por importe SAP confirmado no entregado, solo MXN explícito.', 'mx-note'));
     const peso=new Intl.NumberFormat('es-MX',{style:'currency',currency:'MXN',currencyDisplay:'code'});
     p.append(table(['Cliente','Importe confirmado no entregado'],rank.map(r=>[r.name,peso.format(r.cents/100)])));
    }else p.append(table(['Cliente','Pedidos','Líneas pendientes'],q.slice(0,10).map(c=>[c.customer,c.orders.length,c.pendingLines])));
   }
   panel.append(p);
 }
 async function updateSchedule(k,d){
   if(!canAccess()||loading||states.routes!=='ready'||!dateOK(d))return;
   const card=cards().find(g=>g.key===k);
   if(!card?.rows.length||card.rows.some(r=>!known(r))||card.date===d)return;
   const id=identity, epoch=accessEpoch, first=card.rows[0];
   if(!root.confirm('¿Programar '+card.rows.length+' línea(s) de '+card.customer+' para '+dateFormat(d)+' en MX300?'))return;
   loading=true;ctx.status='Guardando fecha de MX300…';refresh();
   try{
    const r=await rpc('tms_mx_schedule_stop',{p_country:MK,p_warehouse:WH,p_expected_revision:revisions.routes,
     p_customer_id:first.customerId,p_address:first.address||'',p_current_date:first.date||null,
     p_current_route:first.route||'',p_current_truck:first.truck||'',p_current_trip:first.trip||'',
     p_destination_date:d,p_keys:card.rows.map(x=>[x.customerId,x.order,x.line,x.material])});
    if(!same(id,epoch))return;
    if(r?.changed!==card.rows.length)throw Error('Respuesta incompleta del calendario');
    ctx.focus=d;
    if(await read('routes',{quiet:true}))ctx.status='Fecha guardada en MX300: '+dateFormat(d)+'.';
    else ctx.status='Fecha enviada, pero no pude verificar el calendario. Actualiza antes de reintentar.';
   }catch(error){
    if(!same(id,epoch))return;
    if(error?.code==='42501'){revoke();return;}
    if(same(id,epoch)){ctx.status=publicError(error,'No se pudo confirmar la programación. Actualiza la vista antes de reintentar.');if(error?.code==='40001')void read('routes');}
   }finally{if(same(id,epoch)){loading=false;refresh();}}
 }
 function cardElement(c,queue){
  const e=n('article',null,'mx-card');e.append(n('strong',c.customer),n('small',c.orders.length+' pedido(s) · '+c.pendingLines+' líneas pendientes'));
  if(ctx.transit.length&&root.TMSMexicoTransit?.findEvidence){
   const detail=n('details'), label=n('summary','Consultar materiales en tránsito'), result=n('p',null,'mx-note');
   detail.addEventListener('toggle',()=>{
    if(!detail.open)return;
    const docs=new Set();
    for(const line of c.rows)for(const found of root.TMSMexicoTransit.findEvidence(line,ctx.transit))docs.add(found.document);
    result.textContent=docs.size?'Coincidencia documental en '+[...docs].slice(0,8).join(', ')+(docs.size>8?' y otros.':'.')+' No confirma saldo disponible ni reserva.':'No hay coincidencias verificadas por cliente, material y unidad.';
   });
   detail.append(label,result);e.append(detail);
  }
  if(c.pendingLines>0){
   e.draggable=true;e.ondragstart=ev=>{drag=c.key;ev.dataTransfer.setData('text/plain',c.key);};
   e.ondragend=()=>{drag=null;};
   const detail=n('details'), s=n('summary',queue?'Programar ficha':'Cambiar fecha'), [l,p]=dateField('Fecha de despacho',c.date||ctx.focus);
   detail.append(s,l,btn('Programar',()=>updateSchedule(c.key,p.value),'mx-primary'));
   e.append(detail);
  }
  return e;
 }
 function renderCalendar(panel){
   panel.append(heading('Programación semanal'));
   const tools=n('div',null,'mx-tools');
   if(states.routes==='ready'&&ctx.rows.length===0)tools.append(inputFile('Cargar programación SAP de MX300','.xml,.xlsx,.xls',loadPlan));
   const [l]=dateField('Semana de referencia',ctx.focus,date=>{if(dateOK(date)){ctx.focus=date;refresh();}});
   tools.append(l,refreshButton('routes'));panel.append(tools,status(ctx.status||(states.routes==='loading'?'Consultando MX300…':ctx.rows.length?'Los pedidos sin fecha se muestran en Por programar.':'Sin datos cargados para MX300.')));
   if(ctx.rows.length)panel.append(n('p','La programación inicial ya está registrada. No se reemplaza con una carga completa.','mx-note'));
   if(dateOK(ctx.focus)){
    const first=monday(ctx.focus), week=n('div',null,'mx-week');
    for(let i=0;i<7;i++){
     const d=shift(first,i),day=n('section',null,'mx-day');day.setAttribute('aria-label',dateFormat(d));day.append(n('strong',dateFormat(d)));
     for(const c of cards(ctx.rows.filter(r=>r.date===d)))day.append(cardElement(c,false));
     day.ondragover=ev=>{if(drag){ev.preventDefault();day.classList.add('mx-drag');}};
     day.ondragleave=()=>day.classList.remove('mx-drag');
     day.ondrop=ev=>{if(drag){ev.preventDefault();const k=drag;drag=null;updateSchedule(k,d);}};
     week.append(day);
    }panel.append(week);
   }
   const q=cards(ctx.rows.filter(notScheduled)), block=makePanel('Por programar',null,q.length?q.length+' fichas por cliente · '+new Set(q.flatMap(c=>c.orders)).size+' pedidos pendientes':'No hay fichas cargadas sin fecha.');
   if(q.length){
    const filter=n('label','Buscar cliente o pedido de MX300'),search=n('input'),grid=n('div',null,'mx-queue');
    const more=btn('Ver más fichas',()=>{ctx.queueLimit+=18;repaint();});
    const folded=x=>String(x??'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase();
    function repaint(){
     const v=folded(ctx.queueSearch.trim());const filtered=q.filter(c=>folded([c.customer,c.customerId,...c.orders].join(' ')).includes(v));
     grid.replaceChildren(...filtered.slice(0,ctx.queueLimit).map(c=>cardElement(c,true)));
     if(!filtered.length)grid.append(n('p','Sin coincidencias.', 'mx-note'));
     more.hidden=filtered.length<=ctx.queueLimit;
    }
    search.type='search';search.value=ctx.queueSearch;search.placeholder='Cliente, código o pedido';
    search.addEventListener('input',()=>{ctx.queueSearch=search.value;ctx.queueLimit=18;repaint();});
    filter.append(search);block.append(filter,grid,more);repaint();
   }
   panel.append(block);
 }
 async function fileTask(file,channel,callback){
   if(!canAccess()||loading)return;
   if(!file.size||file.size>20*1024*1024){ctx[channel]='Selecciona un archivo de hasta 20 MB.';refresh();return;}
   const id=identity, epoch=accessEpoch;loading=true;ctx[channel]='Revisando archivo…';refresh();
   try{const b=await file.arrayBuffer();if(same(id,epoch))await callback(b,file);}
   catch(err){if(!same(id,epoch))return;if(err?.code==='42501'){revoke();return;}if(same(id,epoch))ctx[channel]=err?.code?publicError(err,'No se pudo completar la operación. No vuelvas a cargar sin consultar el estado.'):err?.message||'No se pudo leer el archivo.';}
   finally{if(same(id,epoch)){loading=false;refresh();}}
 }
 function loadPlan(file){
   if(states.routes!=='ready'||ctx.rows.length){ctx.status='No se puede reemplazar una programación registrada. Actualiza la vista si todavía no se verificó la carga inicial.';refresh();return;}
   return fileTask(file,'status',async bytes=>{
     if(!root.XLSX||!getData())throw Error('Falta el lector de SAP.');
     const r=await getData().parsePlan(bytes,root.XLSX);
     if(!r.valid){ctx.status=(r.errors||[]).slice(0,3).join(' ')||'No se pudo validar MX300.';return;}
     if(!r.stage?.length||!r.stage.every(known))throw Error('El reporte no pertenece completo a MX300.');
     const label=r.summary.orders+' pedidos · '+r.summary.customers+' clientes · '+r.summary.lines+' líneas';
     const sourceDate=dateOK(r.exportDate)?r.exportDate:null;
     if(!root.confirm('¿Guardar la programación inicial de MX300? '+label+'. No modifica RD ni Jamaica.')){ctx.status='Carga cancelada. No se guardaron pedidos.';return;}
     const rows=r.stage.map(row=>({...row,...(sourceDate?{sourceExportDate:sourceDate}:{})}));
     const result=await append('routes',rows);
     if(result?.inserted!==rows.length)throw Error('No se confirmó el lote completo. Actualiza la vista antes de reintentar.');
     if(await read('routes',{quiet:true}))ctx.status=label+' guardados en MX300.';
     else ctx.status='Lote enviado. Actualiza la vista para verificarlo antes de volver a cargar.';
   });
 }
 function matrices(bytes){
   if(!root.XLSX)throw Error('Falta el lector de Excel.');
   const w=root.XLSX.read(new Uint8Array(bytes),{type:'array',cellDates:true});
   if(w.SheetNames.length>20)throw Error('La vista admite hasta 20 pestañas.');
   return w.SheetNames.map(name=>{
    const sheet=w.Sheets[name];if(!sheet['!ref'])return {name,rows:[]};
    if(w.Workbook?.Sheets?.find(s=>s.name===name)?.Hidden)throw Error('El archivo contiene una hoja oculta; revísala antes de importar.');
    const box=XLSX.utils.decode_range(sheet['!ref']);if(box.e.r-box.s.r>2000||box.e.c-box.s.c>100)throw Error('Una hoja supera el tamaño de revisión.');
    return {name,rows:XLSX.utils.sheet_to_json(sheet,{header:1,defval:'',raw:true,blankrows:false})};
   });
 }
 function loadImports(file){
   return fileTask(file,'importStatus',async bytes=>{
     const r=root.TMSMexicoDocs.reviewImports(matrices(bytes),{market:MK,existing:ctx.imports.map(x=>({...x,ref:x.reference??x.ref,bl:x.bill??x.bl}))});
     if(r.status!=='ready'){ctx.importStatus=r.reasons.slice(0,4).join(' ');return;}
     if(!root.confirm('¿Registrar '+r.rows.length+' embarques de México? El registro no asigna materiales a pedidos.')){ctx.importStatus='Carga cancelada. No se guardaron embarques.';return;}
     const rows=r.rows.map(x=>({country:MK,warehouse:WH,reference:x.ref,bill:x.bl,origin:x.origin,destination:x.destination,etd:x.etd||null,eta:x.eta||null,received:x.received||null,customs:x.customs,notes:x.notes}));
     const saved=await append('imports',rows);
     if(saved?.inserted!==rows.length)throw Error('No se confirmó el lote; consulta antes de recargar.');
     if(await read('imports',{quiet:true}))ctx.importStatus=rows.length+' embarques de México registrados. Asignación a almacén por confirmar.';
   });
 }
 function loadTransit(file){
   return fileTask(file,'transitStatus',async(bytes,f)=>{
     const d=root.TMSMexicoTransit;if(!d)throw Error('No se cargó el lector de Materiales en tránsito.');
     const cfg={market:MK,warehouse:WH,XLSX:root.XLSX,extractPdfText:root.TMSAuditCore?.extractPdfText,parseTransitMaterialsFile:root.TMSAuditCore?.parseTransitMaterialsFile};
     const r=await d.parseFile(f,cfg);
     if(r.status!=='ready'){ctx.transitStatus=r.reasons?.slice(0,4).join(' ')||'No se pudo validar el documento de MX300.';return;}
     const rows=r.rows;if(!rows?.length||!rows.every(known))throw Error('El documento no quedó validado para MX300.');
     if(!root.confirm('¿Guardar '+rows.length+' líneas en Materiales en tránsito de MX300? No se reservará stock ni se modificará ningún pedido.')){ctx.transitStatus='Carga cancelada. No se guardaron materiales.';return;}
     const saved=await append('transit',rows);
     if(saved?.inserted!==rows.length)throw Error('No se confirmó el documento; consulta antes de recargar.');
     if(await read('transit',{quiet:true}))ctx.transitStatus=rows.length+' líneas guardadas en Materiales en tránsito de MX300.';
   });
 }
 function renderImports(panel){
   panel.append(heading('Revisión de embarques'));
   const actions=n('div',null,'mx-tools');actions.append(inputFile('Cargar listado de embarques de México','.xlsx,.xls,.xml,.csv',loadImports),refreshButton('imports'));
   panel.append(actions,status(ctx.importStatus||(states.imports==='loading'?'Consultando embarques…':'No se vinculan embarques a pedidos solo por el país.')));
   if(ctx.imports.length)panel.append(table(['Referencia','BL','Destino','ETA','Recepción real'],ctx.imports.map(r=>[r.reference??r.ref,r.bill??r.bl,r.destination||'México',r.eta||null,r.received||null])));
 }
 function renderTransit(panel){
   panel.append(heading('Revisión de destino'));
   const actions=n('div',null,'mx-tools');actions.append(inputFile('Cargar factura, planilla o packing list','.xlsx,.xls,.xml,.pdf',loadTransit),refreshButton('transit'));
   panel.append(actions,status(ctx.transitStatus||(states.transit==='loading'?'Consultando materiales…':ctx.transit.length?'Documento y almacén verificados. Las cantidades de tránsito no son stock disponible.':'Sin documentos confirmados en Materiales en tránsito de MX300.')));
   if(ctx.transit.length)panel.append(table(['Documento','Material','Cantidad','Unidad','ETA'],ctx.transit.map(r=>[r.document,r.material,r.quantity,r.unit||null,r.eta||null])));
 }
 function render(host,view){
  host.replaceChildren();
  if(!canAccess())return;
  const panel=n('div',null,'tms-mx300');host.append(panel);
  if(view==='hoy')renderHoy(panel);else if(view==='calendario')renderCalendar(panel);else if(view==='importaciones')renderImports(panel);else if(view==='materialesTransito')renderTransit(panel);
 }
 function mount(host,{view}={}){
   if(!host||!['hoy','calendario','importaciones','materialesTransito'].includes(view))return;
   mounted.set(host,view);render(host,view);
   const ds=view==='hoy'?['routes','imports']:view==='calendario'?['routes','transit']:view==='materialesTransito'?['transit']:['imports'];
   for(const d of ds)if(states[d]==='idle')void read(d,{quiet:true});
 }
 function unmount(host){if(!host)return;mounted.delete(host);host.replaceChildren();}
 root.TMSMexicoPilot=Object.freeze({canAccess,hasDraft,mount,unmount});
 root.addEventListener('DOMContentLoaded',checkAccess);
 root.addEventListener('tms-permissions-changed',checkAccess);
 root.addEventListener('focus',checkAccess);
})(window);
