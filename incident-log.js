(function(root){
'use strict';
const markets={DO:['República Dominicana','America/Santo_Domingo'],JM:['Jamaica','America/Jamaica'],MX:['México · MX300',null]};
const statuses=['Pendiente','En proceso','Resuelta'];
const mounted=new WeakMap();
const iso=d=>d.toISOString().slice(0,10);
function validDay(s){
 if(!/^20\d\d-\d\d-\d\d$|^2100-\d\d-\d\d$/.test(s)||s<'2020-01-01')return false;
 const d=new Date(s+'T00:00:00Z');return Number.isFinite(+d)&&iso(d)===s;
}
function today(market,now=new Date()){
 if(!markets[market]?.[1])return ''; // Require a chosen date when a market timezone is not configured.
 const p=Object.fromEntries(new Intl.DateTimeFormat('en-CA',{timeZone:markets[market][1],year:'numeric',month:'2-digit',day:'2-digit'}).formatToParts(now).map(v=>[v.type,v.value]));
 return p.year+'-'+p.month+'-'+p.day;
}
function period(mode,anchor){
 if(!validDay(anchor))throw Error('Selecciona una fecha válida.');
 const d=new Date(anchor+'T00:00:00Z'), y=d.getUTCFullYear(), m=d.getUTCMonth();
 if(mode==='week'){
  d.setUTCDate(d.getUTCDate()-((d.getUTCDay()+6)%7));
  const from=iso(d);d.setUTCDate(d.getUTCDate()+6);return [from,iso(d)];
 }
 if(mode==='month')return [iso(new Date(Date.UTC(y,m,1))),iso(new Date(Date.UTC(y,m+1,0)))];
 if(mode==='year')return [y+'-01-01',y+'-12-31'];
 throw Error('Período no válido.');
}
function matches(rows,market,from,to){
 return rows.filter(r=>r?.market===market&&validDay(r.occurred_on)&&r.occurred_on>=from&&r.occurred_on<=to)
   .sort((a,b)=>b.occurred_on.localeCompare(a.occurred_on)||String(b.created_at).localeCompare(String(a.created_at))||String(a.id).localeCompare(String(b.id)));
}
const tmsActor=(market,action='ver')=>{
 const p=typeof APP==='object'?APP.currentUserProfile:null;
 if(!p?.activo||p.rol!=='Admin'||root.TMSAuditCore?.hasPermission('incidenciasDespacho',action)!==true)return '';
 if(market==='JM'&&!(root.TMSCountryContext?.allowed()&&root.TMSCountryContext.get()==='JM'))return '';
 if(market==='MX'&&root.TMSCountryContext?.allowedFor('MX')!==true)return '';
 if(root.TMSCountryContext&&root.TMSCountryContext.get()!==market)return '';
 return String(p.authUserId||p.userId||'');
};
async function rpc(method,args){
 if(typeof SB==='undefined' || !SB?.rpc)throw Error('No hay conexión con el TMS.');
 const r=await SB.rpc(method,args);
 if(r?.error)throw Error(r.error.code==='42501'?'Tu perfil no tiene acceso a la bitácora de este país.':'No se pudo confirmar la operación con el TMS.');
 return r?.data;
}
const live={
 actor:tmsActor,
 read:(market,from,to)=>rpc('tms_incident_log_read',{p_market:market,p_from:from,p_to:to}),
 add:(market,row)=>rpc('tms_incident_log_add',{p_market:market,p_id:row.id,p_occurred_on:row.occurred_on,p_description:row.description,p_reference:row.reference,p_responsible:row.responsible,p_status:row.status})
};
const h=(tag,text,cls)=>{
 const n=document.createElement(tag);if(text!==undefined)n.textContent=text;if(cls)n.className=cls;return n;
};
const btn=(label,cb,cls)=>{const n=h('button',label,cls);n.type='button';n.addEventListener('click',cb);return n;};
const field=(label,el)=>{const n=h('label',label);n.append(el);return n;};
const options=(values)=>{const n=h('select');for(const [v,lab] of values){const o=h('option',lab);o.value=v;n.append(o);}return n;};
const icons={
 add:'M12 5v14M5 12h14',
 excel:'M5 3h14v18H5zM5 9h14M5 14h14M10 9v12',
 report:'M6 3h8l4 4v14H6zM14 3v5h4M9 12h6m-6 4h6',
 refresh:'M4 12a8 8 0 1 1 2 5m-2-5V7m0 5h5',
 expand:'m9 6 6 6-6 6'
};
function icon(type){
 const ns='http://www.w3.org/2000/svg',svg=document.createElementNS(ns,'svg'),path=document.createElementNS(ns,'path');
 for(const [k,v] of Object.entries({viewBox:'0 0 24 24',fill:'none',stroke:'currentColor','stroke-width':'1.7','stroke-linecap':'round','stroke-linejoin':'round','aria-hidden':'true',focusable:'false'}))svg.setAttribute(k,v);
 path.setAttribute('d',icons[type]);svg.append(path);return svg;
}
function compactButton(node,key,label){
 const full=node.textContent;
 node.setAttribute('aria-label',full);node.title=full;
 const small=h('span',label,'il-btn-short');small.setAttribute('aria-hidden','true');
 node.replaceChildren(icon(key),h('span',full,'il-btn-full'),small);
}
const listHeaders=['Fecha del incidente','Referencia','Qué ocurrió','Responsable','Estado al registrar','Registrado por'];
const cells=r=>[r.occurred_on,r.reference,r.description,r.responsible,r.status,r.created_by_name].map(x=>String(x??''));
function workbook(rows,market,from,to,X){
 const w=X.utils.book_new();
 X.utils.book_append_sheet(w,X.utils.aoa_to_sheet([['País',markets[market][0]],['Desde',from],['Hasta',to],['Incidencias',rows.length]]),'Período');
 const sh=X.utils.aoa_to_sheet([listHeaders,...rows.map(cells)]);
 sh['!cols']=[{wch:20},{wch:22},{wch:70},{wch:24},{wch:20},{wch:26}];
 X.utils.book_append_sheet(w,sh,'Incidencias');return w;
}
function printReport(rows,market,from,to,preview){
 if(preview || document.body.classList.contains('tms-il-printing'))return;
 const report=h('section',undefined,'tms-il-print');report.append(h('h1','Reporte ejecutivo de incidencias'),h('p',markets[market][0]+' · '+from+' a '+to));
 const totals=statuses.map(s=>s+': '+rows.filter(r=>r.status===s).length);
 report.append(h('p','Total de incidencias: '+rows.length),h('h2','Estado al registrar'),h('p',totals.join(' · ')),h('p','Historial de registro. No indica el estado actual de seguimiento.'));
 const table=h('table'),head=h('thead'),tr=h('tr');listHeaders.forEach(s=>tr.append(h('th',s)));head.append(tr);table.append(head);
 const body=h('tbody');for(const r of rows){const tr=h('tr');cells(r).forEach(s=>tr.append(h('td',s)));body.append(tr);}table.append(body);report.append(table);
 const cleanup=()=>{report.remove();document.body.classList.remove('tms-il-printing');};
 root.addEventListener('afterprint',cleanup,{once:true});
 document.body.append(report);document.body.classList.add('tms-il-printing');
 try{root.print();}finally{cleanup();}
}
function mount(host,{market='DO',adapter=live,now=()=>new Date()}={}){
 if(!host||!markets[market])return;
 unmount(host);
 const panel=h('section',undefined,'tms-il'),title=h('h2','Bitácora de incidencias');
 panel.setAttribute('aria-label','Bitácora de incidencias');
 const note=h('p','','tms-il-status');note.setAttribute('role','status');
 const results=h('div',undefined,'il-results');
 const form=h('form');form.hidden=true;
 const eventDate=h('input');eventDate.type='date';eventDate.required=true;eventDate.value=today(market,now());
 const desc=h('textarea');desc.required=true;desc.maxLength=1500;
 const ref=h('input');ref.maxLength=150;
 const responsible=h('input');responsible.maxLength=120;
 const incidentStatus=options(statuses.map(s=>[s,s]));
 const fields=h('div',undefined,'il-fields');fields.append(field('Fecha del incidente',eventDate),field('Pedido, cliente o ruta (opcional)',ref),field('Responsable (opcional)',responsible),field('Estado al registrar',incidentStatus));
 const save=h('button','Guardar incidencia','il-primary');save.type='submit';
 const cancel=btn('Cancelar',()=>{if(writing)return;if(pending){note.textContent='Reintenta el mismo registro o consulta el historial antes de abrir otro.';return;}form.hidden=true;form.reset();eventDate.value=today(market,now());entry.focus();});
 const formActions=h('div',undefined,'il-actions');formActions.append(save,cancel);form.append(fields,field('Qué ocurrió',desc),formActions);
 const entry=btn('+ Registrar incidencia',()=>{if(!same('editar'))return;form.hidden=false;desc.focus();},'il-primary');
 const head=h('header',undefined,'il-heading');
 const selector=options([['week','Semana'],['month','Mes'],['year','Año']]);
 const anchor=h('input');anchor.type='date';anchor.value=today(market,now());anchor.required=true;
 const refresh=btn('Ver historial',()=>{page=0;load();});
 const exportExcel=btn('Exportar Excel',()=>{if(!ready||!same())return;const X=root.XLSX;if(!X?.utils){note.textContent='No se pudo cargar el generador de Excel.';return;}X.writeFile(workbook(rows,market,...activeRange,X),'Bitácora '+market+' '+activeRange.join(' a ')+'.xlsx');});
 const report=btn('Reporte ejecutivo',()=>{if(ready&&same())printReport(rows,market,...activeRange);});
 const headerActions=h('div',undefined,'il-actions il-header-actions');
 const filters=h('div',undefined,'il-filters');
 const periodLabel=field('Historial por',selector),dateLabel=field('Fecha del período',anchor);
 for(const [label,short,input] of [[periodLabel,'Período',selector],[dateLabel,'Fecha',anchor]]){
   input.setAttribute('aria-label',label.firstChild.textContent);
   const brief=h('span',short,'il-filter-short');brief.setAttribute('aria-hidden','true');
   label.firstChild.replaceWith(h('span',label.firstChild.textContent,'il-filter-full'),brief);
 }
 filters.append(periodLabel,dateLabel,refresh);
 compactButton(entry,'add','Registrar');compactButton(exportExcel,'excel','Excel');compactButton(report,'report','Reporte');compactButton(refresh,'refresh','Ver');
 headerActions.append(entry,exportExcel,report);head.append(title,headerActions);
 panel.append(head,form,filters,note,results);
 let identity=adapter.actor(market),disposed=false,sequence=0,writing=false,ready=false,rows=[],activeRange=[],page=0,pending=null;
 const same=(action='ver')=>!disposed&&panel.isConnected&&!!identity&&adapter.actor(market,action)===identity;
 function paint(){
  results.replaceChildren();exportExcel.disabled=report.disabled=!ready||!same();
  if(!ready||!same())return;
  if(!rows.length){results.append(h('p','Sin incidencias para este período.'));return;}
  const size=12, pages=Math.ceil(rows.length/size), ul=h('ul');
  const start=page*size;
  for(const row of rows.slice(start,start+size)){
   const li=h('li'), details=h('details',undefined,'il-row-mobile'), summary=h('summary');
   const when=h('time',row.occurred_on.slice(5).split('-').reverse().join('/'));when.dateTime=row.occurred_on;when.title=row.occurred_on;
   summary.append(when,h('span',row.reference||row.description,'il-row-name'),h('span',row.status,'il-row-state'),icon('expand'));
   const full=h('div',undefined,'il-row-content');
   full.append(h('strong',row.occurred_on+' · '+row.status),h('small',[row.reference,row.responsible?'Responsable: '+row.responsible:'','Registrado por: '+(row.created_by_name||'No disponible')].filter(Boolean).join(' · ')),h('p',row.description));
   details.append(summary,full.cloneNode(true));full.classList.add('il-row-desktop');li.append(details,full);ul.append(li);
  }
  results.append(ul);
  if(pages>1){
   const nav=h('div',undefined,'il-actions'),prev=btn('Anterior',()=>{page--;paint();}),next=btn('Siguiente',()=>{page++;paint();});
   prev.disabled=page===0;next.disabled=page===pages-1;nav.append(prev,h('span',(page+1)+' de '+pages),next);results.append(nav);
  }
 }
 async function load(message=''){
  const seq=++sequence;
  ready=false;rows=[];paint();
  if(!same())return;
  try{activeRange=period(selector.value,anchor.value);}catch(e){note.textContent=e.message;return;}
  const range=activeRange.slice();
  note.textContent=message+'Consultando historial…';
  try{
   const data=await adapter.read(market,...range);
   if(!same()||seq!==sequence)return;
   if(!Array.isArray(data))throw Error('No se pudo verificar el historial.');
   rows=matches(data,market,...range);ready=true;page=0;
   note.textContent=message+rows.length+' '+(rows.length===1?'incidencia':'incidencias')+' · '+range.join(' a ');
  }catch(e){if(!same()||seq!==sequence)return;note.textContent=message+String(e.message||'No se pudo consultar el historial.');}
  paint();
 }
 selector.addEventListener('change',()=>load());anchor.addEventListener('change',()=>load());
 form.addEventListener('submit',async e=>{
  e.preventDefault();if(writing||!same('editar'))return;
  const values={occurred_on:eventDate.value,description:desc.value.trim(),reference:ref.value.trim(),responsible:responsible.value.trim(),status:incidentStatus.value};
  if(!validDay(values.occurred_on)||!values.description){note.textContent='Indica la fecha y qué ocurrió.';return;}
  const signature=JSON.stringify(values);
  if(pending&&pending.signature!==signature){note.textContent='Hay un guardado sin confirmar. Reintenta los mismos datos antes de cambiarlos.';return;}
  pending??={signature,id:root.crypto.randomUUID()};
  const id=pending.id;
  writing=true;form.setAttribute('aria-busy','true');for(const n of form.elements)n.disabled=true;
  note.textContent='Guardando incidencia…';
  try{
   const row=await adapter.add(market,{...values,id});
   if(!same('editar'))return;
   if(row?.id!==id||row.market!==market)throw Error('No se pudo confirmar el registro.');
   pending=null;form.hidden=true;form.reset();eventDate.value=today(market,now());
   anchor.value=values.occurred_on;entry.focus();await load('Incidencia guardada. ');
  }catch{
   if(same('editar'))note.textContent='Guardado sin confirmar. Reintenta sin modificar los datos para evitar duplicados.';
  }finally{writing=false;form.removeAttribute('aria-busy');for(const n of form.elements)n.disabled=false;}
 });
 function revoke(){ if(!same()){++sequence;ready=false;rows=[];pending=null;disposed=true;panel.remove();} }
 if(!identity)return;
 entry.hidden=!adapter.actor(market,'editar');
 host.append(panel);
 const listener=()=>revoke();
 root.addEventListener('tms-country-context-changed',listener);
 root.addEventListener('tms-permissions-changed',listener);
 let subscription;
 if(adapter===live&&typeof SB!=='undefined'){
  subscription=SB.auth?.onAuthStateChange?.((event,session)=>{
   if(event==='SIGNED_OUT'||(event==='SIGNED_IN'&&session?.user?.id&&session.user.id!==identity)){disposed=true;rows=[];pending=null;panel.remove();}
  })?.data?.subscription;
 }
 mounted.set(host,{hasDraft:()=>panel.isConnected&&!form.hidden,cleanup:()=>{disposed=true;rows=[];pending=null;root.removeEventListener('tms-country-context-changed',listener);root.removeEventListener('tms-permissions-changed',listener);subscription?.unsubscribe();panel.remove();}});
 if(anchor.value)load();else{note.textContent='Elige una fecha para consultar el historial.';paint();}
}
function unmount(host){const s=mounted.get(host);if(s){s.cleanup();mounted.delete(host);}}
root.TMSIncidentLog=Object.freeze({mount,unmount,hasDraft:host=>mounted.get(host)?.hasDraft()===true,period,today,workbook});
})(typeof window==='object'?window:globalThis);
