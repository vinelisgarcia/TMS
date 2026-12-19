'use strict';
const D=Dispatch, SAP=SapOrders, C=JamaicaControl, $=id=>document.getElementById(id), fmt=new Intl.NumberFormat('es-DO',{maximumFractionDigits:3});
const display=(iso,options)=>new Intl.DateTimeFormat('es-DO',{...options,timeZone:'UTC'}).format(new Date(iso+'T12:00:00Z'));
const words=(el,s)=>{el.textContent=s;return el};
const el=(tag,value,cls)=>{const a=document.createElement(tag);if(value!==undefined)a.textContent=value;if(cls)a.className=cls;return a};
const titles=['País de despacho','Fecha de despacho','Cliente final','Dirección de entrega','Pedido','Línea','Material','Cantidad','Unidad','Entregado','Ruta','Camión','Viaje'];
let active='JM', pending=null, selected=Object.fromEntries(Object.keys(D.countries).map(k=>[k,D.monday(D.today(D.countries[k].tz))]));
let monthView=D.today(D.countries.JM.tz).slice(0,7), folded=false, searchValue='';
let rows=[], revision=null, busy=false, writing=false, parsing=false, lastControlDate=null;
const W=window.JamaicaStopWorkflow;
let transitIndex=new Map(),transitStatus='loading',transitAttempt=0,detailGroup=null,dragKey=null,visibleGroups=new Map();
let openReport=null;
function api(){return window.parent!==window?window.parent.TMSJamaicaDispatch:null}
const readOnly=()=>api()?.readOnly?.(window)===true;
window.TMSDispatchHasDraft=()=>!readOnly()&&(writing||parsing||!$('review').hidden||($('detail').open&&!$('edit-line').hidden));
window.TMSDispatchRefreshMode=()=>{
 const previous=document.documentElement.classList.contains('dispatch-readonly'), next=readOnly();
 document.documentElement.classList.toggle('dispatch-readonly',next);
 if(previous!==next&&$('detail').open)$('detail').close();
 syncParentToolbar();
};
async function refreshRemote(){
 if(busy)return;
 busy=true;$('file').disabled=true;$('reload-jm').disabled=true;
 try{
   if(!api())throw Error('Abre este calendario desde Rutas → Calendario en el TMS.');
   const result=await api().read(window);
   if(!Number.isSafeInteger(result?.revision)||!Array.isArray(result?.rows))throw Error('No se recibió un calendario válido.');
   rows=result.rows;revision=result.revision;lastControlDate=result.controlDate||null;pending=null;$('review').hidden=true;
   words($('message'),'');render();void refreshTransit();
 }catch(err){revision=null;pending=null;$('review').hidden=true;words($('message'),err?.message||'No se pudo cargar Jamaica.');}
 finally{busy=false;$('file').disabled=revision===null;$('reload-jm').disabled=false;}
}
async function writeRemote(op,payload,date){
 if(readOnly())throw Error('Comercial Jamaica es de solo consulta.');
 if(revision===null||busy)throw Error('Actualiza el calendario antes de guardar.');
 writing=true;busy=true;$('file').disabled=true;$('reload-jm').disabled=true;
 try{return op==='control'?await api().control(window,revision,date,payload):await api().save(window,revision,op,payload);}
 finally{writing=false;busy=false;$('file').disabled=false;$('reload-jm').disabled=false;}
}
$('reload-jm').onclick=()=>{
 if(window.TMSDispatchHasDraft()){words($('message'),'Guarda o descarta la revisión antes de actualizar.');return;}
 refreshRemote();
};
function groupRows(source){
 const map=new Map();
 for(const r of source){const key=JSON.stringify([r.date,r.route,r.truck,r.trip,r.customerId||r.customer,r.address]);if(!map.has(key))map.set(key,{key,date:r.date,route:r.route,truck:r.truck,trip:r.trip,customer:r.customer,address:r.address,lines:[]});map.get(key).lines.push(r)}
 return [...map.values()].sort((a,b)=>a.customer.localeCompare(b.customer,'es'));
}
function groupStatus(g){
 if(g.lines.some(r=>r.needsReview))return 'Por verificar';
 if(g.lines.every(r=>r.delivered===r.quantity))return 'Entregado';
 if(g.lines.some(r=>r.delivered>0))return g.lines.some(r=>(C.pending(r)??0)>0)?'Entregado parcial':'Por confirmar';
 if(g.lines.some(r=>r.delivered===null))return 'Sin confirmación';
 return g.route?'Pendiente':'Por asignar';
}
const pill=s=>el('span',s,'pill '+(s==='Entregado parcial'?'partial':s==='Entregado'?'done':''));
function table(cols,data){
 const t=el('table'),head=el('thead'),tr=el('tr'),body=el('tbody');
 for(const title of cols){const h=el('th',title);h.scope='col';tr.append(h)}
 head.append(tr);for(const record of data){const r=el('tr');for(const c of record)r.append(el('td',c));body.append(r)}
 t.append(head,body);const wrap=el('div',undefined,'scroll');wrap.append(t);return wrap;
}
function qtyLabel(n,unit){return unit?fmt.format(n)+' '+unit:fmt.format(n)+' (unidad no informada)'}
function qtyOrUnknown(n,unit){return n==null?'Sin confirmar':qtyLabel(n,unit)}
async function readTransit(){
 const host=window.parent, bridge=api();
 if(bridge?.readTransit)return bridge.readTransit(window);
 if(host===window)throw Error('Tránsito no disponible');
 const transit=host.TMSJamaicaTransit;
 const allowed=()=>host.document.getElementById('jmDispatchFrame')?.contentWindow===window &&
   host.TMSCountryContext?.get?.()==='JM' && transit?.allowed?.() &&
   host.TMSAuditCore?.hasPermission?.('materialesTransito','ver');
 if(!allowed())throw Error('Tránsito no disponible');
 const result=await transit.load();
 if(!allowed())throw Error('Tránsito no disponible');
 return result;
}
async function refreshTransit(){
 const token=++transitAttempt;
 transitIndex=new Map();transitStatus='loading';renderTransitDetail();renderTransitBadges();renderOpenReport();
 try{
   const result=await readTransit();
   if(token!==transitAttempt)return;
   if(!Number.isSafeInteger(result?.revision)||!Array.isArray(result?.rows))throw Error('Tránsito no disponible');
   transitIndex=W.matchIndex(result.rows);transitStatus='ready';
 }catch(_){if(token!==transitAttempt)return;transitStatus='unavailable';}
 renderTransitDetail();renderTransitBadges();renderOpenReport();
}
function transitLabel(g){
 if(transitStatus==='loading')return 'Consultando tránsito…';
 if(transitStatus!=='ready')return 'Tránsito no disponible';
 const n=new Set(W.inspect(g,transitIndex).map(item=>item.material)).size;
 return n?`${n} ${n===1?'referencia':'referencias'} con coincidencias en tránsito`:'Sin coincidencias en tránsito';
}
function renderTransitBadges(){
 document.querySelectorAll('[data-transit-key]').forEach(b=>{const group=visibleGroups.get(b.dataset.transitKey);if(group)renderCardTransit(b,group);});
}
function renderCardTransit(node,g){
 const matches=transitStatus==='ready'?W.inspect(g,transitIndex):[];
 const label=transitLabel(g);
 node.classList.toggle('with-invoices',matches.length>0);
 if(!matches.length){node.replaceChildren(el('span',label));return;}
 const unique=new Map();
 for(const row of matches)unique.set(JSON.stringify([row.invoice,row.eta]),row);
 const invoices=[...unique.values()];
 const details=invoices.slice(0,2).map(row=>{
   const line=el('span',undefined,'stop-invoice');
   const eta=D.day(row.eta)?display(row.eta,{day:'2-digit',month:'2-digit',year:'numeric'}):'Sin ETA';
   line.append(el('strong',row.invoice||'Sin factura'),el('span',eta==='Sin ETA'?eta:'ETA '+eta));
   return line;
 });
 if(invoices.length>2)details.push(el('span',`+${invoices.length-2} en la ficha`));
 node.replaceChildren(el('span','Facturas en tránsito','stop-invoice-label'),...details,el('span',label,'stop-invoice-count'));
}
function renderTransitDetail(){
 const area=$('stop-transit');if(!area||!$('detail').open||!detailGroup)return;
 const matches=transitStatus==='ready'?W.inspect(detailGroup,transitIndex):[];
 area.replaceChildren(el('h3','Materiales en tránsito'),el('p',transitLabel(detailGroup),'note'));
 if(matches.length)area.append(table(['Material','Factura','ETA','Asignación','Unidad'],matches.map(item=>[item.material,item.invoice||'Sin factura',item.eta||'Sin ETA',item.scope,item.unit])),el('p','Coincidencias informativas. No son existencias disponibles ni reservadas.','note'));
}
function renderOpenReport(){
 const r=openReport;
 if(!r||r.group!==detailGroup||!$('detail').open||r.area.hidden)return;
 r.model=null;
 r.print.disabled=true;
 try{
   const g=r.group, api=window.JamaicaStopReport;
   const model=api.build(g,{transit:transitStatus==='ready'?W.inspect(g,transitIndex):[],transitStatus:transitLabel(g),status:groupStatus(g)});
   r.contents.innerHTML=api.render(model);
   r.model=model;
   r.print.disabled=transitStatus==='loading';
   words($('stop-report-message'),'');
 }catch(error){
   r.contents.replaceChildren();
   words($('stop-report-message'),error.message||'No se pudo abrir el reporte.');
 }
}
function open(g,prefill=null){
 detailGroup=g;
 openReport=null;
 words($('detail-kicker'),D.countries[active].name+' · '+(g.date?display(g.date,{weekday:'long',day:'numeric',month:'long'}):'Por programar'));
 words($('detail-title'),g.customer);
 $('edit-line').replaceChildren();$('edit-line').hidden=true;
 const box=$('detail-data'),actions=el('div',undefined,'stop-actions'),reportArea=el('section',undefined,'jm-report-inline');reportArea.hidden=true;
 if(!readOnly()&&W.canMove(g)){
   const move=el('button',g.date?'Mover ficha':'Programar ficha','primary');move.type='button';move.onclick=()=>editStop(g);actions.append(move);
 }else if(!readOnly())actions.append(el('small','Esta ficha tiene control o evidencia de entrega y no se puede mover completa.','note'));
 if(window.JamaicaStopReport){
 const report=el('button','Reporte ejecutivo','outline');report.type='button';report.onclick=()=>{
   if(!openReport){
     const print=el('button','Imprimir / Guardar PDF','outline'),contents=el('div');
     const r={group:g,area:reportArea,print,contents,model:null};
     print.type='button';print.onclick=()=>{
       if(openReport!==r||!$('detail').open||print.disabled||!r.model)return;
       try{window.JamaicaStopReport.print(r.model);}catch(error){words($('stop-report-message'),error.message||'No se pudo imprimir.');}
     };
     openReport=r;reportArea.replaceChildren(print,contents);
   }
   reportArea.hidden=false;renderOpenReport();reportArea.scrollIntoView({block:'start'});
 };actions.append(report);
 }
 const note=el('p');note.id='stop-report-message';note.setAttribute('role','status');
 const transit=el('section',undefined,'stop-transit');transit.id='stop-transit';
 box.replaceChildren(el('p',g.address||'Dirección no informada'),el('p',[g.route||'Ruta por asignar',g.truck,g.trip&&'Viaje '+g.trip].filter(Boolean).join(' · ')),pill(groupStatus(g)),actions,note,reportArea,transit,el('h3','Detalle del despacho'),table(['Pedido / línea','Material','Previsto','Entregado acumulado según SAP','Pendiente anterior','Pendiente actual','Fecha de control','Envío planificado'],g.lines.map(r=>[
   r.order+' / '+r.line,r.material,qtyLabel(r.quantity,r.unit),qtyOrUnknown(r.delivered,r.unit),
   qtyOrUnknown(r.previousPending,r.unit),qtyOrUnknown(C.pending(r),r.unit),r.controlDate||'Sin control',r.shipDate||'No informado'
 ])));
 if(!$('detail').open)$('detail').showModal();
 renderTransitDetail();
 if(prefill&&W.canMove(g)&&!readOnly())editStop(g,prefill);
}
function editStop(g,prefill=''){
 if(readOnly()||!W.canMove(g))return;
 const box=$('edit-line');box.hidden=false;
 const title=el('h3',`Programar ficha completa · ${g.lines.length} líneas`);
 const caveat=!g.date&&g.lines.some(r=>r.delivered==null&&Number.isFinite(r.sourcePending)&&r.sourcePending<r.quantity)?el('p','El archivo indica un saldo pendiente menor que la cantidad pedida en algunas líneas. Se conserva el saldo sin dar por confirmada la entrega.','note'):null;
 const form=el('form');const schema=[['date','Fecha de entrega','date',10],['route','Ruta','text',80],['truck','Camión','text',32],['trip','Viaje','text',32]];
 const fields={};for(const [key,label,type,max] of schema){const l=el('label'),i=el('input');i.type=type;i.maxLength=max;i.value=key==='date'?(prefill||g.date||''):(g[key]||'');if(type==='date'){i.min='2020-01-01';i.max='2100-12-31';i.required=true;}l.append(el('span',label),i);form.append(l);fields[key]=i;}
 const save=el('button','Confirmar programación','primary'),cancel=el('button','Cancelar','outline');save.type='submit';cancel.type='button';cancel.onclick=()=>{box.hidden=true;box.replaceChildren();$('detail').querySelector('.stop-actions button')?.focus();};const msg=el('p');msg.setAttribute('role','status');form.append(save,cancel,msg);
 form.onsubmit=async e=>{e.preventDefault();save.disabled=true;try{
   const values=Object.fromEntries(Object.entries(fields).map(([k,i])=>[k,i.value.trim()]));
   if(!D.day(values.date))throw Error('Indica una fecha de entrega válida.');
   if(Object.keys(values).every(key=>values[key]===(g[key]||'')))throw Error('La ficha ya está programada con esos datos.');
   await writeRemote('schedule_stop',g.lines.map(r=>({country:'JM',warehouse:'JM500',customerId:r.customerId,order:r.order,line:r.line,material:r.material,...values})));
   $('detail').close();setWeek(values.date);await refreshRemote();
   if(revision!==null)words($('message'),`Ficha programada · ${g.lines.length} líneas.`);
 }catch(err){words(msg,err.message);save.disabled=false;}};
 box.replaceChildren(title,...(caveat?[caveat]:[]),form);fields[prefill?'route':'date'].focus();
}
function stopCard(g){
 const b=el('article',undefined,'stop customer-stop'),main=el('button',undefined,'stop-card-main');main.type='button';
 const n=new Set(g.lines.map(r=>r.order)).size;
 const pending=g.lines.filter(r=>W.pending(r)>0).length,unknown=g.lines.filter(r=>W.pending(r)===null).length;
 const list=el('dl',undefined,'stop-card-metrics');
 for(const [name,val] of [['Pedidos',n],['Líneas',g.lines.length],['Líneas pendientes',unknown===g.lines.length?'Sin confirmar':pending]]){
   const metric=el('div');metric.append(el('dt',name),el('dd',String(val)));list.append(metric);
 }
 const identity=el('span',undefined,'stop-identity');
 identity.append(el('strong',g.customer),el('small',[g.lines[0]?.customerId,g.address].filter(Boolean).join(' · ')||'Sin dirección registrada'));
 const t=el('span',undefined,'stop-transit-indicator');t.dataset.transitKey=g.key;renderCardTransit(t,g);
 main.append(identity,list);
 if(unknown>0&&unknown<g.lines.length)main.append(el('small',`${unknown} sin confirmar`,'stop-card-muted'));
 main.append(t);main.onclick=()=>open(g);
 const foot=el('div',undefined,'stop-card-footer');foot.append(pill(groupStatus(g)));
 if(g.route||g.truck)foot.append(el('small',[g.route,g.truck,g.trip&&'Viaje '+g.trip].filter(Boolean).join(' · '),'stop-card-muted'));
 b.append(main,foot);visibleGroups.set(g.key,g);
 if(!readOnly()&&W.canMove(g)){
   const move=el('button',g.date?'Mover':'Programar','stop-card-move');move.type='button';
   move.setAttribute('aria-label',(g.date?'Mover ficha de ':'Programar ficha de ')+g.customer);
   move.onclick=()=>{open(g);editStop(g);};foot.append(move);
   b.draggable=true;
   b.addEventListener('dragstart',event=>{dragKey=g.key;event.dataTransfer.effectAllowed='move';event.dataTransfer.setData('text/plain','Ficha de Jamaica');});
   b.addEventListener('dragend',()=>{dragKey=null;document.querySelectorAll('.drop-ready').forEach(node=>node.classList.remove('drop-ready'));});
 }
 return b;
}
function showUnscheduled(){
 const set=groupRows(rows.filter(r=>r.country===active&&!r.date)).filter(matchesSearch);
 const box=$('unscheduled');box.hidden=!set.length;box.replaceChildren();
 if(set.length){const list=el('div',undefined,'unplanned-list');for(const g of set)list.append(stopCard(g));box.append(el('h3','Por programar · '+set.length),el('p',readOnly()?'Fichas pendientes de programación.':'Arrastra una ficha al día de entrega o ábrela para programar.','note'),list);}
}
function isoMonthOffset(key, offset) {
 const date=new Date(key+'-01T12:00:00Z'); date.setUTCMonth(date.getUTCMonth()+offset);
 return date.toISOString().slice(0,7);
}
function monthOptions() {
 const now=D.today(D.countries.JM.tz).slice(0,7);
 let low=isoMonthOffset(now,-12),high=isoMonthOffset(now,12);
 for(const date of [monthView,...rows.map(r=>r.date?.slice(0,7)).filter(Boolean)]) {
   if(date<low)low=date;
   if(date>high)high=date;
 }
 const options=[];
 for(let cursor=low;cursor<=high;cursor=isoMonthOffset(cursor,1)){
   options.push([cursor,display(cursor+'-01',{month:'long',year:'numeric'})]);
 }
 return options;
}
function isoWeekTitle(key) {
 const thursday=new Date(D.shift(key,3)+'T12:00:00Z'), year=thursday.getUTCFullYear();
 const week=Math.ceil((1+(thursday-Date.UTC(year,0,1,12))/86400000)/7);
 return `Semana ${week} · ${year}`;
}
function rangeTitle(key) {
 return display(key,{day:'numeric',month:'short'})+' – '+display(D.shift(key,6),{day:'numeric',month:'short',year:'numeric'});
}
function setWeek(date) {
 selected[active]=D.monday(date);monthView=date.slice(0,7);folded=false;dragKey=null;
}
function syncParentToolbar() {
 const mounted=window.parent!==window&&window.parent.TMSDispatchCalendarToolbar?.(window,{month:monthView,options:monthOptions(),search:searchValue,readOnly:readOnly()});
 $('local-calendar-toolbar').hidden=!!mounted;
}
function chooseMonth(value) {
 if(!/^\d{4}-(?:0[1-9]|1[0-2])$/.test(value)||!D.day(value+'-01'))return;
 const from=D.monday(value+'-01'), today=D.today(D.countries.JM.tz);
 if(value!==monthView)selected[active]=today.startsWith(value)?D.monday(today):from;
 monthView=value; folded=false;dragKey=null;render();
}
function matchesSearch(g) {
 const needle=searchValue.trim().toLowerCase();
 return !needle||[g.customer,g.route,...g.lines.flatMap(r=>[r.customerId,r.order])].some(v=>String(v||'').toLowerCase().includes(needle));
}
function groupsOnWeek(week) {
 const end=D.shift(week,6);
 return groupRows(rows.filter(r=>r.country===active&&r.date&&r.date>=week&&r.date<=end)).filter(matchesSearch);
}
async function downloadWeek(week, button) {
 if(!window.CalendarWeekImage||busy||revision===null)return;
 const groups=groupsOnWeek(week);
 if(!groups.length){words($('message'),'No hay despachos en esta semana con el filtro actual.');return;}
 const days=Array.from({length:7},(_,i)=>{
   const date=D.shift(week,i);const byTruck=new Map();
   for(const g of groups.filter(group=>group.date===date)){
     const truck=g.truck||'Sin camión';if(!byTruck.has(truck))byTruck.set(truck,[]);
     byTruck.get(truck).push({name:g.customer,route:g.route||'Sin ruta asignada',trips:g.trip?'Viaje '+g.trip:'',status:groupStatus(g)});
   }
   return {date:date.split('-').reverse().join('/'), holiday:false, lanes:[...byTruck].map(([truck,groups])=>({truck,groups}))};
 });
 button.disabled=true;
 try{await window.CalendarWeekImage.download({days,filtered:!!searchValue.trim(),market:'JM'});}
 catch(err){words($('message'),err.message||'No se pudo exportar la semana.');}
 finally{button.disabled=false;}
}
function renderWeekMenu() {
 const first=monthView+'-01', next=isoMonthOffset(monthView,1)+'-01', menu=$('week-menu');
 const weeks=[];for(let key=D.monday(first);key<next;key=D.shift(key,7)) weeks.push(key);
 menu.replaceChildren(...weeks.map(key=>{
   const open=selected[active]===key&&!folded;
   const row=el('div',undefined,'jm-week-row'+(open?' expanded':''));
   const toggle=el('button',undefined,'jm-week-toggle');toggle.type='button';
   toggle.id='jm-week-'+key;toggle.setAttribute('aria-expanded',String(open));toggle.setAttribute('aria-controls','week-content');
   const sign=el('span',open?'−':'+');sign.setAttribute('aria-hidden','true');
   toggle.append(sign,el('strong',isoWeekTitle(key)),el('small',rangeTitle(key)));
   toggle.onclick=()=>{folded=open;selected[active]=key;dragKey=null;render();$(toggle.id)?.focus();};
   const download=el('button','Exportar ruta de la semana','jm-week-export');download.type='button';
   download.setAttribute('aria-label','Exportar ruta de la semana: '+isoWeekTitle(key));download.disabled=revision===null;
   download.onclick=()=>downloadWeek(key,download);
   row.append(toggle,download);
   if(open)row.append(window.jmWeekContent);
   return row;
 }));
 // Preserve the week DOM across a collapsed render, without display or targets.
 if(folded)menu.after(window.jmWeekContent);
 window.jmWeekContent.hidden=folded;
}
window.jmWeekContent=$('week-content');
window.TMSDispatchCalendarAction=(action,value)=>{
 if(action==='month')chooseMonth(value);
 if(action==='back'||action==='next')chooseMonth(isoMonthOffset(monthView,action==='back'?-1:1));
 if(action==='today'){$('today').click();}
 if(action==='search'){searchValue=String(value||'').slice(0,120);dragKey=null;render();}
 if(action==='reload')$('reload-jm').click();
 if(action==='template'&&!readOnly())$('template').click();
 if(action==='import'&&!readOnly())$('import-title').scrollIntoView({block:'start'});
};
function render(){
 visibleGroups=new Map();
 const c=D.countries[active],dates=Array.from({length:7},(_,i)=>D.shift(selected[active],i));const groups=groupsOnWeek(selected[active]);
 for(const b of document.querySelectorAll('[data-country]'))b.setAttribute('aria-pressed',String(b.dataset.country===active));
 words($('tz'),c.name+' · Hora local de '+c.city);
 words($('week'),display(dates[0],{day:'numeric',month:'short'})+' – '+display(dates[6],{day:'numeric',month:'short',year:'numeric'}));
 $('jump').value=dates[0];words($('stops'),groups.length);words($('routes'),new Set(groups.filter(g=>g.route).map(g=>JSON.stringify([g.date,g.route,g.truck,g.trip]))).size);words($('partial'),groups.filter(g=>groupStatus(g)==='Entregado parcial').length);
 $('calendar').replaceChildren(...dates.map(date=>{
   const dayGroups=groups.filter(g=>g.date===date),card=el('section',undefined,'day'+(dayGroups.length?' has-stops':''));
   const top=el('h3',undefined,'day-top'),time=el('time',display(date,{day:'2-digit',month:'2-digit'}));time.dateTime=date;
   top.append(el('span',display(date,{weekday:'short'})),time);const body=el('div',undefined,'day-body');
   if(!dayGroups.length)body.append(el('p','Sin despachos','muted'));
   for(const g of dayGroups)body.append(stopCard(g));
   if(!readOnly()){
    card.addEventListener('dragover',event=>{if(!dragKey||!visibleGroups.has(dragKey))return;event.preventDefault();event.dataTransfer.dropEffect='move';card.classList.add('drop-ready');});
    card.addEventListener('dragleave',event=>{if(!card.contains(event.relatedTarget))card.classList.remove('drop-ready');});
    card.addEventListener('drop',event=>{card.classList.remove('drop-ready');const g=dragKey&&visibleGroups.get(dragKey);if(!g||!W.canMove(g))return;event.preventDefault();dragKey=null;open(g,date);});
   }
   card.append(top,body);return card;
 }));
 showUnscheduled();renderWeekMenu();syncParentToolbar();
}
for(const b of document.querySelectorAll('[data-country]'))b.addEventListener('click',()=>{active=b.dataset.country;render()});
$('back').onclick=()=>{const next=D.shift(selected[active],-7);if(D.day(next))setWeek(next);render()};
$('next').onclick=()=>{const next=D.shift(selected[active],7);if(D.day(next))setWeek(next);render()};
$('today').onclick=()=>{setWeek(D.today(D.countries[active].tz));render()};
$('jump').onchange=e=>{if(D.day(e.target.value)){setWeek(e.target.value);render()}};
$('template').onclick=()=>{
 if(!window.XLSX){words($('message'),'El lector de Excel no está disponible.');return}
 const w=XLSX.utils.book_new();
 const h=['Almacén','Cliente','Nombre Comercial','Pedido de cliente','Posición de pedido de cliente','Producto','Cantidad solicitada','Unidad de medida','Cantidad entregada','Cantidad pendiente de servir','Fecha de envío planificada','Ruta','Camión'];
 const example=[['JM500','0001','Hotel Jamaica (demo)','00101','01','MAT01',12,'UND',4,8,D.shift(selected.JM,1),'Kingston','JM-01'],['RD-EJEMPLO','0001','Hotel RD (demo)','00101','01','MAT01',10,'UND',null,10,D.shift(selected.DO,2),'Santo Domingo','RD-01'],['JM500','0002','Hotel sin fecha (demo)','00102','01','MAT02',6,'UND',null,6,null,null,null]];
 XLSX.utils.book_append_sheet(w,XLSX.utils.aoa_to_sheet([h,...example]),'Pedidos SAP');
 XLSX.utils.book_append_sheet(w,XLSX.utils.aoa_to_sheet([['Ejemplo ficticio: puedes seguir usando tu propio Excel de pedidos.'],['JM500 corresponde a Jamaica; confirma los demás almacenes antes de llevarlos a RD.'],['Sin fecha de entrega entrará en Por programar.']]),'Instrucciones');
 XLSX.writeFile(w,'Pedidos_SAP_RD_JM500_Ejemplo.xlsx');
};
function workbook(buf){
 const w=XLSX.read(new Uint8Array(buf),{type:'array',cellDates:true});return w.SheetNames.map(name=>{
   const sheet=w.Sheets[name]; const range=sheet['!ref']?XLSX.utils.decode_range(sheet['!ref']):null;
   if(range&&(range.e.r-range.s.r>4000||range.e.c-range.s.c>100))throw Error(name+': rango demasiado grande. Usa el formato de ejemplo.');
   const data=XLSX.utils.sheet_to_json(sheet,{header:1,defval:'',raw:true,blankrows:true});
   const nativeHeader=SAP.find(data);const idHeader=nativeHeader>=0?nativeHeader:data.slice(0,30).findIndex(r=>D.required.every(k=>r.some(v=>D.col[k].includes(D.norm(v)))));
   if(range&&idHeader>=0){const indexes=data[idHeader].map((v,i)=>['order','line','material','customerId'].some(k=>((nativeHeader>=0?SAP.header[k]:D.col[k])||[]).includes(D.norm(v)))?i:-1).filter(i=>i>=0);
     for(let i=idHeader+1;i<data.length;i++)for(const c of indexes){const cell=sheet[XLSX.utils.encode_cell({r:i+range.s.r,c:c+range.s.c})];if(cell?.t==='n'&&/^0\d+$/.test(String(cell.w)))data[i][c]=cell.w}
   }
   return {name,rows:data};
 });
}
function showReview(result){
 pending=result;$('review').hidden=false;
 const items=result.stage,errs=result.errors;
 const summary=el('h3',items.length+' líneas JM500 para revisar');
 const count=el('p',(result.ignored||0)+' filas de otros almacenes fuera de esta carga. RD no cambia.');
 $('review').replaceChildren(summary,count);
 if(errs.length){const ul=el('ul',undefined,'issues');ul.append(...errs.slice(0,8).map(x=>el('li',x)));if(errs.length>8)ul.append(el('li','Y '+(errs.length-8)+' incidencias más.'));$('review').append(ul,el('p','No se agregará ninguna fila hasta corregir el archivo.','note'))}
 if(items.length){$('review').append(table(['País','Almacén','Fecha','Cliente final','Pedido','Material','Cantidad'],items.slice(0,15).map(r=>[D.countries[r.country].name,r.warehouse||'—',r.date||'Por programar',r.customer,r.order+' / '+r.line,r.material,qtyLabel(r.quantity,r.unit)])));if(items.length>15)$('review').append(el('p','Mostrando las primeras 15 de '+items.length+' líneas.','note'))}
 if(!errs.length&&items.length){
   const confirm=el('button','Guardar en Jamaica','primary');confirm.onclick=async()=>{
     if(!pending||pending.errors.length)return;
     const actual=pending.stage;confirm.disabled=true;
     try{
       await writeRemote('import',actual);
       const dated=actual.find(r=>r.date);if(dated)setWeek(dated.date);
       await refreshRemote();
       if(revision!==null)words($('message'),actual.length+' líneas guardadas en Jamaica. RD no cambió.');
     }catch(err){words($('message'),err.message);confirm.disabled=false;}
   };
   $('review').append(confirm);
 }
 discardReview();
}
function clearPreview(){pending=null;$('review').hidden=true;}
function discardReview(){const cancel=el('button','Descartar revisión','outline');cancel.type='button';cancel.onclick=()=>{if(!writing)clearPreview();};$('review').append(cancel);}
$('load-mode').onchange=()=>{
 clearPreview();
 const control=$('load-mode').value==='control';
 $('control-date-wrap').hidden=!control;
 words($('mode-note'),control?'Actualiza cantidades JM500, sin mover pedidos ni cambiar RD.':'Agrega pedidos de Jamaica al calendario.');
};
$('control-date').onchange=clearPreview;
$('control-date').max=D.today(D.countries.JM.tz);
function showControlReview(result){
 pending=result;const panel=$('review');panel.hidden=false;
 panel.replaceChildren(el('h3',result.rows.length+' líneas JM500 para actualizar'),el('p','Fecha del control: '+(result.date||'sin confirmar')),el('p',result.ignored+' filas de otros almacenes omitidas. RD y la programación no cambian.'));
 const notices=[...result.errors,...result.warnings];
 if(notices.length){const ul=el('ul',undefined,'issues');ul.append(...notices.map(n=>el('li',n)));panel.append(ul);}
 if(result.rows.length)panel.append(table(['Pedido / línea','Material','Pendiente anterior','Entregado acumulado según SAP','Pendiente actual'],result.rows.map(({row:r,oldPending,newPending})=>[
  r.order+' / '+r.line,r.material,qtyOrUnknown(oldPending,r.unit),qtyOrUnknown(r.delivered,r.unit),qtyOrUnknown(newPending,r.unit)
 ])));
 if(result.errors.length){panel.append(el('p','No se cambió ningún registro.','note'));discardReview();return;}
 const b=el('button','Aplicar control de Jamaica','primary');b.type='button';b.onclick=async()=>{
   if(pending!==result||busy)return;b.disabled=true;
   try{
     await writeRemote('control',result.rows.map(x=>x.row),result.date);
     await refreshRemote();
     if(revision!==null)words($('message'),result.rows.length+' líneas de Jamaica actualizadas. La programación no cambió.');
   }catch(err){words($('message'),err.message);b.disabled=false;}
 };panel.append(b);discardReview();
}
$('file').onchange=async e=>{
 if(readOnly())return;
 const file=e.target.files[0];e.target.value='';if(!file||revision===null||busy)return;
 const mode=$('load-mode').value,startRev=revision;let date=$('control-date').value;
 parsing=true;$('file').disabled=true;pending=null;$('review').hidden=true;words($('message'),'Leyendo archivo en este navegador…');
 try{if(file.size>8*1024*1024)throw Error('El máximo para esta vista previa es 8 MB.');const buf=await file.arrayBuffer();
 if(!/\.(?:xlsx?|xml)$/i.test(file.name))throw Error('Selecciona la exportación SAP en formato XML, XLS o XLSX.');
 const sheets=workbook(buf);
 if(!sheets.some(sh=>SAP.find(sh.rows)>=0))throw Error('Este archivo no tiene la estructura de pedidos SAP.');
 if(startRev!==revision||mode!==$('load-mode').value||(mode==='control'&&date!==$('control-date').value))throw Error('La vista cambió. Selecciona otra vez el archivo.');
 const parsed=SAP.parse(sheets,mode);
 if(mode==='control'){
   const reportedDates=[...new Set(sheets.map(sh=>SAP.exportDate(sh.rows)).filter(Boolean))];
   if(!date&&reportedDates.length===1){date=reportedDates[0];$('control-date').value=date;}
   showControlReview(C.preview(parsed,rows,date,lastControlDate,D.today(D.countries.JM.tz)));
 }else showReview(parsed);
 words($('message'),'');
 }catch(err){words($('message'),err?.message||'No se pudo leer el archivo.');}
 finally{parsing=false;$('file').disabled=false}
};
window.TMSDispatchRefreshMode();
render();
refreshRemote();
