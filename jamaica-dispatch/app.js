'use strict';
const D=Dispatch, SAP=SapOrders, C=JamaicaControl, $=id=>document.getElementById(id), fmt=new Intl.NumberFormat('es-DO',{maximumFractionDigits:3});
const display=(iso,options)=>new Intl.DateTimeFormat('es-DO',{...options,timeZone:'UTC'}).format(new Date(iso+'T12:00:00Z'));
const words=(el,s)=>{el.textContent=s;return el};
const el=(tag,value,cls)=>{const a=document.createElement(tag);if(value!==undefined)a.textContent=value;if(cls)a.className=cls;return a};
const titles=['País de despacho','Fecha de despacho','Cliente final','Dirección de entrega','Pedido','Línea','Material','Cantidad','Unidad','Entregado','Ruta','Camión','Viaje'];
let active='JM', pending=null, selected=Object.fromEntries(Object.keys(D.countries).map(k=>[k,D.monday(D.today(D.countries[k].tz))]));
let rows=[], revision=null, busy=false, writing=false, parsing=false, lastControlDate=null;
function api(){return window.parent!==window?window.parent.TMSJamaicaDispatch:null}
const readOnly=()=>api()?.readOnly?.(window)===true;
window.TMSDispatchHasDraft=()=>!readOnly()&&(writing||parsing||!$('review').hidden||($('detail').open&&!$('edit-line').hidden));
window.TMSDispatchRefreshMode=()=>{
 const previous=document.documentElement.classList.contains('dispatch-readonly'), next=readOnly();
 document.documentElement.classList.toggle('dispatch-readonly',next);
 if(previous!==next&&$('detail').open)$('detail').close();
};
async function refreshRemote(){
 if(busy)return;
 busy=true;$('file').disabled=true;$('reload-jm').disabled=true;
 try{
   if(!api())throw Error('Abre este calendario desde Rutas → Calendario en el TMS.');
   const result=await api().read(window);
   if(!Number.isSafeInteger(result?.revision)||!Array.isArray(result?.rows))throw Error('No se recibió un calendario válido.');
   rows=result.rows;revision=result.revision;lastControlDate=result.controlDate||null;pending=null;$('review').hidden=true;
   words($('message'),'');render();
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
 for(const r of source){const key=JSON.stringify([r.date,r.route,r.truck,r.trip,r.customerId||r.customer,r.address]);if(!map.has(key))map.set(key,{date:r.date,route:r.route,truck:r.truck,trip:r.trip,customer:r.customer,address:r.address,lines:[]});map.get(key).lines.push(r)}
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
function open(g){
 words($('detail-kicker'),D.countries[active].name+' · '+(g.date?display(g.date,{weekday:'long',day:'numeric',month:'long'}):'Por programar'));
 words($('detail-title'),g.customer);
 $('edit-line').replaceChildren();$('edit-line').hidden=true;
 $('detail-data').replaceChildren(el('p',g.address||'Dirección no informada'),el('p',[g.route||'Ruta por asignar',g.truck,g.trip&&'Viaje '+g.trip].filter(Boolean).join(' · ')),pill(groupStatus(g)),table(['Pedido / línea','Material','Previsto','Entregado acumulado según SAP','Pendiente anterior','Pendiente actual','Fecha de control','Envío planificado'],g.lines.map(r=>[
   r.order+' / '+r.line,r.material,qtyLabel(r.quantity,r.unit),qtyOrUnknown(r.delivered,r.unit),
   qtyOrUnknown(r.previousPending,r.unit),qtyOrUnknown(C.pending(r),r.unit),r.controlDate||'Sin control',r.shipDate||'No informado'
 ])));
 if(!readOnly())for(const r of g.lines){
   const b=el('button','Programar '+r.order+' / '+r.line+' · '+r.material,'outline');
   b.addEventListener('click',()=>editLine(r));$('detail-data').append(b)
 }
 $('detail').showModal();
}
function editLine(r){
 if(readOnly())return;
 const box=$('edit-line');box.hidden=false;
 const title=el('h3','Programar '+r.order+' / '+r.line+' · '+r.material);
 const form=el('form');const schema=[['date','Fecha de entrega','date',10],['route','Ruta','text',80],['truck','Camión','text',32],['trip','Viaje','text',32]];
 const fields={};for(const [key,label,type,max] of schema){const l=el('label'),i=el('input');i.type=type;i.maxLength=max;i.value=r[key]||'';if(type==='date'){i.min='2020-01-01';i.max='2100-12-31';}l.append(el('span',label),i);form.append(l);fields[key]=i;}
 const save=el('button','Guardar programación','primary');save.type='submit';const msg=el('p');msg.setAttribute('role','status');form.append(save,msg);
 form.onsubmit=async e=>{e.preventDefault();save.disabled=true;try{
   const row=Object.fromEntries(Object.entries(fields).map(([k,i])=>[k,i.value.trim()]));
   if(row.date&&!D.day(row.date))throw Error('Revisa la fecha de entrega.');
   await writeRemote('schedule',[{country:'JM',warehouse:'JM500',customerId:r.customerId,order:r.order,line:r.line,material:r.material,...row}]);
   $('detail').close();if(row.date)selected.JM=D.monday(row.date);await refreshRemote();
   if(revision!==null)words($('message'),'Programación de Jamaica guardada.');
 }catch(err){words(msg,err.message);save.disabled=false;}};
 box.replaceChildren(title,form);fields.date.focus();
}
function showUnscheduled(){
 const set=groupRows(rows.filter(r=>r.country===active&&!r.date));
 const box=$('unscheduled');box.hidden=!set.length;box.replaceChildren();
 if(set.length){const list=el('div',undefined,'unplanned-list');for(const g of set){const b=el('button',g.customer+' · '+g.lines.length+' línea(s)','outline');b.onclick=()=>open(g);list.append(b)}box.append(el('h3','Por programar · '+set.length),el('p','Pedidos sin fecha de entrega en el archivo.','note'),list)}
}
function render(){
 const c=D.countries[active],dates=Array.from({length:7},(_,i)=>D.shift(selected[active],i));const matches=rows.filter(r=>r.country===active&&dates.includes(r.date)),groups=groupRows(matches);
 for(const b of document.querySelectorAll('[data-country]'))b.setAttribute('aria-pressed',String(b.dataset.country===active));
 words($('tz'),c.name+' · Hora local de '+c.city);
 words($('week'),display(dates[0],{day:'numeric',month:'short'})+' – '+display(dates[6],{day:'numeric',month:'short',year:'numeric'}));
 $('jump').value=dates[0];words($('stops'),groups.length);words($('routes'),new Set(groups.filter(g=>g.route).map(g=>JSON.stringify([g.date,g.route,g.truck,g.trip]))).size);words($('partial'),groups.filter(g=>groupStatus(g)==='Entregado parcial').length);
 $('calendar').replaceChildren(...dates.map(date=>{
   const dayGroups=groups.filter(g=>g.date===date),card=el('section',undefined,'day'+(dayGroups.length?' has-stops':''));
   const top=el('h3',undefined,'day-top'),time=el('time',display(date,{day:'2-digit',month:'2-digit'}));time.dateTime=date;
   top.append(el('span',display(date,{weekday:'short'})),time);const body=el('div',undefined,'day-body');
   if(!dayGroups.length)body.append(el('p','Sin despachos','muted'));
   for(const g of dayGroups){const b=el('button',undefined,'stop');b.type='button';b.append(el('strong',g.customer),el('small',[g.route||'Ruta por asignar',g.truck].filter(Boolean).join(' · ')),pill(groupStatus(g)));b.onclick=()=>open(g);body.append(b)}
   card.append(top,body);return card;
 }));
 showUnscheduled();
}
for(const b of document.querySelectorAll('[data-country]'))b.addEventListener('click',()=>{active=b.dataset.country;render()});
$('back').onclick=()=>{const next=D.shift(selected[active],-7);if(D.day(next))selected[active]=next;render()};
$('next').onclick=()=>{const next=D.shift(selected[active],7);if(D.day(next))selected[active]=next;render()};
$('today').onclick=()=>{selected[active]=D.monday(D.today(D.countries[active].tz));render()};
$('jump').onchange=e=>{if(D.day(e.target.value)){selected[active]=D.monday(e.target.value);render()}};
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
       const dated=actual.find(r=>r.date);if(dated)selected.JM=D.monday(dated.date);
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
