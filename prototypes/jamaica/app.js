'use strict';
const D=Dispatch, SAP=SapOrders, $=id=>document.getElementById(id), fmt=new Intl.NumberFormat('es-DO',{maximumFractionDigits:3});
const display=(iso,options)=>new Intl.DateTimeFormat('es-DO',{...options,timeZone:'UTC'}).format(new Date(iso+'T12:00:00Z'));
const words=(el,s)=>{el.textContent=s;return el};
const el=(tag,value,cls)=>{const a=document.createElement(tag);if(value!==undefined)a.textContent=value;if(cls)a.className=cls;return a};
const titles=['País de despacho','Fecha de despacho','Cliente final','Dirección de entrega','Pedido','Línea','Material','Cantidad','Unidad','Entregado','Ruta','Camión','Viaje'];
let active='JM', pending=null, selected=Object.fromEntries(Object.keys(D.countries).map(k=>[k,D.monday(D.today(D.countries[k].tz))]));
function demo(m){
 const d=selected[m];
 function row(offset,customer,address,order,line,sku,quantity,delivered,route,truck){return [m,D.shift(d,offset),customer,address,order,line,sku,quantity,'UND',delivered,route,truck,'1']}
 return m==='JM'?[row(0,'Hotel Horizonte (demo)','Kingston · Recepción central','JM-101','01','DEMO-001',24,18,'Kingston centro','JM-01'),row(0,'Hotel Horizonte (demo)','Kingston · Recepción central','JM-101','02','DEMO-004',6,6,'Kingston centro','JM-01'),row(2,'Bahía Norte (demo)','Montego Bay · Muelle 2','JM-102','01','DEMO-002',12,null,'Costa norte','JM-02'),row(4,'Casa Palma (demo)','Ocho Ríos · Recepción','JM-103','01','DEMO-003',8,0,'','')]:[row(1,'Hotel Brisa (demo)','Santo Domingo · Recepción','RD-101','01','DEMO-001',10,10,'Distrito Nacional','RD-01'),row(3,'Costa Clara (demo)','Bávaro · Recepción','RD-102','01','DEMO-002',16,null,'Bávaro','RD-02')];
}
let rows=D.parse([{name:'Despatch',rows:[titles,...demo('JM'),...demo('DO')]}]).stage;
function groupRows(source){
 const map=new Map();
 for(const r of source){const key=JSON.stringify([r.date,r.route,r.truck,r.trip,r.customerId||r.customer,r.address]);if(!map.has(key))map.set(key,{date:r.date,route:r.route,truck:r.truck,trip:r.trip,customer:r.customer,address:r.address,lines:[]});map.get(key).lines.push(r)}
 return [...map.values()].sort((a,b)=>a.customer.localeCompare(b.customer,'es'));
}
function groupStatus(g){
 if(g.lines.every(r=>r.delivered===r.quantity))return 'Entregado';
 if(g.lines.some(r=>r.delivered>0))return g.lines.some(r=>r.delivered!==null&&r.delivered<r.quantity)?'Entregado parcial':'Por confirmar';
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
function open(g){
 words($('detail-kicker'),D.countries[active].name+' · '+(g.date?display(g.date,{weekday:'long',day:'numeric',month:'long'}):'Por programar'));
 words($('detail-title'),g.customer);
 $('detail-data').replaceChildren(el('p',g.address||'Dirección no informada'),el('p',[g.route||'Ruta por asignar',g.truck,g.trip&&'Viaje '+g.trip].filter(Boolean).join(' · ')),pill(groupStatus(g)),table(['Pedido / línea','Material','Previsto','Entregado','Pendiente'],g.lines.map(r=>[r.order+' / '+r.line,r.material,qtyLabel(r.quantity,r.unit),r.delivered===null?'Sin confirmar':qtyLabel(r.delivered,r.unit),r.sourcePending!=null?qtyLabel(r.sourcePending,r.unit):r.delivered===null?'Sin confirmar':qtyLabel(r.quantity-r.delivered,r.unit)])));
 $('detail').showModal();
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
function pdfGrid(items){
 const lines=[];
 for(const i of items){const [,,,,x,y]=i.transform;const found=lines.find(l=>Math.abs(l.y-y)<=2);if(found)found.items.push({x,t:i.str,w:i.width||0});else lines.push({y,items:[{x,t:i.str,w:i.width||0}]})}
 return lines.sort((a,b)=>b.y-a.y).map(l=>l.items.sort((a,b)=>a.x-b.x));
}
async function readPdf(buffer){
 const pdfjs=await import('./vendor/pdfjs-6.5.438.min.mjs');
 pdfjs.GlobalWorkerOptions.workerSrc=new URL('./vendor/pdfjs-worker-6.5.438.min.mjs',location.href).href;
 const task=pdfjs.getDocument({data:buffer,isEvalSupported:false,disableFontFace:true,useSystemFonts:false});
 try{
   const pdf=await task.promise;
   if(pdf.numPages>25)throw Error('El PDF supera 25 páginas. Divídelo antes de cargarlo.');
   const tables=[];
   for(let n=1;n<=pdf.numPages;n++){
     const p=await pdf.getPage(n),t=await p.getTextContent(),lines=pdfGrid(t.items.filter(x=>x.str?.trim()));
     const idx=lines.findIndex(l=>['country',...D.required].every(k=>l.some(i=>D.col[k].includes(D.norm(i.t)))));
     if(idx<0)throw Error('Página '+n+': no se detectó la tabla de despacho. El PDF debe ser de texto, no escaneado, y repetir sus encabezados en cada página. Utiliza el Excel si el formato es distinto.');
     const columns=lines[idx].filter(i=>Object.values(D.col).some(a=>a.includes(D.norm(i.t))));
     const rows=[columns.map(i=>i.t)];
     for(const l of lines.slice(idx+1)){
       const joined=l.map(i=>i.t).join(' ').trim();
       if(!joined||/^Página \d+(?:\s+(?:de|\/)\s*\d+)?$/i.test(joined))continue;
       const record=columns.map(()=>[]);
       for(const i of l){let k=-1;for(let j=0;j<columns.length;j++)if(i.x>=columns[j].x-2)k=j;if(k<0)throw Error('Página '+n+': columna o texto fuera del formato de despacho.');record[k].push(i.t)}
       rows.push(record.map(a=>a.join(' ').trim()))
     }
     tables.push({name:'PDF · página '+n,rows});
   }
   return tables;
 } finally {await task.destroy().catch(()=>{})}
}
function workbook(buf){
 const w=XLSX.read(buf,{type:'array',cellDates:true});return w.SheetNames.map(name=>{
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
 const summary=el('h3',items.length+' líneas de despacho para revisar');
 const count=el('p',['JM','DO'].map(k=>D.countries[k].name+': '+items.filter(r=>r.country===k).length).join(' · '));
 $('review').replaceChildren(summary,count);
 if(errs.length){const ul=el('ul',undefined,'issues');ul.append(...errs.slice(0,8).map(x=>el('li',x)));if(errs.length>8)ul.append(el('li','Y '+(errs.length-8)+' incidencias más.'));$('review').append(ul,el('p','No se agregará ninguna fila hasta corregir el archivo.','note'))}
 if(items.length){$('review').append(table(['País','Almacén','Fecha','Cliente final','Pedido','Material','Cantidad'],items.slice(0,15).map(r=>[D.countries[r.country].name,r.warehouse||'—',r.date||'Por programar',r.customer,r.order+' / '+r.line,r.material,qtyLabel(r.quantity,r.unit)])));if(items.length>15)$('review').append(el('p','Mostrando las primeras 15 de '+items.length+' líneas.','note'))}
 if(!errs.length&&items.length){
   const confirm=el('button','Aplicar en la vista previa','primary');confirm.onclick=()=>{
     if(!pending||pending.errors.length)return;
     const actual=pending.stage;rows=D.merge(rows.filter(r=>!r.material.startsWith('DEMO-')),actual);
     const here=actual.find(r=>r.country===active)||actual[0];active=here.country;
     for(const k of Object.keys(D.countries)){const first=actual.find(r=>r.country===k&&r.date);if(first)selected[k]=D.monday(first.date)}
     $('review').hidden=true;pending=null;words($('message'),actual.length+' líneas aplicadas solo a esta pestaña.');render();
   };
   $('review').append(confirm);
 }
}
$('file').onchange=async e=>{
 const file=e.target.files[0];e.target.value='';if(!file)return;
 $('file').disabled=true;pending=null;$('review').hidden=true;words($('message'),'Leyendo archivo en este navegador…');
 try{if(file.size>8*1024*1024)throw Error('El máximo para esta vista previa es 8 MB.');const buf=await file.arrayBuffer();
 const sheets=/\.pdf$/i.test(file.name)?await readPdf(buf):/\.xlsx?$/i.test(file.name)?workbook(buf):(()=>{throw Error('Elige un Excel o PDF en el formato de ejemplo.')})();
 const isSap=sheets.some(sh=>SAP.find(sh.rows)>=0);
 showReview(isSap?SAP.parse(sheets,{nonJmAreRd:$('rd-confirm').checked}):D.parse(sheets));words($('message'),'');
 }catch(err){words($('message'),err?.message||'No se pudo leer el archivo.');}
 finally{$('file').disabled=false}
};
render();
