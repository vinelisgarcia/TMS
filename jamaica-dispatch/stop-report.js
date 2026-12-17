(function(root,make){const api=make();if(typeof module==='object'&&module.exports)module.exports=api;else root.JamaicaStopReport=api;})(globalThis,function(){
'use strict';
const s=x=>String(x??'').trim(),escape=x=>s(x).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const n=x=>typeof x==='number'&&Number.isFinite(x)&&x>=0?x:null;
const f=new Intl.NumberFormat('es-DO',{maximumFractionDigits:6});
const fmt=(v,u)=>v===null?'Sin confirmar':f.format(v)+(u?' '+u:'');
const date=x=>/^\d{4}-\d{2}-\d{2}$/.test(s(x))?s(x).split('-').reverse().join('/'):'';
const headers=['Pedido / línea','Material','Previsto','Entregado acumulado','Pendiente anterior','Pendiente actual','Control SAP','Envío planificado'];
function build(stop,{transit=[],transitStatus,status}={}){
 if(!stop?.lines?.length)throw Error('Selecciona una ficha con pedidos.');
 const first=stop.lines[0];
 if(stop.lines.some(row=>row.country!=='JM'||row.warehouse!=='JM500'||row.customerId!==first.customerId||['date','route','truck','trip','address'].some(k=>s(row[k])!==s(stop[k]))))throw Error('Las líneas no corresponden a la ficha de Jamaica.');
 const lines=stop.lines.map(r=>{
   const prev=n(r.previousPending),delivered=n(r.delivered),planned=n(r.quantity),pending=r.needsReview?null:n(r.sourcePending)??(planned!==null&&delivered!==null?n(planned-delivered):null);
   return [s(r.order)+' / '+s(r.line),s(r.material),fmt(planned,r.unit),fmt(delivered,r.unit),fmt(prev,r.unit),fmt(pending,r.unit),date(r.controlDate)||'Sin control',date(r.shipDate)||'No informado'];
 });
 const matches=new Set(stop.lines.map(r=>s(r.material).toUpperCase()));
 return {customer:s(stop.customer),customerId:s(first.customerId),address:s(stop.address),route:s(stop.route),truck:s(stop.truck),trip:s(stop.trip),date:date(stop.date),status:s(status),orders:new Set(stop.lines.map(r=>r.order)).size,lines,transit:transit.filter(row=>matches.has(s(row.material).toUpperCase())).map(row=>[row.material,row.invoice||'Sin factura',date(row.eta)||'Sin ETA',row.scope||'Por verificar',row.unit||'Unidad por confirmar']),transitStatus:s(transitStatus),issued:new Intl.DateTimeFormat('es-DO',{dateStyle:'short',timeStyle:'short',timeZone:'America/Jamaica'}).format(new Date())};
}
const table=(cols,rows)=>'<table><thead><tr>'+cols.map(x=>'<th scope="col">'+escape(x)+'</th>').join('')+'</tr></thead><tbody>'+rows.map(row=>'<tr>'+row.map((x,i)=>'<td data-label="'+escape(cols[i])+'">'+escape(x)+'</td>').join('')+'</tr>').join('')+'</tbody></table>';
function render(r){
 const meta=[['Entrega',r.date||'Por programar'],['Ruta',r.route||'Por asignar'],['Camión',r.truck||'Sin asignar'],['Viaje',r.trip||'No informado'],['Estado',r.status],['Pedidos / líneas',r.orders+' / '+r.lines.length]];
 return '<article class="jm-r"><header><p>HOSPITALITY BY ÁLVAREZ · JAMAICA</p><h1>Reporte ejecutivo de despacho</h1><h2>'+escape(r.customer)+'</h2><p>'+escape([r.customerId,r.address].filter(Boolean).join(' · '))+'</p></header><dl>'+meta.map(([k,v])=>'<div><dt>'+escape(k)+'</dt><dd>'+escape(v)+'</dd></div>').join('')+'</dl><h3>Qué se despacha</h3>'+table(headers,r.lines)+'<h3>Materiales en tránsito</h3><p>'+escape(r.transitStatus)+'</p>'+(r.transit.length?table(['Material','Factura','ETA','Asignación','Unidad'],r.transit)+'<p>Coincidencias informativas: no implican disponibilidad ni reserva.</p>':'')+'<footer>Emitido '+escape(r.issued)+' · Hora local de Kingston</footer></article>';
}
const css='body{font:16px system-ui,sans-serif;color:#14263d;margin:16px}header{background:#103358;color:#fff;padding:1rem;border-radius:.7rem}header>*{margin:.25rem 0}dl{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,8em),1fr));gap:.6rem}dl>div{padding:.65rem;background:#eff5fb;border-radius:.45rem}dd{margin:.25rem 0;font-weight:bold}table{width:100%;border-collapse:collapse;overflow-wrap:anywhere}th,td{text-align:left;padding:.45rem;border-bottom:1px solid #cad8e6;vertical-align:top}th{background:#edf3fa}footer{margin-top:1.2rem;color:#415369}button{font:inherit;padding:.6rem;margin-bottom:.8rem}@media screen and (max-width:680px){table,tbody,tr{display:block}thead{position:absolute;width:1px;height:1px;clip-path:inset(50%);overflow:hidden}tr{border:1px solid #cad8e6;margin:.4rem 0;border-radius:.4rem}td{display:grid;grid-template-columns:1fr 1fr;gap:.4rem}td::before{content:attr(data-label);font-weight:bold}}@media print{button{display:none}header{background:#fff;color:#14263d;border-bottom:2px solid #103358}table{font-size:9pt}thead{display:table-header-group}tr{break-inside:avoid}h3{break-after:avoid}@page{margin:14mm}}';
function print(r){
 const w=window.open('','_blank');
 if(!w)throw Error('Permite ventanas emergentes para imprimir o guardar el PDF.');
 try{w.opener=null;const doc=w.document;doc.open();doc.write('<!doctype html><html lang="es"><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Reporte ejecutivo · Jamaica</title><style>'+css+'</style><body><button type="button">Imprimir / Guardar PDF</button>'+render(r)+'</body></html>');doc.close();doc.querySelector('button').onclick=()=>w.print();}catch(error){w.close();throw error;}
}
return Object.freeze({build,render,print,styles:css});
});
