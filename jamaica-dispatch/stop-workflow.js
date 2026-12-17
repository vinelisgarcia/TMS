(function(root,make){const api=make();if(typeof module==='object'&&module.exports)module.exports=api;else root.JamaicaStopWorkflow=api;})(globalThis,function(){
'use strict';
const label=v=>String(v??'').trim();
const exact=v=>label(v).normalize('NFC').replace(/\s+/g,' ').toUpperCase();
const pending=r=>r.needsReview?null:Number.isFinite(r.sourcePending)?r.sourcePending:Number.isFinite(r.delivered)&&Number.isFinite(r.quantity)?Math.max(0,r.quantity-r.delivered):null;
const isLine=r=>r?.country==='JM'&&r.warehouse==='JM500';
const active=r=>r?.pais==='JM'&&!r.accountedAt&&!r.receivedAt&&!['contabilizada','contabilizado','recibida','recibido'].includes(r.estado)&&Number(r.cantidad)>0;
const controlled=r=>!!(r.controlDate||r.needsReview||Number.isFinite(r.previousPending)||r.delivered>0||(!!r.date&&Number.isFinite(r.sourcePending)&&r.sourcePending<r.quantity));
const canMove=g=>!!(g?.lines?.length&&g.lines.every(r=>isLine(r)&&r.customerId&&r.order&&r.line&&r.material&&!controlled(r)));
function matchIndex(rows){
 const m=new Map();for(const row of rows||[]){if(!active(row)||!label(row.codigoMaterial))continue;const key=exact(row.codigoMaterial);if(!m.has(key))m.set(key,[]);m.get(key).push(row);}return m;
}
function inspect(stop,index){
 const found=new Map();
 for(const line of stop?.lines||[]){
  if(!isLine(line)||pending(line)===0||line.needsReview)continue;
  for(const item of index.get(exact(line.material))||[]){
   const assigned=exact(item.cliente), destination=exact(item.destino), order=exact(item.pedidoCliente);
   if(assigned&&assigned!==exact(line.customerId)&&assigned!==exact(line.customer))continue;
   if(destination&&destination!==exact(line.address))continue;
   if(order&&order!==exact(line.order))continue;
   const k=JSON.stringify([exact(line.material),exact(item.factura),label(item.eta),assigned,destination,order]);
   if(found.has(k))continue;
   const compatible=!!(label(item.unidad||item.unit)&&exact(item.unidad||item.unit)===exact(line.unit));
   const named=!!(assigned&&assigned===exact(line.customerId));
   found.set(k,{invoice:label(item.factura),eta:label(item.eta),material:label(line.material),order:label(item.pedidoCliente),line:'',scope:named?(destination?'Cliente y destino indicados':'Cliente indicado · destino sin asignar'):(assigned?'Nombre coincide · validar cliente':'Sin cliente asignado'),unit:compatible?'Unidad compatible':'Unidad por confirmar',note:'Coincidencia en tránsito, no reserva'});
  }
 }
 return [...found.values()].sort((a,b)=>(a.eta||'9999').localeCompare(b.eta||'9999')||a.material.localeCompare(b.material)||a.invoice.localeCompare(b.invoice));
}
return Object.freeze({pending,controlled,canMove,matchIndex,inspect});
});
