(function(root,f){const api=f(typeof module==='object'&&module.exports?require('./domain.js'):root.Dispatch);if(typeof module==='object'&&module.exports)module.exports=api;else root.JamaicaControl=api})(globalThis,function(D){'use strict';
const pending=r=>r.sourcePending??(r.delivered==null?null:r.quantity-r.delivered);
function preview(parsed,planned,date,lastDate,today){
 const errors=[...parsed.errors],rows=[],warnings=[];let deliveryUnknown=0;
 if(!D.day(date)||date>today||date<(lastDate||''))errors.push('Selecciona una fecha de control válida y no anterior al último control guardado.');
 const known=new Map(planned.map(r=>[D.key(r),r]));
 if(!known.size)errors.push('Primero carga la Programación de Jamaica.');
 for(const r of parsed.stage){
   const old=known.get(D.key(r)),label=r.order+' / '+r.line+' · '+r.material;
   if(!old){warnings.push(label+': no está en la programación. No se modificará.');continue;}
   if(r.quantity!==old.quantity||(old.unit&&r.unit&&D.norm(old.unit)!==D.norm(r.unit))){
      errors.push(label+': cambió la cantidad solicitada o su unidad. Revisa la programación antes de aplicar el control.');continue;
   }
   if(r.sourcePending==null&&r.delivered==null){warnings.push(label+': sin cantidades explícitas de entrega ni pendiente. No se modificará.');continue;}
   const lastConfirmed=old.lastConfirmedDelivered??old.delivered;
   if(old.controlDate&&r.delivered!=null&&lastConfirmed!=null&&r.delivered<lastConfirmed){
      errors.push(label+': el entregado acumulado bajaría. Revisa el dato de SAP.');continue;
   }
   const oldPending=old.controlDate===date?old.previousPending??null:pending(old);
   if(r.delivered==null)deliveryUnknown++;
   rows.push({row:r,oldPending,newPending:pending(r)});
 }
 if(!rows.length&&!errors.length)errors.push('No hay líneas de la programación con cantidades de control para actualizar.');
 if(deliveryUnknown)warnings.push(deliveryUnknown+' líneas no informan cantidad entregada. Se actualizará su pendiente y la entrega quedará por verificar.');
 return {rows,errors,warnings,date,ignored:parsed.ignored};
}
return {preview,pending};
});
