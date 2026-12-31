/* Presentation-only: identify real scroll tables, not card grids or checkboxes. */
(function(){
 'use strict';
 let scheduled=false;
 const mq=matchMedia('(max-width:780px)');
 // Explicit allowlist of static explanations. Never collapse errors, sync state,
 // action controls, dynamic data, or unrecognised messages.
 function helpLabel(node){
  const t=node.textContent.trim().replace(/\s+/g,' ');
  if(node.matches('.inv-notice')&&t.startsWith('Los reportes cambiaron. Este ciclo conserva sus referencias originales.'))
   return {label:'Ciclo de otro corte',kind:'warning'};
  if(node.matches('.inv-notice')&&t.startsWith('Este ciclo conserva los tops anteriores'))
   return {label:'Criterio anterior',kind:'warning'};
  if(node.matches('.inv-muted')&&/^\d+ artículos obligatorios pendientes de completar o procesar\. Las referencias se conservan/.test(t))
   return {label:t.split('. Las referencias')[0],kind:'progress'};
  if(node.matches('.inv-muted')&&(
    t.startsWith('Los artículos proceden de ')||
    t.startsWith('El guiado ordena los materiales; puedes contar')||
    t.startsWith('Cada caja se suma. No se compara el total')||
    t.startsWith('Las referencias se conservan aunque cambien los reportes')))
   return {label:'Información',kind:'info'};
  if(node.matches('.config-help-note')&&t.startsWith('Aquí se crean rutas, días de operación y costos.'))
   return {label:'Información sobre rutas',kind:'info'};
  if(node.matches('.access-permission-help')&&t.startsWith('Ver permite consultar. Editar permite modificar.'))
   return {label:'Información sobre permisos',kind:'info'};
  return null;
 }
 function compactHelp(){
  if(!mq.matches){
   document.querySelectorAll('#content .tms-mobile-help').forEach(detail=>{
    const original=detail.querySelector(':scope > [data-mobile-help-original]');
    if(original){delete original.dataset.mobileHelpOriginal;detail.replaceWith(original);}
   });
   return;
  }
  for(const node of document.querySelectorAll('#content .view.active :is(.inv-notice,.inv-muted,.config-help-note,.access-permission-help)')){
   if(node.closest('details,[hidden],.inv-error,[role="alert"],[aria-live]')||
      node.querySelector('button,input,select,textarea,a,details,[role="alert"],[aria-live]')||
      !node.getClientRects().length)continue;
   const info=helpLabel(node);if(!info)continue;
   const detail=document.createElement('details'),summary=document.createElement('summary');
   detail.className='tms-mobile-help';detail.dataset.helpKind=info.kind;
   summary.textContent=info.label;
   summary.setAttribute('aria-label',info.label+'; ver detalles');
   node.before(detail);node.dataset.mobileHelpOriginal='';detail.append(summary,node);
  }
 }
 function inspect(){
  scheduled=false;
  compactHelp();
  for(const table of document.querySelectorAll('#content .view.active :is(.table-wrap,.commercial-table-wrap,.transit-table-wrap) > table')){
   const wrap=table.parentElement, head=table.tHead?.rows[0]?.cells[0];
   const label=(head?.textContent||'').trim().normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase();
   const explicit=/^(articulo|material|codigo|referencia|cliente|pedido|factura|contenedor|ubicacion)(\b|\s|\/)/.test(label+' ');
   const eligible=mq.matches&&explicit&&!!head&&!head.querySelector('input,button')&&
    !table.matches('.inv-catalog-table,.invmap-grid')&&!table.closest('#inventoryTraceBody,#inventoryCountMount[data-count-view="results"],#showroomCountMount,#showroomPhysicalLocations')&&
    getComputedStyle(table).display==='table'&&getComputedStyle(head).display==='table-cell'&&wrap.scrollWidth>wrap.clientWidth+2;
   table.classList.toggle('tms-mobile-identity-table',eligible);
   wrap.classList.toggle('tms-mobile-identity-wrap',eligible);
  }
 }
 function schedule(){if(!scheduled){scheduled=true;requestAnimationFrame(inspect)}}
 function init(){schedule();new MutationObserver(schedule).observe(document.getElementById('content'),{childList:true,subtree:true,characterData:true});window.addEventListener('resize',schedule);window.addEventListener('tms-permissions-changed',schedule);window.addEventListener('tms-country-context-changed',schedule);document.addEventListener('click',schedule,true)}
 if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',init);else init();
})();
