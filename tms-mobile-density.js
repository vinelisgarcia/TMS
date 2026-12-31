/* Presentation-only: identify real scroll tables, not card grids or checkboxes. */
(function(){
 'use strict';
 let scheduled=false;
 const mq=matchMedia('(max-width:780px)');
 function inspect(){
  scheduled=false;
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
