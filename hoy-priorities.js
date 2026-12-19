(function (root) {
  'use strict';
  const state = new WeakMap();
  const zone = 'America/Santo_Domingo';
  const labels = { pendiente: 'Pendiente', proceso: 'En proceso' };
  const inputDate = /^(\d{4})-(\d{2})-(\d{2})$/;
  const dayLength = 86400000;
  function civilOrdinal(day) {
    if (typeof day !== 'string' || !inputDate.test(day)) return null;
    const d = new Date(day+'T00:00:00Z');
    return Number.isFinite(+d) && d.toISOString().slice(0,10)===day ? +d/dayLength : null;
  }
  function dayForMarket(now = new Date()) {
    const parts = Object.fromEntries(new Intl.DateTimeFormat('en-CA',{timeZone:zone,year:'numeric',month:'2-digit',day:'2-digit'})
      .formatToParts(now).map(part=>[part.type,part.value]));
    return parts.year+'-'+parts.month+'-'+parts.day;
  }
  function selectForToday(rows,day) {
    const ordinal = civilOrdinal(day);
    if (ordinal===null || !Array.isArray(rows)) return [];
    return rows.flatMap((row,index)=>{
      const status = row?.estado;
      if (status !== 'proceso' && status !== 'pendiente') return [];
      const due = civilOrdinal(row.fecha);
      if (due !== null && due > ordinal) return [];
      const title = String(row.titulo||row.texto||'').trim() || 'Tarea sin título';
      const lateDays = due === null ? null : ordinal - due;
      return [{title, status, lateDays, order:Number.isFinite(row.orden)?row.orden:index}];
    }).sort((a,b)=>(b.lateDays??-1)-(a.lateDays??-1)||a.order-b.order||a.title.localeCompare(b.title,'es'));
  }
  function element(tag,text,cls) {
    const node = document.createElement(tag);
    if (text !== undefined) node.textContent = text;
    if (cls) node.className = cls;
    return node;
  }
  function mount(container,{market='DO'}={}) {
    if (!container) return;
    unmount(container);
    let previous='';
    let scheduled=false;
    const paint = view => {
      const signature = JSON.stringify(view);
      if (signature === previous) return;
      previous=signature;
      if (view.message) {
        const message = element('p',view.message,'hoy-priorities-note');
        message.setAttribute('role','status');
        container.replaceChildren(message);
        return;
      }
      const list = element('ul',undefined,'hoy-priorities-list');
      if (view.tasks.length > 3) {
        list.tabIndex=0;
        list.setAttribute('aria-label','Tareas abiertas. Desplázate para ver todas.');
      }
      for (const task of view.tasks) {
        const row = element('li',undefined,'hoy-priorities-row');
        const late = task.lateDays === null ? 'Sin fecha verificable' : task.lateDays === 0
          ? 'Sin atraso' : task.lateDays+' '+(task.lateDays === 1 ? 'día de atraso' : 'días de atraso');
        row.append(element('span',task.title,'hoy-priorities-title'),
          element('span',labels[task.status],'hoy-priorities-state hoy-priorities-'+task.status),
          element('span',late,'hoy-priorities-age '+(task.lateDays === null ? 'hoy-priorities-unknown' : task.lateDays > 0 ? 'hoy-priorities-late' : 'hoy-priorities-on-time')));
        list.append(row);
      }
      container.replaceChildren(list);
    };
    const read = () => {
      if (!container.isConnected) return;
      const country = root.TMSCountryContext;
      if (market !== 'DO' || (country?.allowed()===true&&country.get()!=='DO')) {
        paint({message:'No hay una fuente de prioridades para este país.'});
        return;
      }
      if (typeof APP === 'undefined' || !APP.currentUserProfile?.activo || root.TMSAuditCore?.hasPermission('prioridades','ver')!==true) {
        paint({message:'No tienes acceso a las prioridades.'});
        return;
      }
      const badge=document.getElementById('tmsSyncBadge');
      if (badge?.textContent?.trim()!=='Sincronizado'||!/^Versión compartida \d+$/.test(badge.title||'')) {
        const loading=!badge || ['Cargando datos compartidos…','Guardando…'].includes(badge.textContent.trim());
        paint({message:loading?'Consultando prioridades compartidas…':'Prioridades no disponibles hasta confirmar los datos compartidos.'});
        return;
      }
      if (!Array.isArray(APP.dailyPriorities)) {paint({message:'Prioridades no disponibles.'});return;}
      const tasks=selectForToday(APP.dailyPriorities,dayForMarket());
      if (!tasks.length) {paint({message:'No hay tareas pendientes ni en proceso para hoy.'});return;}
      paint({tasks});
    };
    const refresh=()=>{
      if(scheduled)return;
      scheduled=true;
      queueMicrotask(()=>{
        scheduled=false;
        if(state.has(container)) read();
      });
    };
    const header=document.getElementById('appHeader');
    let observer;
    if (header && typeof MutationObserver === 'function') {
      observer=new MutationObserver(refresh);
      observer.observe(header,{subtree:true,childList:true,characterData:true,attributes:true,attributeFilter:['title']});
    }
    const timer=root.setInterval(refresh,60000);
    root.addEventListener('tms-permissions-changed',refresh);
    root.addEventListener('tms-country-context-changed',refresh);
    document.addEventListener('visibilitychange',refresh);
    state.set(container,()=>{
      observer?.disconnect();
      root.clearInterval(timer);
      root.removeEventListener('tms-permissions-changed',refresh);
      root.removeEventListener('tms-country-context-changed',refresh);
      document.removeEventListener('visibilitychange',refresh);
      container.replaceChildren();
    });
    read();
  }
  function unmount(container) {
    const cleanup=state.get(container);
    if(!cleanup)return;
    state.delete(container);
    cleanup();
  }
  if (typeof module==='object' && module.exports) module.exports={selectForToday,civilOrdinal,dayForMarket};
  else root.TMSHoyPriorities=Object.freeze({mount,unmount});
})(typeof window==='object'?window:globalThis);
