(function () {
  'use strict';
  const instances = new WeakMap();
  const zones = {DO:'America/Santo_Domingo', JM:'America/Jamaica'};
  const fmt = new Intl.NumberFormat('es-DO');
  const day = (market,now=new Date()) => {
    const p = Object.fromEntries(new Intl.DateTimeFormat('en-CA',{timeZone:zones[market],year:'numeric',month:'2-digit',day:'2-digit'})
      .formatToParts(now).map(({type,value})=>[type,value]));
    return p.year+'-'+p.month+'-'+p.day;
  };
  const mayRead = () => window.TMSAuditCore?.hasPermission('calendario','ver') === true;
  const mayReadJM = () => mayRead() && window.TMSCountryContext?.allowed() === true && window.TMSCountryContext.get() === 'JM';
  const group = (source,key) => {
    const groups=new Map();
    for(const row of source){
      const id=key(row);
      if(!groups.has(id))groups.set(id,[]);
      groups.get(id).push(row);
    }
    return [...groups.values()];
  };
  const numeric = value => typeof value==='number' && Number.isFinite(value);
  function summarizeJM(rows,date) {
    const scheduled=rows.filter(r=>r?.country==='JM'&&r.warehouse==='JM500'&&r.date===date);
    const stops=group(scheduled,r=>JSON.stringify([r.route,r.truck,r.trip,r.customerId||r.customer,r.address]));
    let partial=0, unknown=0;
    for(const lines of stops){
      if(lines.some(r=>r.needsReview)){unknown++;continue;}
      if(lines.every(r=>numeric(r.delivered)&&numeric(r.quantity)&&r.delivered===r.quantity))continue;
      const balance=r=>numeric(r.sourcePending)?r.sourcePending:numeric(r.delivered)&&numeric(r.quantity)?r.quantity-r.delivered:null;
      if(lines.some(r=>numeric(r.delivered)&&r.delivered>0)&&lines.some(r=>balance(r)>0)){partial++;continue;}
      if(lines.some(r=>!numeric(r.delivered)||r.delivered>0))unknown++;
    }
    return {groups:stops.length,partial,unknown};
  }
  function summarizeRD(routes,date) {
    const groups=Object.values(routes?.[date]||{}).flat().filter(Boolean);
    const scopes=new Set(groups.flatMap(g=>Array.isArray(g.partialRouteScopes)?g.partialRouteScopes:[]));
    const unknown=groups.filter(g=>['Por confirmar','Por verificar','Sin confirmación'].includes(g.deliveryStatus)).length;
    return {groups:groups.length,partial:scopes.size,unknown};
  }
  function mount(container,{market='DO',dateNode,progressNode}={}) {
    market=market==='JM'?'JM':'DO';
    if(!container)return;
    let state=instances.get(container);
    if(!state){
      state={market,generation:0,jm:null,inFlight:false,scheduled:false};
      instances.set(container,state);
      const dateText=()=>day(state.market);
      const add=(parent,tag,label)=>{const node=document.createElement(tag);node.textContent=label;parent.appendChild(node);return node;};
      const paint=(status,dispatchEntries=[],progressEntries=[],source='')=>{
        const date=dateText();
        if(dateNode){
          dateNode.dateTime=date;
          dateNode.textContent=(state.market==='JM'?'Kingston':'Santo Domingo')+' · '
            +new Intl.DateTimeFormat('es-DO',{timeZone:zones[state.market],day:'numeric',month:'short',year:'numeric'}).format(new Date());
        }
        container.replaceChildren();
        add(container,'p',status);
        const addCounts=(target,entries)=>{
          if(!entries.length)return;
          const list=add(target,'ul','');
          for(const [label,number] of entries)add(list,'li',label+': '+fmt.format(number));
        };
        addCounts(container,dispatchEntries);
        if(progressNode){
          progressNode.replaceChildren();
          addCounts(progressNode,progressEntries);
          add(progressNode,'p',source||'Estado de entregas no disponible.');
        }
      };
      const requestJM=()=>{
        if(!mayReadJM()||state.inFlight||state.jm)return;
        if(typeof SB==='undefined'||!SB?.rpc){paint('Calendario de Jamaica no disponible.');return;}
        const generation=state.generation;
        state.inFlight=true;
        paint('Consultando el calendario de Jamaica…');
        let timer;
        const query=Promise.resolve().then(()=> {
          if(state.generation!==generation||!mayReadJM())return null;
          return SB.rpc('tms_jm_dispatch_read');
        });
        const timeout=new Promise((_,reject)=>{timer=setTimeout(()=>reject(new Error('Tiempo de espera agotado.')),9000);});
        Promise.race([query,timeout]).then(result=>{
          if(state.generation!==generation||!container.isConnected||!mayReadJM())return;
          state.inFlight=false;
          if(!result||result.error||!Array.isArray(result.data?.rows)||!Number.isSafeInteger(result.data.revision)){
            state.jm={error:true};
          }else{
            const date=dateText();
            state.jm={summary:summarizeJM(result.data.rows,date),date,control:result.data.controlDate||'',observed:new Intl.DateTimeFormat('es-JM',{timeZone:zones.JM,hour:'2-digit',minute:'2-digit'}).format(new Date())};
          }
          render();
        }).catch(()=>{
          if(state.generation!==generation||!container.isConnected||!mayReadJM())return;
          state.inFlight=false;state.jm={error:true};render();
        }).finally(()=>clearTimeout(timer));
      };
      const render=()=>{
        if(!container.isConnected){state.observer?.disconnect();return;}
        if(!mayRead()){
          if(state.jm||state.inFlight)reset();
          paint('No tienes acceso al calendario de despachos.');
          return;
        }
        if(state.market==='JM'){
          if(!mayReadJM()){
            if(state.jm||state.inFlight)reset();
            paint('Calendario de Jamaica no disponible para tu perfil.');
            return;
          }
          if(state.jm?.error){paint('No se pudo consultar el calendario de Jamaica. Puedes abrir el calendario para reintentar.');return;}
          if(state.jm?.date && state.jm.date!==dateText())reset();
          if(!state.jm){requestJM();return;}
          const s=state.jm.summary;
          paint(s.groups?'Despachos programados para hoy':'Sin despachos programados para hoy',
            (s.groups?[['Paradas programadas',s.groups]]:[]),
            [...(state.jm.control?[['Paradas con entrega parcial',s.partial]]:[]), ...(s.unknown?[['Paradas por confirmar o verificar',s.unknown]]:[])],
            (state.jm.control?'Último control SAP: '+state.jm.control:'Sin control diario confirmado; no se puede confirmar el estado de entrega.')+' · Consultado a las '+state.jm.observed+'.');
          return;
        }
        const badge=document.getElementById('tmsSyncBadge');
        if(badge?.textContent?.trim()!=='Sincronizado'||!/^Versión compartida \d+$/.test(badge.title||'')){
          const info=badge?.textContent?.trim();
          paint(info ? 'Resumen pendiente de datos compartidos. '+info : 'Esperando los datos compartidos.');
          return;
        }
        if(typeof APP==='undefined'||!APP.planLoaded){paint('No hay planificación SAP cargada.');return;}
        const s=summarizeRD(APP.rutas,dateText());
        const control=APP.controlLoaded&&APP.controlFecha;
        paint(s.groups?'Despachos programados para hoy':'Sin despachos programados para hoy',
          (s.groups?[['Grupos de entrega programados',s.groups]]:[]),
          [...(control?[['Rutas con entrega parcial',s.partial]]:[]), ...(s.unknown?[['Grupos por confirmar o verificar',s.unknown]]:[])],
          control?'Último control SAP: '+control:'Sin control diario confirmado; no se puede confirmar el estado de entrega.');
      };
      const reset=()=>{state.generation++;state.jm=null;state.inFlight=false;};
      state.refresh=render;
      state.reset=reset;
      let observedDay=dateText();
      state.dateTimer=setInterval(()=>{
        const currentDay=dateText();
        if(currentDay!==observedDay){observedDay=currentDay;render();}
      },60000);
      if(typeof MutationObserver==='function'){
        const header=document.getElementById('appHeader');
        if(header){
          state.observer=new MutationObserver(()=>{
            if(state.scheduled)return;
            state.scheduled=true;
            queueMicrotask(()=>{state.scheduled=false;render();});
          });
          state.observer.observe(header,{childList:true,subtree:true,characterData:true,attributes:true,attributeFilter:['title']});
        }
      }
    }
    if(state.market!==market){state.reset();state.market=market;}
    state.refresh();
  }
  function unmount(container) {
    const state=instances.get(container);
    if(!state)return;
    state.reset();state.observer?.disconnect();clearInterval(state.dateTimer);
    instances.delete(container);
    container.replaceChildren();
  }
  window.TMSToday=Object.freeze({mount,unmount});
})();
