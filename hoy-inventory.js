(function () {
  'use strict';
  const mounts=new WeakMap();
  const sources=[
    {id:'showroom', label:'Showroom', rpc:'tms_showroom_get_snapshot', table:'tms_showroom_state', domain:'ShowroomDomain'},
    {id:'inventario', label:'CT vs. AD', rpc:'tms_inventory_get_snapshot', table:'tms_inventory_state', domain:'InventoryDomain'}
  ];
  const can=id=>!!window.TMSAuditCore?.hasPermission(id,'ver');
  const client=()=>typeof SB!=='undefined'?SB:window.SB;
  const number=new Intl.NumberFormat('es-DO');
  const pretty=value=>/^\d{4}-\d{2}-\d{2}$/.test(value||'')?value.split('-').reverse().join('/'):'';
  function measure(source,payload){
    if(!payload?.sources)return {text:'Sin comparación disponible'};
    const ct=payload.sources.ct,ad=payload.sources.ad;
    if(!ct||!ad)return {text:'Falta una fuente para comparar'};
    const both=window[source.domain]?.compare?.(ct,ad);
    if(!both?.ready||!Number.isSafeInteger(both.summary?.differences))return {text:'Sin comparación válida'};
    const summary=both.summary;
    const total=source.id==='showroom'?summary.differences:summary.differences-summary.unitConflicts;
    if(!Number.isSafeInteger(total)||total<0)return {text:'Sin comparación válida'};
    const cuts=[...new Set([pretty(ct.asOf),pretty(ad.asOf)].filter(Boolean))];
    const uncertain=source.id==='showroom'?summary.notCounted:summary.unitConflicts;
    const sourceInfo=cuts.length===2?'Cortes distintos: '+cuts.join(' / '):cuts.length===1?'Corte: '+cuts[0]:'';
    const note=uncertain>0 ? number.format(uncertain)+(source.id==='showroom'?' sin conteo':' con unidad por revisar'):'';
    return {total, meta:[sourceInfo,note].filter(Boolean).join(' · ')};
  }
  function mount(node,{market='DO'}={}){
    if(!node)return;
    unmount(node);
    const state={results:new Map(),requests:new Map(),started:new Set(),stopped:false,observer:null,sub:null};
    mounts.set(node,state);
    const add=(parent,tag,txt,cls)=>{
      const el=document.createElement(tag);
      if(cls)el.className=cls;
      if(txt)el.textContent=txt;
      parent.appendChild(el);
      return el;
    };
    const valid=()=>!state.stopped&&node.isConnected;
    let lastPaint = null;
    function paint(){
      if(!valid())return;
      const mark=JSON.stringify([market,sources.map(s=>[can(s.id),state.results.get(s.id)])]);
      if(mark===lastPaint)return;
      lastPaint=mark;
      node.replaceChildren();
      if(market!=='DO'){add(node,'p','No hay conciliación de inventario disponible para Jamaica.');return;}
      const allowed=sources.filter(s=>can(s.id));
      if(!allowed.length){add(node,'p','Inventario no disponible para tu perfil.');return;}
      const max=Math.max(1,...allowed.map(s=>state.results.get(s.id)?.total||0));
      for(const s of allowed){
        const value=state.results.get(s.id);
        const row=add(node,'div',null,'hoy-inventory-row');
        const line=add(row,'div',null,'hoy-inventory-label');
        add(line,'strong',s.label);
        if(!Number.isSafeInteger(value?.total)){add(row,'small',value?.text||'Consultando diferencias…');continue;}
        add(line,'span',number.format(value.total)+' '+(value.total===1?'material':'materiales'));
        const track=add(row,'div',null,'hoy-inventory-track');track.setAttribute('aria-hidden','true');
        const fill=add(track,'span');fill.style.width=(100*value.total/max)+'%';
        if(value.meta)add(row,'small',value.meta);
      }
    }
    function stopRequest(s){
      const pending=state.requests.get(s.id);
      pending?.controller.abort();clearTimeout(pending?.timer);
      state.requests.delete(s.id);
    }
    function start(s){
      const sb=client(); if(!sb?.rpc)return;
      state.started.add(s.id);
      const controller=new AbortController();
      const key={controller};
      state.requests.set(s.id,key);
      const current=()=>valid()&&state.requests.get(s.id)===key&&can(s.id);
      key.timer=setTimeout(()=>{
        if(!current())return;
        stopRequest(s);state.results.set(s.id,{text:'No se pudo consultar el inventario'});paint();
      },10000);
      Promise.resolve().then(async()=>{
        if(!current())return;
        let request=sb.rpc(s.rpc,{p_known_revision:null});
        if(typeof request?.abortSignal==='function')request=request.abortSignal(controller.signal);
        const result=await request;
        if(!current())return;
        const data=result?.data, payload=data?.tables?.[s.table]?.[0]?.payload;
        if(result?.error || !data || !Number.isSafeInteger(Number(data.revision)) || data.revision==null || !payload)
          throw Error('No se recibió el inventario compartido.');
        state.results.set(s.id,measure(s,payload));
        paint();
      }).catch(()=>{
        if(!current())return;
        state.results.set(s.id,{text:'No se pudo consultar el inventario'});paint();
      }).finally(()=>{if(state.requests.get(s.id)===key)stopRequest(s);});
    }
    function refresh(){
      if(!valid())return;
      for(const s of sources)if(!can(s.id)){stopRequest(s);state.started.delete(s.id);state.results.delete(s.id);}
      paint();
      if(market!=='DO')return;
      // Don't add large inventory reads to sign-in or the initial shared-route load.
      const badge=document.getElementById('tmsSyncBadge');
      if(badge?.textContent?.trim()!=='Sincronizado'||!/^Versión compartida \d+$/.test(badge.title||''))return;
      for(const s of sources)if(can(s.id)&&!state.started.has(s.id))start(s);
    }
    state.stop=()=>{state.stopped=true;state.observer?.disconnect();state.sub?.unsubscribe?.();window.removeEventListener('tms-permissions-changed',refresh);for(const s of sources)stopRequest(s);state.results.clear();};
    window.addEventListener('tms-permissions-changed',refresh);
    const header=document.getElementById('appHeader');
    if(header&&typeof MutationObserver==='function'){
      state.observer=new MutationObserver(refresh);
      state.observer.observe(header,{subtree:true,childList:true,characterData:true,attributes:true,attributeFilter:['title']});
    }
    const sub=client()?.auth?.onAuthStateChange?.(event=>{if(event==='SIGNED_OUT'){unmount(node);node.replaceChildren();}});
    state.sub=sub?.data?.subscription;
    refresh();
  }
  function unmount(node){const request=mounts.get(node);request?.stop();mounts.delete(node);}
  window.TMSHoyInventory=Object.freeze({mount,unmount});
})();
