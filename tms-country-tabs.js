(function(){
'use strict';
function allowed(){
  return typeof APP==='object'&&APP.currentUserProfile?.rol==='Admin'&&APP.currentUserProfile?.activo!==false&&
    (APP.currentUserProfile?.email||'').trim().toLowerCase()==='vinelis.garcia@hbyalvarez.com';
}
const validMarket=value=>String(value||'').toUpperCase()==='JM'?'JM':'DO';
const selectedFromUrl=()=>{try{return new URL(location.href).searchParams.get('pais')}catch{return null}};
let preference=validMarket(selectedFromUrl()), wasAllowed=false;
const get=()=>allowed()?preference:'DO';
function notify(){window.dispatchEvent?.(new CustomEvent('tms-country-context-changed',{detail:{market:get(),allowed:allowed()}}));}
const canChange=()=>!(window.TMSIncidentLog?.hasDraft?.(document.getElementById('tmsIncidentLogMount')) || window.TMSAuditCore?.hasUnsubmittedDraft?.() || window.TMSJamaicaDispatch?.hasDraft?.() || window.TMSJamaicaImports?.hasDraft?.() || window.TMSJamaicaTransit?.busy?.() ||
  document.getElementById('transitFile')?.files?.length || document.getElementById('jmTransitEtaDialog')?.open ||
  document.getElementById('jmTransitNoteDialog')?.open);
function set(value){
  const next=validMarket(value);
  if(!allowed())return false;
  if(next===preference)return true;
  if(!canChange()){
    window.alert?.('Termina o cancela la edición antes de cambiar de país.');
    return false;
  }
  preference=next;
  try {
    const url=new URL(location.href);
    const module=url.searchParams.get('modulo');
    if(!module||module==='rutas'||module==='importaciones'||module==='comercial'||module==='hoy'){
      url.searchParams.set('pais',next);
      history.replaceState(history.state,'',url);
    }
  } catch {}
  notify();return true;
}
function accessRefresh(){
 const ok=allowed();
 if(ok===wasAllowed)return;
 if(!ok){
   preference='DO';
   try{
    const url=new URL(location.href);url.searchParams.delete('pais');
    history.replaceState(history.state,'',url);
   }catch{}
 }
 wasAllowed=ok;notify();
}
window.TMSCountryContext=Object.freeze({allowed,get,set,canChange});
function section(id,frameId,url,readRpc,saveRpc,viewId){
  const tabs=document.getElementById(id+'CountryTabs'),rd=document.getElementById(id+'PanelDO'),jm=document.getElementById(id+'PanelJM'),frame=document.getElementById(frameId),
    label=document.getElementById(id+'RDLocal');
  if(!tabs||!rd||!jm||!frame)return null;
  let current='DO';
  function updateDispatchClock() {
    if(id!=='dispatch'||!label) return;
    const jamaica=current==='JM';
    const time=new Intl.DateTimeFormat('es-DO',{timeZone:jamaica?'America/Jamaica':'America/Santo_Domingo',hour:'numeric',minute:'2-digit'}).format(new Date());
    label.textContent=`Hora local de ${jamaica?'Kingston':'Santo Domingo'} · ${time}`;
  }
  if(id==='dispatch')setInterval(updateDispatchClock,30000);
  const scopedMarket=get;
  const buttons=[...tabs.querySelectorAll('button[data-market]')];
  const commercial = () => id==='dispatch' && new URL(location.href).searchParams.get('modulo')==='comercial';
  const readOnly = (caller) => caller!==frame.contentWindow || commercial();
  function hasFrameDraft(){
    try { return !!(id==='dispatch' ? frame.contentWindow?.TMSDispatchHasDraft?.() : frame.contentWindow?.TMSJamaicaImportDraft?.()); }
    catch { return false; }
  }
  function select(market,load=true){
    current=market==='JM'&&allowed()?'JM':'DO';
    const changingDispatch = id==='dispatch' && (rd.hidden !== (current!=='DO'));
    rd.hidden=current!=='DO';jm.hidden=current!=='JM';
    if (id==='dispatch') {
      const rdTools=document.getElementById('dispatchToolbarDO'), jmTools=document.getElementById('dispatchToolbarJM');
      if(rdTools)rdTools.hidden=current!=='DO';
      if(jmTools)jmTools.hidden=current!=='JM';
      updateDispatchClock();
      if(changingDispatch)window.limpiarSeleccionCalendario?.();
    }
    for(const button of buttons)button.setAttribute('aria-pressed',String(button.dataset.market===current));
    if(current==='JM'&&load&&!frame.getAttribute('src'))frame.setAttribute('src',url);
    if(current==='JM')frame.contentWindow?.TMSDispatchRefreshMode?.();
  }
  for(const b of buttons)b.addEventListener('click',()=>{
    if(set(b.dataset.market))sync();
  });
  function active(){
    const node=document.getElementById(viewId);
    return !document.body?.classList?.contains('module-home')&&node?.classList?.contains('active');
  }
  function sync(){
    if(!allowed())return;
    const show=active();
    if(show)select(scopedMarket());
    else if(frame.getAttribute('src'))select(scopedMarket(),false);
  }
  window.addEventListener?.('tms-country-context-changed',sync);
  function refresh(){
    const ok=allowed();
    tabs.hidden=!ok;
    if(label&&id!=='dispatch')label.hidden=!ok;
    if(!ok){
      if(frame.getAttribute('src'))frame.removeAttribute('src');
      select('DO');
    }else sync();
  }
  async function request(caller,name,args){
    if(current!=='JM'||caller!==frame.contentWindow||!allowed()||typeof SB==='undefined')
      throw new Error('No tienes acceso a esta vista de Jamaica.');
    if (commercial() && name!==readRpc) throw new Error('Comercial Jamaica es de solo consulta.');
    const {data,error}=await SB.rpc(name,args||{});
    if(!allowed()||caller!==frame.contentWindow)throw new Error('Cambió el acceso a esta vista.');
    if(error)throw new Error(error.code==='40001'?'El registro cambió. Actualiza y revisa antes de volver a guardar.':error.message||'No se pudo conectar.');
    return data;
  }
  refresh();
  return {refresh,request,readOnly,hasFrameDraft,read:(caller)=>request(caller,readRpc),save:(caller,args)=>request(caller,saveRpc,args)};
}
const dispatch=section('dispatch','jmDispatchFrame','./jamaica-dispatch/?v=20261219-calendar-toolbar','tms_jm_dispatch_read','tms_jm_dispatch_save','calendario');
window.jmCalendarControl=(action,value)=>{
 const frame=document.getElementById('jmDispatchFrame');
 if(!allowed()||get()!=='JM')return;
 frame?.contentWindow?.TMSDispatchCalendarAction?.(action,value);
};
window.TMSDispatchCalendarToolbar=(caller,state)=>{
 const frame=document.getElementById('jmDispatchFrame');
 const controls=document.getElementById('dispatchToolbarJM');
 const select=document.getElementById('jmCalMonth');
 if(!allowed()||get()!=='JM'||frame?.contentWindow!==caller||!controls||!select||!Array.isArray(state?.options))return false;
 const mark=state.options.map(pair=>pair[0]).join('|');
 if(select.dataset.options!==mark) {
  select.replaceChildren(...state.options.map(([key,label])=>new Option(label,key)));
  select.dataset.options=mark;
 }
 select.value=state.month;
 const search=document.getElementById('jmCalSearch');
 if(search&&search.value!==state.search)search.value=state.search;
 const importMenu=document.getElementById('jmCalImport');
 if(importMenu)importMenu.hidden=state.readOnly;
 return true;
};
const imports=section('imports','jmImportsFrame','./jamaica-imports/?v=phase1-draft','tms_jm_imports_read','tms_jm_imports_save','importaciones');
window.TMSJamaicaDispatch=Object.freeze({
  refresh(){accessRefresh();dispatch?.refresh();imports?.refresh()},
  readOnly(caller){return dispatch?.readOnly(caller)!==false},
  hasDraft(){return !!dispatch?.hasFrameDraft()},
  read(caller){return dispatch.read(caller)},
  control(caller,expected,date,rows){return dispatch.request(caller,'tms_jm_dispatch_control',{p_expected_revision:expected,p_control_date:date,p_rows:rows})},
  save(caller,expected,op,rows){return dispatch.save(caller,{p_expected_revision:expected,p_operation:op,p_rows:rows})}
});
window.TMSJamaicaImports=Object.freeze({
  hasDraft(){return !!imports?.hasFrameDraft()},
  read(caller){return imports.read(caller)},
  save(caller,expected,rows){return imports.save(caller,{p_expected_revision:expected,p_rows:rows})}
});
window.addEventListener?.('beforeunload',event=>{
 if(window.TMSJamaicaDispatch.hasDraft() || window.TMSJamaicaImports.hasDraft()){event.preventDefault();event.returnValue='';}
});
})();
