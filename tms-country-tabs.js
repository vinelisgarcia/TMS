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
const canChange=()=>!(window.TMSAuditCore?.hasUnsubmittedDraft?.()|| window.TMSJamaicaTransit?.busy?.() ||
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
    if(!module||module==='rutas'||module==='importaciones'){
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
  let current='DO', commercialMarket='DO';
  const commercialView=()=>id==='dispatch'&&(()=>{try{return new URL(location.href).searchParams.get('modulo')==='comercial'}catch{return false}})();
  const scopedMarket=()=>commercialView()?commercialMarket:get();
  const buttons=[...tabs.querySelectorAll('button[data-market]')];
  function select(market,load=true){
    current=market==='JM'&&allowed()?'JM':'DO';
    rd.hidden=current!=='DO';jm.hidden=current!=='JM';
    for(const button of buttons)button.setAttribute('aria-pressed',String(button.dataset.market===current));
    if(current==='JM'&&load&&!frame.getAttribute('src'))frame.setAttribute('src',url);
  }
  for(const b of buttons)b.addEventListener('click',()=>{
    if(commercialView()){
      if(!allowed()||!canChange())return;
      commercialMarket=validMarket(b.dataset.market);sync();return;
    }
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
    if(label)label.hidden=!ok;
    if(!ok){
      commercialMarket='DO';
      if(frame.getAttribute('src'))frame.removeAttribute('src');
      select('DO');
    }else sync();
  }
  async function request(caller,name,args){
    if(current!=='JM'||caller!==frame.contentWindow||!allowed()||typeof SB==='undefined')
      throw new Error('No tienes acceso a esta vista de Jamaica.');
    const {data,error}=await SB.rpc(name,args||{});
    if(!allowed()||caller!==frame.contentWindow)throw new Error('Cambió el acceso a esta vista.');
    if(error)throw new Error(error.code==='40001'?'El registro cambió. Actualiza y revisa antes de volver a guardar.':error.message||'No se pudo conectar.');
    return data;
  }
  refresh();
  return {refresh,request,read:(caller)=>request(caller,readRpc),save:(caller,args)=>request(caller,saveRpc,args)};
}
const dispatch=section('dispatch','jmDispatchFrame','./jamaica-dispatch/?v=20261216-control','tms_jm_dispatch_read','tms_jm_dispatch_save','calendario');
const imports=section('imports','jmImportsFrame','./jamaica-imports/?v=20261216-country-tabs','tms_jm_imports_read','tms_jm_imports_save','importaciones');
window.TMSJamaicaDispatch=Object.freeze({
  refresh(){accessRefresh();dispatch?.refresh();imports?.refresh()},
  read(caller){return dispatch.read(caller)},
  control(caller,expected,date,rows){return dispatch.request(caller,'tms_jm_dispatch_control',{p_expected_revision:expected,p_control_date:date,p_rows:rows})},
  save(caller,expected,op,rows){return dispatch.save(caller,{p_expected_revision:expected,p_operation:op,p_rows:rows})}
});
window.TMSJamaicaImports=Object.freeze({
  read(caller){return imports.read(caller)},
  save(caller,expected,rows){return imports.save(caller,{p_expected_revision:expected,p_rows:rows})}
});
})();
