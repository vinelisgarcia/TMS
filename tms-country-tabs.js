(function(){
'use strict';
function allowed(){
  return typeof APP==='object'&&APP.currentUserProfile?.rol==='Admin'&&APP.currentUserProfile?.activo!==false&&
    (APP.currentUserProfile?.email||'').trim().toLowerCase()==='vinelis.garcia@hbyalvarez.com';
}
function section(id,frameId,url,readRpc,saveRpc){
  const tabs=document.getElementById(id+'CountryTabs'),rd=document.getElementById(id+'PanelDO'),jm=document.getElementById(id+'PanelJM'),frame=document.getElementById(frameId),
    label=document.getElementById(id+'RDLocal');
  if(!tabs||!rd||!jm||!frame)return null;
  let current='DO';
  const buttons=[...tabs.querySelectorAll('button[data-market]')];
  function select(market){
    current=market==='JM'&&allowed()?'JM':'DO';
    rd.hidden=current!=='DO';jm.hidden=current!=='JM';
    for(const button of buttons)button.setAttribute('aria-pressed',String(button.dataset.market===current));
    if(current==='JM'&&!frame.getAttribute('src'))frame.setAttribute('src',url);
  }
  for(const b of buttons)b.addEventListener('click',()=>select(b.dataset.market));
  function refresh(){
    const ok=allowed();
    tabs.hidden=!ok;
    if(label)label.hidden=!ok;
    if(!ok){
      if(frame.getAttribute('src'))frame.removeAttribute('src');
      select('DO');
    }
  }
  async function request(caller,name,args){
    if(current!=='JM'||caller!==frame.contentWindow||!allowed()||typeof SB==='undefined')
      throw new Error('No tienes acceso a esta vista de Jamaica.');
    const {data,error}=await SB.rpc(name,args||{});
    if(error)throw new Error(error.code==='40001'?'El registro cambió. Actualiza y revisa antes de volver a guardar.':error.message||'No se pudo conectar.');
    return data;
  }
  refresh();
  return {refresh,request,read:(caller)=>request(caller,readRpc),save:(caller,args)=>request(caller,saveRpc,args)};
}
const dispatch=section('dispatch','jmDispatchFrame','./jamaica-dispatch/?v=20261216-control','tms_jm_dispatch_read','tms_jm_dispatch_save');
const imports=section('imports','jmImportsFrame','./jamaica-imports/?v=20261216-country-tabs','tms_jm_imports_read','tms_jm_imports_save');
window.TMSJamaicaDispatch=Object.freeze({
  refresh(){dispatch?.refresh();imports?.refresh()},
  read(caller){return dispatch.read(caller)},
  control(caller,expected,date,rows){return dispatch.request(caller,'tms_jm_dispatch_control',{p_expected_revision:expected,p_control_date:date,p_rows:rows})},
  save(caller,expected,op,rows){return dispatch.save(caller,{p_expected_revision:expected,p_operation:op,p_rows:rows})}
});
window.TMSJamaicaImports=Object.freeze({
  read(caller){return imports.read(caller)},
  save(caller,expected,rows){return imports.save(caller,{p_expected_revision:expected,p_rows:rows})}
});
})();
