(function () {
  'use strict';
  const button=document.getElementById('jmDispatchOpen'),back=document.getElementById('jmDispatchBack'),
    frame=document.getElementById('jmDispatchFrame'),box=document.getElementById('jmDispatchBox');
  if(!button||!back||!frame||!box)return;
  function allowed(){return typeof APP==='object'&&APP.currentUserProfile?.rol==='Admin'&&APP.currentUserProfile?.activo!==false&&(APP.currentUserProfile?.email||'').toLowerCase()==='vinelis.garcia@hbyalvarez.com';}
  function close(){if(box.open)box.close();frame.removeAttribute('src');button.setAttribute('aria-expanded','false');}
  function refresh(){button.hidden=!allowed();if(!allowed()&&box.open)close();}
  async function request(caller,name,args){
    if(!box.open||caller!==frame.contentWindow||!allowed()||typeof SB==='undefined')throw new Error('No tienes acceso al calendario de Jamaica.');
    const {data,error}=await SB.rpc(name,args||{});
    if(error)throw new Error(error.code==='40001'?'El calendario cambió. Usa «Actualizar» y revisa antes de volver a guardar.':error.message||'No se pudo conectar.');
    return data;
  }
  const bridge=Object.freeze({
    refresh,
    read(caller){return request(caller,'tms_jm_dispatch_read');},
    save(caller,expected,op,rows){return request(caller,'tms_jm_dispatch_save',{p_expected_revision:expected,p_operation:op,p_rows:rows});}
  });
  window.TMSJamaicaDispatch=bridge;
  button.addEventListener('click',()=>{
    if(!allowed())return;
    frame.src='./jamaica-dispatch/?v=20261216-jm500';
    button.setAttribute('aria-expanded','true');box.showModal();back.focus();
  });
  back.addEventListener('click',()=>{close();button.focus();});
  box.addEventListener('close',()=>{frame.removeAttribute('src');button.setAttribute('aria-expanded','false');});
  refresh();
})();
