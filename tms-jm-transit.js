(function(){
'use strict';
let data=null,busy=false,session='';
function allowed(){return typeof APP==='object'&&APP.currentUserProfile?.rol==='Admin'&&APP.currentUserProfile?.activo!==false&&(APP.currentUserProfile?.email||'').trim().toLowerCase()==='vinelis.garcia@hbyalvarez.com';}
function snapshot(){if(!allowed()){data=null;session='';}return data;}
function refreshAccess(){
 const ok=allowed(), nav=document.getElementById('nav-importaciones');
 if(nav)nav.hidden=!ok;
 const opt=document.querySelector('#mobileModuleSelect option[value="importaciones"]');
 if(opt)opt.hidden=!ok;
 if(!ok){data=null;session='';}
}
async function rpc(name,args){
 if(!allowed()||window.TMSCountryContext?.get()==='MX'||typeof SB==='undefined')throw Error('Este perfil no tiene acceso a Materiales en tránsito de Jamaica.');
 const {data:result,error}=await SB.rpc(name,args||{});
 if(!allowed()||window.TMSCountryContext?.get()==='MX')throw Error('Tu acceso cambió. Abre nuevamente la vista.');
 if(error)throw Error(error.code==='40001'?'Los materiales cambiaron en otra sesión. Actualiza antes de volver a guardar.':error.message||'No se pudo conectar.');
 if(!Number.isSafeInteger(result?.revision)||!Array.isArray(result?.rows))throw Error('No se confirmó el estado de Jamaica. Actualiza la vista.');
 return result;
}
async function run(operation){
 if(busy)throw Error('Ya hay una actualización en curso.');
 busy=true;
 try{data=await operation();session='';return data;}
 catch(e){session=e.message;throw e;}finally{busy=false;}
}
function load(){return run(async()=>rpc('tms_jm_transit_read'));}
function write(rows,expected){
 if(!data||!allowed()||expected!==data.revision)throw Error('Actualiza Jamaica y revisa los cambios antes de guardar.');
 return run(async()=>rpc('tms_jm_transit_save',{p_expected_revision:expected,p_rows:rows}));
}
window.TMSJamaicaTransit=Object.freeze({allowed,snapshot,load,write,refreshAccess,busy:()=>busy,error:()=>session});
})();
