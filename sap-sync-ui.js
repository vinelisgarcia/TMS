(function(){
'use strict';
const $=id=>document.getElementById(id),say=(s)=>{$('status').textContent=s},warning=s=>{$('warning').textContent=s};
let client,checked=null,busy=false;
const esc=s=>String(s??'').replace(/[&<>"']/g,x=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[x]));
const fmt=v=>new Intl.NumberFormat('es-DO').format(Number(v||0));
const stamp=v=>v?new Intl.DateTimeFormat('es-DO',{dateStyle:'medium',timeStyle:'medium',timeZone:'America/Santo_Domingo'}).format(new Date(v)):'—';
function reset(){checked=null;$('apply').disabled=true;$('result').hidden=true;warning('');}
function setBusy(s){busy=s;$('preview').disabled=s;$('xml').readOnly=s;$('closeLegacy').disabled=s;$('clear').disabled=s;if(s)$('apply').disabled=true;}
function show(data,applied=false){
 $('result').hidden=false;$('source').textContent='SAP RD200 · '+stamp(data.generation)+' · Revisión '+data.revision;
 const fields=[['Líneas leídas',data.lines],['Pedidos',data.orders],['Nuevas',data.new??data.inserted],['Coincidentes',data.matched??data.updated],['Ya no aparecen',data.disappeared],['Cierres de programación',applied?data.closed_current:data.scheduled_closures],['Antiguas por revisar',data.legacy_scheduled_review],['Identidad por revisar',data.identity_conflicts],['Rutas divididas',data.split_schedules]];
 $('metrics').innerHTML=fields.map(([label,n])=>'<div class="metric">'+esc(label)+'<strong>'+fmt(n)+'</strong></div>').join('');
 $('details').textContent=applied?'Se conservó la planificación original, las rutas no cerradas y el historial anterior.':'Las líneas históricas solo se cierran si corresponden al alcance del control. No se han modificado registros.';
}
async function init(){
 try{
  if(typeof supabase==='undefined')throw Error('No está disponible la conexión del TMS.');
  client=supabase.createClient(SUPA_URL,SUPA_KEY);
  const {data,error}=await client.auth.getSession();if(error)throw error;
  if(!data?.session){$('accessStatus').textContent='Inicia sesión para continuar.';$('login').hidden=false;return;}
  $('accessStatus').textContent='Sesión activa · la validación del servidor comprueba permisos de administrador.';$('syncPanel').hidden=false;
 }catch(e){$('accessStatus').textContent=e.message||'No se pudo verificar la sesión.';}
}
$('xml').addEventListener('input',reset);$('closeLegacy').addEventListener('change',reset);
$('clear').addEventListener('click',()=>{if(busy)return;$('xml').value='';reset();say('Sin actualización aplicada.');});
$('preview').addEventListener('click',async()=>{
 if(busy)return;reset();const raw=$('xml').value;
 if(!raw.trim()){warning('Introduce el XML original.');return;}
 const legacy=$('closeLegacy').checked;setBusy(true);say('Validando archivo y comparando con el TMS…');
 try{
  const {data,error}=await client.rpc('tms_sap_pending_preview',{p_xml:raw,p_close_legacy:legacy});if(error)throw error;
  show(data);const reasons=[];
  if(data.outdated)reasons.push('El archivo es anterior al último control aceptado.');
  if(data.same_generation_conflict)reasons.push('Misma hora de generación con distinto contenido.');
  if(data.future_warning)reasons.push('Fecha de generación futura.');
  if(data.duplicates_control||data.identity_conflicts)reasons.push('Hay claves o identidades incompatibles.');
  if(legacy&&data.last_generation)reasons.push('Los cierres de líneas antiguas corresponden solo al primer control.');
  if(data.repeated){say('Este archivo ya fue sincronizado; no se necesita otro guardado.');return;}
  if(data.stale_warning)reasons.push('Aviso: el archivo tiene más de 7 horas. Revisa la generación.');
  warning(reasons.join(' '));say('Vista previa validada. Sin cambios en el TMS.');
  // Stale warning alone is informational; other inconsistencies block apply.
  if(!data.outdated&&!data.same_generation_conflict&&!data.future_warning&&!data.duplicates_control&&!data.identity_conflicts&&!(legacy&&data.last_generation))checked={raw,legacy,hash:data.hash,revision:data.revision};
 }catch(e){warning(e.message||'No se pudo validar el XML.');say('No se realizó ningún cambio.');}
 finally{setBusy(false);$('apply').disabled=!checked;}
});
$('apply').addEventListener('click',async()=>{
 if(busy||!checked)return;const task=checked;setBusy(true);warning('');say('Aplicando el control validado…');
 try{
  const {data,error}=await client.rpc('tms_sap_pending_apply',{p_xml:task.raw,p_expected_revision:task.revision,p_expected_hash:task.hash,p_close_legacy:task.legacy});if(error)throw error;
  checked=null;$('xml').value='';if(data.changed){show(data,true);say('Control sincronizado y registrado.');}else{say('El archivo ya estaba sincronizado.');}
 }catch(e){checked=null;warning(e.message||'No se pudo verificar el resultado.');say('Revisa el estado antes de reintentar. No se fuerza un guardado.');}
 finally{setBusy(false);$('apply').disabled=true;}
});
$('history').addEventListener('click',async()=>{
 const box=$('historyResult');box.textContent='Consultando…';
 try{const {data,error}=await client.rpc('tms_sap_pending_history',{p_pedido:$('historyOrder').value||null});if(error)throw error;
 box.innerHTML='<p>Controles recientes: '+data.runs.length+' · Antiguas en revisión: '+fmt(data.legacyReview)+'</p>'+data.runs.map(r=>'<p>'+esc(stamp(r.generation))+' · '+fmt(r.lines)+' líneas · '+fmt(r.new)+' nuevas · '+fmt(r.disappeared)+' ausentes</p>').join('')+data.closed.map(r=>'<p>'+esc(r.pedido)+' / '+esc(r.posicion)+' · '+esc(r.dataset)+' · '+esc(r.fechaPlan||'—')+' · '+esc(r.ruta||'—')+' · '+esc(r.reason)+'</p>').join('');
 }catch(e){box.textContent=e.message||'No se pudo consultar el historial.';}
});
init();
})();
