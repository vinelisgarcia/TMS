// Showroom controller: isolated state, permissions, dialogs and sync; shared reconciliation engine.
(function () {
  'use strict';
  const D=window.ShowroomDomain, copy=value=>JSON.parse(JSON.stringify(value));
  const empty=()=>({version:1,sources:{ct:null,ad:null},cases:{},settings:{sameScope:true}});
  const fileDate=name=>{const date=String(name).match(/(\d{2})[.\/-](\d{2})[.\/-](\d{4})/);return date?`${date[3]}-${date[2]}-${date[1]}`:'';};
  const escape=value=>String(value??'').replace(/[&<>"']/g,char=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[char]));
  const number=value=>value===null||value===undefined?'—':new Intl.NumberFormat('es-DO',{maximumFractionDigits:3}).format(value);
  const money=value=>value===null||value===undefined?'Sin valoración':new Intl.NumberFormat('es-DO',{style:'currency',currency:'DOP',maximumFractionDigits:2}).format(value);
  const unitMoney=value=>value===null||value===undefined?'Sin valoración':new Intl.NumberFormat('es-DO',{style:'currency',currency:'DOP',minimumFractionDigits:2,maximumFractionDigits:6}).format(value);
  const can=action=>!!(window.TMSAuditCore&&window.TMSAuditCore.hasPermission('showroom',action));
  const client=()=>typeof SB!=='undefined'?SB:window.SB;
  let data=empty(),sync=null,user=null,starting=null,pending=null,editor=null,message='',schemaMissing=false,exporting=false,syncState={phase:'disconnected'};
  const filters={search:'',status:'all',followup:'',page:0};
  const statuses={equal:'Coincide',difference:'Diferencia',only_ct:'Solo físico',only_ad:'Solo virtual',not_counted:'Sin conteo físico',unit_conflict:'Unidades incompatibles'};
  const workflow={pendiente:'Pendiente',en_revision:'En revisión',rectificado:'Rectificación registrada',justificado:'Diferencia justificada'};
  const pairKey=()=>[data.sources.ct?.semanticHash||'ct-pendiente',data.sources.ad?.semanticHash||'ad-pendiente'].join(':');
  const caseKey=code=>pairKey()+':'+code;
  const getCase=code=>data.cases[caseKey(code)]||{status:'pendiente',note:'',owner:'',document:''};
  const report=()=>D.compare(data.sources.ct,data.sources.ad);
  const hasDraft=()=>!!(pending||editor||window.ShowroomCounts?.hasDraft());
  function notify(value){message=value;const node=document.getElementById('showroomMessage');if(node){node.textContent=message;node.hidden=!message;}}
  function syncStatus(state){
    syncState=state;window.ShowroomCounts?.onSync(state);
    const badge=document.getElementById('showroomSyncStatus');
    if(badge)badge.textContent=({loading:'Cargando…',synced:'Inventario sincronizado',pending:'Cambios pendientes',saving:'Guardando inventario…',offline:'Sin conexión',conflict:'Actualización pendiente'})[state.phase]||'Sincronización pendiente';
    const panel=document.getElementById('showroomSyncPanel');
    if(panel){panel.hidden=!state.conflict&&state.phase!=='offline'&&!state.error;panel.innerHTML=`<span>${escape(state.conflict?'Otra sesión actualizó el inventario. Tus cambios se conservan. Descarga tu copia antes de cargar la versión compartida.':state.error||'Se reintentará al volver la conexión.')}</span><div class="inv-actions"><button class="btn btn-outline btn-sm" data-show-inv="backup">Descargar mi copia</button><button class="btn btn-outline btn-sm" data-show-inv="reload">${state.conflict?'Cargar versión compartida':'Reintentar'}</button></div>`;}
  }
  function getSync(){
    if(!sync)sync=window.TMSSessionSync.create({snapshotCache:window.TMSSnapshotCache,
      namespace:'tms_showroom',startTimeoutMs:45000,getSnapshotRpc:'tms_showroom_get_snapshot',saveSnapshotRpc:'tms_showroom_save_snapshot',realtimeTable:'tms_showroom_sync_state',getClient:client,
      capture:()=>({tms_showroom_state:[{id:true,payload:copy(data)}]}),
      applySnapshot:snapshot=>{const row=snapshot.tables?.tms_showroom_state?.[0];if(!row?.payload)throw new Error('No se recibió el inventario compartido.');data=copy(row.payload);render();},
      onStatus:syncStatus,hasDraft,
      captureDrafts:()=>[...(editor?[{type:'case',code:editor,values:readCaseForm()}]:[]),...(window.ShowroomCounts?.captureDrafts()||[])],
      restoreDrafts:drafts=>{window.ShowroomCounts?.restoreDrafts(drafts);const draft=drafts?.find(row=>row.type==='case');if(draft){openCase(draft.code);Object.entries(draft.values).forEach(([key,value])=>{const el=document.getElementById('showroomCase_'+key);if(el)el.value=value;});}}
    });
    return sync;
  }
  async function start(){
    if(!can('ver'))throw new Error('Tu rol no tiene acceso al inventario.');
    if(starting)return starting;
    starting=(async()=>{
      const result=await client().auth.getUser();if(result.error)throw result.error;
      const next=result.data?.user;if(!next)throw new Error('Inicia sesión para usar el inventario.');
      if(user&&user.id!==next.id){sync?.stop();data=empty();pending=null;editor=null;noteReset();}
      user=next;schemaMissing=false;await getSync().start(user);const recovered=noteLoadDraft(user.id);if(recovered&&can('editar')&&!noteDialog){noteDraft=recovered;render();notify('Hay un borrador de nota para ' + recovered.code + '. Busca la referencia o abre su historial.');}
    })();
    try{await starting;}catch(error){
      if(['PGRST202','42883','42P01'].includes(error.code)){
        schemaMissing=true;sync?.stop();render();
      }else notify(error.message);
      throw error;
    }finally{starting=null;}
  }
  async function open(){render();try{await start();}catch(_){} }
  async function save(){
    if(!can('editar')&&!can('importar'))throw new Error('Tu rol solo puede consultar el inventario.');
    if(!sync||sync.getState().revision===null)await start();
    getSync().markDirty();
    try{return await sync.save();}catch(error){notify(error.message);throw error;}
  }
  // The notes ledger is independent of stock snapshots. Drafts are tiny and
  // account-scoped in this tab; typing never captures, compares or uploads
  // the multi-megabyte inventory. Server authentication owns the saved author.
  let noteDialog=null,noteDraft=null,noteBusy=false,noteRequest=0,noteStorageError=false;
  const noteKey=account=>'tms_showroom_manual_note_draft_v1:'+account;
  const noteAccount=()=>user?.id||'';
  const noteGuard=account=>account&&noteAccount()===account&&can('ver');
  const noteText=value=>window.InventoryCommentsDomain?.displayText(value)||String(value??'');
  const noteStamp=value=>{const at=new Date(value);return Number.isFinite(at.getTime())?new Intl.DateTimeFormat('es-DO',{dateStyle:'short',timeStyle:'short',timeZone:'America/Santo_Domingo'}).format(at):'Fecha no registrada';};
  const notesButton=code=>`<button type="button" class="btn btn-outline btn-sm" data-show-note="open" data-code="${escape(code)}">Notas</button>`;
  function noteHeaderDraft(){
    const button=document.getElementById('showroomNoteResume');if(!button)return;
    button.hidden=!(noteDraft&&noteDraft.account===noteAccount()&&can('editar'));button.style.display=button.hidden?'none':'';button.dataset.code=noteDraft?.code||'';
  }
  function noteSetDraft(next,account=noteAccount()){
    noteDraft=next;noteStorageError=false;noteHeaderDraft();if(!account)return;
    try{if(next)sessionStorage.setItem(noteKey(account),JSON.stringify(next));else sessionStorage.removeItem(noteKey(account));}
    catch(_){noteStorageError=true;}
  }
  function noteLoadDraft(account){
    if(!account)return null;
    try{const draft=JSON.parse(sessionStorage.getItem(noteKey(account))||'null');return draft?.account===account&&draft.code&&draft.id&&draft.actionId&&['append','edit','delete'].includes(draft.action)?draft:null;}
    catch(_){return null;}
  }
  function noteNotice(message='',isError=false){
    const node=document.getElementById('showroomNoteMessage');
    if(node){node.textContent=[message,noteStorageError?'No se pudo guardar el borrador local; conserva el texto antes de recargar.':''].filter(Boolean).join(' ');node.classList.toggle('inv-error',isError);node.hidden=!node.textContent;}
  }
  function noteHide(){
    noteRequest++;noteDialog=null;document.getElementById('showroomNotesDialog')?.remove();
  }
  function noteReset(){noteHide();noteDraft=null;noteBusy=false;noteStorageError=false;noteHeaderDraft();}
  function noteClose(){
    if(noteBusy)return;
    // Keep the draft until it is explicitly discarded or successfully saved.
    // Leaving the dialog does not mean discarding a pending note.
    noteHide();
  }
  function noteDescribe(code){
    return [data.sources.ct,data.sources.ad].map(source=>source?.materials?.find(row=>String(row.code)===code)?.description).find(Boolean)||'';
  }
  function noteLegacy(code){
    return Object.entries(data.cases||{}).filter(([key,row])=>(key===code||key.endsWith(':'+code))&&row?.note?.trim()).map(([,row])=>({text:row.note,by:row.updatedBy,at:row.updatedAt,group:'Seguimiento de un corte'})).sort((a,b)=>String(b.at||'').localeCompare(String(a.at||'')));
  }
  function noteRender(){
    if(!noteDialog||!noteGuard(noteDialog.account))return;
    const {code,notes,loading}=noteDialog;
    const editable=can('editar')&&!!user?.email;
    const draft=noteDraft?.code===code?noteDraft:null;
    const safeDraft=draft&&draft.account===noteDialog.account?draft:null;
    const entries=[...(notes||[]).map(row=>({...row,group:'Comentario manual'})),...noteLegacy(code)];
    const node=document.getElementById('showroomNotesDialog');
    const html=`<h3 id="showroomNoteTitle" style="font-size:1.125rem;margin:0 0 6px">Historial del material · ${escape(code)}</h3><p class="inv-muted" style="margin:0 0 6px">${escape(noteDescribe(code))}</p>
      ${editable?`<form id="showroomNoteForm" class="article-manual-form inv-form" style="grid-template-columns:1fr;gap:6px;margin:10px 0"><label for="showroomNoteText">${safeDraft?.action==='edit'?'Editar mi nota':safeDraft?.action==='delete'?'Eliminar mi nota':'Nueva nota'}<textarea id="showroomNoteText" rows="2" style="font-size:.8125rem;min-height:70px" maxlength="2000" placeholder="Escribe una observación…" ${safeDraft?.submitted||safeDraft?.action==='delete'||noteBusy?'readonly':''}>${escape(safeDraft?.text||'')}</textarea></label><div class="inv-actions"><button type="submit" class="btn btn-primary btn-sm" ${noteBusy||!safeDraft?.text?.trim()||loading?'disabled':''}>${safeDraft?.submitted?'Reintentar guardado':safeDraft?.action==='delete'?'Eliminar nota':safeDraft?.action==='edit'?'Guardar modificación':'Guardar nota'}</button><button type="button" class="btn btn-outline btn-sm" data-show-note="discard" ${noteBusy?'disabled':''} ${safeDraft?'':'hidden style="display:none"'}>Descartar borrador</button></div></form>`:''}
      <div id="showroomNoteMessage" class="inv-notice" role="status" hidden></div>
      ${loading?'<p role="status">Cargando historial…</p>':`<div class="article-comment-list article-history-summary" style="display:grid;gap:8px;margin:10px 0">${entries.map(entry=>`<article class="article-comment-card" style="border-left:1px solid var(--border);padding:6px 8px"><div style="display:flex;flex-wrap:wrap;gap:4px;align-items:center;font-size:.6875rem"><span class="article-comment-label">${escape(entry.group)}</span><small>${escape(noteStamp(entry.at))}${entry.by?' · '+escape(entry.by):''}</small></div><p class="article-comment-text">${escape(noteText(entry.text))}</p>${entry.updatedAt?`<small>Editada: ${escape(noteStamp(entry.updatedAt))}</small>`:''}${entry.history?.length?`<details><summary>Versiones anteriores (${entry.history.length})</summary>${entry.history.map(old=>`<p class="article-comment-text">${escape(noteText(old.text))}<br><small>${escape(noteStamp(old.at))}</small></p>`).join('')}</details>`:''}${editable&&entry.group==='Comentario manual'&&entry.authorId===noteDialog.account?`<div class="inv-actions"><button type="button" class="btn btn-outline btn-sm" data-show-note="edit" data-id="${escape(entry.id)}" ${noteBusy?'disabled':''}>Editar</button><button type="button" class="btn btn-outline btn-sm" data-show-note="delete" data-id="${escape(entry.id)}" ${noteBusy?'disabled':''}>Eliminar</button></div>`:''}</article>`).join('')||'<p>Este material no tiene notas registradas.</p>'}</div>`}
      <div class="inv-actions"><button type="button" class="btn btn-outline btn-sm" data-show-note="refresh" ${noteBusy||loading?'disabled':''}>Actualizar notas</button><button type="button" class="btn btn-outline btn-sm" data-show-note="close" ${noteBusy?'disabled':''}>Cerrar</button></div>`;
    if(node)node.querySelector('.inv-dialog').innerHTML=html;else{
      const dialog=modal('showroomNotesDialog',html),panel=dialog.querySelector('[role="dialog"]');panel.setAttribute('aria-labelledby','showroomNoteTitle');panel.style.width='min(660px,100%)';
    }
    if(noteStorageError)noteNotice();
  }
  async function noteRefresh(){
    if(!noteDialog)return;
    const current=noteDialog,request=++noteRequest;current.loading=true;noteRender();
    try{
      const response=await client().rpc('tms_showroom_notes_read',{p_code:current.code});
      if(request!==noteRequest||noteDialog!==current||!noteGuard(current.account))return;
      if(response.error)throw response.error;
      if(!Array.isArray(response.data))throw Error('No se recibió el historial de notas.');
      current.notes=response.data;current.loading=false;noteRender();return true;
    }catch(error){
      if(request!==noteRequest||noteDialog!==current||!noteGuard(current.account))return;
      current.loading=false;noteRender();noteNotice(error.message||'No se pudo cargar el historial.',true);return false;
    }
  }
  async function noteOpen(code){
    if(!can('ver')||!noteAccount())throw Error('Inicia sesión para consultar las notas.');
    if(noteBusy)return;
    const account=noteAccount(),old=noteDraft?.account===account?noteDraft:noteLoadDraft(account);
    if(old&&old.code!==code){
      if(!confirm('Hay un borrador para '+old.code+'. ¿Descartarlo para abrir otra referencia?'))return;
      noteSetDraft(null,account);
    }else noteDraft=old;
    noteDialog={code:String(code),account,notes:[],loading:false};await noteRefresh();
  }
  function noteBegin(id,action){
    if(!noteDialog||!can('editar')||noteBusy)return;
    const entry=noteDialog.notes.find(n=>n.id===id),account=noteAccount();
    if(!entry||entry.authorId!==account)throw Error('Solo puedes modificar tus propias notas.');
    if(noteDraft&&!confirm('¿Descartar el borrador actual?'))return;
    if(action==='delete'&&!confirm('¿Eliminar tu nota del historial visible?'))return;
    noteSetDraft({account,code:noteDialog.code,id,actionId:crypto.randomUUID(),action,revision:entry.revision,text:entry.text,submitted:false});noteRender();
    if(action==='delete')noteSave().catch(error=>noteNotice(error.message,true));
  }
  async function noteSave(){
    if(noteBusy||!noteDialog||!noteDraft||!noteDraft.text.trim())return;
    const draft=noteDraft,account=draft.account;
    if(!noteGuard(account)||!can('editar')||!user?.email)throw Error('Tu perfil no puede guardar esta nota.');
    // Mark this exact action sent. A retry reuses the same UUID even when the
    // HTTP response was lost. No stale edit is automatically rebased.
    noteBusy=true;draft.submitted=true;noteSetDraft(draft,account);noteRender();noteNotice('Guardando…');
    try{
      const response=await client().rpc('tms_showroom_note_write',{p_code:draft.code,p_id:draft.id,p_action_id:draft.actionId,p_action:draft.action,p_expected_revision:draft.revision,p_note:draft.action==='delete'?null:draft.text.trim()});
      if(!noteGuard(account)||noteDraft!==draft)return;
      if(response.error)throw response.error;
      if(response.data?.id!==draft.id||!Number.isInteger(response.data?.revision))throw Error('No se pudo confirmar el guardado. Reintenta con la misma solicitud.');
      noteSetDraft(null,account);noteBusy=false;
      const refreshed=await noteRefresh();if(noteGuard(account)&&noteDialog?.code===draft.code)noteNotice((draft.action==='delete'?'Nota eliminada.':draft.action==='edit'?'Nota actualizada.':'Nota guardada.')+(refreshed?'':' Pulsa Actualizar notas para consultar el historial.'),!refreshed);
    }catch(error){
      if(!noteGuard(account)||noteDraft!==draft)return;
      noteBusy=false;noteRender();
      const conflict=error.code==='40001';
      noteNotice(conflict?'La nota cambió en otra sesión. Tu borrador se conserva; copia el texto y descarta el borrador antes de revisar la nueva versión.':(error.message||'No se pudo guardar. Reintenta la misma solicitud.'),true);
    }finally{if(noteGuard(account))noteBusy=false;}
  }
  document.addEventListener('input',event=>{
    if(event.target.id!=='showroomNoteText'||noteBusy||!noteDialog||!can('editar'))return;
    const account=noteAccount();if(!noteGuard(account)||noteDialog.account!==account)return;
    if(!noteDraft)noteDraft={account,code:noteDialog.code,id:crypto.randomUUID(),actionId:crypto.randomUUID(),action:'append',revision:0,text:'',submitted:false};
    if(noteDraft.submitted||noteDraft.action==='delete')return;
    noteDraft.text=event.target.value;
    noteSetDraft(noteDraft.action==='append'&&!noteDraft.text.trim()?null:noteDraft,account);
    event.target.form.querySelector('[type="submit"]').disabled=!!noteDialog.loading||!noteDraft?.text.trim();const discard=event.target.form.querySelector('[data-show-note="discard"]');discard.hidden=!noteDraft;discard.style.display=discard.hidden?'none':'';
    if(noteStorageError)noteNotice();
  });
  document.addEventListener('submit',event=>{if(event.target.id==='showroomNoteForm'){event.preventDefault();noteSave().catch(error=>noteNotice(error.message,true));}});
  document.addEventListener('click',event=>{
    const button=event.target.closest('[data-show-note]');if(!button||button.disabled)return;
    const actions={open:()=>noteOpen(button.dataset.code),close:noteClose,refresh:noteRefresh,edit:()=>noteBegin(button.dataset.id,'edit'),delete:()=>noteBegin(button.dataset.id,'delete'),discard:()=>{if(noteBusy)return;if(confirm(noteDraft?.submitted?'¿Descartar este borrador? Si llegó a guardarse, la nota seguirá en el historial.':'¿Descartar este borrador de nota?')){noteSetDraft(null);noteRender();}}};
    try{Promise.resolve(actions[button.dataset.showNote]?.()).catch(error=>{if(noteDialog)noteNotice(error.message,true);else notify(error.message);});}catch(error){if(noteDialog)noteNotice(error.message,true);else notify(error.message);}
  });

  const compactDate=value=>typeof value==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(value)?value.split('-').reverse().join('/'):value;
  function sourceCard(source,label){
    const s=data.sources[source];
    const quantities=s?Object.entries(s.totals?.byUnit||{}):[];
    const quantitySummary=quantities.length?quantities.length<=2?quantities.map(([unit,qty])=>escape(number(qty)+' '+unit)).join(' · '):quantities.length+' unidades de medida':number(s?.totals?.quantity);
    const ware=s?[...new Set(s.materials.flatMap(row=>row.warehouses||[]))].join(', '):'';
    return `<section class="card inv-source inv-source-compact"><div class="inv-actions inv-source-top"><h3>${label}</h3><span class="inv-pill">${s?'Corte '+escape(compactDate(s.asOf)):'Pendiente'}</span></div>
      ${s?`<dl class="inv-source-metrics"><div><dt>Materiales</dt><dd>${number(s.materials.length)}</dd></div><div><dt>Cantidad</dt><dd>${quantitySummary}</dd></div>${source==='ad'?`<div><dt>Valor virtual</dt><dd>${money(s.totals.totalValueDop)}</dd></div>`:''}</dl>`:'<p>Sin reporte cargado</p>'}
      <div class="inv-actions">${can('importar')||can('editar')?`<label class="btn btn-outline" for="showroom${source.toUpperCase()}File">${s?'Reemplazar reporte':'Cargar reporte'}</label><input id="showroom${source.toUpperCase()}File" type="file" accept=".xlsx,.xls,.csv,.txt" data-show-inv-file="${source}" style="display:none">`:''}</div>
      ${s?`<details class="inv-source-details"><summary>Detalles del reporte</summary><strong>${escape(s.fileName)}</strong><p>${number(s.acceptedRowCount)} filas · ${number(s.repeatedMaterials)} referencias consolidadas${ware?' · Almacén '+escape(ware):''}</p>${s.stockTypes?.length?`<p>Tipo de stock: ${escape(s.stockTypes.join(', '))}</p>`:''}${s.filteredRows?`<p>${number(s.filteredRows)} filas excluidas por alcance</p>`:''}${s.valuationExceptions?.length?`<p>${number(s.valuationExceptions.length)} excepciones de valoración aceptadas</p>`:''}</details>`:''}</section>`;
  }
  function render(){
    const mount=document.getElementById('showroomMount');if(!mount)return;
    if(!can('ver')){mount.innerHTML='<div class="inv-empty"><h3>Inventario del showroom</h3><p>Solicita al administrador acceso a este módulo.</p></div>';window.ShowroomCounts?.reset();return;}
    if(schemaMissing){
      window.ShowroomCounts?.reset();
      mount.innerHTML='<header class="inv-head"><div><div class="inv-eyebrow">Inventario del showroom</div><h2>Activación pendiente</h2></div></header><section class="card"><p role="status">El módulo está publicado, pero su base de datos necesita activación por el administrador. Las cargas y los conteos estarán disponibles después de activarla.</p><div class="inv-actions"><button class="btn btn-outline" onclick="TMSShowroom.open()">Comprobar activación</button></div></section>';
      return;
    }
    const result=report(),s=result.summary;
    mount.innerHTML=`<header class="inv-head"><div><h2>Inventario del showroom</h2></div><div class="inv-actions"><span id="showroomSyncStatus" class="inv-pill"></span><button type="button" class="btn btn-outline btn-sm" id="showroomNoteResume" data-show-note="open" data-code="" hidden style="display:none">Borrador de nota</button><button class="btn btn-outline" data-show-inv="export" ${!result.ready?'disabled':''}>Exportar Excel completo</button></div></header><div id="showroomMessage" class="inv-notice" role="status" ${!message?'hidden':''}>${escape(message)}</div><div id="showroomSyncPanel" class="inv-notice" hidden></div><div class="inv-sources">${sourceCard('ct','SHOWROOM · CONTEO FÍSICO')}${sourceCard('ad','ÁLVAREZ · STOCK VIRTUAL')}</div>${result.ready?`<div class="inv-grid"><div class="inv-kpi"><span>Diferencias con valoración</span><strong>${money(s.grossImpactDop)}</strong><small>Impacto absoluto · no compensa sobrantes con faltantes</small></div><div class="inv-kpi"><span>Materiales con diferencias</span><strong>${number(s.differences)}</strong><small>${number(s.equal)} coinciden · ${number(s.materials)} en el cruce</small></div><div class="inv-kpi"><span>Pendientes de valoración</span><strong>${number(s.unvalued)}</strong><small>No se consideran impacto cero</small></div><div class="inv-kpi"><span>Diferencia neta valorada</span><strong>${money(s.netImpactDop)}</strong><small>Signo de Físico menos virtual</small></div></div>${registrationPanel(s)}${result.issues.map(issue=>`<div class="inv-notice">${escape(issue)}</div>`).join('')}${priorityPanels(result)}<section class="card"><div class="card-title">Conciliación y rectificación</div><div class="inv-toolbar"><input id="showroomSearch" type="search" placeholder="Buscar material, descripción o ubicación" aria-label="Buscar material, descripción o ubicación" value="${escape(filters.search)}"><select id="showroomStatus"><option value="differences">Con diferencias</option><option value="all">Todos</option><option value="equal">Coinciden</option><option value="pending_registration">Pendientes de alta</option><option value="pending_provisional">Pendientes P- / PV-</option><option value="only_ct">Solo físico</option><option value="not_counted">Sin conteo físico</option><option value="unvalued">Sin valoración</option><option value="unit_conflict">Unidades incompatibles</option></select><select id="showroomFollowup"><option value="">Todo el seguimiento</option>${Object.entries(workflow).map(([key,label])=>`<option value="${key}">${label}</option>`).join('')}</select></div><div id="showroomResults"></div></section>`:`<div class="inv-notice" role="status">${data.sources.ct?'Carga el reporte virtual para comparar.':data.sources.ad?'Carga el conteo físico para comparar.':'Carga ambos reportes para comparar.'}</div>`}${!result.ready&&data.sources.ct?`<section class="card"><div class="card-title">Ubicaciones del conteo físico</div><div class="inv-toolbar"><input id="showroomSearch" type="search" aria-label="Buscar material, descripción o ubicación" placeholder="Buscar material, descripción o ubicación" value="${escape(filters.search)}"></div><div id="showroomPhysicalLocations"></div></section>`:''}<details class="card inv-method"><summary>Método de valoración y opciones de carga</summary><p><strong>Consolidación:</strong> cada material suma todas sus cantidades y todos sus valores virtuales. El costo ponderado se calcula después de consolidar: valor total virtual en DOP ÷ cantidad virtual. La diferencia es Físico − virtual; el impacto para priorizar es su valor absoluto × costo ponderado. El costo no se redondea antes del cálculo; el impacto de cada material se redondea a centavos. No se utiliza un valor físico ni una tasa de cambio supuesta.</p><p><strong>Carga directa disponible:</strong> Excel XLSX/XLS o CSV. Revisa hoja, columnas, unidad y fecha antes de confirmar. Cada reporte sustituye la fuente seleccionada; no se acumulan las dos versiones del mismo inventario.</p><p><strong>Carpeta en la nube:</strong> puede alimentar el mismo proceso cuando se defina Drive, OneDrive u otro proveedor, la carpeta y sus permisos. Requiere una conexión y un sincronizador; esta pantalla no simula esa conexión. Por ahora, los archivos se procesan al cargarlos y el inventario consolidado se guarda de forma privada en el TMS.</p><p>El seguimiento documenta la revisión; no modifica SAP ni el archivo de conteo. Un nuevo par de reportes inicia su propio seguimiento.</p></details>`;
    const status=document.getElementById('showroomStatus');if(status)status.value=filters.status;
    const followup=document.getElementById('showroomFollowup');if(followup)followup.value=filters.followup;
    renderTable();noteHeaderDraft();syncStatus(sync?sync.getState():syncState);window.ShowroomCounts?.mount();
  }
  function registrationPanel(summary){
    if(!summary.pendingRegistration)return '';
    return `<section class="show-registration-banner" aria-label="Artículos pendientes de alta"><div><strong>${number(summary.pendingRegistration)} ${summary.pendingRegistration===1?'artículo pendiente':'artículos pendientes'} de alta</strong><p>Están contados con cantidad positiva y no aparecen en el reporte virtual. ${summary.provisionalPending?number(summary.provisionalPending)+' con prefijo P- / PV- para revisar. ':''}Verifica la referencia antes de solicitar el alta; esto no crea artículos en SAP.</p></div><div class="inv-actions"><button type="button" class="btn btn-primary btn-sm" data-show-inv="pending-registration">Ver pendientes</button>${summary.provisionalPending?'<button type="button" class="btn btn-outline btn-sm" data-show-inv="pending-provisional">Ver P- / PV-</button>':''}</div></section>`;
  }
  function priorityPanels(result){
    const ranks=window.ShowroomCountDomain.priorities(result);
    const panel=(title,rows,scenario)=>{
      const maximum=Math.max(0,...rows.map(row=>Math.abs(row.signedImpactDop)));
      return `<section class="card inv-top-panel inv-top-${scenario}" data-scenario="${scenario}"><div class="card-title">${title}</div><p class="inv-muted">${scenario==='surplus'?'Se contó más que el stock virtual.':'Se contó menos que el stock virtual.'} Ordenado de mayor a menor impacto económico.</p><div class="table-wrap"><table class="inv-table"><thead><tr><th>Material / impacto</th><th class="inv-number">Físico − virtual</th><th class="inv-number">Importe DOP</th><th>Conteo</th></tr></thead><tbody>${rows.map(row=>`<tr><td><strong>${escape(row.code)}</strong><small>${escape(row.description)}</small>${notesButton(row.code)}<div class="inv-priority-bar" aria-hidden="true"><i style="width:${maximum?Math.max(1,Math.abs(row.signedImpactDop)/maximum*100):0}%"></i></div></td><td class="inv-number inv-top-value">${row.difference>0?'+':''}${number(row.difference)}</td><td class="inv-number inv-top-value">${row.signedImpactDop>0?'+':''}${money(row.signedImpactDop)}</td><td><span class="inv-pill">Obligatorio</span></td></tr>`).join('')||'<tr><td colspan="4">No hay diferencias valoradas de este signo.</td></tr>'}</tbody></table></div></section>`;
    };
    return `<div class="inv-priority-columns">${panel('Top 10 sobrantes · mayor importe positivo',ranks.positive,'surplus')}${panel('Top 20 faltantes · importes más negativos',ranks.negative,'shortage')}</div><div class="inv-notice">Estos ${ranks.mandatory.length} artículos alimentan el conteo guiado obligatorio. La cantidad física se valida antes de documentar un alta o ajuste en Álvarez.</div>${ranks.unvalued.length?`<section class="card"><div class="card-title">Sobrantes sin valoración virtual · ${ranks.unvalued.length} materiales</div><p class="inv-muted">No se ordenan como si tuvieran costo cero. Puedes verificar su existencia y preparar su alta en Álvarez.</p><div class="table-wrap"><table class="inv-table"><thead><tr><th>Material</th><th>Cantidad sobrante</th><th>Acción</th></tr></thead><tbody>${ranks.unvalued.slice(0,10).map(row=>`<tr><td><strong>${escape(row.code)}</strong><small>${escape(row.description)}</small>${notesButton(row.code)}</td><td>${number(row.difference)}</td><td>${can('editar')?`<button class="btn btn-outline btn-sm" data-show-count="require" data-code="${escape(row.code)}">Añadir al guiado</button>`:'Sin valoración'}</td></tr>`).join('')}</tbody></table></div><p class="inv-muted">Se muestran los 10 de mayor cantidad. La conciliación conserva todos los materiales sin valoración.</p></section>`:''}`;
  }
  async function editInventory(change){
    if(!can('editar'))throw new Error('Tu rol no puede modificar conteos o datos de inventario.');
    if(!sync||sync.getState().revision===null)await start();
    change(data);render();await save();
  }
  const searchKey=value=>String(value??'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase();
  function physicalPositions(material){
    if(!material)return [];
    const grouped=new Map();
    for(const detail of material.details||[]){
      const label=String(detail.location??'').trim().replace(/\s+/g,' ');
      const warehouse=String(detail.warehouse??'').trim();
      const unit=String(detail.unit??'').trim();
      const key=JSON.stringify([warehouse.toLocaleLowerCase('es'),label.toLocaleLowerCase('es'),unit]);
      if(!grouped.has(key))grouped.set(key,{label,warehouse,unit,quantity:null});
      const position=grouped.get(key);
      if(Number.isFinite(detail.quantity))position.quantity=(position.quantity??0)+detail.quantity;
    }
    return [...grouped.values()].sort((a,b)=>Number(!a.label)-Number(!b.label)||a.label.localeCompare(b.label,'es',{numeric:true})||a.warehouse.localeCompare(b.warehouse,'es')||a.unit.localeCompare(b.unit,'es'));
  }
  const positionLabel=position=>[position.label||'Sin ubicación registrada',position.warehouse].filter(Boolean).join(' · ');
  const physicalLocations=material=>physicalPositions(material).map(positionLabel);
  const positionQuantity=position=>[number(position.quantity),position.unit].filter(Boolean).join(' ');
  const locationMarkup=material=>!material?'Sin conteo físico':physicalPositions(material).map(position=>'<span class="showroom-position">'+escape(positionLabel(position))+' <small>'+escape(positionQuantity(position))+'</small></span>').join('')||'Sin ubicación registrada';
  function filteredRows(){
    const query=searchKey(filters.search.trim());
    return report().rows.filter(row=>(!query||[row.code,row.description,...physicalLocations(row.ct)].some(value=>searchKey(value).includes(query)))&&(filters.status==='all'||filters.status==='differences'&&row.difference!==null&&row.difference!==0||filters.status==='unvalued'&&row.difference!==null&&row.difference!==0&&row.impactDop===null||filters.status==='pending_registration'&&row.pendingRegistration||filters.status==='pending_provisional'&&row.provisionalCode||row.status===filters.status)&&(!filters.followup||getCase(row.code).status===filters.followup));
  }
  function renderPhysicalLookup(){
    const mount=document.getElementById('showroomPhysicalLocations');if(!mount)return;
    const query=searchKey(filters.search.trim());
    const rows=(data.sources.ct?.materials||[]).flatMap(row=>{
      const positions=physicalPositions(row);
      const list=positions.length?positions:[{label:'',warehouse:'',unit:row.unit,quantity:row.quantity}];
      return list.filter(position=>!query||[row.code,row.description,positionLabel(position)].some(value=>searchKey(value).includes(query))).map(position=>({row,position}));
    });
    const pages=Math.max(1,Math.ceil(rows.length/100));filters.page=Math.max(0,Math.min(filters.page,pages-1));
    const body=rows.slice(filters.page*100,(filters.page+1)*100).map(({row,position})=>'<tr><td><strong>'+escape(row.code)+'</strong> '+notesButton(row.code)+'</td><td>'+escape(row.description)+'</td><td class="inv-number">'+escape(positionQuantity(position))+'</td><td>'+escape(positionLabel(position))+'</td></tr>').join('');
    mount.innerHTML='<div class="table-wrap"><table class="inv-table"><thead><tr><th>Material</th><th>Descripción</th><th class="inv-number">Cantidad</th><th>Ubicación</th></tr></thead><tbody>'+(body||'<tr><td colspan="4">No hay materiales con esta búsqueda.</td></tr>')+'</tbody></table></div><div class="inv-pagination"><span>'+number(rows.length)+' registros · Página '+(filters.page+1)+' de '+pages+'</span><div class="inv-actions"><button class="btn btn-outline btn-sm" data-show-inv="prev" '+(!filters.page?'disabled':'')+'>Anterior</button><button class="btn btn-outline btn-sm" data-show-inv="next" '+(filters.page>=pages-1?'disabled':'')+'>Siguiente</button></div></div>';
  }
  function renderTable(){
    const mount=document.getElementById('showroomResults');if(!mount){renderPhysicalLookup();return;}
    const rows=filteredRows(),pages=Math.max(1,Math.ceil(rows.length/100));filters.page=Math.min(filters.page,pages-1);
    const visible=rows.slice(filters.page*100,(filters.page+1)*100);
    mount.innerHTML=`<div class="table-wrap"><table class="inv-table"><thead><tr><th>Material / descripción</th><th>Ubicación</th><th class="inv-number">Físico</th><th class="inv-number">Virtual</th><th class="inv-number">Físico − virtual</th><th class="inv-number">Costo virtual / unidad</th><th class="inv-number">Impacto absoluto DOP</th><th>Seguimiento</th></tr></thead><tbody>${visible.map(row=>{const follow=getCase(row.code);return `<tr><td><strong>${escape(row.code)}</strong><small>${escape(row.description)}</small><span class="inv-unit">${escape(row.unit)} · ${row.pendingRegistration?'Pendiente de alta':statuses[row.status]}</span>${row.pendingRegistration?`<small class="show-registration-text">Pendiente de alta en virtual${row.provisionalCode?' · prefijo P- / PV-, revisar referencia':''}</small>`:''}${row.issues.length?`<small>${escape(row.issues.join(' '))}</small>`:''}</td><td>${locationMarkup(row.ct)}</td><td class="inv-number">${number(row.ctQty)}<small>${row.ct?row.ct.rowCount+' filas':'No registrado'}</small></td><td class="inv-number">${row.ad?number(row.adQty):'—'}<small>${row.ad?row.ad.rowCount+' filas':'No registrado'}</small></td><td class="inv-number ${row.difference?'inv-delta':''}">${row.difference>0?'+':''}${number(row.difference)}</td><td class="inv-number">${unitMoney(row.unitCostDop)}</td><td class="inv-number"><strong>${money(row.impactDop)}</strong></td><td><span class="inv-pill">${workflow[follow.status]||workflow.pendiente}</span>${follow.owner?`<small>${escape(follow.owner)}</small>`:''}<button class="btn btn-outline btn-sm" data-show-inv="case" data-code="${escape(row.code)}">${can('editar')?'Revisar':'Ver detalle'}</button>${notesButton(row.code)}</td></tr>`;}).join('')||'<tr><td colspan="8">No hay materiales con estos filtros.</td></tr>'}</tbody></table></div><div class="inv-pagination"><span>${number(rows.length)} materiales · Página ${filters.page+1} de ${pages}</span><div class="inv-actions"><button class="btn btn-outline btn-sm" data-show-inv="prev" ${!filters.page?'disabled':''}>Anterior</button><button class="btn btn-outline btn-sm" data-show-inv="next" ${filters.page>=pages-1?'disabled':''}>Siguiente</button></div></div>`;
  }
  async function sha(value){const bytes=typeof value==='string'?new TextEncoder().encode(value):value;const hash=await crypto.subtle.digest('SHA-256',bytes);return [...new Uint8Array(hash)].map(value=>value.toString(16).padStart(2,'0')).join('');}
  async function prepareImport(source,file){
    if(!can('importar')&&!can('editar'))throw new Error('Tu rol no puede cargar inventarios.');
    if(!file||file.size===0)throw new Error('El archivo está vacío (0 bytes). Selecciona una copia válida.');
    if(file.size>30*1024*1024)throw new Error('El archivo supera 30 MB. Divide el reporte por almacén antes de cargarlo.');
    if(!sync||sync.getState().revision===null)await start();
    const buffer=await file.arrayBuffer(),fileHash=await sha(buffer);let sheets;
    if(/\.(csv|txt)$/i.test(file.name)){
      let decoded;try{decoded=new TextDecoder('utf-8',{fatal:true}).decode(buffer);}catch(_){decoded=new TextDecoder('windows-1252').decode(buffer);}
      sheets=[{name:'Reporte',matrix:D.parseCsv(decoded)}];
    }else if(/\.(xlsx|xls)$/i.test(file.name)){
      const book=XLSX.read(buffer,{type:'array',cellDates:false,cellNF:true});
      sheets=book.SheetNames.map(name=>{
        const sheet=book.Sheets[name],formats={};if(!sheet['!ref'])return {name,matrix:[],formats};
        const range={s:{r:0,c:0},e:XLSX.utils.decode_range(sheet['!ref']).e};
        for(const [address,cell]of Object.entries(sheet))if(address[0]!=='!'&&cell.t==='n'&&/^0+$/.test(cell.z||'')&&/^\d+$/.test(cell.w||'')){
          const pos=XLSX.utils.decode_cell(address);formats[pos.r+':'+pos.c]=cell.w;
        }
        const matrix=XLSX.utils.sheet_to_json(sheet,{header:1,defval:null,raw:true,range});
        if(source==='ad')for(const [address,cell] of Object.entries(sheet)){
          if(address[0]==='!'||cell.t!=='e')continue;
          const {r,c}=XLSX.utils.decode_cell(address);
          if(matrix[r])matrix[r][c]=cell.w||'Error de fórmula';
        }
        return {name,matrix,formats};
      });
    }else throw new Error('Formato no compatible. Usa XLSX, XLS o CSV.');
    if(!sheets.length||sheets.every(sheet=>sheet.matrix.length===0))throw new Error('El archivo no contiene hojas con datos.');
    pending={source,fileName:file.name,fileHash,sheets,sheetIndex:source==='ct'?Math.max(0,sheets.findIndex(sheet=>sheet.name.trim().toLowerCase()==='conteo')):0,preview:null,codeCorrections:{}};
    renderImportDialog();
  }
  function modal(id,html){document.getElementById(id)?.remove();const node=document.createElement('div');node.id=id;node.className='inv-modal';node.innerHTML=`<section class="inv-dialog" role="dialog" aria-modal="true">${html}</section>`;document.body.appendChild(node);return node;}
  function renderImportDialog(){
    if(!pending)return;pending.preview=null;const sheet=pending.sheets[pending.sheetIndex],layout=D.detectLayout(sheet.matrix,pending.source),headers=sheet.matrix[layout.headerRow]||[];
    const labels={code:'Material / código *',description:'Descripción',quantity:'Cantidad física / stock *',totalValue:'Valor TOTAL virtual en DOP *',unit:'Unidad',warehouse:'Almacén',location:'Ubicación del artículo',batch:'Lote',availability:'Disponibilidad (opcional)',stockType:'Tipo de stock',currency:'Moneda del valor virtual'};
    modal('showroomImportDialog',`<h3>Revisar carga ${(pending.source==='ct'?'Físico':'Virtual')}</h3><p class="inv-muted">${escape(pending.fileName)} · Las referencias repetidas se suman. El reporte reemplazará solo la fuente ${(pending.source==='ct'?'Físico':'Virtual')}.</p><div class="inv-form"><label>Hoja<select id="showroomSheet">${pending.sheets.map((entry,index)=>`<option value="${index}" ${index===pending.sheetIndex?'selected':''}>${escape(entry.name)}</option>`).join('')}</select></label><label>Fila de encabezados<input id="showroomHeaderRow" type="number" min="1" value="${layout.headerRow+1}"></label><label>Fecha de corte *<input id="showroomAsOf" type="date" value="${escape(layout.asOf||fileDate(pending.fileName))}"></label>${Object.entries(labels).filter(([key])=>pending.source==='ad'||!['totalValue','currency','stockType'].includes(key)).map(([key,label])=>`<label>${label}<select id="showroomMap_${key}"><option value="">No indicada</option>${headers.map((header,index)=>`<option value="${index}" ${layout.columns[key]===index?'selected':''}>${index+1}. ${escape(header||'Columna sin título')}</option>`).join('')}</select></label>`).join('')}<label>Separador decimal<select id="showroomDecimal"><option value="comma">Coma decimal: 1.234,56</option><option value="dot">Punto decimal: 1,234.56</option><option value="auto">Detectar; rechazar cifras ambiguas</option></select></label><label>Unidad si no hay columna<input id="showroomUnit" value="UND"></label><label>Almacén, opcional<input id="showroomWarehouse" placeholder="Todos; separar códigos con coma"></label>${pending.source==='ad'?`<label>Tipos de stock a incluir<input id="showroomStockType" value="${escape((layout.suggestedStockTypes||[]).join(', '))}" placeholder="Todos; separar tipos con coma"><small>${escape((layout.stockTypes||[]).join(' · '))}</small></label>`:''}<label class="inv-wide"><span><input id="showroomScope" type="checkbox" checked style="width:auto"> Este reporte corresponde al showroom y usa unidades comparables.</span></label></div><div class="inv-actions"><button class="btn btn-outline" data-show-inv="preview">Calcular vista previa</button><button class="btn btn-primary" id="showroomConfirmImport" data-show-inv="confirm" disabled>Confirmar carga</button><button class="btn btn-outline" data-show-inv="cancel-import">Cancelar</button></div><div id="showroomImportPreview" class="inv-preview">Revisa las columnas y la fecha de corte antes de confirmar.${pending.source==='ad'?'<br>El campo de valor es el total en DOP de cada fila, nunca un precio unitario. Una celda vacía se carga sin valoración.':''}</div>${pending.source==='ad'?'<div id="showroomValuationOptions" class="inv-notice" hidden><label><input type="checkbox" id="showroomAcceptValuationExceptions"> Acepto conservar las cantidades de estas filas y cargar sus importes como Sin valoración.</label></div>':''}`);
  }
  function importOptions(){
    const mapping={};['code','description','quantity','totalValue','unit','warehouse','location','batch','availability','stockType','currency'].forEach(key=>{const value=document.getElementById('showroomMap_'+key)?.value;if(value!==undefined&&value!=='')mapping[key]=Number(value);});
    const asOf=document.getElementById('showroomAsOf').value;if(!asOf)throw new Error('Indica la fecha de corte del reporte.');
    if(!document.getElementById('showroomScope').checked)throw new Error('Confirma el alcance de los reportes antes de comparar.');
    return {source:pending.source,fileName:pending.fileName,fileHash:pending.fileHash,asOf,headerRow:Number(document.getElementById('showroomHeaderRow').value)-1,mapping,stockTypes:(document.getElementById('showroomStockType')?.value||'').split(',').map(value=>value.trim()).filter(Boolean),decimal:document.getElementById('showroomDecimal').value,unitDefault:document.getElementById('showroomUnit').value||'UND',allowUnvaluedAmounts:pending.source==='ad',acceptValuationExceptions:document.getElementById('showroomAcceptValuationExceptions')?.checked===true,warehouses:document.getElementById('showroomWarehouse').value.split(',').map(value=>value.trim()).filter(Boolean)};
  }
  function previewImport(){
    if(!pending)return;
    pending.preview=null;document.getElementById('showroomConfirmImport').disabled=true;
    try{
      const options=importOptions(),sheet=pending.sheets[pending.sheetIndex],prepared=D.prepareCodes(sheet.matrix,{codeColumn:options.mapping.code,headerRow:options.headerRow,formats:sheet.formats,corrections:pending.codeCorrections[pending.sheetIndex]});
      const source=D.consolidate(prepared.matrix,options);pending.preview=source;
      const exceptionRows=new Set(source.valuationExceptions.map(row=>row.row));
      const blocking=source.invalidRows.filter(row=>!exceptionRows.has(row.row));
      const exceptionBox=document.getElementById('showroomValuationOptions');
      if(exceptionBox)exceptionBox.hidden=!source.valuationExceptions.length||!!blocking.length;
      const exceptions=source.valuationExceptions.length?`<div class="inv-notice" role="status"><strong>${number(source.valuationExceptions.length)} filas con errores de valoración.</strong> ${options.acceptValuationExceptions&&!blocking.length?'Se conservarán sus cantidades, sin sumar estos importes.':'Corrige los importes o acepta conservar las cantidades sin valoración.'}<details open><summary>Ver filas y motivos</summary><ul>${source.valuationExceptions.map(row=>`<li>Fila ${row.row} · ${escape(row.code)}: ${escape(row.message)}</li>`).join('')}</ul></details></div>`:'';
      if(prepared.corrections.length)source.codeCorrections=prepared.corrections;
      if(prepared.formattedCount)source.warnings.push('Se '+(prepared.formattedCount===1?'conservó 1 referencia':'conservaron '+prepared.formattedCount+' referencias')+' con ceros iniciales según su formato de Excel.');
      document.getElementById('showroomImportPreview').innerHTML=`<strong>${number(source.acceptedRowCount)} filas → ${number(source.materials.length)} materiales consolidados</strong><br>Cantidad total: ${number(source.totals.quantity)} · ${escape(Object.keys(source.totals.byUnit).join(', '))}<br>${number(source.repeatedMaterials)} materiales con filas repetidas · ${number(source.filteredRows)} filas excluidas por alcance${source.stockTypes?.length?' · '+escape(source.stockTypes.join(', ')):''}${source.source==='ad'?`<br>Valor total virtual: ${money(source.totals.totalValueDop)}${source.totals.missingValueMaterials?` · ${number(source.totals.missingValueMaterials)} materiales sin valoración completa`:''}`:''}${source.warnings.map(value=>`<div>${escape(value)}</div>`).join('')}${importProblems(blocking,prepared.corrections)}${exceptions}<details><summary>Primeros materiales consolidados</summary><table class="inv-table"><thead><tr><th>Código</th><th>Cantidad</th><th>Filas sumadas</th><th>Valor virtual</th></tr></thead><tbody>${source.materials.slice(0,8).map(row=>`<tr><td>${escape(row.code)}</td><td>${number(row.quantity)}</td><td>${row.rowCount}</td><td>${source.source==='ad'?money(row.totalValueDop):'No se valora desde el conteo físico'}</td></tr>`).join('')}</tbody></table></details>`;
      document.getElementById('showroomConfirmImport').disabled=!source.valid;
      return source.valid?source:null;
    }catch(error){pending.preview=null;const box=document.getElementById('showroomValuationOptions');if(box)box.hidden=true;document.getElementById('showroomImportPreview').innerHTML=`<div class="inv-notice inv-error" role="alert">${escape(error.message)}</div>${importProblems(error.invalidRows||[])}`;return null;}
  }
  function importProblems(errors,corrections=[]){
    const review=new Map();for(const row of [...corrections,...errors.filter(row=>row.field==='code')])review.set(row.row+':'+row.column,row);
    const problems=errors.length?`<div class="inv-notice inv-error" role="alert">${number(errors.length)} ${errors.length===1?'fila pendiente':'filas pendientes'} de corregir. La carga completa está bloqueada; no se omiten estas filas.<ul>${errors.map(row=>`<li>Fila ${row.row}${row.column?', celda '+XLSX.utils.encode_cell({r:row.row-1,c:row.column-1}):''}: ${escape(row.message)}</li>`).join('')}</ul></div>`:'';
    if(!review.size)return problems;
    return problems+`<section class="inv-notice"><strong>Revisar referencias · hoja ${escape(pending.sheets[pending.sheetIndex].name)}</strong><p>Escribe el código exacto como texto y pulsa «Calcular vista previa». Si Excel redondeó un código largo, confirma la referencia en el origen.</p><div class="showroom-code-list">${[...review.values()].map(row=>{const key=(row.row-1)+':'+(row.column-1),value=pending.codeCorrections[pending.sheetIndex]?.[key]||'';return `<div class="showroom-code-row"><div><strong>Celda ${XLSX.utils.encode_cell({r:row.row-1,c:row.column-1})}</strong><small>Valor leído: ${escape(pending.sheets[pending.sheetIndex].matrix[row.row-1]?.[row.column-1]??'Vacío')}</small></div><label>Referencia exacta<input type="text" aria-label="Referencia exacta fila ${row.row}" data-show-code-row="${row.row}" data-show-code-column="${row.column}" value="${escape(value)}" placeholder="Escribe la referencia exacta"></label></div>`;}).join('')}</div></section>`;
  }
  async function confirmImport(){
    const snapshot=previewImport();if(!snapshot)return;
    const draft=pending,account=user?.id,hash=await sha(snapshot.semanticKey);
    if(pending!==draft||pending.preview!==snapshot||!account||user?.id!==account||!can('importar')&&!can('editar'))throw new Error('La carga o la sesión cambió. Recalcula la vista previa antes de confirmar.');
    snapshot.semanticHash=hash;delete snapshot.semanticKey;
    snapshot.worksheet=pending.sheets[pending.sheetIndex].name;snapshot.importedBy=user?.email||'';
    const previous=data.sources[snapshot.source];
    if(previous?.semanticHash===snapshot.semanticHash){cancelImport();notify('Este reporte ya está cargado. Se reconoció por su contenido; no se sumó de nuevo.');return;}
    data.sources[snapshot.source]=snapshot;
    data.settings.importLog=[{source:snapshot.source,fileName:snapshot.fileName,asOf:snapshot.asOf,semanticHash:snapshot.semanticHash,at:snapshot.importedAt,by:snapshot.importedBy,materials:snapshot.materials.length},...(data.settings.importLog||[])].slice(0,30);
    pending=null;document.getElementById('showroomImportDialog')?.remove();filters.page=0;render();
    notify('Reporte consolidado. Guardando el inventario compartido…');await save();notify('Reporte guardado. Las otras sesiones autorizadas recibirán la actualización.');
  }
  function cancelImport(){pending=null;document.getElementById('showroomImportDialog')?.remove();if(sync){sync.markDirty();sync.refresh().catch(()=>{});}}
  function openCase(code){
    const row=report().rows.find(item=>item.code===code);if(!row)return;editor=code;const follow=getCase(code),editable=can('editar');
    modal('showroomCaseDialog',`<h3>${escape(row.code)} · ${escape(row.description)}</h3><p class="inv-muted">Físico ${number(row.ctQty)} · Virtual ${number(row.adQty)} · Diferencia ${number(row.difference)} · Impacto ${money(row.impactDop)}</p><div class="inv-form"><label>Estado<select id="showroomCase_status" ${!editable?'disabled':''}>${Object.entries(workflow).map(([key,label])=>`<option value="${key}" ${key===follow.status?'selected':''}>${label}</option>`).join('')}</select></label><label>Responsable<input id="showroomCase_owner" value="${escape(follow.owner)}" ${!editable?'readonly':''}></label><label>Referencia de ajuste / soporte<input id="showroomCase_document" value="${escape(follow.document)}" ${!editable?'readonly':''}></label><label class="inv-wide">Notas de revisión<textarea id="showroomCase_note" rows="4" ${!editable?'readonly':''}>${escape(follow.note)}</textarea></label></div><p class="inv-muted">Registrar el seguimiento no cambia las cantidades de los reportes. Un ajuste debe verificarse en una nueva carga.</p><div class="inv-actions">${editable?'<button class="btn btn-primary" data-show-inv="save-case">Guardar seguimiento</button>':''}<button class="btn btn-outline" data-show-inv="close-case">Cerrar</button></div><details><summary>Detalle de filas consolidadas Físico / virtual</summary>${['ct','ad'].map(source=>`<h4 style="margin-top:12px">${source==='ct'?'Físico':'Virtual'}</h4><div class="table-wrap"><table class="inv-table"><thead><tr><th>Fila</th><th>Almacén</th><th>Ubicación / sector</th><th>Responsable / nota de origen</th><th>Lote / tipo de stock</th><th>Cantidad</th><th>Valor DOP</th></tr></thead><tbody>${(row[source]?.details||[]).map(detail=>`<tr><td>${detail.row}</td><td>${escape(detail.warehouse)}</td><td>${escape([detail.location,detail.area].filter(Boolean).join(" · "))}</td><td>${escape(detail.responsible||'')}<small>${escape(detail.sourceNote||'')}</small></td><td>${escape(detail.batch||detail.stockType||'')}</td><td>${number(detail.quantity)} ${escape(detail.unit)}</td><td>${source==='ad'?money(detail.totalValueDop):'—'}</td></tr>`).join('')||'<tr><td colspan="7">No registrado en esta fuente.</td></tr>'}</tbody></table></div>`).join('')}</details>`);
  }
  function readCaseForm(){return Object.fromEntries(['status','owner','document','note'].map(key=>[key,document.getElementById('showroomCase_'+key)?.value||'']));}
  async function saveCase(){
    if(!can('editar')||!editor)throw new Error('No tienes permiso para cambiar el seguimiento.');
    const fields=readCaseForm();if(!workflow[fields.status])throw new Error('Estado no válido.');
    if(['rectificado','justificado'].includes(fields.status)&&(!fields.note.trim()||!fields.document.trim()))throw new Error('Indica una nota y una referencia de soporte para documentar la rectificación o justificación.');
    data.cases[caseKey(editor)]={...fields,updatedAt:new Date().toISOString(),updatedBy:user?.email||''};editor=null;document.getElementById('showroomCaseDialog')?.remove();renderTable();await save();
  }
  function downloadBackup(){if(!sync)return;const blob=new Blob([JSON.stringify(sync.exportPending(),null,2)],{type:'application/json'}),url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download='TMS-showroom-pendiente.json';a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);}
  async function exportExcel(){
    if(!can('ver')||exporting)return;
    const account=user?.id,guard=()=>{if(!can('ver')||!account||user?.id!==account)throw new Error('La sesión o el acceso cambió. Abre nuevamente el showroom para exportar.');};
    const button=document.querySelector('[data-show-inv="export"]');exporting=true;if(button){button.disabled=true;button.textContent='Preparando informe…';}
    try{
      await window.ShowroomExecutiveExcel.load();guard();const result=report();if(!result.ready)throw new Error('Carga ambos reportes antes de exportar.');
      const context={rows:result.rows,totalRows:result.rows.length,physicalAsOf:data.sources.ct.asOf,virtualAsOf:data.sources.ad.asOf,scope:'Todas las referencias de ambos inventarios',search:'',at:new Date().toISOString()};
      const book=window.ShowroomExecutiveExcel.createWorkbook(window.ExcelJS,context),bytes=await book.xlsx.writeBuffer();guard();
      const url=URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})),link=document.createElement('a');
      link.href=url;link.download='TMS Conciliacion Showroom '+context.physicalAsOf+'.xlsx';document.body.appendChild(link);link.click();link.remove();setTimeout(()=>URL.revokeObjectURL(url),60000);
      notify('Informe completo descargado: '+context.rows.length+' referencias de ambos inventarios, incluidas las que coinciden.');
    }finally{exporting=false;const current=document.querySelector('[data-show-inv="export"]');if(current){current.disabled=!can('ver')||!report().ready;current.textContent='Exportar Excel completo';}}
  }
  function showRegistration(status){
    filters.status=status;filters.search='';filters.followup='';filters.page=0;
    const search=document.getElementById('showroomSearch'),follow=document.getElementById('showroomFollowup'),select=document.getElementById('showroomStatus');
    if(search)search.value='';if(follow)follow.value='';if(select)select.value=status;
    renderTable();document.getElementById('showroomResults')?.scrollIntoView({block:'start',behavior:'smooth'});
  }
  function resetImportReview(){
    pending.preview=null;document.getElementById('showroomConfirmImport').disabled=true;
    const box=document.getElementById('showroomValuationOptions'),accept=document.getElementById('showroomAcceptValuationExceptions');
    if(box){box.hidden=true;accept.checked=false;}
  }
  document.addEventListener('change',event=>{
    const target=event.target;
    if(target.dataset?.showInvFile){prepareImport(target.dataset.showInvFile,target.files[0]).catch(error=>notify(error.message));target.value='';}
    if(target.id==='showroomSheet'&&pending){pending.sheetIndex=Number(target.value);renderImportDialog();}
    if(target.id==='showroomHeaderRow'&&pending){const index=Number(target.value)-1,headers=pending.sheets[pending.sheetIndex].matrix[index]||[];document.querySelectorAll('[id^="showroomMap_"]').forEach(select=>{select.innerHTML='<option value="">No indicada</option>'+headers.map((value,col)=>`<option value="${col}">${col+1}. ${escape(value||'Sin título')}</option>`).join('');});}
    if(pending&&target.closest('#showroomImportDialog')&&target.id!=='showroomSheet'){
      if(target.id==='showroomAcceptValuationExceptions')previewImport();
      else resetImportReview();
    }
    if(['showroomStatus','showroomFollowup'].includes(target.id)){filters[target.id==='showroomStatus'?'status':'followup']=target.value;filters.page=0;renderTable();}
  });
  document.addEventListener('input',event=>{
    const target=event.target;
    if(target.id==='showroomSearch'){filters.search=target.value;filters.page=0;renderTable();}
    if(target.closest('#showroomImportDialog')&&pending&&target.id!=='showroomAcceptValuationExceptions'){
      if(target.dataset.showCodeRow){const overrides=pending.codeCorrections[pending.sheetIndex]||(pending.codeCorrections[pending.sheetIndex]={});overrides[(Number(target.dataset.showCodeRow)-1)+':'+(Number(target.dataset.showCodeColumn)-1)]=target.value;}
      resetImportReview();
    }
    if(target.closest('#showroomCaseDialog'))sync?.markDirty();
  });
  document.addEventListener('click',event=>{
    const button=event.target.closest('[data-show-inv]');if(!button||button.disabled)return;
    const actions={'pending-registration':()=>showRegistration('pending_registration'),'pending-provisional':()=>showRegistration('pending_provisional'),preview:previewImport,confirm:confirmImport,'cancel-import':cancelImport,'case':()=>openCase(button.dataset.code),'save-case':saveCase,'close-case':()=>{editor=null;document.getElementById('showroomCaseDialog')?.remove();sync?.markDirty();sync?.refresh().catch(()=>{});},export:exportExcel,backup:downloadBackup,prev:()=>{filters.page--;renderTable();},next:()=>{filters.page++;renderTable();},reload:async()=>{if(syncState.conflict&&!confirm('¿Cargar la versión compartida? Puedes descargar tu copia antes de continuar.'))return;pending=null;editor=null;document.getElementById('showroomImportDialog')?.remove();document.getElementById('showroomCaseDialog')?.remove();if(sync?.getState().revision===null)await start();else if(syncState.conflict){await sync.discardAndReload();window.ShowroomCounts?.discardDraft();window.ShowroomCounts?.mount();}else if(sync?.getState().dirty)await save();else await sync?.refresh();notify('Versión compartida del inventario actualizada.');}};
    try{Promise.resolve(actions[button.dataset.showInv]?.()).catch(error=>notify(error.message));}catch(error){notify(error.message);}
  });
  window.addEventListener('beforeunload',event=>{if(hasDraft()||sync?.getState().dirty||noteDraft&&noteStorageError){event.preventDefault();event.returnValue='';}});
  window.addEventListener('tms-permissions-changed',()=>{
    if(!can('ver'))noteReset();else if(!can('editar')&&noteDialog)noteRender();
    if(!can('ver')&&sync){sync.stop();data=empty();user=null;pending=null;editor=null;document.getElementById('showroomImportDialog')?.remove();document.getElementById('showroomCaseDialog')?.remove();render();}
  });
  client()?.auth.onAuthStateChange?.((event,session)=>{if(user&&(event==='SIGNED_OUT'||session?.user&&session.user.id!==user.id)){sync?.stop();data=empty();user=null;noteReset();}});
  // Hide the overlay when navigating to another module, but retain the tiny
  // draft so the user can return without affecting another view's save action.
  const showroomView=document.getElementById('showroom');
  if(showroomView&&typeof MutationObserver!=='undefined')new MutationObserver(()=>{
    if(!showroomView.classList.contains('active')&&noteDialog)noteHide();
  }).observe(showroomView,{attributes:true,attributeFilter:['class','hidden']});
  const previousSave=window.guardarCambiosVistaActual;
  window.guardarCambiosVistaActual=function(){if(document.querySelector('.view.active')?.id==='showroom')return save().catch(error=>notify(error.message));return previousSave?previousSave():window.guardarEnSupabase();};
  window.TMSShowroom={edit:editInventory,currentUser:()=>user,can,markDraft:()=>sync?.markDirty(),pairKey,open,start,render,prepareImport,confirmImport,save,getReport:report,getState:()=>copy(data),getSyncState:()=>sync?.getState()||syncState};
})();
