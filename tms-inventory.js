(function () {
  'use strict';
  const D=window.InventoryDomain, copy=value=>JSON.parse(JSON.stringify(value));
  const empty=()=>({version:1,sources:{ct:null,ad:null},cases:{},settings:{sameScope:true}});
  const escape=value=>String(value??'').replace(/[&<>"']/g,char=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[char]));
  const number=value=>value===null||value===undefined?'—':new Intl.NumberFormat('es-DO',{maximumFractionDigits:3}).format(value);
  const money=value=>value===null||value===undefined?'Sin valoración':new Intl.NumberFormat('es-DO',{style:'currency',currency:'DOP',maximumFractionDigits:2}).format(value);
  let usdRate = '';
  const equivalentFormat = new Intl.NumberFormat('es-DO',{minimumFractionDigits:2,maximumFractionDigits:2});
  const displayRate = input => {
    if (!/^\d{1,6}(?:[.,]\d{1,6})?$/.test(input.trim())) return null;
    const rate = Number(input.trim().replace(',', '.'));
    return Number.isFinite(rate) && rate > 0 ? rate : null;
  };
  const getUsdRate = () => usdRate.trim() ? displayRate(usdRate) : (savedPoint()?.usdRate ?? D.defaultUsdRate(data.settings));
  const displayUsd = value => {
    const rate = getUsdRate();
    return value !== null && value !== '' && Number.isFinite(Number(value)) && rate ? equivalentFormat.format(Number(value) / rate) : '—';
  };
  function currencyValue(value) {
    const valid = value !== null && value !== undefined && value !== '' && Number.isFinite(Number(value));
    return `<span class="inv-currency-pair"><span><small>DOP</small><strong>${valid?equivalentFormat.format(Number(value)):'—'}</strong></span><span><small>USD</small><strong data-inv-usd="${valid?Number(value):''}">${displayUsd(value)}</strong></span></span>`;
  }
  function impactValue(amount, summary) {
    if (summary.unvalued > 0 && summary.valued === 0) {
      return '<strong class="inv-impact-status">Sin valoración</strong>';
    }
    const partial = summary.unvalued > 0 ? `<small class="inv-impact-status">Solo partidas valoradas · ${number(summary.unvalued)} sin valorar</small>` : '';
    return currencyValue(amount) + partial;
  }
  function rateControl() {
    const point=currentPoint(),saved=point&&savedPoint(point),fallback=D.defaultUsdRate(data.settings);
    return `<div class="inv-rate-display"><label for="inventoryUsdRate">Tasa DOP por 1 USD</label><input id="inventoryUsdRate" type="text" inputmode="decimal" autocomplete="off" maxlength="13" placeholder="Ingresar tasa" value="${escape(usdRate||saved?.usdRate||fallback||'')}" aria-describedby="inventoryUsdHint">${can('editar')&&point?`<button class="btn btn-outline btn-sm" data-inv="save-rate" data-pair="${escape(pairKey())}">Guardar tasa</button>`:''}<small id="inventoryUsdHint">${saved?.usdRate?'Tasa registrada para este corte.':fallback?'Última tasa guardada · se conserva para los próximos cortes.':'Sin tasa guardada. Regístrala una vez para futuros cortes.'}</small></div>`;
  }
  const unitMoney=value=>value===null||value===undefined?'Sin valoración':new Intl.NumberFormat('es-DO',{style:'currency',currency:'DOP',minimumFractionDigits:2,maximumFractionDigits:6}).format(value);
  const can=action=>!!(window.TMSAuditCore&&window.TMSAuditCore.hasPermission('inventario',action));
  const client=()=>typeof SB!=='undefined'?SB:window.SB;
  let data=empty(),sync=null,user=null,starting=null,pending=null,editor=null,message='',syncState={phase:'disconnected'};
  const filters={search:'',status:'differences',searchStatus:'all',followup:'',page:0};
  const activeStatus=()=>filters.search.trim()?filters.searchStatus:filters.status;
  const statuses={equal:'Coincide',difference:'Diferencia',only_ct:'Solo CT',only_ad:'Solo AD',unit_conflict:'Unidades incompatibles'};
  const workflow={pendiente:'Pendiente',en_revision:'En revisión',rectificado:'Rectificación registrada',justificado:'Diferencia justificada'};
  const pairKey=()=>[data.sources.ct?.semanticHash||'ct-pendiente',data.sources.ad?.semanticHash||'ad-pendiente'].join(':');
  const caseKey=code=>pairKey()+':'+code;
  const getCase=code=>data.cases[caseKey(code)]||{status:'pendiente',note:'',owner:'',document:''};
  const report=()=>D.compare(data.sources.ct,data.sources.ad);
  const hasDraft=()=>!!(pending||editor||window.InventoryCounts?.hasDraft()||window.InventoryTrace?.hasDraft());
  function notify(value){message=value;const node=document.getElementById('inventoryMessage');if(node){node.textContent=message;node.hidden=!message;}}
  function syncStatus(state){
    syncState=state;window.InventoryCounts?.onSync(state);window.InventoryTrace?.onSync(state);
    const badge=document.getElementById('inventorySyncStatus');
    if(badge)badge.textContent=({loading:'Cargando…',synced:'Inventario sincronizado',pending:'Cambios pendientes',saving:'Guardando inventario…',offline:'Sin conexión',conflict:'Actualización pendiente'})[state.phase]||'Sincronización pendiente';
    const panel=document.getElementById('inventorySyncPanel');
    if(panel){panel.hidden=!state.conflict&&state.phase!=='offline'&&!state.error;panel.innerHTML=`<span>${escape(state.conflict?'Otra sesión actualizó el inventario. Tus cambios se conservan. Descarga tu copia antes de cargar la versión compartida.':state.error||'Se reintentará al volver la conexión.')}</span><div class="inv-actions"><button class="btn btn-outline btn-sm" data-inv="backup">Descargar mi copia</button><button class="btn btn-outline btn-sm" data-inv="reload">${state.conflict?'Cargar versión compartida':'Reintentar'}</button></div>`;}
  }
  function getSync(){
    if(!sync)sync=window.TMSSessionSync.create({snapshotCache:window.TMSSnapshotCache,
      namespace:'tms_inventory',getSnapshotRpc:'tms_inventory_get_snapshot',saveSnapshotRpc:'tms_inventory_save_snapshot',selectSaveRequest:window.InventoryCommentSave?.select,realtimeTable:'tms_inventory_sync_state',getClient:client,
      capture:()=>({tms_inventory_state:[{id:true,payload:copy(data)}]}),
      applySnapshot:snapshot=>{const row=snapshot.tables?.tms_inventory_state?.[0];if(!row?.payload)throw new Error('No se recibió el inventario compartido.');const oldPair=pairKey();data=copy(row.payload);if(pairKey()!==oldPair)usdRate='';render();},
      onStatus:syncStatus,hasDraft,
      captureDrafts:()=>[...(editor?[{type:'case',code:editor,values:readCaseForm(),movement:window.InventoryTrace?.readCase()}]:[]),...(window.InventoryCounts?.captureDrafts()||[]),...(window.InventoryTrace?.captureDrafts()||[])],
      restoreDrafts:drafts=>{window.InventoryCounts?.restoreDrafts(drafts);const draft=drafts?.find(row=>row.type==='case');if(draft){openCase(draft.code);Object.entries(draft.values).forEach(([key,value])=>{const el=document.getElementById('inventoryCase_'+key);if(el)el.value=value;});window.InventoryTrace?.restoreCase(draft.movement);}window.InventoryTrace?.restoreDrafts(drafts);}
    });
    return sync;
  }
  async function start(){
    if(!can('ver'))throw new Error('Tu rol no tiene acceso al inventario.');
    if(starting)return starting;
    starting=(async()=>{
      const result=await client().auth.getUser();if(result.error)throw result.error;
      const next=result.data?.user;if(!next)throw new Error('Inicia sesión para usar el inventario.');
      if(user&&user.id!==next.id){sync?.stop();data=empty();pending=null;editor=null;usdRate='';}
      user=next;await getSync().start(user);
    })();
    try{await starting;}catch(error){notify(error.message);throw error;}finally{starting=null;}
  }
  async function open(){render();try{await start();}catch(_){} }
  async function save(){
    if(!can('editar')&&!can('importar'))throw new Error('Tu rol solo puede consultar el inventario.');
    if(!sync||sync.getState().revision===null)await start();
    getSync().markDirty();
    try{return await sync.save();}catch(error){notify(error.message);throw error;}
  }
  const compactDate=value=>typeof value==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(value)?value.split('-').reverse().join('/'):value;
  function sourceCard(source,label){
    const s=data.sources[source];
    const ware=s?[...new Set(s.materials.flatMap(row=>row.warehouses||[]))].join(', '):'';
    return `<section class="card inv-source inv-source-compact"><div class="inv-actions inv-source-top"><h3>${label}</h3><span class="inv-pill">${s?'Corte '+escape(compactDate(s.asOf)):'Pendiente'}</span></div>
      ${s?`<dl class="inv-source-metrics"><div><dt>Materiales</dt><dd>${number(s.materials.length)}</dd></div><div><dt>Unidades</dt><dd>${number(s.totals.quantity)}</dd></div>${source==='ad'?`<div><dt>Valor AD</dt><dd>${currencyValue(s.totals.totalValueDop)}</dd></div>`:''}</dl>`:'<p>Sin reporte cargado</p>'}
      <div class="inv-actions">${can('importar')||can('editar')?`<label class="btn btn-outline" for="inventory${source.toUpperCase()}File">${s?'Reemplazar reporte':'Seleccionar reporte'}</label><input id="inventory${source.toUpperCase()}File" type="file" accept=".xlsx,.xls,.csv,.txt" data-inv-file="${source}" style="display:none">`:''}</div>
      ${s?`<details class="inv-source-details"><summary>Detalles del reporte</summary><strong>${escape(s.fileName)}</strong><p>${number(s.acceptedRowCount)} filas · ${number(s.repeatedMaterials)} referencias consolidadas${ware?' · Almacén '+escape(ware):''}</p>${s.stockTypes?.length?`<p>Tipo de stock: ${escape(s.stockTypes.join(', '))}</p>`:''}${s.filteredRows?`<p>${number(s.filteredRows)} filas excluidas por alcance</p>`:''}${s.valuationExceptions?.length?`<p>${number(s.valuationExceptions.length)} excepciones de valoración aceptadas</p>`:''}</details>`:''}</section>`;
  }
  function savedPoint(point){
    return (data.settings?.reconciliationHistory||[]).find(p=>p.ct===(point?.ct||data.sources.ct?.semanticHash)&&p.ad===(point?.ad||data.sources.ad?.semanticHash)&&(!point||p.scope===point.scope&&p.date===point.date));
  }
  function currentPoint(result){
    if(data.settings?.sameScope===false)return null;
    const point=D.comparablePoint(data.settings?.reconciliationHistory,D.reconciliationPoint(data.sources.ct,data.sources.ad,result));
    if(!point)return null;
    const saved=savedPoint(point);
    return saved?.usdRate?D.valuationPoint(point,saved.usdRate):point;
  }
  function historyPoints(result){
    const now=currentPoint(result),saved=D.reconciliationHistory(data.settings?.reconciliationHistory,now);
    const scope=now?.scope||saved.at(-1)?.scope;
    return {now,points:saved.filter(item=>item.scope===scope)};
  }
  const historyMoney=value=>Number.isFinite(value)?equivalentFormat.format(value):'—';
  function trendPanel(result){
    const {now,points:all}=historyPoints(result),points=all.slice(-12),top=Math.max(1,...points.map(p=>p.differences));
    const newest=points.at(-1),previous=points.at(-2);
    const delta=newest&&previous?newest.differences-previous.differences:null;
    const missing=(!now&&data.sources.ct&&data.sources.ad)?'Corte actual no registrado: verifica que ambos reportes correspondan al mismo corte y alcance.':'';
    const signal=delta===null?'':delta===0?'Sin cambio frente al corte anterior':`${delta>0?'+':'−'}${number(Math.abs(delta))} frente al corte anterior`;
    return `<section class="card inv-trend" aria-labelledby="inventoryTrendTitle"><div class="inv-actions inv-source-top"><h3 id="inventoryTrendTitle">Evolución de diferencias CT / AD</h3>${signal?`<span class="inv-pill">${signal}</span>`:''}</div>
      ${missing?`<p class="inv-trend-note">${missing}</p>`:''}
      ${points.length?`<ol class="inv-trend-list inv-trend-expanded" aria-label="Diferencias de inventario por corte">${points.map(p=>`<li><time datetime="${escape(p.date)}">${escape(compactDate(p.date))}</time><div class="inv-trend-main"><div class="inv-trend-value"><strong>${number(p.differences)}</strong> de ${number(p.materials)}${p.unitConflicts?` · ${number(p.unitConflicts)} por revisar`:''}</div><div class="inv-trend-bar" aria-hidden="true"><span style="width:${p.differences/top*100}%"></span></div></div><dl class="inv-trend-metrics"><div><dt>Sin importe</dt><dd>${number(p.unvalued)}</dd></div><div><dt>Valoradas</dt><dd>${number(p.valued)}</dd></div><div><dt>Impacto DOP</dt><dd>${historyMoney(p.grossImpactDop)}</dd></div><div><dt>Equiv. USD</dt><dd>${historyMoney(p.grossImpactUsd)}</dd>${p.usdRate?`<small>Tasa ${number(p.usdRate)}</small>`:''}</div></dl></li>`).join('')}</ol>`:''}
      ${points.length<2?`<p class="inv-trend-note">${points.length?'Primer corte comparable disponible.':'Sin cortes comparables guardados.'}</p>`:`<p class="inv-trend-note">Barras: diferencias de cantidad · Hasta 12 cortes · — = dato no disponible · Sin importe incluye unidades por revisar.</p>`}
      <details class="inv-trend-method"><summary>Cómo se calcula el impacto total valorado</summary><p>Por material: diferencia = AD − CT; costo unitario = valor total del stock AD ÷ cantidad AD. Impacto total DOP = suma de |diferencia| × costo unitario, sin compensar faltantes con sobrantes. Solo compara unidades compatibles con costo AD conocido y cantidad AD positiva; sin costo no se inventa un importe (cero explícito sí es válido). El neto conserva el signo de cada diferencia. El equivalente USD divide el impacto DOP por la tasa registrada en cada corte. Los nuevos cortes utilizan la última tasa guardada hasta que se cambie; los cortes anteriores conservan su valor o quedan — si no tienen tasa.</p></details></section>`;
  }
  async function saveRate(button){
    if(!can('editar'))throw new Error('Tu perfil no puede guardar tasas.');
    if(pending||editor||hasDraft()||sync?.getState().dirty||sync?.getState().saving||syncState.conflict)throw new Error('Resuelve los cambios pendientes antes de guardar la tasa.');
    if(button.dataset.pair!==pairKey())throw new Error('El corte cambió. Revisa la tasa nuevamente.');
    const point=currentPoint(),rate=displayRate(String(document.getElementById('inventoryUsdRate')?.value||''));
    if(!point||rate===null)throw new Error('Indica una tasa válida para el corte comparable.');
    data.settings ||= {};
    const next=D.valuationPoint(point,rate);
    data.settings.defaultUsdRate=rate;
    data.settings.reconciliationHistory=D.reconciliationHistory(data.settings.reconciliationHistory,next);
    usdRate='';render();await save();notify('Tasa guardada para este corte y los próximos.');
  }
  function render(){
    const mount=document.getElementById('inventoryMount');if(!mount)return;
    if(!can('ver')){mount.innerHTML='<div class="inv-empty"><h3>Inventario CT / AD</h3><p>Solicita al administrador acceso a este módulo.</p></div>';window.InventoryCounts?.reset();window.InventoryTrace?.reset();return;}
    const result=report(),s=result.summary;
    mount.innerHTML=`<header class="inv-head"><div><h2>Inventario CT / AD</h2></div><div class="inv-actions"><span id="inventorySyncStatus" class="inv-pill"></span>${window.InventoryArticleComments?.summary(data)||''}<button class="btn btn-outline" data-inv="export" ${!result.ready?'disabled':''}>Exportar Excel</button></div></header><div id="inventoryMessage" class="inv-notice" role="status" ${!message?'hidden':''}>${escape(message)}</div><div id="inventorySyncPanel" class="inv-notice" hidden></div>${data.sources.ad?rateControl():''}<div class="inv-sources">${sourceCard('ct','Caribetrans · CT')}${sourceCard('ad','Álvarez Dominicana · AD')}</div>${result.ready?`<div class="inv-grid"><div class="inv-kpi"><span>Impacto total valorado</span>${impactValue(s.grossImpactDop,s)}</div><div class="inv-kpi"><span>Materiales con diferencia de cantidad</span><strong>${number(s.differences-s.unitConflicts)}</strong><small>${number(s.equal)} coinciden${s.unitConflicts?' · '+number(s.unitConflicts)+' con unidades por revisar':''}</small></div><div class="inv-kpi"><span>Diferencias sin importe calculado</span><strong>${number(s.unvalued)}</strong></div><div class="inv-kpi"><span>Diferencia neta valorada · AD − CT</span>${impactValue(s.netImpactDop,s)}</div></div>${result.issues.map(issue=>`<div class="inv-notice">${escape(issue)}</div>`).join('')}${trendPanel(result)}${priorityPanels(result)}<section class="card"><div class="card-title">Conciliación y rectificación</div><div class="inv-toolbar"><input id="inventorySearch" type="search" placeholder="Buscar material o descripción" value="${escape(filters.search)}"><select id="inventoryStatus"><option value="differences">Con diferencias</option><option value="all">Todos</option><option value="equal">Coinciden</option><option value="only_ct">Solo CT</option><option value="only_ad">Solo AD</option><option value="unvalued">Sin valoración</option><option value="unit_conflict">Unidades incompatibles</option></select><select id="inventoryFollowup"><option value="">Todo el seguimiento</option>${Object.entries(workflow).map(([key,label])=>`<option value="${key}">${label}</option>`).join('')}</select></div><div id="inventoryResults"></div></section>`:`<div class="inv-empty"><h3>${data.sources.ct?'Falta cargar el reporte AD':data.sources.ad?'Falta cargar el reporte CT':'Carga los dos reportes para comparar'}</h3></div>${trendPanel(result)}`}<details class="card inv-method"><summary>Método y herramientas</summary><p>Diferencia: AD − CT. Costo unitario: valor AD ÷ unidades AD. Impacto total: suma de impactos sin compensar sobrantes y faltantes.</p><p>Los cortes del gráfico usan el mismo día y alcance. Las unidades incompatibles aparecen por separado. Registrar seguimiento no modifica SAP ni CT.</p><button class="btn btn-outline" data-trace="ledger">Ver movimientos e historial</button></details>`;
    const status=document.getElementById('inventoryStatus');if(status)status.value=activeStatus();
    const followup=document.getElementById('inventoryFollowup');if(followup)followup.value=filters.followup;
    renderTable();syncStatus(sync?sync.getState():syncState);window.InventoryCounts?.mount();window.InventoryTrace?.mount();
  }
  function priorityPanels(result){
    const ranks=window.InventoryCountDomain.priorities(result);
    const panel=(title,rows,scenario)=>{
      const maximum=Math.max(0,...rows.map(row=>Math.abs(row.signedImpactDop)));
      return `<section class="card inv-top-panel inv-top-${scenario}" data-scenario="${scenario}"><div class="card-title">${title}</div><div class="table-wrap"><table class="inv-table"><thead><tr><th>Material / impacto</th><th class="inv-number">AD − CT</th><th class="inv-number">Importe DOP / USD</th><th>Conteo</th></tr></thead><tbody>${rows.map(row=>`<tr><td><strong>${escape(row.code)}</strong><small>${escape(row.description)}</small>${window.InventoryArticleComments?.historicalSummary(data,row.code)||window.InventoryArticleComments?.badge(row.code)||''}<span class="inv-priority-mobile-count">Conteo obligatorio</span><div class="inv-priority-bar" aria-hidden="true"><i style="width:${maximum?Math.max(1,Math.abs(row.signedImpactDop)/maximum*100):0}%"></i></div></td><td class="inv-number inv-top-value">${row.difference>0?'+':''}${number(row.difference)}<small class="inv-rank-stock"><span>CT ${number(row.ctQty)}</span><span>AD ${number(row.adQty)}</span><span>${escape(row.unit)}</span></small></td><td class="inv-number inv-top-value">${row.signedImpactDop>0?'+':''}${money(row.signedImpactDop)}<small class="inv-rank-usd">USD <span data-inv-usd="${row.signedImpactDop}">${displayUsd(row.signedImpactDop)}</span></small></td><td><span class="inv-pill" title="Conteo obligatorio" aria-label="Conteo obligatorio">Oblig.</span></td></tr>`).join('')||'<tr><td colspan="4">No hay diferencias valoradas de este signo.</td></tr>'}</tbody></table></div></section>`;
    };
    return `<div class="inv-priority-columns">${panel('Top 10 sobrantes · mayor importe positivo',ranks.positive,'surplus')}${panel('Top 20 faltantes · importes más negativos',ranks.negative,'shortage')}</div><div class="inv-notice">${number(ranks.mandatory.length)} materiales para conteo guiado</div>${ranks.unvalued.length?`<section class="card"><div class="card-title">Sobrantes sin valoración AD · ${ranks.unvalued.length} materiales</div><div class="table-wrap"><table class="inv-table"><thead><tr><th>Material</th><th>Cantidad sobrante</th><th>Acción</th></tr></thead><tbody>${ranks.unvalued.slice(0,10).map(row=>`<tr><td><strong>${escape(row.code)}</strong><small>${escape(row.description)}</small>${window.InventoryArticleComments?.historicalSummary(data,row.code)||window.InventoryArticleComments?.badge(row.code)||''}</td><td>${number(row.difference)}</td><td>${can('editar')?`<button class="btn btn-outline btn-sm" data-count="require" data-code="${escape(row.code)}">Añadir al guiado</button>`:'Sin valoración'}</td></tr>`).join('')}</tbody></table></div></section>`:''}`;
  }
  async function editInventory(change){
    if(!can('editar'))throw new Error('Tu rol no puede modificar conteos o datos de inventario.');
    if(!sync||sync.getState().revision===null)await start();
    change(data);render();await save();
  }
  function filteredRows(){
    const query=filters.search.trim().toLowerCase(),status=activeStatus();
    return report().rows.filter(row=>(!query||[row.code,row.description].some(value=>String(value).toLowerCase().includes(query)))&&(status==='all'||status==='differences'&&row.status!=='equal'||status==='unvalued'&&row.difference!==0&&row.impactDop===null||row.status===status)&&(!filters.followup||getCase(row.code).status===filters.followup));
  }
  function renderTable(){
    const mount=document.getElementById('inventoryResults');if(!mount)return;
    const rows=filteredRows(),pages=Math.max(1,Math.ceil(rows.length/100));filters.page=Math.min(filters.page,pages-1);
    const visible=rows.slice(filters.page*100,(filters.page+1)*100);
    const tracing=window.InventoryTraceDomain?.analyze(data),traceByCode=new Map();for(const entry of tracing?.movements||[]){const state=tracing.assessments[entry.id].status;if(state==='voided')continue;if(!traceByCode.has(entry.code))traceByCode.set(entry.code,{count:0,pending:0});const item=traceByCode.get(entry.code);item.count++;if(state!=='verified')item.pending++;}
    const valued=rows.filter(row=>Number.isFinite(row.ad?.totalValueDop)),unvalued=rows.length-valued.length;
    const subtotal=valued.reduce((sum,row)=>sum+row.ad.totalValueDop,0);
    const summary=filters.search.trim()&&rows.length?`<p class="inv-muted" id="inventoryFilteredValue" role="status"><strong>Valor AD de los resultados: ${money(valued.length?subtotal:null)}</strong>${unvalued?` · ${number(unvalued)} sin valoración${valued.length?' (total parcial)':''}`:''}</p>`:'';
    mount.innerHTML=`${summary}<div class="table-wrap"><table class="inv-table"><thead><tr><th>Material / descripción</th><th class="inv-number">CT</th><th class="inv-number">AD</th><th class="inv-number">AD − CT</th><th class="inv-number">Costo AD / unidad</th><th class="inv-number">Valor total en stock AD (RD$)</th><th class="inv-number">Impacto absoluto DOP</th><th>Seguimiento</th></tr></thead><tbody>${visible.map(row=>{const follow=getCase(row.code);return `<tr><td><strong>${escape(row.code)}</strong><small>${escape(row.description)}</small>${window.InventoryArticleComments?.historicalSummary(data,row.code)||window.InventoryArticleComments?.badge(row.code)||''}<span class="inv-unit">${escape(row.unit)} · ${statuses[row.status]}</span>${row.issues.length?`<small>${escape(row.issues.join(' '))}</small>`:''}</td><td class="inv-number">${number(row.ctQty)}<small>${row.ct?row.ct.rowCount+' filas':'No registrado'}</small></td><td class="inv-number">${number(row.adQty)}<small>${row.ad?row.ad.rowCount+' filas':'No registrado'}</small></td><td class="inv-number ${row.difference?'inv-delta':''}">${row.difference>0?'+':''}${number(row.difference)}</td><td class="inv-number">${unitMoney(row.unitCostDop)}</td><td class="inv-number"><strong>${money(row.ad?.totalValueDop)}</strong></td><td class="inv-number"><strong>${money(row.impactDop)}</strong></td><td><span class="inv-pill">${workflow[follow.status]||workflow.pendiente}</span>${follow.owner?`<small>${escape(follow.owner)}</small>`:''}${traceByCode.has(row.code)?`<small>AD: ${traceByCode.get(row.code).count} movimientos · ${traceByCode.get(row.code).pending} por verificar</small>`:''}<button class="btn btn-outline btn-sm" data-inv="case" data-code="${escape(row.code)}">${can('editar')?'Revisar':'Ver detalle'}</button></td></tr>`;}).join('')||'<tr><td colspan="8">No hay materiales con estos filtros.</td></tr>'}</tbody></table></div><div class="inv-pagination"><span>${number(rows.length)} materiales · Página ${filters.page+1} de ${pages}</span><div class="inv-actions"><button class="btn btn-outline btn-sm" data-inv="prev" ${!filters.page?'disabled':''}>Anterior</button><button class="btn btn-outline btn-sm" data-inv="next" ${filters.page>=pages-1?'disabled':''}>Siguiente</button></div></div>`;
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
      const book=XLSX.read(buffer,{type:'array',cellDates:false});
      sheets=book.SheetNames.map(name=>{
        const sheet=book.Sheets[name],matrix=XLSX.utils.sheet_to_json(sheet,{header:1,defval:null,raw:true});
        if(source==='ad'&&sheet['!ref']){
          const start=XLSX.utils.decode_range(sheet['!ref']).s;
          for(const [address,cell] of Object.entries(sheet)){
            if(address[0]==='!'||cell.t!=='e')continue;
            const {r,c}=XLSX.utils.decode_cell(address);
            if(matrix[r-start.r])matrix[r-start.r][c-start.c]=cell.w||'Error de fórmula';
          }
        }
        return {name,matrix};
      });
    }else throw new Error('Formato no compatible. Usa XLSX, XLS o CSV.');
    if(!sheets.length||sheets.every(sheet=>sheet.matrix.length===0))throw new Error('El archivo no contiene hojas con datos.');
    pending={source,fileName:file.name,fileHash,sheets,sheetIndex:0,preview:null};
    renderImportDialog();
  }
  function modal(id,html){document.getElementById(id)?.remove();const node=document.createElement('div');node.id=id;node.className='inv-modal';node.innerHTML=`<section class="inv-dialog" role="dialog" aria-modal="true">${html}</section>`;document.body.appendChild(node);return node;}
  function renderImportDialog(){
    if(!pending)return;pending.preview=null;const sheet=pending.sheets[pending.sheetIndex],layout=D.detectLayout(sheet.matrix,pending.source),headers=sheet.matrix[layout.headerRow]||[];
    const labels={code:'Material / código *',description:'Descripción',quantity:'Cantidad física / stock *',totalValue:'Valor TOTAL AD en DOP *',unit:'Unidad',warehouse:'Almacén',location:'Ubicación del artículo',batch:'Lote',availability:'Disponibilidad (opcional)',stockType:'Tipo de stock',currency:'Moneda del valor AD'};
    modal('inventoryImportDialog',`<h3>Revisar carga ${pending.source.toUpperCase()}</h3><p class="inv-muted">${escape(pending.fileName)} · Las referencias repetidas se suman. El reporte reemplazará solo la fuente ${pending.source.toUpperCase()}.</p><div class="inv-form"><label>Hoja<select id="inventorySheet">${pending.sheets.map((entry,index)=>`<option value="${index}" ${index===pending.sheetIndex?'selected':''}>${escape(entry.name)}</option>`).join('')}</select></label><label>Fila de encabezados<input id="inventoryHeaderRow" type="number" min="1" value="${layout.headerRow+1}"></label><label>Fecha de corte *<input id="inventoryAsOf" type="date" value="${escape(layout.asOf||'')}"></label>${Object.entries(labels).filter(([key])=>pending.source==='ad'||!['totalValue','currency','stockType'].includes(key)).map(([key,label])=>`<label>${label}<select id="inventoryMap_${key}"><option value="">No indicada</option>${headers.map((header,index)=>`<option value="${index}" ${layout.columns[key]===index?'selected':''}>${index+1}. ${escape(header||'Columna sin título')}</option>`).join('')}</select></label>`).join('')}<label>Separador decimal<select id="inventoryDecimal"><option value="comma">Coma decimal: 1.234,56</option><option value="dot">Punto decimal: 1,234.56</option><option value="auto">Detectar; rechazar cifras ambiguas</option></select></label><label>Unidad si no hay columna<input id="inventoryUnit" value="UND"></label><label>Almacén, opcional<input id="inventoryWarehouse" placeholder="Todos; separar códigos con coma"></label>${pending.source==='ad'?`<label>Tipos de stock a incluir<input id="inventoryStockType" value="${escape((layout.suggestedStockTypes||[]).join(', '))}" placeholder="Todos; separar tipos con coma"><small>${escape((layout.stockTypes||[]).join(' · '))}</small></label>`:''}<label class="inv-wide"><span><input id="inventoryScope" type="checkbox" checked style="width:auto"> Este reporte corresponde a mercancía AD depositada en CT y usa unidades comparables.</span></label></div><div class="inv-actions"><button class="btn btn-outline" data-inv="preview">Calcular vista previa</button><button class="btn btn-primary" id="inventoryConfirmImport" data-inv="confirm" disabled>Confirmar carga</button><button class="btn btn-outline" data-inv="cancel-import">Cancelar</button></div><div id="inventoryImportPreview" class="inv-preview" role="status">Revisa las columnas y la fecha de corte antes de confirmar.${pending.source==='ad'?'<br>El campo de valor es el total en DOP de cada fila, nunca un precio unitario. Una celda vacía se carga sin valoración.':''}</div>${pending.source==='ad'?'<div id="inventoryValuationOptions" class="inv-notice" hidden><label><input type="checkbox" id="inventoryAcceptValuationExceptions"> Acepto conservar las cantidades de estas filas y cargar sus importes como Sin valoración.</label></div>':''}`);
  }
  function importOptions(){
    const mapping={};['code','description','quantity','totalValue','unit','warehouse','location','batch','availability','stockType','currency'].forEach(key=>{const value=document.getElementById('inventoryMap_'+key)?.value;if(value!==undefined&&value!=='')mapping[key]=Number(value);});
    const asOf=document.getElementById('inventoryAsOf').value;if(!asOf)throw new Error('Indica la fecha de corte del reporte.');
    if(!document.getElementById('inventoryScope').checked)throw new Error('Confirma el alcance de los reportes antes de comparar.');
    return {source:pending.source,fileName:pending.fileName,fileHash:pending.fileHash,asOf,headerRow:Number(document.getElementById('inventoryHeaderRow').value)-1,mapping,stockTypes:(document.getElementById('inventoryStockType')?.value||'').split(',').map(value=>value.trim()).filter(Boolean),decimal:document.getElementById('inventoryDecimal').value,unitDefault:document.getElementById('inventoryUnit').value||'UND',allowUnvaluedAmounts:pending.source==='ad',acceptValuationExceptions:document.getElementById('inventoryAcceptValuationExceptions')?.checked===true,warehouses:document.getElementById('inventoryWarehouse').value.split(',').map(value=>value.trim()).filter(Boolean)};
  }
  function previewImport(){
    if(!pending)return;
    try{
      const options=importOptions(),source=D.consolidate(pending.sheets[pending.sheetIndex].matrix,options);pending.preview=source;
      const valuationRows=new Set(source.valuationExceptions.map(row=>row.row));
      const blocking=source.invalidRows.filter(row=>!valuationRows.has(row.row));
      const exceptionBox=document.getElementById('inventoryValuationOptions');
      if(exceptionBox)exceptionBox.hidden=!source.valuationExceptions.length||!!blocking.length;
      const listRows=rows=>rows.map(row=>`<li>Fila ${row.row}${row.code?' · '+escape(row.code):''}: ${escape(row.message)}</li>`).join('');
      document.getElementById('inventoryImportPreview').innerHTML=`<strong>${number(source.acceptedRowCount)} filas → ${number(source.materials.length)} materiales consolidados</strong><br>Cantidad total: ${number(source.totals.quantity)} · ${escape(Object.keys(source.totals.byUnit).join(', '))}<br>${number(source.repeatedMaterials)} materiales con filas repetidas · ${number(source.filteredRows)} filas excluidas por alcance${source.stockTypes?.length?' · '+escape(source.stockTypes.join(', ')):''}${source.source==='ad'?`<br>Valor total AD: ${money(source.totals.totalValueDop)}`:''}${source.warnings.map(value=>`<div>${escape(value)}</div>`).join('')}${blocking.length?`<div class="inv-notice inv-error"><strong>${number(blocking.length)} filas impiden la carga.</strong> Corrige el archivo o el mapeo para evitar perder existencias.<details open><summary>Ver filas</summary><ul>${listRows(blocking)}</ul></details></div>`:''}${source.valuationExceptions.length?`<div class="inv-notice"><strong>${number(source.valuationExceptions.length)} excepciones de valoración.</strong> ${options.acceptValuationExceptions&&!blocking.length?'Se conservarán las cantidades, sin usar estos importes.':'Revisa estos importes. Puedes corregir el archivo o autorizar su carga sin valoración si las cantidades son válidas.'}<details><summary>Ver filas y motivos</summary><ul>${listRows(source.valuationExceptions)}</ul></details></div>`:''}<details><summary>Primeros materiales consolidados</summary><table class="inv-table"><thead><tr><th>Código</th><th>Cantidad</th><th>Filas sumadas</th><th>Valor AD</th></tr></thead><tbody>${source.materials.slice(0,8).map(row=>`<tr><td>${escape(row.code)}</td><td>${number(row.quantity)}</td><td>${row.rowCount}</td><td>${source.source==='ad'?money(row.totalValueDop):'No se usa FOB CT'}</td></tr>`).join('')}</tbody></table></details>`;
      document.getElementById('inventoryConfirmImport').disabled=!source.valid;
    }catch(error){pending.preview=null;document.getElementById('inventoryImportPreview').textContent=error.message;document.getElementById('inventoryConfirmImport').disabled=true;const box=document.getElementById('inventoryValuationOptions');if(box)box.hidden=true;}
  }
  async function confirmImport(){
    previewImport();if(!pending?.preview?.valid)throw new Error('Completa una vista previa válida.');
    const snapshot=pending.preview;snapshot.semanticHash=await sha(snapshot.semanticKey);delete snapshot.semanticKey;
    snapshot.worksheet=pending.sheets[pending.sheetIndex].name;snapshot.importedBy=user?.email||'';
    const previous=data.sources[snapshot.source];
    if(previous?.semanticHash===snapshot.semanticHash){cancelImport();notify('Este reporte ya está cargado. Se reconoció por su contenido; no se sumó de nuevo.');return;}
    window.InventoryTraceDomain?.freezeLegacy(data);
    const oldPoint=currentPoint();
    data.sources[snapshot.source]=snapshot;usdRate='';
    if(oldPoint)data.settings.reconciliationHistory=D.reconciliationHistory(data.settings.reconciliationHistory,oldPoint);
    const newPoint=D.valueNewPoint(data.settings,currentPoint());
    if(newPoint)data.settings.reconciliationHistory=D.reconciliationHistory(data.settings.reconciliationHistory,newPoint);
    if(snapshot.source==='ad')window.InventoryTraceDomain?.checks(data,{user:user?.email||''});
    data.settings.importLog=[{source:snapshot.source,fileName:snapshot.fileName,asOf:snapshot.asOf,semanticHash:snapshot.semanticHash,at:snapshot.importedAt,by:snapshot.importedBy,materials:snapshot.materials.length},...(data.settings.importLog||[])].slice(0,30);
    pending=null;document.getElementById('inventoryImportDialog')?.remove();filters.page=0;render();
    notify('Reporte consolidado. Guardando el inventario compartido…');await save();notify('Reporte guardado. Las otras sesiones autorizadas recibirán la actualización.');
  }
  function cancelImport(){pending=null;document.getElementById('inventoryImportDialog')?.remove();if(sync){sync.markDirty();sync.refresh().catch(()=>{});}}
  function openCase(code){
    const row=report().rows.find(item=>item.code===code);if(!row)return;editor=code;const follow=getCase(code),editable=can('editar');
    modal('inventoryCaseDialog',`<h3>${escape(row.code)} · ${escape(row.description)}</h3><p class="inv-muted">CT ${number(row.ctQty)} · AD ${number(row.adQty)} · Diferencia ${number(row.difference)} · Impacto ${money(row.impactDop)}</p><p class="inv-muted">Costo AD / unidad: ${unitMoney(row.unitCostDop)} · Valor total en stock AD: ${money(row.ad?.totalValueDop)}</p><div class="inv-form"><label>Estado<select id="inventoryCase_status" ${!editable?'disabled':''}>${Object.entries(workflow).map(([key,label])=>`<option value="${key}" ${key===follow.status?'selected':''}>${label}</option>`).join('')}</select></label><label>Responsable<input id="inventoryCase_owner" value="${escape(follow.owner)}" ${!editable?'readonly':''}></label><label>Referencia de ajuste / soporte (opcional)<input id="inventoryCase_document" value="${escape(follow.document)}" ${!editable?'readonly':''}></label><label class="inv-wide">Notas de revisión<textarea id="inventoryCase_note" rows="4" aria-describedby="inventoryCaseNoteHelp" ${!editable?'readonly':''}>${escape(follow.note)}</textarea><small id="inventoryCaseNoteHelp">Obligatorias para registrar una rectificación o justificar una diferencia. La referencia de soporte es opcional.</small></label></div><p class="inv-muted">Registrar el seguimiento no cambia las cantidades de los reportes. Un ajuste debe verificarse en una nueva carga.</p><div id="inventoryCaseMessage" class="inv-notice" role="status" aria-live="polite" hidden></div><div class="inv-actions">${editable?'<button class="btn btn-primary" data-inv="save-case">Guardar seguimiento</button>':''}<button class="btn btn-outline" data-inv="close-case">Cerrar</button></div><details><summary>Detalle de filas consolidadas CT / AD</summary>${['ct','ad'].map(source=>`<h4 style="margin-top:12px">${source.toUpperCase()}</h4><div class="table-wrap"><table class="inv-table"><thead><tr><th>Fila</th><th>Almacén</th><th>Lote / tipo de stock</th><th>Cantidad</th><th>Valor DOP</th></tr></thead><tbody>${(row[source]?.details||[]).map(detail=>`<tr><td>${detail.row}</td><td>${escape(detail.warehouse)}</td><td>${escape(detail.batch||detail.stockType||'')}</td><td>${number(detail.quantity)} ${escape(detail.unit)}</td><td>${source==='ad'?money(detail.totalValueDop):'—'}</td></tr>`).join('')||'<tr><td colspan="5">No registrado en esta fuente.</td></tr>'}</tbody></table></div>`).join('')}</details>`);
    window.InventoryTrace?.mountCase(code,row);
  }
  function readCaseForm(){return Object.fromEntries(['status','owner','document','note'].map(key=>[key,document.getElementById('inventoryCase_'+key)?.value||'']));}
  function caseNotice(value,error=false){
    const node=document.getElementById('inventoryCaseMessage');if(!node)return;
    node.textContent=value;node.hidden=!value;node.classList.toggle('inv-error',error);node.setAttribute('role',error?'alert':'status');
    if(value)node.scrollIntoView({block:'nearest'});
  }
  async function saveCase(){
    const dialog=document.getElementById('inventoryCaseDialog');if(!dialog||dialog.dataset.saving==='true')return;
    const code=editor,account=user?.id,controls=[...dialog.querySelectorAll('input,select,textarea,button')].map(node=>({node,disabled:node.disabled})),button=dialog.querySelector('[data-inv="save-case"]');
    try{
      if(!can('editar')||!code)throw new Error('No tienes permiso para cambiar el seguimiento.');
      const fields=Object.fromEntries(Object.entries(readCaseForm()).map(([key,value])=>[key,value.trim()]));
      if(!workflow[fields.status])throw new Error('Estado no válido.');
      const movement=window.InventoryTrace?.readCase();
      const prepare=()=>{const next=copy(data),options={user:user?.email||'',replacePending:pendingTraceIds(movement?[movement.id]:[])};window.InventoryTraceDomain.recordCase(next,code,fields,options);if(movement)window.InventoryTraceDomain.register(next,code,{...movement,owner:fields.owner,reason:fields.note,document:fields.document},options);return next;};
      const note=document.getElementById('inventoryCase_note');note?.removeAttribute('aria-invalid');
      if(['rectificado','justificado'].includes(fields.status)&&!fields.note){note?.setAttribute('aria-invalid','true');note?.focus();throw new Error('Añade una nota de revisión para registrar la rectificación o justificar la diferencia. La referencia de soporte es opcional.');}
      prepare();
      dialog.dataset.saving='true';dialog.querySelector('.inv-dialog').setAttribute('aria-busy','true');controls.forEach(({node})=>node.disabled=true);button.textContent='Guardando…';caseNotice('Guardando el seguimiento compartido…');
      if(!sync||sync.getState().revision===null)await start();
      if(!dialog.isConnected||editor!==code||user?.id!==account||!can('editar'))throw new Error('El acceso o la sesión cambió. Vuelve a abrir el seguimiento.');
      data=prepare();if(movement)window.InventoryTrace?.caseSubmitted();
      const saved=await save();
      if(!dialog.isConnected||editor!==code||user?.id!==account)return;
      if(saved!==true)throw new Error('No se pudo confirmar el guardado. Tu registro se conserva para volver a intentarlo.');
      editor=null;dialog.remove();renderTable();sync.markDirty();notify('Seguimiento guardado y sincronizado.');
    }catch(error){
      if(dialog.isConnected&&editor===code&&user?.id===account){
        const recovery=dialog.dataset.saving==='true'?' Tus datos se conservan en esta ventana. '+(sync?.getState().conflict?'Cierra y revisa las opciones de sincronización; descarga tu copia antes de cargar la versión compartida.':'Puedes volver a intentar Guardar seguimiento.'):'';
        caseNotice((error.message||'No se pudo guardar el seguimiento.').trim().replace(/[.!?]+$/,'')+'.'+recovery,true);
      }
    }finally{
      if(dialog.isConnected){delete dialog.dataset.saving;dialog.querySelector('.inv-dialog').removeAttribute('aria-busy');controls.forEach(({node,disabled})=>node.disabled=disabled||(!can('editar')&&node.dataset.inv!=='close-case'));if(button)button.textContent='Guardar seguimiento';}
    }
  }

  function downloadBackup(){if(!sync)return;const blob=new Blob([JSON.stringify(sync.exportPending(),null,2)],{type:'application/json'}),url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download='TMS-inventario-pendiente.json';a.click();setTimeout(()=>URL.revokeObjectURL(url),1000);}
  function exportExcel(){
    if(!can('ver'))return;const result=report();if(!result.ready)throw new Error('Carga ambos reportes antes de exportar.');
    const rows=filteredRows().map(row=>{const follow=getCase(row.code);return [row.code,row.description,row.unit,row.ctQty,row.adQty,row.difference,row.ad?.totalValueDop??null,row.unitCostDop,row.impactDop,row.signedImpactDop,statuses[row.status],workflow[follow.status],follow.owner,follow.document,follow.note,follow.updatedAt||'',row.issues.join(' '),row.ct?.rowCount||0,row.ad?.rowCount||0];});
    const book=XLSX.utils.book_new(),sheet=XLSX.utils.aoa_to_sheet([['Material','Descripción','Unidad','Cantidad CT','Cantidad AD','AD menos CT','Valor total AD DOP','Costo ponderado AD DOP','Impacto absoluto DOP','Impacto neto DOP','Resultado','Seguimiento','Responsable','Soporte','Notas','Actualizado','Revisión necesaria','Filas CT','Filas AD'],...rows]);
    sheet['!cols']=[{wch:18},{wch:45},{wch:14},...Array.from({length:7},()=>({wch:23})),...Array.from({length:9},()=>({wch:28}))];
    Object.entries(sheet).forEach(([key,cell])=>{if(key[0]!=='!'&&cell.t==='n')cell.z=/^H/.test(key)?'#,##0.000000':/^[G-J]/.test(key)?'#,##0.00':'#,##0.###';});
    XLSX.utils.book_append_sheet(book,sheet,'Conciliacion');
    const sources=[['Fuente','Archivo','Fecha corte','Filas','Materiales','Cantidad','Valor total DOP','Huella de contenido','Tipos incluidos','Filas excluidas'],...['ct','ad'].map(key=>{const source=data.sources[key];return [key.toUpperCase(),source.fileName,source.asOf,source.acceptedRowCount,source.materials.length,source.totals.quantity,source.totals.totalValueDop,source.semanticHash,(source.stockTypes||[]).join(', '),source.filteredRows||0];}),[],['Método','Costo ponderado = valor total AD consolidado / cantidad AD consolidada. Impacto absoluto = abs(AD - CT) × costo ponderado.'],['Sin valoración','Una celda vacía de costo/impacto indica que no se puede valorar con AD; no representa costo cero.'],['Alcance','Mercancía de AD depositada en CT.'],['Fechas',result.issues.join(' ')||'Fechas de corte iguales.']];
    XLSX.utils.book_append_sheet(book,XLSX.utils.aoa_to_sheet(sources),'Fuentes y metodo');
    const history=historyPoints(result).points;
    if(history.length)XLSX.utils.book_append_sheet(book,XLSX.utils.aoa_to_sheet([['Corte','Materiales','Diferencias de cantidad','Unidades por revisar','Sin importe (incl. unidades por revisar)','Valoradas','Impacto absoluto DOP','Tasa DOP/USD','Impacto equivalente USD','Impacto neto DOP','Impacto neto USD'],...history.map(p=>[p.date,p.materials,p.differences,p.unitConflicts,p.unvalued??null,p.valued??null,p.grossImpactDop??null,p.usdRate??null,p.grossImpactUsd??null,p.netImpactDop??null,p.netImpactUsd??null])]),'Evolucion');

    const filteredCodes=new Set(rows.map(row=>row[0]));
    const exceptions=(data.sources.ad.valuationExceptions||[]).filter(row=>filteredCodes.has(row.code));
    if(exceptions.length)XLSX.utils.book_append_sheet(book,XLSX.utils.aoa_to_sheet([['Fila AD','Material','Motivo','Tratamiento'],...exceptions.map(row=>[row.row,row.code,row.message,'Sin valoración; cantidad conservada'])]),'Excepciones valor AD');
    const historical=[...filteredCodes].flatMap(code=>(window.InventoryCommentsDomain?.historical(data,code)||[]).map(note=>[code,note.text,note.observedMonth||'No registrado',note.fileName||'',note.sheet||'',note.row??null]));
    if(historical.length)XLSX.utils.book_append_sheet(book,XLSX.utils.aoa_to_sheet([['Referencia','Nota histórica (no confirma la diferencia actual)','Mes del levantamiento','Archivo de origen','Hoja','Fila'],...historical]),'Notas historicas');
    window.InventoryTrace?.addSheets(book,data,'',filteredCodes);XLSX.writeFile(book,'TMS Conciliacion CT AD '+data.sources.ct.asOf+'.xlsx');
  }
  document.addEventListener('change',event=>{
    const target=event.target;
    if(target.dataset?.invFile){prepareImport(target.dataset.invFile,target.files[0]).catch(error=>notify(error.message));target.value='';}
    if(target.id==='inventorySheet'&&pending){pending.sheetIndex=Number(target.value);renderImportDialog();}
    if(target.id==='inventoryHeaderRow'&&pending){const index=Number(target.value)-1,headers=pending.sheets[pending.sheetIndex].matrix[index]||[];document.querySelectorAll('[id^="inventoryMap_"]').forEach(select=>{select.innerHTML='<option value="">No indicada</option>'+headers.map((value,col)=>`<option value="${col}">${col+1}. ${escape(value||'Sin título')}</option>`).join('');});}
    if(pending&&target.closest('#inventoryImportDialog')&&target.id!=='inventorySheet'){
      if(target.id==='inventoryAcceptValuationExceptions')previewImport();
      else{
        pending.preview=null;document.getElementById('inventoryConfirmImport').disabled=true;
        const box=document.getElementById('inventoryValuationOptions'),accept=document.getElementById('inventoryAcceptValuationExceptions');
        if(box){box.hidden=true;accept.checked=false;}
        document.getElementById('inventoryImportPreview').textContent='Los ajustes cambiaron. Calcula la vista previa nuevamente.';
      }
    }
    if(['inventoryStatus','inventoryFollowup'].includes(target.id)){filters[target.id==='inventoryStatus'?(filters.search.trim()?'searchStatus':'status'):'followup']=target.value;filters.page=0;renderTable();}
  });
  document.addEventListener('input',event=>{if(event.target.id==='inventorySearch'){filters.search=event.target.value;if(!filters.search.trim())filters.searchStatus='all';const status=document.getElementById('inventoryStatus');if(status)status.value=activeStatus();filters.page=0;renderTable();}if(event.target.closest('#inventoryCaseDialog')){event.target.removeAttribute('aria-invalid');sync?.markDirty();}});
  document.addEventListener('click',event=>{
    const button=event.target.closest('[data-inv]');if(!button||button.disabled)return;
    const actions={'save-rate':()=>saveRate(button),preview:previewImport,confirm:confirmImport,'cancel-import':cancelImport,'case':()=>openCase(button.dataset.code),'save-case':saveCase,'close-case':()=>{editor=null;document.getElementById('inventoryCaseDialog')?.remove();sync?.markDirty();sync?.refresh().catch(()=>{});},export:exportExcel,backup:downloadBackup,prev:()=>{filters.page--;renderTable();},next:()=>{filters.page++;renderTable();},reload:async()=>{if(syncState.conflict&&!confirm('¿Cargar la versión compartida? Puedes descargar tu copia antes de continuar.'))return;pending=null;editor=null;document.getElementById('inventoryImportDialog')?.remove();document.getElementById('inventoryCaseDialog')?.remove();if(sync?.getState().revision===null)await start();else if(syncState.conflict){await sync.discardAndReload();window.InventoryCounts?.discardDraft();window.InventoryCounts?.mount();}else if(sync?.getState().dirty)await save();else await sync?.refresh();notify('Versión compartida del inventario actualizada.');}};
    try{Promise.resolve(actions[button.dataset.inv]?.()).catch(error=>notify(error.message));}catch(error){notify(error.message);}
  });
  window.addEventListener('beforeunload',event=>{if(hasDraft()||sync?.getState().dirty){event.preventDefault();event.returnValue='';}});
  window.addEventListener('tms-permissions-changed',()=>{
    if(!can('ver')&&sync){sync.stop();data=empty();user=null;pending=null;editor=null;usdRate='';document.getElementById('inventoryImportDialog')?.remove();document.getElementById('inventoryCaseDialog')?.remove();render();}
  });
  client()?.auth.onAuthStateChange?.((event,session)=>{if(user&&(event==='SIGNED_OUT'||session?.user&&session.user.id!==user.id)){sync?.stop();data=empty();user=null;pending=null;editor=null;usdRate='';document.getElementById('inventoryImportDialog')?.remove();document.getElementById('inventoryCaseDialog')?.remove();window.InventoryTrace?.reset();render();}});
  window.guardarCambiosVistaActual=function(){if(document.querySelector('.view.active')?.id==='inventario')return save().catch(error=>notify(error.message));return window.guardarEnSupabase();};
  function pendingTraceIds(ids){if(sync?.getState().saving)return [];const saved=sync?.exportPending().base?.tms_inventory_state?.[0]?.payload?.tracking?.events||[];const committed=new Set(saved.map(event=>event.id));return ids.filter(id=>!committed.has(id));}
  document.addEventListener('input', event => {
    if (event.target.id !== 'inventoryUsdRate') return;
    usdRate = event.target.value;
    const invalid = usdRate.trim() !== '' && displayRate(usdRate) === null;
    event.target.setAttribute('aria-invalid', String(invalid));
    const hint = document.getElementById('inventoryUsdHint');
    if (hint) hint.textContent = invalid ? 'Escribe una tasa mayor que cero.' : 'USD de consulta; guarda solo si deseas cambiar la tasa.';
    document.querySelectorAll('#inventoryMount [data-inv-usd]').forEach(node => { node.textContent = displayUsd(node.dataset.invUsd); });
  });
  async function refreshComments(){
    if(!can('ver'))throw new Error('Tu perfil no tiene acceso al inventario.');
    if(!sync||sync.getState().revision===null)await start();
    await sync.refresh({force:true});
    return sync.getState();
  }
  window.TMSInventory={getUsdRate,refreshComments,pendingTraceIds,edit:editInventory,currentUser:()=>user,can,markDraft:()=>sync?.markDirty(),pairKey,open,start,render,prepareImport,confirmImport,save,getReport:report,getState:()=>copy(data),getSyncState:()=>sync?.getState()||syncState};
})();
