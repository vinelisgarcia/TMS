(function(){
 'use strict';
 const D=window.InventoryCommentsDomain,A=()=>window.TMSInventory,esc=value=>String(value??'').replace(/[&<>"']/g,char=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[char]));let pending=null,notice='',saving=false,manualDraft=null,manualSaving=false;
 const stamp=value=>{if(!value)return 'Fecha no registrada';const date=new Date(value);return Number.isFinite(date.getTime())?date.toLocaleString('es-DO',{timeZone:'America/Santo_Domingo',dateStyle:'short',timeStyle:'short'}):value;};
 function notify(text){notice=text;const el=document.getElementById('articleCommentsNotice');if(el)el.textContent=text;}
 function closeImport(){if(saving)return;const hadDraft=!!pending;pending=null;document.getElementById('articleCommentsImport')?.remove();if(hadDraft)A().markDraft();}
 function modal(id,html){document.getElementById(id)?.remove();const node=document.createElement('dialog');node.id=id;node.className='calendar-dispatch-dialog article-comments-dialog';node.setAttribute('aria-labelledby',id+'Title');node.innerHTML=html;document.body.appendChild(node);node.addEventListener('cancel',event=>{event.preventDefault();id==='articleCommentsImport'?closeImport():id==='articleCommentsCard'?closeCard():node.remove();});node.showModal();return node;}
 const badge=(code,entries)=>A().can('ver')?`<button type="button" class="article-comment-badge" data-article-comments="view" data-code="${esc(code)}">${entries?.length?'Historial · '+entries.length:A().can('editar')?'Añadir comentario':'Historial'}</button>`:'';
 const period=value=>/^\d{4}-(0[1-9]|1[0-2])$/.test(value||'')?new Intl.DateTimeFormat('es-DO',{month:'long',year:'numeric',timeZone:'UTC'}).format(new Date(value+'-01T12:00:00Z')):'Fecha del levantamiento no registrada';
 function historicalSummary(data,code){
  const historic=D.historical(data,code),manual=D.manual(data,code),entry=manual[0]||historic[0];
  if(!entry)return '';
  const text=D.displayText(entry.text),short=text.length>125?text.slice(0,122)+'…':text;
  return `<div class="article-history-summary"><span class="article-comment-label">${manual.length?'Último comentario':'Nota histórica'}</span>${manual.length?'':' <span class="article-comment-label">· '+esc(period(entry.observedMonth))+'</span>'}<p class="article-comment-text">${esc(short)}</p></div><button type="button" class="article-comment-badge" data-article-comments="view" data-code="${esc(code)}">Historial · ${historic.length+manual.length}</button>`;
 }
 function summary(data){
  const entries=Object.values(data.articleComments?.byCode||{}).flat(),count=entries.length;
  const months=[...new Set(entries.map(entry=>entry.observedMonth).filter(value=>/^\d{4}-(0[1-9]|1[0-2])$/.test(value||'')))].sort();
  const label=count?new Intl.NumberFormat('es-DO').format(count)+' notas históricas'+(months.length===1?' · '+period(months[0]):''):'Notas históricas';
  return `<span class="inv-pill" data-historical-count="${count}">${esc(label)}</span><button class="btn btn-outline btn-sm" type="button" data-article-comments="refresh">Actualizar notas</button><span class="inv-muted" role="status" data-comments-refresh-status></span>`;
 }
 let refreshingNotes=false;
 async function refreshNotes(){
  if(refreshingNotes)return;refreshingNotes=true;
  const report=text=>document.querySelectorAll('[data-comments-refresh-status]').forEach(node=>node.textContent=text);
  report('Consultando…');
  try{const state=await A().refreshComments();report(state.conflict||state.dirty||state.draft?'Hay cambios locales pendientes. Guárdalos o descarga tu copia antes de cargar la versión compartida.':state.phase==='synced'?'Notas actualizadas.':'No se pudo actualizar. Reintenta.');}
  catch(error){report(error.message||'No se pudieron actualizar las notas.');}
  finally{refreshingNotes=false;}
 }
 function controls(){return `${A().can('editar')?'<button class="btn btn-outline" data-article-comments="pick">Importar comentarios</button><input id="articleCommentsFile" type="file" accept=".xlsx,.xls,.csv" hidden>':''}<span id="articleCommentsNotice" role="status" class="inv-muted">${esc(notice)}</span>`;}
 function closeCard(){
  if(manualSaving)return;
  if(manualDraft?.text&&!manualDraft.submitted&&!confirm('¿Descartar el comentario sin guardar?'))return;
  if(manualDraft?.submitted&&A().getSyncState()?.dirty){const out=document.getElementById('manualCommentStatus');if(out)out.textContent='El comentario está pendiente de sincronización. Reintenta o conserva tu copia antes de cerrar.';return;}
  const hadDraft=!!manualDraft;manualDraft=null;document.getElementById('articleCommentsCard')?.remove();if(hadDraft)A().markDraft();
 }
 function view(code){
  if(!A().can('ver'))throw Error('Tu perfil no puede consultar este inventario.');
  if(manualDraft&&manualDraft.code!==code){closeCard();if(manualDraft)return;}
  const data=A().getState(),item=InventoryCountDomain.catalog(data).find(row=>row.code===code),entries=D.index(data)[code]||[];
  const editable=A().can('editar')&&!!A().currentUser()?.email&&(!!item||entries.length>0);
  const draft=manualDraft?.code===code?manualDraft:null;
  const node=modal('articleCommentsCard',`<h2 id="articleCommentsCardTitle">Historial del material</h2><h3>${esc(code)}</h3><p>${esc(item?(item.description||'Sin descripción registrada'):'Referencia sin inventario cargado')}</p>
  ${editable?`<form class="article-manual-form" id="manualCommentForm"><label for="manualCommentText">${draft?.operation==='edit'?'Editar mi comentario':draft?.operation==='delete'?'Eliminar mi comentario':'Nuevo comentario'}</label><textarea id="manualCommentText" rows="2" maxlength="2000" placeholder="Escribe una observación…"${draft?.submitted||draft?.operation==='delete'?' readonly':''}>${esc(draft?.text||'')}</textarea><div class="inv-actions"><button type="submit" class="btn btn-primary btn-sm" ${draft?.text?.trim()?'':'disabled'}>${draft?.submitted?'Reintentar guardado':draft?.operation==='delete'?'Eliminar comentario':draft?.operation==='edit'?'Guardar modificación':'Guardar comentario'}</button><span id="manualCommentStatus" role="status"></span></div></form>`:''}
  <div class="article-comment-list">${entries.map(entry=>`<article class="article-comment-card"><div class="article-comment-meta"><span class="article-comment-label">${esc(entry.group)}</span>${entry.owner?`<span class="inv-pill">${esc(entry.owner)}</span>`:''}<small>${entry.group==='Nota histórica'?'Cargada: ':''}${esc(stamp(entry.at))}${entry.by?' · '+esc(entry.by):''}</small></div><p class="article-comment-text">${esc(D.displayText(entry.text))}</p>${entry.updatedAt?`<small>Editado: ${esc(stamp(entry.updatedAt))}</small>`:''}${editable&&entry.group==='Comentario manual'&&D.ownsManual(entry,A().currentUser())?`<div class="article-own-actions"><button type="button" class="btn btn-outline btn-sm" data-article-comments="edit-manual" data-code="${esc(code)}" data-id="${esc(entry.id)}">Editar</button><button type="button" class="btn btn-outline btn-sm" data-article-comments="delete-manual" data-code="${esc(code)}" data-id="${esc(entry.id)}">Eliminar</button></div>`:''}${entry.group==='Nota histórica'?`<small>Levantamiento: ${esc(period(entry.observedMonth))}</small>`:''}${(entry.originalText||entry.text)!==D.displayText(entry.text)?`<details><summary>Ver texto original</summary><p class="article-comment-original">${esc(entry.originalText||entry.text)}</p></details>`:''}${entry.countedOn?`<small>Fecha del conteo: ${esc(entry.countedOn)}</small>`:''}${entry.fileName?`<small>Archivo: ${esc(entry.fileName)} · ${esc(entry.sheet)} · fila ${entry.row} · ${esc(entry.field)}</small>`:''}</article>`).join('')||'<p>Este material no tiene comentarios registrados.</p>'}</div><div class="inv-actions"><button class="btn btn-outline" data-article-comments="close-card">Cerrar</button></div>`);node.dataset.code=code;
 }
 async function saveManual(){
  if(manualSaving||!manualDraft||!manualDraft.text.trim())return;
  if(!A().can('editar')||A().currentUser()?.id!==manualDraft.account||!A().currentUser()?.email)throw Error('Tu perfil no permite guardar este comentario.');
  const draft=manualDraft,form=document.getElementById('manualCommentForm'),status=document.getElementById('manualCommentStatus');
  if(A().getSyncState()?.dirty&&!draft.submitted){status.textContent='Guarda primero los otros cambios pendientes del inventario. Se conserva tu borrador.';return;}
  const field=document.getElementById('manualCommentText'),button=form.querySelector('button');manualSaving=true;button.disabled=true;field.readOnly=true;status.textContent='Guardando…';
  try{
   await A().edit(data=>{if(draft.operation)D.changeManual(data,{code:draft.code,id:draft.targetId,action:draft.operation,text:draft.text,actionId:draft.id,at:draft.at,actor:A().currentUser()});else D.appendManual(data,{...draft,by:A().currentUser().email,authorId:A().currentUser().id});draft.submitted=true;});
   if(A().currentUser()?.id!==draft.account)return;
   if(A().getSyncState()?.dirty||A().getSyncState()?.conflict)throw Error('Comentario pendiente de sincronización.');
   manualDraft=null;manualSaving=false;A().markDraft();view(draft.code);
   const success=document.getElementById('manualCommentStatus');if(success)success.textContent=draft.operation==='delete'?'Comentario eliminado.':draft.operation==='edit'?'Comentario actualizado.':'Comentario guardado.';
  }catch(error){if(status.isConnected)status.textContent=error.message||'No se pudo guardar. Reintenta.';if(button.isConnected){button.disabled=false;button.textContent=draft.submitted?'Reintentar guardado':'Guardar comentario';}if(field.isConnected)field.readOnly=!!draft.submitted||draft.operation==='delete';}
  finally{manualSaving=false;}
 }
 function beginOwn(button,operation){
  if(!A().can('editar')||manualSaving)return;
  if(manualDraft?.text){if(manualDraft.submitted||!confirm('¿Descartar el borrador actual?'))return;}
  const entry=D.manual(A().getState(),button.dataset.code).find(n=>n.id===button.dataset.id);
  const actor=A().currentUser();if(!entry||!D.ownsManual(entry,actor))throw Error('Solo puedes modificar tus propios comentarios.');
  if(operation==='delete'&&!confirm('¿Eliminar tu comentario del historial visible?'))return;
  manualDraft={operation,targetId:entry.id,code:entry.code,account:actor.id,id:crypto.randomUUID(),at:new Date().toISOString(),text:entry.text};
  A().markDraft();view(entry.code);
  if(operation==='delete')saveManual().catch(showError);
 }
 document.addEventListener('submit',event=>{if(event.target.id!=='manualCommentForm')return;event.preventDefault();saveManual().catch(error=>{const status=document.getElementById('manualCommentStatus');if(status)status.textContent=error.message;});});
 async function prepare(file){
  if(!A().can('editar'))throw Error('Tu perfil no permite importar comentarios.');if(!file?.size)throw Error('El archivo está vacío.');if(file.size>30*1024*1024)throw Error('El archivo supera 30 MB.');const account=A().currentUser()?.id,buffer=await file.arrayBuffer();const fileHash=window.crypto?.subtle?[...new Uint8Array(await crypto.subtle.digest('SHA-256',buffer))].map(value=>value.toString(16).padStart(2,'0')).join(''):'';if(!account||account!==A().currentUser()?.id||!A().can('editar'))return;let sheets;
  if(/\.csv$/i.test(file.name)){let text;try{text=new TextDecoder('utf-8',{fatal:true}).decode(buffer);}catch(_){text=new TextDecoder('windows-1252').decode(buffer);}sheets=[{name:'Comentarios',matrix:InventoryDomain.parseCsv(text)}];}
  else{const book=XLSX.read(buffer,{type:'array',cellDates:false,cellNF:true,raw:true});sheets=book.SheetNames.map(name=>{const sheet=book.Sheets[name],matrix=XLSX.utils.sheet_to_json(sheet,{header:1,defval:null,raw:true,range:0});for(const [address,cell]of Object.entries(sheet))if(!address.startsWith('!')&&cell.t==='n'&&Number.isSafeInteger(cell.v)&&cell.v>=0&&/^0{2,}$/.test(cell.z||'')){const point=XLSX.utils.decode_cell(address);if(matrix[point.r])matrix[point.r][point.c]=String(cell.v).padStart(cell.z.length,'0');}return {name,matrix};});}
  pending={fileName:file.name,fileHash,observedMonth:'',page:0,edits:{},sheets:sheets.map(sheet=>{const info=D.layout(sheet.matrix);return {...sheet,...info,enabled:info.code>=0&&info.comments.length>0};}),rows:null};renderImport();A().markDraft();
 }
 function mappings(){if(!pending?.sheets)return;pending.sheets.forEach((sheet,index)=>{sheet.enabled=!!document.getElementById('commentsInclude-'+index)?.checked;sheet.headerRow=Number(document.getElementById('commentsHeader-'+index)?.value||1)-1;sheet.code=Number(document.getElementById('commentsCode-'+index)?.value??-1);sheet.comments=[...(document.getElementById('commentsColumns-'+index)?.selectedOptions||[])].map(option=>Number(option.value));});}
 function renderImport(){
  if(!pending)return;
  modal('articleCommentsImport',`<h2 id="articleCommentsImportTitle">Importar comentarios del análisis</h2><p>${esc(pending.fileName)} · Excel de referencia y nota. Las notas se conservan para los siguientes cortes.</p><label>Mes del levantamiento, si está confirmado <input id="commentsObservedMonth" type="month" value="${esc(pending.observedMonth||'')}"></label>${pending.sheets?pending.sheets.map((sheet,index)=>{const headers=sheet.matrix[sheet.headerRow]||[];return `<details class="article-comment-mapping"><summary>${esc(sheet.name)}</summary><label><input id="commentsInclude-${index}" type="checkbox" ${sheet.enabled?'checked':''}> Incluir esta hoja</label><div class="inv-form"><label>Fila de encabezados<input id="commentsHeader-${index}" data-comments-header="${index}" type="number" min="1" max="${sheet.matrix.length||1}" value="${sheet.headerRow+1}"></label><label>Columna de referencia<select id="commentsCode-${index}"><option value="-1">Selecciona la referencia</option>${headers.map((value,column)=>`<option value="${column}" ${sheet.code===column?'selected':''}>${column+1}. ${esc(value||'Sin título')}</option>`).join('')}</select></label><label class="inv-wide">Columnas de comentarios (puedes seleccionar varias)<select id="commentsColumns-${index}" multiple size="4">${headers.map((value,column)=>`<option value="${column}" ${sheet.comments.includes(column)?'selected':''}>${column+1}. ${esc(value||'Sin título')}</option>`).join('')}</select></label></div></details>`;}).join(''):'<p>Vista previa recuperada. Se conservan los comentarios preparados antes de la recarga.</p>'}<div class="inv-actions">${pending.sheets?'<button class="btn btn-outline" data-article-comments="preview">Calcular vista previa</button>':''}<button class="btn btn-primary" id="commentsConfirm" data-article-comments="commit" disabled>Confirmar comentarios</button><button class="btn btn-outline" data-article-comments="cancel">Cancelar</button></div><div id="commentsPreview"></div><p id="commentsError" role="alert" hidden></p>`);preview();
 }
 const rowKey=row=>JSON.stringify([row.sheet,row.row,row.column??row.field,row.code,row.originalText??row.text]);
 function preview(reparse=true){
  if(!pending||saving)return;try{
   const month=document.getElementById('commentsObservedMonth');pending.observedMonth=month?.value||'';
   if(reparse){mappings();const rows=pending.sheets?D.parse(pending.sheets):pending.rows;pending.rows=rows.map(row=>({...row,originalText:row.originalText??row.text,displayText:pending.edits[rowKey(row)]??row.displayText??D.suggestSpacing(row.text)}));}
   const data=A().getState(),rows=pending.rows,known=new Set(InventoryCountDomain.catalog(data).map(item=>item.code));
   if(!rows?.length)throw Error('Selecciona una hoja con referencias y notas.');
   const result=D.plan(data,rows,{fileHash:pending.fileHash,observedMonth:pending.observedMonth});
   const pageCount=Math.ceil(rows.length/25);pending.page=Math.max(0,Math.min(pending.page,pageCount-1));
   const offset=pending.page*25;
   document.getElementById('commentsPreview').innerHTML=`<div class="inv-notice"><strong>${result.added} nuevas · ${result.duplicates} ya cargadas</strong>${result.unmatched.length?`<br>${result.unmatched.length} referencias sin coincidencia exacta quedarán pendientes de vincular.`:''}</div><p>Confirma la lectura propuesta. Solo se pueden añadir o quitar espacios; el original se conserva.</p><div class="table-wrap"><table class="inv-table"><thead><tr><th>Referencia</th><th>Nota original</th><th>Lectura propuesta</th><th>Vinculación</th></tr></thead><tbody>${rows.slice(offset,offset+25).map((row,i)=>`<tr><td><strong>${esc(row.code)}</strong><small>${esc(row.sheet)} · fila ${row.row}</small></td><td class="article-comment-text">${esc(row.originalText)}</td><td><textarea rows="2" data-comments-edit="${offset+i}" aria-label="Lectura propuesta fila ${row.row}">${esc(row.displayText)}</textarea>${row.displayText===row.originalText?'':'<small>Espaciado ajustado</small>'}</td><td>${known.has(row.code)?'Referencia encontrada':'Sin coincidencia exacta'}</td></tr>`).join('')}</tbody></table></div>${pageCount>1?`<div class="inv-actions"><button class="btn btn-outline btn-sm" data-article-comments="prev" ${pending.page===0?'disabled':''}>Anterior</button><span>Página ${pending.page+1} de ${pageCount}</span><button class="btn btn-outline btn-sm" data-article-comments="next" ${pending.page===pageCount-1?'disabled':''}>Siguiente</button></div>`:''}`;
   document.getElementById('commentsConfirm').disabled=!result.added&&!pending.waitingSync;document.getElementById('commentsError').hidden=true;
  }catch(error){if(reparse&&pending.sheets){pending.rows=null;document.getElementById('commentsPreview').replaceChildren();}document.getElementById('commentsConfirm').disabled=true;showError(error);}
 }
 function editReading(target){
  const index=Number(target.dataset.commentsEdit),row=pending?.rows?.[index];if(!row)return;
  row.displayText=target.value;pending.edits[rowKey(row)]=target.value;
  const button=document.getElementById('commentsConfirm'),message=document.getElementById('commentsError');
  try{
   const result=D.plan(A().getState(),pending.rows,{fileHash:pending.fileHash,observedMonth:pending.observedMonth});
   button.disabled=!result.added&&!pending.waitingSync;message.hidden=true;
  }catch(error){button.disabled=true;showError(error);}
  A().markDraft();
 }
 function showError(error){const text=error.invalidRows?.map(row=>row.sheet+' · fila '+row.row+': '+row.message).slice(0,20).join(' ')||error.message,node=document.getElementById('commentsError');if(node){node.textContent=text;node.hidden=false;}else notify(text);}
 async function commit(){
  if(saving||!pending?.rows)return;if(!A().can('editar'))throw Error('Tu perfil no permite importar comentarios.');
  const draft=pending,{rows,fileName,fileHash,observedMonth}=draft,opts={fileName,fileHash,observedMonth,user:A().currentUser()?.email||''};
  const preview=D.plan(A().getState(),rows,opts);if(!preview.added&&!draft.waitingSync){notify('Esas notas ya están cargadas.');closeImport();return;}
  saving=true;const dialog=document.getElementById('articleCommentsImport');dialog.setAttribute('aria-busy','true');const controls=[...dialog.querySelectorAll('input,select,textarea,button')].filter(node=>!node.disabled);controls.forEach(node=>node.disabled=true);
  try{
   if(draft.waitingSync)await A().save();
   else await A().edit(data=>{draft.waitingSync=D.append(data,rows,opts);});
   const result=draft.waitingSync;
   saving=false;if(pending===draft){pending=null;dialog.remove();A().markDraft();}
   notify(`${result.added} notas históricas guardadas. ${result.duplicates} repetidas omitidas.${result.unmatched.length?' '+result.unmatched.length+' referencias sin coincidencia exacta.':''}`);
  }finally{saving=false;if(dialog.isConnected){dialog.removeAttribute('aria-busy');controls.forEach(node=>node.disabled=false);}}
 }
 function unlinked(){const data=A().getState(),known=new Set(InventoryCountDomain.catalog(data).map(item=>item.code)),rows=Object.entries(D.index(data)).filter(([code])=>!known.has(code));modal('articleCommentsUnlinked',`<h2 id="articleCommentsUnlinkedTitle">Comentarios sin artículo cargado</h2><p>Se vincularán por referencia cuando el artículo aparezca en CT, AD o el maestro.</p>${rows.map(([code,entries])=>`<p><strong>${esc(code)}</strong> ${badge(code,entries)}</p>`).join('')||'<p>Todos los comentarios tienen artículo cargado.</p>'}<button class="btn btn-outline" data-article-comments="close-unlinked">Cerrar</button>`);}
 document.addEventListener('click',event=>{const button=event.target.closest('[data-article-comments]');if(!button||button.disabled)return;const actions={refresh:refreshNotes,pick:()=>{if(!A().can('editar'))throw Error('Tu perfil no permite importar comentarios.');document.getElementById('articleCommentsFile')?.click();},view:()=>view(button.dataset.code),preview:()=>preview(),prev:()=>{pending.page--;preview(false);},next:()=>{pending.page++;preview(false);},commit,cancel:closeImport,'close-card':closeCard,'edit-manual':()=>beginOwn(button,'edit'),'delete-manual':()=>beginOwn(button,'delete'),unlinked,'close-unlinked':()=>document.getElementById('articleCommentsUnlinked')?.remove()};try{Promise.resolve(actions[button.dataset.articleComments]?.()).catch(showError);}catch(error){showError(error);}});
 document.addEventListener('change',event=>{const target=event.target;if(target.id==='articleCommentsFile'){prepare(target.files[0]).catch(showError);target.value='';}if(target.id==='commentsObservedMonth'&&pending){preview(false);A().markDraft();return;}if(target.dataset.commentsEdit!==undefined)return;if(target.closest('#articleCommentsImport')&&pending?.sheets){mappings();if(target.dataset.commentsHeader!==undefined){const sheet=pending.sheets[Number(target.dataset.commentsHeader)];Object.assign(sheet,D.columns(sheet.matrix[sheet.headerRow]||[]));renderImport();}else preview();A().markDraft();}});
 document.addEventListener('input',event=>{if(event.target.id==='manualCommentText'&&!manualSaving){const code=event.target.closest('dialog').dataset.code,account=A().currentUser()?.id;if(!account||!A().can('editar'))return;
  if(!manualDraft)manualDraft={code,account,id:crypto.randomUUID(),at:new Date().toISOString(),text:''};
  manualDraft.text=event.target.value;event.target.form.querySelector('button').disabled=!manualDraft.text.trim();if(!manualDraft.text.trim()&&!manualDraft.operation)manualDraft=null;A().markDraft();return;}
  if(!saving&&event.target.dataset.commentsEdit!==undefined)editReading(event.target);});
 window.InventoryArticleComments={index:D.index,badge,controls,summary,historicalSummary,unlinkedControl:(data,index)=>{const codes=new Set(InventoryCountDomain.catalog(data).map(item=>item.code)),count=Object.keys(index).filter(code=>!codes.has(code)).length;return count?`<button class="btn btn-outline btn-sm" data-article-comments="unlinked">Comentarios sin artículo cargado · ${count}</button>`:'';},refreshViewer:()=>{const node=document.getElementById('articleCommentsCard');if(node&&!manualDraft&&!manualSaving)view(node.dataset.code);},hasDraft:()=>!!(pending||manualDraft),reset:()=>{pending=null;manualDraft=null;notice='';for(const id of ['articleCommentsImport','articleCommentsCard','articleCommentsUnlinked'])document.getElementById(id)?.remove();},captureDrafts:()=>[...(manualDraft?[{type:'manual-article-comment',draft:{...manualDraft}}]:[]),...(pending?[{type:'article-comments',fileName:pending.fileName,fileHash:pending.fileHash,observedMonth:pending.observedMonth,waitingSync:pending.waitingSync||null,rows:pending.rows}]:[])],restoreDrafts:rows=>{const manual=rows?.find(row=>row.type==='manual-article-comment')?.draft;if(manual?.account===A().currentUser()?.id&&A().can('editar')){manualDraft={...manual};view(manual.code);}const value=rows?.find(row=>row.type==='article-comments');if(value?.rows?.length){pending={fileName:value.fileName,fileHash:value.fileHash||'',observedMonth:value.observedMonth||'',waitingSync:value.waitingSync||null,page:0,edits:{},rows:value.rows};renderImport();}else if(value)notify('Vuelve a seleccionar el archivo para completar la elección de columnas.');}};
})();
