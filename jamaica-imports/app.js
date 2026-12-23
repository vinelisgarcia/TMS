'use strict';
const D=JamaicaImportsDomain,$=id=>document.getElementById(id);
const e=(tag,label,cl)=>{const n=document.createElement(tag);if(label!==undefined)n.textContent=label;if(cl)n.className=cl;return n;};
const controls=['add','export','xlsx'];
let rows=[],revision=null,busy=false,editing=null,pending=null,writePending=false,parsingUpload=false,editorBaseline=null;
const bridge=()=>window.parent!==window?window.parent.TMSJamaicaImports:null;
const txt=(id,text)=>{$(id).textContent=text};
function busyUi(flag){for(const id of controls)$(id).disabled=flag||revision===null;$('refresh').disabled=flag;}
function displayDate(iso){if(!iso)return 'Sin confirmar';return new Intl.DateTimeFormat('es-DO',{day:'2-digit',month:'short',year:'numeric',timeZone:'UTC'}).format(new Date(iso+'T12:00:00Z'))}
function visible(){
 const q=D.norm($('search').value),f=$('status-filter').value;
 return rows.filter(r=>(!q||D.norm([r.ref,r.bl,r.origin,r.destination].join(' ')).includes(q))&&(!f||(f==='received'?r.received:f==='open'?!r.received:r.customs===f)));
}
function render(){
 const list=visible();txt('count',rows.length);txt('customs-count',rows.filter(r=>r.customs==='en_aduana'&&!r.received).length);txt('received-count',rows.filter(r=>!!r.received).length);
 if(!list.length){$('results').replaceChildren(e('p',rows.length?'No hay coincidencias.':'Aún no hay embarques guardados en Jamaica.','note'));return;}
 const grid=e('div',undefined,'shipgrid');
 for(const r of list){
   const card=e('article',undefined,'ship'),top=e('div',undefined,'toolbar'),id=e('div');
   id.append(e('h3',r.ref||r.bl),e('p','BL: '+(r.bl||'sin confirmar'),'note'));
   const edit=e('button','Editar');edit.type='button';edit.setAttribute('aria-label','Editar '+(r.ref||r.bl));edit.onclick=()=>open(r);
   top.append(id,edit);if(r.id&&window.parent.TMSImportDocuments?.canOpen('JM')){const docs=e('button','Generar documentos');docs.type='button';docs.onclick=()=>window.parent.TMSImportDocuments.open('JM',r.id,window);top.append(docs);}card.append(top,e('p',[r.origin,r.destination].filter(Boolean).join(' → ')||'Trayecto sin confirmar'),e('span',D.stages[r.customs]||'Pendiente','pill '+(r.customs==='liberado'?'done':r.customs==='en_aduana'?'partial':'')));
   const dates=e('div',undefined,'values');
   for(const [name,val] of [['Salida / ETD',r.etd],['ETA',r.eta],['Recepción real',r.received]]){const f=e('div');f.append(e('small',name),e('strong',displayDate(val)));dates.append(f);}
   card.append(dates);if(r.notes)card.append(e('p',r.notes,'note'));grid.append(card);
 }
 $('results').replaceChildren(grid);
}
async function loadRemote(){
 if(busy)return false;busy=true;busyUi(true);
 try{
   if(!bridge())throw Error('Abre esta vista desde Importaciones en el TMS.');
   const result=await bridge().read(window);
   if(!Array.isArray(result?.rows)||!Number.isSafeInteger(result.revision))throw Error('No se recibió el registro de embarques.');
   rows=result.rows;revision=result.revision;pending=null;$('review').hidden=true;txt('state','');render();return true;
 }catch(err){revision=null;rows=[];pending=null;$('review').hidden=true;$('results').replaceChildren();txt('state',err.message||'No se pudo cargar Jamaica.');return false;}
 finally{busy=false;busyUi(false);}
}
async function save(values){
 if(busy||revision===null)throw Error('Actualiza la vista antes de guardar.');
 busy=true;writePending=true;busyUi(true);
 try{const result=await bridge().save(window,revision,values);if(!Number.isSafeInteger(result?.revision))throw Error('No se pudo confirmar el guardado. Actualiza antes de intentar de nuevo.');}
 finally{writePending=false;busy=false;busyUi(false);}
}
const form=$('edit-form');
const editorSnapshot=()=>JSON.stringify([...new FormData(form)]);
const editorDirty=()=>$('editor').open&&editorBaseline!==editorSnapshot();
window.TMSJamaicaImportDraft=()=>writePending||parsingUpload||editorDirty()||!!(pending&&!pending.errors.length&&pending.rows.length);
function discardReview(){
 if(busy)return;
 pending=null;$('review').hidden=true;$('review').replaceChildren();$('xlsx').focus();
}

function open(row){
 if(revision===null||busy)return;
 editing=row?.id||null;form.reset();txt('edit-title',editing?'Editar embarque':'Nuevo embarque');txt('edit-message','');
 if(row)for(const f of D.fields)if(form.elements.namedItem(f))form.elements.namedItem(f).value=row[f]||'';
 editorBaseline=editorSnapshot();$('editor').showModal();
}
$('add').onclick=()=>open(null);
$('close-editor').onclick=()=>{if(!writePending)$('editor').close();};
$('editor').addEventListener('cancel',ev=>{if(writePending)ev.preventDefault();});
$('refresh').onclick=()=>{if(pending&&!pending.errors.length&&pending.rows.length){txt('state','Guarda o descarta la revisión del Excel antes de actualizar.');return;}return loadRemote();};
$('search').oninput=render;$('status-filter').onchange=render;
form.onsubmit=async ev=>{
 ev.preventDefault();const data=Object.fromEntries(new FormData(form));data.country='JM';if(editing)data.id=editing;
 const val=D.validate(data);if(val.error){txt('edit-message',val.error);return;}
 $('save-editor').disabled=true;
 try{await save([val.row]);$('editor').close();if(await loadRemote())txt('state','Embarque guardado en Jamaica.');}
 catch(err){txt('edit-message',err.message);}finally{$('save-editor').disabled=false;}
};
function excel(rows,name,extra=false){
 const w=XLSX.utils.book_new();const sheet=XLSX.utils.aoa_to_sheet([D.headers,...rows.map(r=>D.fields.map(k=>k==='customs'?(D.stages[r.customs]||r.customs):r[k]))]);
 sheet['!cols']=D.headers.map(h=>({wch:Math.max(15,h.length+4)}));
 XLSX.utils.book_append_sheet(w,sheet,'Jamaica');
 if(extra)XLSX.utils.book_append_sheet(w,XLSX.utils.aoa_to_sheet([['Completa el país de destino (JM o RD). Esta pantalla solo guarda Jamaica.'],['Se requiere Referencia o BL. Las fechas usan AAAA-MM-DD o DD/MM/AAAA.'],['Aduana: Pendiente de validar, En aduana o Liberado. Recepción real se completa solo cuando llega al almacén.'],['Una celda vacía no borra información existente si coinciden Referencia y BL.']]),'Instrucciones');
 XLSX.writeFile(w,name);
}
$('sample').onclick=()=>excel([],'Plantilla_importaciones_Jamaica.xlsx',true);
$('export').onclick=()=>excel(visible(),'Importaciones_Jamaica.xlsx');
function workbook(buf){
 const w=XLSX.read(new Uint8Array(buf),{type:'array',cellDates:true});
 return w.SheetNames.map(name=>{
   const sh=w.Sheets[name],range=sh['!ref']?XLSX.utils.decode_range(sh['!ref']):null;
   if(range&&(range.e.r-range.s.r>2100||range.e.c-range.s.c>80))throw Error('El rango del archivo es demasiado grande.');
   const data=XLSX.utils.sheet_to_json(sh,{header:1,defval:'',raw:true,blankrows:true});
   const idLabels=['referencia','referencia de embarque','shipment reference','embarque','bl','b l','guia','sea waybill','bill of lading','awb'];
   const head=data.slice(0,60).findIndex(r=>r.some(v=>idLabels.includes(D.norm(v))));
   const cols=head>=0?data[head].map((v,i)=>idLabels.includes(D.norm(v))?i:-1).filter(i=>i>=0):[];
   if(range)for(let i=head+1;head>=0&&i<data.length;i++)for(const c of cols){
      const cell=sh[XLSX.utils.encode_cell({r:i+range.s.r,c:c+range.s.c})];if(cell?.t==='n'&&/^0\d+$/.test(String(cell.w)))data[i][c]=cell.w;
   }
   return {name,rows:data};
 });
}
$('xlsx').onchange=async ev=>{
 const file=ev.target.files[0];ev.target.value='';if(!file||busy||revision===null)return;
 const startRev=revision;pending=null;$('review').hidden=true;busy=true;parsingUpload=true;busyUi(true);
 try{
   if(!/\.xlsx?$/i.test(file.name)||file.size>5*1024*1024)throw Error('Selecciona un Excel de hasta 5 MB.');
   const result=D.parse(workbook(await file.arrayBuffer()),rows);
   if(revision!==startRev)throw Error('El registro cambió. Revisa y vuelve a cargar el Excel.');
   drawReview(result);
 }catch(err){txt('state',err.message);}
 finally{parsingUpload=false;busy=false;busyUi(false);}
};
function drawReview(result){
 const panel=$('review');panel.hidden=false;pending=result;txt('state','');
 panel.replaceChildren(e('h3',result.rows.length+' embarques de Jamaica para revisar'),e('p',result.outside+' filas de RD fuera de esta carga.'));
 const cancel=e('button','Descartar revisión');cancel.type='button';cancel.onclick=discardReview;panel.append(cancel);
 if(result.errors.length){const ul=e('ul',undefined,'issues');for(const msg of result.errors.slice(0,8))ul.append(e('li',msg));if(result.errors.length>8)ul.append(e('li','Y '+(result.errors.length-8)+' avisos más.'));panel.append(ul,e('p','Corrige el archivo para guardar. No se cambió ningún registro.','note'));return;}
 const table=e('table'),head=e('thead'),tr=e('tr');for(const k of ['Referencia','BL','Destino','ETA','Acción']){const t=e('th',k);t.scope='col';tr.append(t)}head.append(tr);table.append(head);const tbody=e('tbody');
 for(const r of result.rows.slice(0,20)){const t=e('tr');for(const val of [r.ref,r.bl,r.destination,r.eta,r.id?'Actualizar':'Nuevo'])t.append(e('td',val||'—'));tbody.append(t)}
 table.append(tbody);const scroll=e('div',undefined,'scroll');scroll.append(table);panel.append(scroll);
 if(result.rows.length>20)panel.append(e('p','Se muestran 20 de '+result.rows.length+' embarques.','note'));
 const b=e('button','Guardar embarques de Jamaica','primary');b.type='button';b.onclick=async()=>{
   if(pending!==result||busy)return;b.disabled=true;
   try{await save(result.rows);pending=null;$('review').hidden=true;if(await loadRemote())txt('state',result.rows.length+' embarques guardados en Jamaica. Importaciones RD no cambió.');}
   catch(err){txt('state',err.message);b.disabled=false;}
 };
 panel.append(b);
}
loadRemote();
