(function(root,factory){const api=factory(typeof module==='object'&&module.exports?require('./inventory-domain.js'):root.InventoryDomain,typeof module==='object'&&module.exports?require('./inventory-counts-domain.js'):root.InventoryCountDomain,typeof module==='object'&&module.exports?require('./inventory-trace-domain.js'):root.InventoryTraceDomain);if(typeof module==='object'&&module.exports)module.exports=api;else root.InventoryCommentsDomain=api;})(typeof globalThis==='object'?globalThis:this,function(D,C,T){
 'use strict';
 const clean=value=>String(value??'').replace(/\r\n?/g,'\n').trim(),norm=value=>clean(value).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]/g,''),copy=value=>JSON.parse(JSON.stringify(value));
 const codeHeader=value=>/^(codigo|codigomaterial|codigodematerial|codigodearticulo|codigoarticulo|material|materialcode|itemcode|referencia|ref|sku|id|articulo|codigosap)(ct|ad)?$/.test(norm(value));
 const commentHeader=value=>/^(coment|observ|nota|analisis|motivo)/.test(norm(value))||norm(value)==='obs';
 function columns(headers){return {code:headers.findIndex(codeHeader),comments:headers.map((value,index)=>commentHeader(value)?index:-1).filter(index=>index>=0)};}
 function layout(matrix){let best={headerRow:0,code:-1,comments:[],score:-1};matrix.slice(0,40).forEach((headers,headerRow)=>{const found=columns(headers),score=(found.code>=0?5:0)+found.comments.length*3;if(score>best.score)best={...found,headerRow,score};});return best;}
 function owner(value){const text=clean(value).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]/g,' '),plain=norm(value),ct=/\bct\b|caribe\s*trans/.test(text)||/^(comentarios?|observaciones?|notas?)ct$/.test(plain),ad=/\bad\b|alvarez|dominicana/.test(text)||/^(comentarios?|observaciones?|notas?)ad$/.test(plain);return ct&&ad?'CT / AD':ct?'CT':ad?'AD':'';}
 function parse(sheets){
  const rows=[],errors=[];
  for(const sheet of sheets.filter(value=>value.enabled)){
   if(!Number.isInteger(sheet.headerRow)||sheet.headerRow<0||sheet.headerRow>=sheet.matrix.length)throw Error('La fila de encabezados no es válida en '+sheet.name+'.');
   if(sheet.code<0||!sheet.comments.length)throw Error('Selecciona referencia y al menos una columna de comentarios en '+sheet.name+'.');
   const headers=sheet.matrix[sheet.headerRow]||[];
   sheet.matrix.slice(sheet.headerRow+1).forEach((values,index)=>{
    const row=index+sheet.headerRow+2,notes=sheet.comments.map(column=>({column,text:clean(values[column])})).filter(note=>note.text);if(!notes.length)return;
    try{const code=D.normalizeCode(values[sheet.code]);if(!code)throw Error('Falta la referencia.');if(/^(total|totales|grandtotal)$/.test(norm(code)))return;
     for(const note of notes)rows.push({code,text:note.text,owner:owner(headers[note.column])||owner(sheet.name)||'Análisis',field:clean(headers[note.column])||'Comentarios',sheet:sheet.name,row,column:note.column});
    }catch(error){errors.push({sheet:sheet.name,row,message:error.message});}
   });
  }
  if(errors.length){const error=Error('Revisa las referencias antes de importar.');error.invalidRows=errors;throw error;}
  if(!rows.length)throw Error('No se encontraron comentarios en las hojas y columnas seleccionadas.');return rows;
 }
 const withoutSpaces=value=>String(value??'').replace(/\s/gu,'');
 const standardPhrases=['Diferencia en verificación por Caribe Trans.','Diferencia en verificación por Caribe Trans','En verificación por CT','En verificación por Caribe Trans','Pendiente de revisión','Pendiente de verificar','Sin registro en CT','Sin registro en AD','Material pendiente de regularización','Pendiente de reconteo'];
 function suggestSpacing(text){
  const original=clean(text);
  const letters=withoutSpaces(original);
  const phrase=standardPhrases.find(value=>withoutSpaces(value).toLocaleLowerCase('es')===letters.toLocaleLowerCase('es'));
  if(!phrase||withoutSpaces(phrase).length!==letters.length)return original;
  let position=0;return phrase.split(' ').map(word=>letters.slice(position,position+=word.length)).join(' ');
 }
 const signature=row=>JSON.stringify([row.code,row.owner||'Análisis',withoutSpaces(row.originalText??row.text)]);
 const provenance=(row,hash)=>hash?JSON.stringify([hash,row.sheet,row.row,row.column??row.field,row.code]):'';
 const validMonth=month=>/^\d{4}-(0[1-9]|1[0-2])$/.test(month);
 function plan(data,rows,{fileHash='',observedMonth=''}={}){
  if(data.articleComments&&data.articleComments.version!==1)throw Error('Actualiza el TMS para importar esta versión de comentarios.');
  if(observedMonth&&!validMonth(observedMonth))throw Error('Indica un mes válido o deja el período sin confirmar.');
  const previous=Object.values(data.articleComments?.byCode||{}).flat();
  const old=new Set(previous.filter(row=>!row.fileHash).map(signature));
  const seen=new Set(previous.map(row=>provenance(row,row.fileHash)).filter(Boolean));
  const loose=new Set(previous.map(signature)),known=new Set(C.catalog(data).map(row=>row.code));
  const entries=[],unmatched=new Set();let duplicates=0;
  for(const row of rows){
   const code=D.normalizeCode(row.code),originalText=clean(row.originalText??row.text),text=clean(row.displayText??row.text);
   if(!code||!originalText||!text)throw Error('Cada comentario debe tener referencia y texto.');
   if(withoutSpaces(text)!==withoutSpaces(originalText))throw Error('Revisa '+code+': la lectura propuesta solo puede cambiar los espacios.');
   const entry={...row,code,text,originalText,displayText:text},key=provenance(entry,fileHash),sig=signature(entry);
   if((key&&seen.has(key))||(!key&&loose.has(sig))||old.has(sig)){duplicates++;continue;}
   if(!known.has(code))unmatched.add(code);
   if(key)seen.add(key);loose.add(sig);entries.push(entry);
  }
  return {entries,added:entries.length,duplicates,unmatched:[...unmatched],references:new Set(rows.map(row=>row.code)).size};
 }
 function append(data,rows,{fileName='',fileHash='',observedMonth='',user='',now=new Date().toISOString()}={}){
  const {entries,...result}=plan(data,rows,{fileHash,observedMonth});
  if(!entries.length)return result;
  const next=copy(data.articleComments||{version:1,byCode:{},imports:[]});next.byCode||={};next.imports||=[];
  for(const entry of entries){
   (next.byCode[entry.code]||=[]).push({...entry,id:typeof crypto!=='undefined'&&crypto.randomUUID?crypto.randomUUID():Date.now().toString(36)+'-'+Math.random().toString(36).slice(2),fileName,fileHash,observedMonth,at:now,by:user});
  }
  next.imports.push({fileName,fileHash,observedMonth,at:now,by:user,added:result.added,duplicates:result.duplicates,unmatched:result.unmatched});data.articleComments=next;
  return result;
 }
 function historical(data,code){return [...(data.articleComments?.byCode?.[code]||[])].sort((a,b)=>String(b.observedMonth||'').localeCompare(String(a.observedMonth||''))||String(b.at||'').localeCompare(String(a.at||'')));}
 // Keep manual comments in a separate collection inside the existing version-1
 // payload: historical imports and their original text are never rewritten.
 function manual(data,code,includeDeleted=false){return [...(data.articleComments?.manualByCode?.[code]||[])].filter(entry=>includeDeleted||!entry.deletedAt).sort((a,b)=>String(b.at||'').localeCompare(String(a.at||'')));}
 function appendManual(data,{code,text,id,by,authorId,at=new Date().toISOString()}){
  if(data.articleComments&&data.articleComments.version!==1)throw Error('Actualiza el TMS para guardar comentarios.');
  code=D.normalizeCode(code);text=clean(text);
  if(!code||!text||text.length>2000||!id||!by||!Number.isFinite(Date.parse(at)))throw Error('Escribe un comentario de hasta 2.000 caracteres.');
  if(!C.catalog(data).some(item=>item.code===code)&&!historical(data,code).length&&!manual(data,code).length)throw Error('La referencia no está registrada en este inventario.');
  const existing=manual(data,code,true).find(entry=>entry.id===id);
  if(existing){if(existing.text!==text||existing.by!==by)throw Error('El comentario ya existe con otros datos.');return false;}
  const next=copy(data.articleComments||{version:1,byCode:{},imports:[]});
  next.manualByCode||={};(next.manualByCode[code]||=[]).push({id,code,text,by,at,...(authorId?{authorId}:{})});
  data.articleComments=next;return true;
 }
 function ownsManual(entry,actor){return !!actor?.id&&!!actor.email&&(entry.authorId?entry.authorId===actor.id:entry.by===actor.email);}
 function changeManual(data,{code,id,action,text,actionId,at,actor}){
  const next=copy(data.articleComments),entry=next?.manualByCode?.[code]?.find(n=>n.id===id);
  if(!entry||!ownsManual(entry,actor))throw Error('Solo puedes modificar tus propios comentarios.');
  if(entry.lastActionId===actionId)return false;
  if(entry.deletedAt||!actionId||!Number.isFinite(Date.parse(at))||!['edit','delete'].includes(action))throw Error('El comentario ya no está disponible.');
  if(action==='edit'){
   text=clean(text);if(!text||text.length>2000)throw Error('Escribe un comentario de hasta 2.000 caracteres.');
   entry.history=[...(entry.history||[]),{text:entry.text,at:entry.updatedAt||entry.at}];entry.text=text;entry.updatedAt=at;
  }else entry.deletedAt=at;
  entry.lastActionId=actionId;data.articleComments=next;return true;
 }
 // Normalize visual reading only, never alter the saved source or identifiers.
 const acronyms=new Set(['CT','AD','SAP','RD','JM','MX','USD','DOP','EAN','SKU','OC','PO','BL','PDF','XML','POD','NCF','UND','UD','UOM','FIFO','PNC','CTAD']);
 function displayText(value){
  const original=clean(value);
  const allCaps=original===original.toLocaleUpperCase('es'),allLower=original===original.toLocaleLowerCase('es');
  let normalized=original.replace(/[\p{L}\p{N}]+(?:[-/][\p{L}\p{N}]+)*/gu,word=>{
   if(/\d/.test(word)||/[-/]/.test(word))return word;
   const upper=word.toLocaleUpperCase('es');
   if(acronyms.has(upper))return upper;
   if(allCaps||allLower||word===upper&&word.length>3)return word.toLocaleLowerCase('es');
   return word;
  });
  return normalized.replace(/(^|[.!?]\s+|\n+)(\p{L})/gu,(_,prefix,letter)=>prefix+letter.toLocaleUpperCase('es'));
 }
 function index(data){
  const result={},seen=new Set(),add=entry=>{const text=clean(entry.text);if(!text)return;const key=JSON.stringify([entry.code,entry.group,entry.owner||'',entry.group==='Comentario manual'?entry.id:entry.fileHash?provenance(entry,entry.fileHash):'',text]);if(seen.has(key))return;seen.add(key);(result[entry.code]||=[]).push({...entry,text});};
  for(const event of T.events(data))if(event.kind==='followup')add({id:event.id,code:event.code,text:event.fields?.note,owner:event.fields?.owner||'',at:event.at,by:event.by,group:'Seguimiento CT / AD'});
  for(const [code,value]of Object.entries(data.cases||{}))if(!code.includes(':'))add({code,text:value?.note,owner:value?.owner||'',at:value?.updatedAt,by:value?.updatedBy,group:'Seguimiento CT / AD'});
  for(const cycle of data.counting?.cycles||[]){
   for(const [code,notes]of Object.entries(cycle.followups||{}))for(const note of notes)add({id:note.id,code,text:note.notes,owner:note.responsible||'',at:note.at,by:note.by,group:'Apunte de conteo'});
   for(const record of cycle.records||[])if(!(cycle.followups?.[record.code]||[]).some(note=>note.id===record.differenceNoteId&&clean(note.notes)===clean(record.note)))add({id:record.id,code:record.code,text:record.note,at:record.at,by:record.countedBy||record.by,countedOn:C.recordDay(record),group:record.voided?'Conteo anulado':'Conteo físico'});
  }
  for(const [code,notes]of Object.entries(data.articleComments?.byCode||{}))for(const note of notes)add({...note,code,group:'Nota histórica'});
  for(const [code,notes]of Object.entries(data.articleComments?.manualByCode||{}))for(const note of notes)if(!note.deletedAt)add({...note,code,group:'Comentario manual'});
  for(const entries of Object.values(result))entries.sort((a,b)=>String(b.at||'').localeCompare(String(a.at||'')));return result;
 }
 return {layout,columns,parse,plan,append,index,historical,manual,appendManual,ownsManual,changeManual,displayText,suggestSpacing};
});
