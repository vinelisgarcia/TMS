(function(root){
'use strict';
const norm=x=>String(x??'').trim();
const key=x=>norm(x).toUpperCase();
// Internal values must be numeric or canonical decimal strings, never implicit thousands stripping.
const asNum=x=>typeof x==='number'?(Number.isFinite(x)?x:null):(/^[+-]?(?:\d+(?:\.\d+)?|\.\d+)$/.test(norm(x))&&Number.isFinite(Number(x))?Number(x):null);
function sourceNumber(x,format='auto'){
 if(typeof x==='number')return {value:asNum(x),invalid:!Number.isFinite(x),original:String(x)};
 const original=norm(x);if(!original)return {value:null,invalid:false,original};
 const s=original.replace(/^\s*\$\s*/,'').trim();
 let canonical=null;
 const en=/^[+-]?(?:\d+|[1-9]\d{0,2}(?:,\d{3})+)(?:\.\d+)?$/;
 const es=/^[+-]?(?:\d+|[1-9]\d{0,2}(?:\.\d{3})+)(?:,\d+)?$/;
 const validEn=en.test(s),validEs=es.test(s);
 if(format==='en'){if(validEn)canonical=s.replace(/,/g,'');}
 else if(format==='es'){if(validEs)canonical=s.replace(/\./g,'').replace(',','.');}
 else if(validEn&&!validEs)canonical=s.replace(/,/g,'');
 else if(validEs&&!validEn)canonical=s.replace(/\./g,'').replace(',','.');
 else if(validEn&&validEs){
  const a=s.replace(/,/g,''),b=s.replace(/\./g,'').replace(',','.');
  if(Number(a)===Number(b))canonical=a;
 }
 const value=asNum(canonical);return {value,invalid:value===null,original};
}
const cents=x=>Math.round((Number(x)||0)*100);
const rowKey=r=>[r.supplierOrder||r.invoice,r.po,r.packslip,r.ref].map(key).join('|');
const sum=(rows,field)=>rows.some(r=>asNum(r[field])===null)?null:rows.reduce((s,r)=>s+asNum(r[field]),0);
const totals=rows=>({refs:new Set(rows.map(r=>key(r.ref)).filter(Boolean)).size,lines:rows.length,orders:new Set(rows.map(r=>key(r.po)).filter(Boolean)).size,qty:sum(rows,'qty'),boxes:sum(rows,'boxes'),value:rows.some(r=>asNum(r.amount)===null)?null:rows.reduce((s,r)=>s+cents(r.amount),0)/100,missing:rows.filter(r=>!norm(r.code)).length});
function parseSteelite(text,source){
 const lines=String(text).split(/\r?\n/).map(x=>x.trim()).filter(Boolean),rows=[];
 let invoice='',po='',shipment='',packslip='',current=null;
 const summary={};
 for(let i=0;i<lines.length;i++){
  let l=lines[i];
  const h=l.match(/^(EX[0-9O]{7,})\s+(\d{4,})\s+(ALVAREZDOMIN\w*)\s+(EXD[O0]\d+)/i);
  if(h){[invoice,po,shipment]=[h[1].replace(/O/g,'0'),h[2],h[4].replace(/^EXD0/,'EXDO')];packslip='';current=null;continue;}
  let m=l.match(/^(?:(EX\d{7,}-\d+-)(\d+)?\s+)?([A-Z0-9][A-Z0-9-]{4,})\s+(.+?)\s+([0-9]{4}\.\d{2}\.\d{4})\s+([A-Z]{2})\s+(\d+)\s+(\d+)\s+(\d+)\s+([\d,.]+)\s+\$?([\d,.]+)\s*$/i);
  if(!m&&(/ALVAREZDOMIN/i.test(l)||/EXDO\d+/.test(l)&&/^EX/i.test(l))){invoice='';po='';packslip='';current=null;continue;}
  if(m&&(invoice||m[1]||packslip)){
   if(m[1]){let suffix=m[2]||lines[i+1]?.match(/^(\d+)\s+/)?.[1]||'';packslip=m[1]+suffix;const fromPack=m[1].split('-')[0];if(fromPack!==invoice){invoice=fromPack;po='';}}
   if(!invoice&&packslip)invoice=packslip.split('-')[0];
   current={supplierOrder:invoice,invoice:'',po,shipment,packslip,ref:m[3],description:m[4],hs:m[5],origin:m[6],boxes:+m[7],unitBox:+m[8],qty:+m[9],price:sourceNumber(m[10],'en').value,amount:sourceNumber(m[11],'en').value,client:'ALVAREZ DOMINICANA SRL',provider:'Steelite International',currency:'USD',code:'',ean:'',customerOrder:'',source,sourceLine:i+1,review:['Verificar lectura OCR']};
   current.numericEvidence={price:m[10],amount:m[11]};current.numericPending={};for(const [f,v] of [['price',m[10]],['amount',m[11]]])if(sourceNumber(v,'en').invalid)current.numericPending[f]=v;
   rows.push(current);continue;
  }
  if(current&&!/^Total|^Eaches|^Dollars|^EX\d|^Telephone|^Commercial/i.test(l)&&/^[A-Z0-9]/i.test(l)&&l.length<95){let ext=l.replace(/^\d\s+(?=[A-Z])/,'');current.description+=' '+ext}
  if(/^Total/i.test(l))current=null;
  let t=l.match(/Total Number Of Eaches Shipped\s*:\s*([\d,]+)/i);if(t){const v=sourceNumber(t[1],'en');summary.qty=v.value;if(v.invalid)(summary.pending??={}).qty=v.original;};
  t=l.match(/Total Number of Cases\s*:\s*([\d,]+)/i);if(t){const v=sourceNumber(t[1],'en');summary.boxes=v.value;if(v.invalid)(summary.pending??={}).boxes=v.original;};
  t=l.match(/Total Value In US Dollars\s*:\s*\$?([\d,.]+)/i);if(t){const v=sourceNumber(t[1],'en');summary.value=v.value;if(v.invalid)(summary.pending??={}).value=v.original;};
 }
 return {rows,summary};
}
function identify(text){const t=String(text);if(/Commercial Invoice|FACTURA COMERCIAL/i.test(t))return 'Factura comercial';if(/Bill Of Lading|BILL OF LADING|AIR WAYBILL|guía aérea/i.test(t))return 'BL / guía';if(/Packing List|lista de empaque/i.test(t))return 'Packing List';if(/Entry and Manifest|TRANSPORTATION ENTRY|manifest/i.test(t))return 'Manifiesto';return 'Complementario · revisar'}
function extractHeader(text){let b=String(text).match(/Bill Of Lading Number\s*:\s*(\d{10,})/i);let s=String(text).match(/EXDO\d+/i);return {bl:b?.[1]||'',shipment:s?.[0]||''}}
function mapCodes(rows,sources){
 return rows.map(r=>{
  
  const candidates=sources.filter(s=>key(s.ref)===key(r.ref)&&key(s.provider)===key(r.provider)&&(!s.country||!r.country||s.country===r.country)&&norm(s.code));
  const distinct=[...new Set([...candidates.map(c=>norm(c.code)),...(norm(r.code)?[norm(r.code)]:[])])];
  if(distinct.length===1){const best=candidates.sort((a,b)=>a.rank-b.rank)[0];return {...r,code:distinct[0],codeSource:best?.source||r.codeSource||'Código informado'}}
  return {...r,code:'',codeSource:distinct.length>1?'Conflicto de equivalencias':'Pendiente de revisar'};
 })
}
function mergeRows(base,incoming){
 const rows=base.map(r=>({...r,review:[...(r.review||[])]}));const conflicts=[],quarantine=[];
 for(const r of incoming){
  // Incomplete identities cannot prove duplication.
  if(![r.supplierOrder||r.invoice,r.po,r.packslip,r.ref].every(norm)){quarantine.push({...r,reason:'Identidad incompleta'});continue}
  const matches=rows.filter(x=>rowKey(x)===rowKey(r));
  if(matches.length!==1){const similar=rows.filter(x=>key(x.ref)===key(r.ref)&&key(x.shipment)===key(r.shipment)&&asNum(x.qty)===asNum(r.qty)&&(!norm(x.po)||!norm(r.po)||key(x.po)===key(r.po)||(r.review||[]).some(v=>/OCR/i.test(v))));if(matches.length||similar.length){quarantine.push({...r,reason:'Referencia y cantidad ya existentes con identidad distinta; confirmar pedido/packslip'});continue}rows.push({...r,sourceIdentityKeys:[...new Set([...(r.sourceIdentityKeys||[]),rowKey(r)])],review:[...(r.review||[])]});continue}
  const m=matches[0];let bad=false;
  for(const f of ['invoice','supplierOrder','customerOrder','qty','boxes','unitBox','amount','price','origin','hs','code','ean']){
   const a=norm(m[f]),b=norm(r[f]);
   if(a&&b&&a!==b){bad=true;const msg=f+': '+a+' vs '+b;if(!m.review.includes(msg))m.review.push(msg);conflicts.push({key:rowKey(r),field:f,a,b})}
   else if(!a&&b)m[f]=r[f];
  }
  if(bad)m.needsReview=true;
  m.sourceIdentityKeys=[...new Set([...(m.sourceIdentityKeys||[]),...(r.sourceIdentityKeys||[]),rowKey(r)])];
  m.numericPending={...m.numericPending,...r.numericPending};
  m.numericEvidence={...m.numericEvidence,...r.numericEvidence};
  m.source=[...new Set([m.source,r.source].filter(Boolean))].join(' / ');
 }
 return {rows,conflicts,quarantine}
}
function validate(rows,expected,meta){
 const t=totals(rows),issues=[];
 for(const r of rows){
  for(const [f,v] of Object.entries(r.numericPending||{}))issues.push({critical:true,text:'Formato numérico por confirmar ('+f+'): '+r.ref+' · '+v});
  if(!r.po||!r.ref||!(r.invoice||r.supplierOrder)||!r.packslip)issues.push({critical:true,text:'Identidad incompleta: '+(r.ref||'sin referencia')});
  if(asNum(r.qty)===null||asNum(r.qty)<=0||!Number.isInteger(+r.qty))issues.push({critical:true,text:'Cantidad inválida: '+r.ref});
  for(const f of ['boxes','unitBox','price','amount','netUnit','netTotal','gross','grossLine','length','width','height','volume']){const val=r[f];if(norm(val)&&(asNum(val)===null||asNum(val)<0))issues.push({critical:true,text:'Valor inválido ('+f+'): '+r.ref})}
  if([r.boxes,r.unitBox,r.qty].every(x=>asNum(x)!==null)&&+r.boxes*+r.unitBox!==+r.qty)issues.push({critical:true,text:'Cajas × unidades por caja no coincide: '+r.ref});
  if([r.qty,r.price,r.amount].every(x=>asNum(x)!==null)&&cents(+r.qty*+r.price)!==cents(r.amount))issues.push({critical:true,text:'Precio × cantidad no coincide: '+r.ref});
  if(!norm(r.invoice))issues.push({critical:false,text:'Factura no confirmada: '+r.ref});
  if(!r.code)issues.push({critical:false,text:'Código Álvarez pendiente: '+r.ref});
  if(r.needsReview)issues.push({critical:true,text:'Discrepancia de documentos: '+r.ref});
 }
 const counts={};for(const r of rows){let k=rowKey(r);counts[k]=(counts[k]||0)+1}if(Object.values(counts).some(n=>n>1))issues.push({critical:true,text:'Identidad repetida; resolver antes de exportar.'});
 for(const k of ['refs','orders','qty','boxes','value'])if(expected?.[k]!=null&&t[k]!==expected[k])issues.push({critical:true,text:'No coincide '+k+': '+(t[k]??'sin dato')+' vs '+expected[k]});
 if(expected?.grossLb!=null&&(asNum(meta.grossLb)!==expected.grossLb))issues.push({critical:true,text:'Peso bruto no concilia'});
 if(expected?.pallets!=null&&asNum(meta.pallets)!==expected.pallets)issues.push({critical:true,text:'Paletas no concilian'});
 if(rows.some(r=>(asNum(r.price)!==null||asNum(r.amount)!==null)&&r.currency!=='USD'))issues.push({critical:true,text:'Plantillas USD: confirmar moneda sin convertir importes.'});
 if(new Set(rows.map(r=>r.currency).filter(Boolean)).size>1)issues.push({critical:true,text:'Monedas mezcladas; seleccione plantilla y moneda compatibles.'});
 return {totals:t,issues};
}
function reconcileSources(rows,sources){
 const issues=[];let sourcesChecked=0, legacy=false;
 for(const entry of Object.values(sources||{})){
  if(!entry?.summary||!Array.isArray(entry.keys)){legacy=true;continue;}
  const label=entry.name||'Documento';
  for(const [field,v] of Object.entries(entry.summary.pending||{}))issues.push({critical:true,text:label+': formato del total '+field+' sin confirmar ('+v+')'});
  const keys=new Set(entry.keys),matched=rows.filter(r=>keys.has(rowKey(r))||(r.sourceIdentityKeys||[]).some(k=>keys.has(k)));
  if(!keys.size||keys.size!==entry.keys.length||matched.length!==keys.size){issues.push({critical:true,text:label+': no se pudo reconciliar el conjunto de líneas con el total fuente.'});continue;}
  const t=totals(matched);for(const k of ['refs','orders','qty','boxes','value'])if(entry.summary[k]!=null&&t[k]!==entry.summary[k])issues.push({critical:true,text:label+': '+k+' no coincide ('+(t[k]??'sin dato')+' vs '+entry.summary[k]+')'});
  sourcesChecked++;
 }
 return {issues,sourcesChecked,legacy};
}
const api={norm,key,asNum,sourceNumber,cents,rowKey,totals,parseSteelite,identify,extractHeader,mapCodes,mergeRows,validate,reconcileSources};
if(typeof module!=='undefined')module.exports=api;else root.ImportDocs=api;
})(globalThis);
