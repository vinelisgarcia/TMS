const D=window.ImportDocs,$=id=>document.getElementById(id);
const bridge=window.parent!==window?window.parent.TMSImportDocuments:null;
const context=bridge?.context(window);
if(!context){document.querySelector('main').replaceChildren(Object.assign(document.createElement('p'),{textContent:'Abre Generar documentos desde una ficha de Importaciones después de iniciar sesión.'}));throw Error('Sin acceso');}
const seed={codes:[]},baseTemplates={packing:await (await fetch('./assets/packing.xlsx')).arrayBuffer(),entrada:await(await fetch('./assets/entrada.xlsx')).arrayBuffer()};
const clone=x=>JSON.parse(JSON.stringify(x));
const empty=country=>({rows:[],meta:{country,shipment:'',provider:'',bl:'',carrier:'',blDate:'',pallets:'',grossLb:'',palletDimensions:'',deliveryPoint:'',status:'',vessel:'',eta:''},expected:{},docs:[],warnings:[],generated:[],reviewed:false});
const stateKey='alvarez-import-docs-v1:'+context.account+':'+context.country;
let warehouse={};try{warehouse=JSON.parse(localStorage.getItem(stateKey)||'{}')}catch{}
const draftKey=stateKey+'-shipments';
let drafts={};try{drafts=JSON.parse(localStorage.getItem(draftKey)||'{}')}catch{}
let country=context.country;
const id=context.shipment.id;
let state=drafts[id]||{...empty(country),id};
state.meta={...state.meta,country,shipment:context.shipment.ref||state.meta.shipment,provider:state.meta.provider||context.shipment.provider||'',bl:state.meta.bl||context.shipment.bl||'',eta:state.meta.eta||context.shipment.eta||''};
drafts[id]=state;
if(state.numberValidationVersion!==2){
 if(state.rows?.length){state.reviewed=false;state.warnings??=[];state.warnings.unshift('Revisa cantidades, cajas, precios e importes de la versión anterior contra cada documento original. No se modificó ningún dato guardado.');}
 state.numberValidationVersion=2;
}
document.documentElement.dataset.theme=context.theme||'light';
$('country').value=country;$('country').disabled=true;
for(const id of ['newShip','loadSeed','shipmentPicker','sourcePdf','reloadScan']){$(id).hidden=true;$(id).style.display='none';}
state.generated??=[];state.codes??=clone(seed.codes);
let templates=country==='DO'?{...baseTemplates}:{},sourceList=clone(seed.codes),detailIndex=-1,busy=false;
try{sourceList.push(...JSON.parse(localStorage.getItem(stateKey+'-equiv')||'[]'))}catch{}
window.TMSImportDocsBusy=()=>busy;
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const display=v=>v===null||v===undefined||v===''?'—':String(v);
const usd=v=>v==null?'—':Number(v).toLocaleString('en-US',{style:'currency',currency:'USD'});
const metaFields=[['shipment','Referencia embarque'],['provider','Proveedor'],['bl','BL / guía aérea'],['carrier','Transportista'],['pallets','Paletas','number'],['grossLb','Peso bruto (lb)','number'],['palletDimensions','Dimensiones paleta'],['blDate','Fecha BL'],['status','Estatus'],['vessel','Buque'],['eta','ETA'],['deliveryPoint','Punto de entrega']];
const fields=[['po','Pedido DOM'],['customerOrder','Pedido del cliente (si consta)'],['ref','Referencia proveedor'],['code','Código Álvarez'],['ean','EAN confirmado'],['description','Descripción'],['client','Cliente'],['provider','Proveedor'],['supplierOrder','Orden del proveedor'],['invoice','Factura comercial confirmada'],['packslip','Packslip proveedor'],['shipment','Ref. embarque'],['origin','País origen'],['hs','HTS / arancelario'],['qty','Cantidad','number'],['boxes','Cajas','number'],['unitBox','Unidades/caja','number'],['price','Precio unitario USD','number'],['amount','Importe USD','number'],['currency','Moneda (USD)'],['netUnit','Peso neto unitario','number'],['netTotal','Peso neto total','number'],['gross','Peso bruto unitario','number'],['grossLine','Peso bruto línea','number'],['length','Largo','number'],['width','Ancho','number'],['height','Alto','number'],['volume','Volumen','number'],['albaran','Albarán'],['npi','NPI'],['boxId','ID cajas'],['containerType','Tipo contenedor']];
function persist(){if(!bridge.context(window))return;warehouse[country]=state;drafts[state.id]=state;try{localStorage.setItem(draftKey,JSON.stringify(drafts));localStorage.setItem(stateKey,JSON.stringify(warehouse));localStorage.setItem(stateKey+'-equiv',JSON.stringify(sourceList.filter(x=>x.rank===5||x.source!=='Plantillas remitidas · coincidencia exacta')))}catch(e){$('progress').textContent='El almacenamiento local no está disponible; exporta los documentos antes de salir.'}}
function notify(s){$('progress').textContent=s}
function checkedValidation(){
 const result=D.validate(state.rows,state.expected,state.meta);
 const independent=D.reconcileSources(state.rows,state.sourceTotals);
 result.issues.push(...independent.issues);result.independent=independent;return result;
}
function summarize(){
 const {totals:t,issues,independent}=checkedValidation();
 const values=[['Referencias',t.refs],['Pedidos',t.orders],['Unidades',t.qty],['Cajas',t.boxes],['Paletas',state.meta.pallets],['Peso bruto',state.meta.grossLb===''?'—':display(state.meta.grossLb)+' lb'],['Valor comercial',usd(t.value)]];
 $('stats').innerHTML=values.map(([k,v])=>'<div class="stat"><span>'+esc(k)+'</span><b>'+esc(display(v))+'</b></div>').join('');
 $('codeStatus').textContent=(state.rows.length-t.missing)+' códigos identificados · '+t.missing+' pendientes · '+t.lines+' líneas';
 const pendingRows=state.quarantine?.length||0;const has=issues.length||!state.rows.length||!state.reviewed||pendingRows;
 $('validation').className=has?'err':'';
 $('validation').innerHTML=has?esc(!state.rows.length?'Sin referencias. Cargue documentación.':!state.reviewed?'Revisión de extracción pendiente. Confirma los datos antes de generar.':'Validaciones pendientes: '+[...issues.map(x=>x.text),...(pendingRows?[pendingRows+' líneas OCR en revisión (no sumadas)']:[])].slice(0,5).join(' · '))+(!state.reviewed&&state.rows.length?' <button id="reviewAll">Confirmar revisión de datos</button>':''):esc(independent.sourcesChecked?'Validación de líneas y totales fuente completada.':'Líneas revisadas. Sin control de total independiente.');
 $('reviewAll')?.addEventListener('click',()=>{if(confirm('¿Confirmas el país y embarque, y haber revisado las referencias, cantidades, cajas, precios, importes e identidades contra los documentos originales? Las discrepancias independientes seguirán bloqueando la exportación.')){state.reviewed=true;persist();summarize()}});
 for(const id of ['downPacking','downEntrada','downBoth'])$(id).disabled=busy||!state.rows.length||issues.some(x=>x.critical)||!state.reviewed||pendingRows>0;
}
function render(){
 state.id??=crypto.randomUUID();drafts[state.id]=state;
 $('shipmentPicker').innerHTML=Object.values(drafts).filter(d=>d.meta.country===country).map(d=>'<option value="'+esc(d.id)+'">'+esc(d.meta.shipment||'Nuevo embarque')+'</option>').join('');$('shipmentPicker').value=state.id;
 $('shipTitle').textContent=state.meta.shipment?[state.meta.provider,state.meta.shipment].filter(Boolean).join(' · '):'Embarque nuevo';
 $('shipSub').textContent=state.meta.bl?'B/L '+(state.meta.carrier||'')+' '+state.meta.bl+' · '+(state.meta.country==='DO'?'República Dominicana':state.meta.country==='JM'?'Jamaica':'México'):'Sin documentos de transporte confirmados';
 $('docs').innerHTML=state.docs.length?state.docs.map((d,i)=>'<div><div><strong>'+esc(d.name)+'</strong><small>'+esc(d.type)+' · '+esc(d.detail||'')+'</small></div><div class="actions"><span class="pill">'+esc(d.state)+'</span>'+(d.sourceId?'<button data-source="'+esc(d.sourceId)+'">Abrir</button>':'')+'</div></div>').join(''):'<p class="muted">Carga los documentos del embarque. El OCR se ejecuta en el navegador.</p>';
 $('meta').innerHTML=metaFields.map(([k,l,t])=>'<label>'+esc(l)+'<input data-meta="'+k+'" type="'+(t||'text')+'" '+(t==='number'?'min="0" step="any"':'')+' value="'+esc(state.meta[k])+'" '+(k==='shipment'?'readonly':'')+'></label>').join('');
 $('warnList').innerHTML=(state.warnings||[]).map(x=>'<li>'+esc(x)+'</li>').join('');
 $('warnings').hidden=!state.warnings?.length;
 $('rows').innerHTML=state.rows.map((r,i)=>'<tr><td><input aria-label="Pedido DOM línea '+(i+1)+'" data-row="'+i+'" data-field="po" value="'+esc(r.po)+'"></td><td><input data-row="'+i+'" data-field="ref" value="'+esc(r.ref)+'"></td><td><input class="'+(!r.code?'pending':'')+'" data-row="'+i+'" data-field="code" value="'+esc(r.code)+'" placeholder="Por revisar" title="'+esc(r.codeSource)+'"></td><td class="desc">'+esc(r.description||'Sin descripción')+'</td><td><input type="number" min="0" step="1" data-row="'+i+'" data-field="qty" value="'+esc(r.qty)+'"></td><td><input type="number" min="0" step="1" data-row="'+i+'" data-field="boxes" value="'+esc(r.boxes)+'"></td><td><div class="money">'+esc(usd(D.asNum(r.amount)))+'</div></td><td><button data-detail="'+i+'">'+(r.needsReview?'Revisar':'Ver')+'</button></td></tr>').join('');
 $('equivCount').textContent=sourceList.filter(s=>!s.country||s.country===country).length+' equivalencias disponibles en este navegador.';
 $('sourcePdf').hidden=true;
 $('reloadScan').hidden=true;
 $('quarantine').innerHTML=(state.quarantine||[]).length?'<h3>Identidades OCR pendientes · no sumadas</h3>'+(state.quarantine||[]).map((r,i)=>'<div class="quarantine-row"><b>'+esc(r.ref)+'</b> '+esc([r.invoice,r.po,r.packslip,r.qty].join(' / '))+'<small> '+esc(r.reason)+'</small><button data-q="'+i+'">Resolver</button></div>').join(''):'';
 renderGenerated();summarize();renderTransitLinks();
}
function updateRow(i,k,v){const r=state.rows[i];if(!r)return;r[k]=v;state.reviewed=false;if(r.numericPending&&Object.hasOwn(r.numericPending,k)&&D.asNum(v)!==null){delete r.numericPending[k];}
 if(k==='amount')r.amountDerived=false;
 if(['qty','price'].includes(k)&&(!D.norm(r.amount)||r.amountDerived)&&!D.norm(r.numericEvidence?.amount)&&!r.numericPending?.amount&&D.asNum(r.qty)!=null&&D.asNum(r.price)!=null){r.amount=D.cents(+r.qty*+r.price)/100;r.amountDerived=true;}if(k==='code')r.codeSource='Edición manual pendiente de confirmar';if(['ref','provider'].includes(k)){r.code='';r.codeSource='Revisar referencia modificada'}persist();summarize()}
$('meta').addEventListener('change',e=>{const k=e.target.dataset.meta;if(k){if(k==='shipment')return;state.meta[k]=e.target.value;state.reviewed=false;persist();summarize();$('shipTitle').textContent=[state.meta.provider,state.meta.shipment].filter(Boolean).join(' · ')||'Embarque nuevo'}});
$('rows').addEventListener('change',e=>{const i=e.target.dataset.row,k=e.target.dataset.field;if(i!=null){updateRow(+i,k,e.target.value);render()}});
$('rows').addEventListener('click',e=>{const k=e.target.dataset.detail;if(k!=null)showDetail(+k)});
function showDetail(i){detailIndex=i;let r=state.rows[i];$('detailInfo').textContent=[r.source,r.codeSource,...Object.entries(r.numericEvidence||{}).filter(([,v])=>D.norm(v)).map(([field,val])=>field+' original: '+val),...(r.review||[])].filter(Boolean).join(' · ');$('detailFields').innerHTML=fields.map(([k,l,t])=>'<label>'+esc(l)+'<input data-field="'+k+'" type="'+(t||'text')+'" '+(t==='number'?'min="0" step="any"':'')+' value="'+esc(r[k])+'"></label>').join('');$('detail').showModal()}
$('detailFields').addEventListener('change',e=>{let k=e.target.dataset.field;if(k)updateRow(detailIndex,k,e.target.value)});
$('closeDetail').onclick=()=>{$('detail').close();render()};
$('confirmCode').onclick=()=>{let r=state.rows[detailIndex];if(!r?.code||!r.ref||!r.provider)return alert('Completa proveedor, referencia y código.');if(!confirm('¿Confirmas guardar esta equivalencia para futuros embarques de este navegador?'))return;let c={ref:r.ref,provider:r.provider,code:r.code,country,rank:5,source:'Equivalencia confirmada manualmente'};if(sourceList.some(s=>D.key(s.ref)===D.key(c.ref)&&D.key(s.provider)===D.key(c.provider)&&s.country===country&&s.code!==c.code)){alert('Existe una equivalencia distinta. Revísala antes de guardar.');return}sourceList.push(c);r.codeSource=c.source;persist();$('detailInfo').textContent=c.source};
$('resolveConflict').onclick=()=>{if(confirm('¿Verificaste esta línea contra los documentos originales?')){const r=state.rows[detailIndex];r.needsReview=false;for(const field of Object.keys(r.numericPending||{}))if(D.asNum(r[field])!==null)delete r.numericPending[field];r.review=['Revisión confirmada manualmente'];persist();$('detailInfo').textContent='Revisión confirmada manualmente';summarize()}};
$('deleteRow').onclick=()=>{if(confirm('¿Quitar esta línea de este navegador?')){state.rows.splice(detailIndex,1);persist();$('detail').close();render()}};
$('addRow').onclick=()=>{state.rows.push({country,provider:state.meta.provider,shipment:state.meta.shipment,currency:'USD',review:[]});state.reviewed=false;render();showDetail(state.rows.length-1)};
$('saveDraft').onclick=()=>{persist();notify('Borrador guardado en este navegador.')};
$('openDocs').onclick=()=>{const d=$('documentos').closest('details');if(d)d.open=true;$('documentos').scrollIntoView({behavior:'smooth'})};
$('toggleSources').onclick=()=>{$('sourcePanel').hidden=!$('sourcePanel').hidden};
$('country').onchange=()=>{$('country').value=context.country;};
$('newShip').onclick=()=>{};
$('shipmentPicker').onchange=()=>{};
$('loadSeed').onclick=()=>{};
const canon=x=>D.key(x).normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[^A-Z0-9]/g,'');
const aliases={po:['PEDIDODOM','PO','PONUMBER','PEDIDO'],customerOrder:['PEDIDOCLIENTE','CUSTOMERORDER'],ref:['REFERENCIAPROVEEDOR','SUPPLIERREFERENCE','PRODUCT','REFPROVEEDOR','ITEMNUMBER'],code:['CODIGOCLIENTEDELPRODUCTO','ARTICULO','CODIGOALVAREZ','MATERIAL','CODIGOARTICULO'],description:['DESCRIPCIONDEPRODUCTO','DESCRIPCION','DESCRIPTION','NOMBRE'],qty:['CANTIDADSOLICITADA','CANTIDAD','QTYINEACHES','UNIDADES','QUANTITY'],boxes:['CAJAS','QTYINCASES','CARTONS'],unitBox:['UNITB','QTYPERCASE','UNIDADESPORCAJA'],price:['PRECIOUSDUD','UNITPRICE','VALUEINEACHES','PRECIOUNITARIO'],amount:['VALORUSD','VALUETOTAL','IMPORTETOTAL'],origin:['PAIS','COUNTRYOFORIGIN'],hs:['ARANCELARIO','HTSCODE','HSCODE'],ean:['EAN'],provider:['PROVEEDOR','SUPPLIER'],invoice:['FACTURANO','FACTURA','INVOICE','INVOICENUMBER'],supplierOrder:['ORDERNUM','ORDENPROVEEDOR','SUPPLIERORDER'],currency:['MONEDA','CURRENCY'],packslip:['PACKSLIPPROVEEDOR','PACKSLIP'],shipment:['REFERENCIAEMBARQUE','SHIPMENT','EMBARQUE'],client:['CLIENTE','CUSTOMER']};
function parseExcel(buffer,name,rank){
 const w=XLSX.read(buffer,{type:'array',cellText:true,raw:true});let rows=[],maps=[];
 for(const sh of w.SheetNames){
  const sheet=w.Sheets[sh],range=XLSX.utils.decode_range(sheet['!ref']||'A1');
  const data=XLSX.utils.sheet_to_json(sheet,{header:1,raw:false,defval:'',blankrows:true});
  let head=-1,map={};for(let i=0;i<Math.min(data.length,50);i++){
   const cols=data[i].map(canon),cand={};for(const [f,al] of Object.entries(aliases)){const n=cols.findIndex(c=>al.includes(c));if(n>=0)cand[f]=n}
   if((rank&&cand.ref!=null&&cand.code!=null)||(!rank&&cand.qty!=null&&(cand.ref!=null||cand.ean!=null))){head=i;map=cand;break}
  }
  if(head<0)continue;
  // Supplied historic templates use EAN for supplier ref and reverse the labels Packslip/Referencia embarque.
  const isPacking=map.code!=null&&map.ean!=null&&map.ref==null&&map.po!=null&&map.shipment!=null;
  const isEntrada=canon(data[head][0])==='PEDIDODOM'&&map.ref!=null&&map.shipment!=null&&map.packslip!=null;
  for(const [ix,a] of data.entries()){
   if(ix<=head)continue;const r={};for(const [k,c] of Object.entries(map))r[k]=D.norm(a[c]);
   if(isPacking&&r.ean){r.ref=r.ean;r.ean=''}
   if((isPacking||isEntrada)&&/^EXDO/i.test(r.packslip||'')&&/^EX\d+-/.test(r.shipment||'')){[r.packslip,r.shipment]=[r.shipment,r.packslip];}
   if(/^EX\d{7,}$/i.test(r.invoice||'')&&/steelite/i.test(r.provider||state.meta.provider||'')){r.supplierOrder=r.invoice;r.invoice='';}
   if(rank){if(r.ref&&r.code)maps.push({ref:r.ref,code:r.code,provider:r.provider||state.meta.provider,country,rank,source:name+' · '+sh+' fila '+(ix+1)});continue;}
   if(!r.ref&&!r.ean)continue;if(!r.ref)r.ref=r.ean;
   r.provider=r.provider||state.meta.provider;r.shipment=r.shipment||state.meta.shipment;r.country=country;r.currency=(r.currency||'').toUpperCase();if(!r.currency&&(isPacking||isEntrada))r.currency=isPacking?'USD':'';r.source=name+' · '+sh+' fila '+(ix+1);r.review=['Validar datos de Excel'];
   r.numericEvidence={};r.numericPending={};
   for(const f of ['qty','boxes','unitBox','price','amount']){
    const col=map[f],cell=col==null?null:sheet[XLSX.utils.encode_cell({r:range.s.r+ix,c:range.s.c+col})];
    const displayed=D.norm(r[f]);const raw=cell?.t==='n'&&typeof cell.v==='number'?cell.v:displayed;
    const parsed=D.sourceNumber(raw);r.numericEvidence[f]=displayed;
    r[f]=parsed.value;if(parsed.invalid)r.numericPending[f]=parsed.original;
   }
   if(r.amount==null&&!r.numericPending.amount&&r.price!=null&&r.qty!=null){r.amount=D.cents(r.qty*r.price)/100;r.amountDerived=true;}
   if(r.code)r.codeSource='Código informado en el archivo';rows.push(r)
  }
 }
 return {rows,maps}
}
async function scanPdf(file){
 const pages=await bridge.readPdf(window,await file.arrayBuffer(),file.name,(p,n)=>notify('Leyendo '+file.name+' · página '+p+'/'+n));
 return pages.map(p=>({page:p.page,text:p.text||'',type:D.identify(p.text||'')}));
}
async function hash(file){const h=await crypto.subtle.digest('SHA-256',await file.arrayBuffer());return [...new Uint8Array(h)].map(x=>x.toString(16).padStart(2,'0')).join('')}
async function ingest(files,rank=0,reanalyze=false){
 if(busy||!bridge.context(window))return;busy=true;for(const id of ['country','shipmentPicker','newShip','loadSeed','addRow','upload','sourceUpload','reloadScan'])$(id).disabled=true;summarize();
 try{
 for(const file of files){
  if(file.size>20*1024*1024){notify('Archivo demasiado grande para prueba local: '+file.name);continue}
  let fingerprint=await hash(file);
  if(!rank&&!reanalyze&&state.docs.some(d=>d.hash===fingerprint)){notify('Documento ya cargado: '+file.name);continue}
  let incoming=[],docTypes=[],detail='',pageChecks=[];
  if(/\.pdf$/i.test(file.name)&&!rank){
   const text=await scanPdf(file);$('raw').hidden=false;$('rawText').textContent=text.map(p=>'PÁGINA '+p.page+' · '+p.type+'\n'+p.text).join('\n\n');
   for(const p of text){docTypes.push(p.type);let b=D.extractHeader(p.text);if(b.bl&&!state.meta.bl)state.meta.bl=b.bl;else if(b.bl&&b.bl!==state.meta.bl)state.warnings.push('BL diferente del registro: '+b.bl+' · confirmar documento.');if(b.shipment&&b.shipment!==state.meta.shipment)state.warnings.push('Referencia de documento diferente del embarque: '+b.shipment+' · revisar.');
    if(p.type==='Factura comercial'&&country==='DO'){let a=D.parseSteelite(p.text,file.name+' · pág. '+p.page);incoming.push(...a.rows.map(r=>({...r,country})));if(Object.keys(a.summary).length)pageChecks.push({summary:a.summary,keys:a.rows.map(D.rowKey),name:file.name+' · pág. '+p.page});}
   }detail=text.length+' páginas · OCR / texto';
  }else if(/\.(xls|xlsx|csv)$/i.test(file.name)){const a=parseExcel(await file.arrayBuffer(),file.name,rank);if(rank){sourceList.push(...a.maps);state.rows=D.mapCodes(state.rows,sourceList);notify(a.maps.length+' equivalencias leídas de '+file.name);continue}incoming=a.rows;docTypes.push('Excel · detalle');detail=incoming.length+' líneas extraídas';}
  else{docTypes.push('Documento complementario');detail='Revisión manual necesaria';}
  if(!rank){
   if(incoming.some(r=>r.country&&r.country!==country))throw Error('Documento con destino distinto al embarque');
   if(incoming.length){
    state.reviewed=false;let merged=D.mergeRows(state.rows,D.mapCodes(incoming,sourceList));state.rows=merged.rows;state.quarantine??=[];state.quarantine.push(...merged.quarantine);
    if(!state.meta.provider)state.meta.provider=incoming[0].provider||'';
    if(!state.meta.shipment)state.meta.shipment=context.shipment.ref||context.shipment.id;
    if(pageChecks.length){
     state.sourceTotals??={};
     // Remove only superseded controls for this exact document hash.
     for(const k of Object.keys(state.sourceTotals))if(k===fingerprint||k.startsWith(fingerprint+':'))delete state.sourceTotals[k];
     if(pageChecks.length===1)state.sourceTotals[fingerprint]={name:file.name,summary:pageChecks[0].summary,keys:incoming.map(D.rowKey)};
     else pageChecks.forEach((check,i)=>state.sourceTotals[fingerprint+':'+i]=check);
     // The document-level totals are checked against its own lines; only legacy single totals stay as overall checks.
     if(!Object.values(state.sourceTotals).some(v=>!v?.summary))state.expected={};
    }
    state.warnings??=[];if(merged.conflicts.length)state.warnings.push(merged.conflicts.length+' discrepancias de datos; verificar en el detalle.');
   }else{if(pageChecks.length){state.sourceTotals??={};pageChecks.forEach((check,i)=>state.sourceTotals[fingerprint+':'+i]=check);}state.reviewed=false;state.warnings??=[];state.warnings.push('Sin referencias extraídas de '+file.name+'. No se contabiliza como material; revisar documentación.')}
   const sourceId=crypto.randomUUID();try{await put(sourceId,file)}catch{};if(!reanalyze||!state.docs.some(d=>d.hash===fingerprint))state.docs.push({sourceId,name:file.name,type:[...new Set(docTypes)].join(' / ')||'Complementario',state:incoming.length?'Extraído · por revisar':'Revisión pendiente',detail,hash:fingerprint});
  }
  persist();render();
 }
 notify('Lectura completada. Revisa las líneas y documentos pendientes antes de generar.');
 }catch(e){notify('No se pudo completar la lectura: '+e.message+'. Conserva los datos anteriores y revisa el archivo.');}
 finally{busy=false;for(const id of ['addRow','upload','sourceUpload'])$(id).disabled=false;$('country').disabled=true;persist();render()}
}
$('docs').onclick=async e=>{let id=e.target.dataset.source;if(id){let blob=await get(id);if(blob)download(blob,state.docs.find(x=>x.sourceId===id)?.name||'documento');else notify('No se encuentra la copia del documento en este navegador.')}};
$('quarantine').onclick=e=>{const i=e.target.dataset.q;if(i!=null){const r=state.quarantine[+i];if(!r)return;const match=state.rows.filter(x=>D.key(x.ref)===D.key(r.ref)&&D.key(x.supplierOrder||x.invoice)===D.key(r.supplierOrder||r.invoice)&&D.key(x.packslip)===D.key(r.packslip));if(match.length===1&&D.asNum(match[0].qty)===D.asNum(r.qty)){if(!confirm('Se encontró la misma referencia, factura y packslip con igual cantidad. ¿Confirmar que es duplicación OCR y conservar el pedido de la línea existente?'))return;}else if(!confirm('¿Descartar esta lectura dudosa sin modificar las líneas existentes? Si es un pedido diferente, usa + Línea con los datos confirmados.'))return;state.quarantine.splice(+i,1);state.reviewed=false;persist();render()}};
$('upload').onchange=e=>{const files=[...e.target.files];if(files.length)ingest(files);e.target.value=''};
$('sourceUpload').onchange=e=>{ingest([...e.target.files],+$('sourceRank').value);e.target.value=''};
$('reloadScan').onclick=()=>{};
function validateTemplate(bytes,kind){const w=XLSX.read(bytes,{type:'array'}),s=w.Sheets[w.SheetNames[0]];const q=a=>canon(s[a]?.v);return kind==='packing'?q('D6')==='PEDIDO'&&q('G6')==='ARTICULO'&&q('AC6')==='PACKSLIP':q('A9')==='PEDIDODOM'&&q('D9')==='REFERENCIAPROVEEDOR'&&q('J9')==='REFERENCIAEMBARQUE'}
for(const [id,kind,label] of [['packTemplate','packing','packingName'],['entryTemplate','entrada','entradaName']])$(id).onchange=async e=>{try{const f=e.target.files[0];if(!f)return;if(!state.meta.provider)throw Error('Indica primero el proveedor para guardar su plantilla.');const b=await f.arrayBuffer();if(!validateTemplate(b,kind))throw Error('Estructura diferente: requiere configuración y mapeo independiente, no se modificará.');templates[kind]=b;$(label).textContent=f.name;const id='template:'+country+':'+D.key(state.meta.provider)+':'+kind;try{await put(id,new Blob([b]));state.templateNames??={};state.templateNames[kind]=f.name;persist()}catch{};notify('Plantilla compatible seleccionada para '+country+'.')}catch(e){notify(e.message)}};
const dbPromise=new Promise((res,rej)=>{let req=indexedDB.open(stateKey,1);req.onupgradeneeded=()=>req.result.createObjectStore('files');req.onsuccess=()=>res(req.result);req.onerror=()=>rej(req.error)});
async function put(id,blob){let db=await dbPromise;return new Promise((res,rej)=>{let t=db.transaction('files','readwrite');t.objectStore('files').put(blob,id);t.oncomplete=res;t.onerror=()=>rej(t.error)})}
async function get(id){let db=await dbPromise;return new Promise((res,rej)=>{let r=db.transaction('files').objectStore('files').get(id);r.onsuccess=()=>res(r.result);r.onerror=()=>rej(r.error)})}
function download(blob,name){const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(a.href),30000)}
function renderTransitLinks(){
 const result=bridge.transit?.(window,state.rows.map(r=>({invoice:D.norm(r.invoice),code:D.norm(r.code)})));
 const el=$('transitLinks');if(!el)return;
 el.textContent=result==null?'Coincidencias automáticas de tránsito aún no disponibles para este destino.':result.length?result.length+' registros del TMS con coincidencia exacta de factura y artículo; solo consulta, sin asignación ni cambio de stock.':'Sin coincidencias exactas en tránsito por factura y artículo.';
}
function renderGenerated(){$('generated').innerHTML=state.generated?.length?state.generated.map(f=>'<div class="download"><div><b>'+esc(f.name)+(f.numberValidationVersion!==2?' · REVISAR IMPORTES':'')+'</b><small> · '+esc(f.shipment)+' · '+f.lines+' líneas vinculadas</small></div><button data-file="'+esc(f.id)+'">Descargar</button></div>').join(''):'<p class="muted">Aún no hay documentos generados en este embarque.</p>'}
$('generated').onclick=async e=>{const id=e.target.dataset.file;if(id){let f=state.generated.find(x=>x.id===id),blob=await get(id);if(blob){if(f.numberValidationVersion!==2&&!confirm('Archivo generado antes de la validación numérica. Verifica cantidades e importes contra los originales o vuelve a generarlo. ¿Descargar copia anterior?'))return;download(blob,f.name)}else notify('No se encontró la copia local.')}}
async function generate(kind){
 if(busy)return;
 try{
 const v=checkedValidation();if(v.issues.some(x=>x.critical)||!state.rows.length||!state.reviewed||(state.quarantine||[]).length)throw Error('Resuelve las diferencias y confirma la revisión.');
 if(!state.meta.shipment)throw Error('Falta referencia del embarque.');
 if((kind==='both'||kind==='packing')&&!templates.packing||(kind==='both'||kind==='entrada')&&!templates.entrada)throw Error('Selecciona las plantillas del destino actual.');
 if(!bridge.context(window))throw Error('La sesión o el país cambió.');
 if(busy)throw Error('Espera a que termine la extracción.');let pending=v.totals.missing>0||state.rows.some(r=>!D.norm(r.invoice))||v.totals.boxes===null||v.totals.value===null||v.independent.legacy;if(pending&&!confirm('Hay datos pendientes de códigos, facturas, cajas, importes o conciliación antigua. ¿Descargar como BORRADOR?'))return;
 busy=true;summarize();let files=[],safe=String(state.meta.shipment).replace(/[^a-zA-Z0-9_-]/g,'_');
 for(const k of (kind==='both'?['packing','entrada']:[kind])){
  const bytes=ImportWorkbook.editXlsx(templates[k],k,state.rows,state.meta);
  const name=(pending?'BORRADOR_':'')+(k==='packing'?'Packing_List_':'Planilla_Entrada_')+safe+'.xlsx';
  files.push({name,bytes});
 }
 for(const f of files){let id=crypto.randomUUID();let blob=new Blob([f.bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});try{await put(id,blob);state.generated.push({id,name:f.name,shipment:state.meta.shipment,lines:state.rows.length,linked:state.rows.map(r=>({key:D.rowKey(r),qty:r.qty,code:r.code,invoice:r.invoice||'',supplierOrder:r.supplierOrder||''})),numberValidationVersion:2,when:new Date().toISOString()})}catch{notify('No se pudo guardar copia local; conserva la descarga.')}
 if(kind!=='both')download(blob,f.name)}
 let zipBlob=null,zipName='';if(kind==='both'){let z=XLSX.CFB.utils.cfb_new();for(const f of files)XLSX.CFB.utils.cfb_add(z,f.name,new Uint8Array(f.bytes));let bytes=XLSX.CFB.write(z,{type:'array',fileType:'zip',compression:true});zipBlob=new Blob([bytes],{type:'application/zip'});zipName=(pending?'BORRADOR_':'')+'Documentos_'+safe+'.zip';download(zipBlob,zipName)}
 persist();renderGenerated();$('exportStatus').textContent='Documentos generados en las plantillas seleccionadas. Guardados en este navegador, en esta ficha. No modifican materiales en tránsito.';if(zipBlob){const link=document.createElement('a');link.href=URL.createObjectURL(zipBlob);link.download=zipName;link.textContent='Descargar ZIP';link.className='btn';$('exportStatus').append(' ',link);}
 }catch(e){$('exportStatus').textContent=e.message;}finally{busy=false;summarize();}
}
$('downPacking').onclick=()=>generate('packing');$('downEntrada').onclick=()=>generate('entrada');$('downBoth').onclick=()=>generate('both');
async function restoreTemplates(){
 if(!state.meta.provider)return;for(const [kind,label] of [['packing','packingName'],['entrada','entradaName']]){const provider=D.key(state.meta.provider),id='template:'+country+':'+provider+':'+kind;try{const b=await get(id);if(b&&provider===D.key(state.meta.provider)){templates[kind]=await b.arrayBuffer();$(label).textContent=state.templateNames?.[kind]||'Plantilla guardada del proveedor'}}catch{}}
}
$('shipmentPicker').addEventListener('change',restoreTemplates);$('country').addEventListener('change',restoreTemplates);

$('packingName').textContent=country==='DO'?'Plantilla original Álvarez (en blanco)':'Selecciona plantilla del destino';
$('entradaName').textContent=country==='DO'?'Plantilla original Caribe Trans (en blanco)':'Selecciona plantilla del destino';
$('meta').addEventListener('change',e=>{if(e.target.dataset.meta==='provider'){templates=country==='DO'?{...baseTemplates}:{};$('packingName').textContent=country==='DO'?'Plantilla original Álvarez (en blanco)':'Selecciona plantilla del destino';$('entradaName').textContent=country==='DO'?'Plantilla original Caribe Trans (en blanco)':'Selecciona plantilla del destino';restoreTemplates();}});
$('generated').addEventListener('click',()=>{});
render();
restoreTemplates();

