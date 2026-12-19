/* MX300 transit document intake, pure and fail-closed. No persistence. */
(function(root,f){const api=f();if(typeof module==='object'&&module.exports)module.exports=api;else root.TMSMexicoTransit=api;})(globalThis,function(){
'use strict';
const MX='MX', W='MX300';
const str=v=>String(v??'').trim(), n=v=>str(v).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]+/g,' ').trim(), code=v=>str(v).toUpperCase();
const cols={
 country:['pais de destino','pais destino','destination country','country of destination','mercado de destino','ship to country','consignee country','pais del consignatario'],
 warehouse:['almacen de destino','almacen destino','codigo de almacen de destino','destination warehouse','receiving warehouse','almacen','codigo de almacen'],
 company:['cliente','customer','consignee','consignatario','ship to'],
 document:['factura','factura no','no factura','numero de factura','invoice','invoice no','invoice number','factura importacion','factura comercial','commercial invoice','referencia factura'],
 line:['posicion de factura','linea de factura','posicion factura','invoice line','document line','linea de documento'],
 material:['codigo cliente del producto','codigo de material','codigo material','material','articulo','article','item code','itemcode','referencia','ref','sku','producto'],
 description:['nombre','descripcion','description','descripcion de producto','descripcion del producto','descripcion producto','descripcion material','texto breve'],
 quantity:['cantidad solicitada','cantidad de factura','cantidad factura','cantidad','quantity','qty','unidades'],
 box:['cajas id','cajasid','box id','boxid','package id'],
 unit:['unidad','unidad de medida','u m','um','udm','uom','unit','unidad comercial','sales unit','unidad de venta'],
 eta:['eta','fecha llegada','fecha de llegada','fecha eta','llegada estimada','estimated arrival'],
 customerId:['id de cliente','id cliente','codigo de cliente','codigo de cliente final','cliente id','customer id','customer code','sold to code','ship to code'],
 customer:['cliente final','cliente asignado','customer name','final customer','ship to name'],
 reference:['referencia de embarque','embarque','shipment reference','bl','bill of lading','awb']
};
const country=v=>{
 const s=n(v);if(['mx','mex','mexico','estados unidos mexicanos','alvarez mexico','alvarez mexico s a de c v','alvarez mexico sa de cv'].includes(s))return MX;
 if(['do','dom','rd','republica dominicana','dominican republic','alvarez dominicana'].includes(s))return 'DO';
 if(['jm','jam','jamaica','alvarez jamaica'].includes(s))return 'JM';
 return '';
};
const c=(field,v)=>cols[field].includes(n(v));
const outcome=(status,reasons=[],rows=[])=>{const distinct=[...new Set(reasons)];return {status,reasons:distinct.length>12?[...distinct.slice(0,12),'Hay '+(distinct.length-12)+' observaciones adicionales.']:distinct,rows};};
const scope=opts=>opts?.market===MX&&opts.warehouse===W;
const blank=r=>!r.some(v=>str(v));
const footer=r=>/^(grand |sub ?)?total(?: general)?$/.test(n(r.find(v=>str(v))));
const trustedId=(v,max)=>typeof v==='string'&&str(v)&&str(v).length<=max&&!/[\x00-\x1f\x7f]/.test(v);
function date(v,ssf,date1904){
 if(v instanceof Date)return Number.isFinite(+v)?date(v.toISOString().slice(0,10)):null;
 if(typeof v==='number'){
   if(!Number.isSafeInteger(v)||!ssf?.parse_date_code)return null;const d=ssf.parse_date_code(v,{date1904:!!date1904});
   return d?date(String(d.y).padStart(4,'0')+'-'+String(d.m).padStart(2,'0')+'-'+String(d.d).padStart(2,'0')):null;
 }
 let s=str(v);if(!s)return '';
 const m=s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);if(m)s=m[3]+'-'+m[2].padStart(2,'0')+'-'+m[1].padStart(2,'0');
 if(!/^\d{4}-\d{2}-\d{2}$/.test(s)||s<'2020-01-01'||s>'2100-12-31')return null;
 const d=new Date(s+'T12:00:00Z');return Number.isFinite(+d)&&d.toISOString().slice(0,10)===s?s:null;
}
function qty(v){
 if(typeof v==='string'){
   v=str(v);
   // Do not guess meaning of a single thousands separator. Numeric workbook cells remain exact.
   if(!/^\d+(?:\.\d{1,8})?$/.test(v))return null;
   v=Number(v);
 }
 return typeof v==='number'&&Number.isFinite(v)&&v>0&&v<=1e9?v:null;
}
function fields(row){return Object.fromEntries(Object.keys(cols).map(k=>[k,row.flatMap((v,i)=>c(k,v)?[i]:[])]));}
function table(r){const a=fields(r);return a.material.length&&a.quantity.length;}
function split(v){const s=str(v),j=s.indexOf(':');return j>=0?[s.slice(0,j),s.slice(j+1).trim()]:[s,''];}
function meta(rows,isPacking){
 const keys=['country','warehouse','document','eta','reference',...(isPacking?['company']:[])];
 const ret=Object.fromEntries(keys.map(k=>[k,[]]));
 for(const row of rows){for(let j=0;j<row.length;j++){
   const [lab,val]=split(row[j]);
   for(const k of keys)if(c(k,lab))ret[k].push(val||row[j+1]||'');
 }}
 return ret;
}
function proof(states, values, type, where){
 for(const v of values){if(!str(v)){states.held.push(where+': falta '+(type==='country'?'país de destino':'almacén de destino')+'.');continue;}
   if(type==='country'){const cc=country(v);if(cc&&cc!==MX)states.bad.push(where+': documento de otro país.');else if(!cc)states.held.push(where+': país de destino sin confirmar.');}
   else if(code(v)!==W)states.bad.push(where+': el almacén indicado no es MX300.');
 }
}
function checkSource(row,ctx){
 const document=str(row.document),line=str(row.line),material=str(row.material),unit=str(row.unit),eta=date(row.eta,ctx.ssf,ctx.date1904),quantity=qty(row.quantity);
 if(!trustedId(document,96)||!trustedId(line,96)||!trustedId(material,96)||quantity===null||eta===null)return null;
 const customerId=str(row.customerId),customer=str(row.customer),description=str(row.description),reference=str(row.reference);
 if([unit,customerId,customer,description,reference].some(x=>x&&(!trustedId(x,500))))return null;
 return {country:MX,warehouse:W,document,line,material,quantity,unit,eta,customerId,customer,description,reference};
}
function aggregate(ctx, rows){
 if(ctx.bad.length)return outcome('blocked',[...ctx.bad,...ctx.held]);
 if(ctx.held.length)return outcome('review',ctx.held);
 if(!rows.length)return outcome('review',['No se encontraron líneas del documento compatibles.']);
 if(rows.length>250)return outcome('review',['El documento supera 250 líneas. Requiere revisión y no debe dividirse en cargas parciales.']);
 if(new Set(rows.map(r=>code(r.document))).size!==1)return outcome('blocked',['El archivo mezcla facturas. Revisa una factura por carga.']);
 const ids=new Set();
 for(const r of rows){const k=JSON.stringify([r.document,r.line,r.material].map(code));if(ids.has(k))return outcome('blocked',['Hay líneas del documento repetidas.']);ids.add(k);}
 return outcome('ready',[],rows);
}
function parseSheets(sheets,opts={}){
 if(!scope(opts))return outcome('blocked',['Selecciona México y el almacén MX300.']);
 const ctx={bad:[],held:[],ssf:opts.ssf,date1904:opts.date1904}, rows=[];
 if(!Array.isArray(sheets)||sheets.length>20)return outcome('blocked',['El archivo no tiene hojas válidas o sobrepasa el límite de hojas.']);
 for(const [si,s] of sheets.entries()){
  if(!s||!Array.isArray(s.rows)||s.rows.length>2100||s.rows.some(r=>!Array.isArray(r)||r.length>100)){ctx.bad.push('El archivo tiene una hoja inválida o fuera del límite.');continue;}
  if(s.rows.every(blank))continue;
  const prefix='Hoja '+(si+1);
  const candidates=s.rows.map((r,i)=>table(r)?i:-1).filter(x=>x>=0);
  if(candidates.length!==1){ctx.held.push(prefix+': no se encontró una sola tabla compatible de materiales.');continue;}
  const top=candidates[0], f=fields(s.rows[top]), isPacking=!!(f.description.length&&f.box.length&&f.company.length);
  if(Object.entries(f).some(([k,v])=>v.length>1&&k!=='company')){ctx.bad.push(prefix+': hay columnas duplicadas.');continue;}
  const header=meta(s.rows.slice(0,top),isPacking), opening=[...header.country,...(header.company||[])];
  proof(ctx,opening,'country',prefix+' · encabezado');proof(ctx,header.warehouse,'warehouse',prefix+' · encabezado');
  const documentIds=[...new Set(header.document.filter(v=>str(v)).map(str))];
  const etas=[...new Set(header.eta.filter(v=>str(v)).map(v=>date(v,ctx.ssf,ctx.date1904)))];
  if(documentIds.length>1||etas.length>1||etas.includes(null)){ctx.bad.push(prefix+': factura o ETA del encabezado es ambigua.');continue;}
  for(let i=top+1;i<s.rows.length;i++){
   const r=s.rows[i];if(blank(r))continue;
   const where=prefix+' · fila '+(i+1), g=k=>r[f[k][0]], inline=meta([r],false);
   proof(ctx,inline.country,'country',where);proof(ctx,inline.warehouse,'warehouse',where);
   const identifiedFooter=[g('document'),g('line'),g('country'),g('warehouse'),g('company'),g('customerId'),g('customer')].some(v=>str(v));
   if(footer(r)&&!identifiedFooter)continue;
   const declared=[g('country'),...(isPacking?[g('company')]:[])].filter(v=>str(v));
   if(!declared.length&&!opening.some(v=>country(v)===MX))ctx.held.push(where+': falta confirmar el país de destino.');
   if(!str(g('warehouse'))&&!header.warehouse.some(v=>code(v)===W))ctx.held.push(where+': falta confirmar MX300; la empresa receptora no basta.');
   proof(ctx,declared,'country',where);if(str(g('warehouse')))proof(ctx,[g('warehouse')],'warehouse',where);
   const actual=str(g('document'));if(actual&&documentIds[0]&&code(actual)!==code(documentIds[0])){ctx.bad.push(where+': factura contradictoria.');continue;}
   const row=checkSource({document:actual||documentIds[0],line:str(g('line'))||('hoja-'+(si+1)+':fila-'+(i+1)),material:g('material'),
     description:g('description'),quantity:g('quantity'),unit:g('unit'),eta:g('eta')||etas[0],customerId:g('customerId'),
     customer:g('customer'),reference:g('reference')||header.reference[0]},ctx);
   if(!row){ctx.held.push(where+': revisa factura, material, cantidad o fecha de la línea.');continue;}
   rows.push(row);
  }
 }
 return aggregate(ctx,rows);
}
function parseWorkbook(bytes,XLSX,opts={}){
 if(!scope(opts))return outcome('blocked',['Selecciona México y el almacén MX300.']);
 try{
   if(!bytes||typeof bytes.byteLength!=='number'||bytes.byteLength===0||bytes.byteLength>12*1024*1024)return outcome('blocked',['Archivo vacío o superior a 12 MB.']);
   const wb=XLSX.read(bytes instanceof Uint8Array?bytes:new Uint8Array(bytes),{type:'array',cellNF:true,cellDates:false});
   if(wb.SheetNames.length>20)return outcome('blocked',['El libro supera 20 hojas.']);
   const identifiers=['document','line','material','customerId','reference','warehouse'];
   const sheets=wb.SheetNames.map(name=>{
     const sheet=wb.Sheets[name],range=sheet['!ref']&&XLSX.utils.decode_range(sheet['!ref']);
     if(!range)return {rows:[]};
     if(range.e.r>2099||range.e.c>99)throw Error('Dimensiones del libro fuera del límite.');
     const rows=XLSX.utils.sheet_to_json(sheet,{header:1,raw:true,defval:'',range:0,blankrows:true});
     const h=rows.findIndex(table);
     if(h>=0){const f=fields(rows[h]);
       for(let r=h+1;r<rows.length;r++)for(const c of identifiers.flatMap(k=>f[k])){
         const cell=sheet[XLSX.utils.encode_cell({r,c})];
         if(cell?.f)throw Error('La identidad de una línea se calcula con fórmula; se debe usar el identificador de origen.');
         if(Number.isSafeInteger(rows[r]?.[c])&&/^0{2,}$/.test(cell?.z||''))rows[r][c]=String(rows[r][c]).padStart(cell.z.length,'0');
         else if(typeof rows[r]?.[c]==='number'&&!Number.isSafeInteger(rows[r][c]))throw Error('Identificador numérico fuera de precisión; en el archivo se debe conservar como texto.');
       }
     }
     return {rows};
   });
   return parseSheets(sheets,{...opts,ssf:XLSX.SSF,date1904:wb.Workbook?.WBProps?.date1904});
 }catch(e){return outcome('blocked',[e?.message||'No se pudo leer el archivo.']);}
}
function inspectText(text,opts={}){
 if(!scope(opts))return outcome('blocked',['Selecciona México y el almacén MX300.']);
 const source=String(text??'');
 if(source.length>2e6)return outcome('blocked',['Documento de texto fuera del límite de revisión.']);
 const metadata=meta(source.split(/\r?\n/).map(line=>[line]),false),ctx={bad:[],held:[]};
 proof(ctx,metadata.country,'country','PDF');proof(ctx,metadata.warehouse,'warehouse','PDF');
 if(ctx.bad.length)return outcome('blocked',ctx.bad);
 if(ctx.held.length||!metadata.country.some(v=>country(v)===MX)||!metadata.warehouse.some(v=>code(v)===W))return outcome('review',['No se pudo verificar en el texto que todo el documento corresponde a México y MX300.']);
 return {...outcome('review',['Se verificó el destino explícito en el texto. Confirma las líneas y unidades con una planilla de origen antes de guardar; no se carga el PDF directamente.']),documentDestinationVerified:true};
}
async function parseFile(file,opts={}){
 if(!scope(opts))return outcome('blocked',['Selecciona México y el almacén MX300.']);
 if(!file||typeof file.size!=='number'||file.size<=0||file.size>12*1024*1024)return outcome('blocked',['Archivo vacío o superior a 12 MB.']);
 const name=str(file.name);
 try{
   if(/^application\/pdf$/i.test(file.type||'')||/\.pdf$/i.test(name)){
     if(typeof opts.extractPdfText!=='function')return outcome('review',['El PDF necesita revisión del destino, almacén y líneas. Usa una planilla de origen para guardar.']);
     const checked=inspectText(await opts.extractPdfText(file),opts);
     if(checked.documentDestinationVerified&&typeof opts.parseTransitMaterialsFile==='function'){
       const parsed=await opts.parseTransitMaterialsFile(file,{country:MX});
       return {...checked,legacyPreviewCount:Array.isArray(parsed)?parsed.length:0};
     }
     return checked;
   }
   if(!/\.(xls|xlsx|xml)$/i.test(name)||typeof file.arrayBuffer!=='function')return outcome('blocked',['Sube una factura/planilla o packing list en Excel o XML, o un PDF de texto para revisión.']);
   return parseWorkbook(await file.arrayBuffer(),opts.XLSX,opts);
 }catch(e){return outcome('blocked',[e?.message||'No se pudo leer el archivo.']);}
}
function findEvidence(line,rows=[]){
 if(line?.country!==MX||line.warehouse!==W||!str(line.customerId)||!str(line.material)||!str(line.unit))return [];
 const seen=new Set();
 return rows.flatMap(r=>{
   if(r?.country!==MX||r.warehouse!==W||!str(r.document)||!str(r.line)||!str(r.customerId)||!str(r.unit)||
      code(r.customerId)!==code(line.customerId)||code(r.material)!==code(line.material)||code(r.unit)!==code(line.unit))return [];
   const k=JSON.stringify([r.document,r.line,r.material].map(code));if(seen.has(k))return [];seen.add(k);
   const open=r.balanceVerified===true&&typeof r.incomingBalance==='number'&&Number.isFinite(r.incomingBalance)&&r.incomingBalance>0&&r.incomingBalance<=r.quantity;
   return [{document:r.document,line:r.line,eta:date(r.eta)||'',match:open&&date(r.eta)?'confirmed_balance':'document_only',quantity:open&&date(r.eta)?r.incomingBalance:null}];
 });
}
return Object.freeze({parseFile,parseSheets,parseWorkbook,inspectText,findEvidence});
});
