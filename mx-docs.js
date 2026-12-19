(function(root,f){
  const api=f();if(typeof module==='object'&&module.exports)module.exports=api;else root.TMSMexicoDocs=api;
})(globalThis,function(){
'use strict';
const str=x=>String(x??'').trim();
const n=x=>str(x).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]+/g,' ').trim();
const oneOf=(x,labels)=>labels.includes(n(x));
const dest=['pais de destino','pais destino','destination country','country of destination','mercado de destino','ship to country','consignee country','pais del consignatario'];
const packingFields=[['articulo','article','item code','itemcode','referencia'],['nombre','descripcion','description'],['cantidad','quantity','qty'],['cajas id','box id','package id']];
const receivingCompany=['cliente','customer','consignatario','consignee','ship to'];
const cols={country:dest,ref:['referencia','referencia de embarque','shipment reference','embarque'],bl:['bl','b l','guia','sea waybill','bill of lading','awb'],origin:['puerto de origen','origen','pol','port of loading'],destination:['puerto de destino','destino','pod','port of discharge'],etd:['etd','salida','fecha de embarque'],eta:['eta','fecha estimada de llegada','llegada estimada'],customs:['aduana','estado en aduana','estado de aduana','customs'],received:['recepcion real','fecha de recepcion','recepcion real en almacen','warehouse receipt date'],notes:['notas','observaciones','notes']};
const statusLabels={pendiente:'pendiente','pendiente de validar':'pendiente','en aduana':'en_aduana',liberado:'liberado'};
function country(v){
  const k=n(v); if(['mx','mex','mexico','estados unidos mexicanos','alvarez mexico','alvarez mexico s a de c v','alvarez mexico sa de cv'].includes(k))return 'MX';
  if(['do','dom','rd','republica dominicana','dominican republic','alvarez dominicana'].includes(k))return 'DO';
  if(['jm','jam','jamaica','alvarez jamaica'].includes(k))return 'JM';
  return '';
}
const instruction=s=>oneOf(s?.name,['instrucciones','instructions','readme']);
const isBlank=r=>!Array.isArray(r)||!r.some(v=>str(v));
const isFooter=r=>/^(grand |sub ?)?total(?: general)?$/.test(n(r.find(v=>str(v))));
const materialCols=['referencia','ref','codigo material','material','articulo','article','item code','itemcode','sku','producto','codigo cliente del producto'];
const qtyCols=['cantidad','cantidad factura','quantity','qty','unidades','cantidad solicitada'];
const cut=x=>str(x).slice(0,240);
const source=(s,i)=>cut(s.name||'Hoja')+' · fila '+(i+1);
const evidence=(value,where)=>({country:country(value),source:where});
function splitLabel(v){
  const t=str(v),p=t.indexOf(':');
  return p<0?[t,'']:[t.slice(0,p),t.slice(p+1).trim()];
}
function destinationEvidence(sheets){
 const out=[], errors=[];
 for(const s of sheets??[]){
   if(instruction(s))continue;
   if(!Array.isArray(s?.rows)||s.rows.some(r=>!Array.isArray(r))){errors.push('Hoja inválida.');continue;}
   if(s.rows.length>2001){errors.push(cut(s.name||'Hoja')+': demasiadas filas para revisar.');continue;}
   const data=s.rows;
   if(!data.some(r=>!isBlank(r)))continue;
   let table=-1, indices=[], companyTable=false;
   for(let i=0;i<data.length;i++){
     const row=data[i], has=aliases=>row.some(v=>oneOf(v,aliases));
     const isPacking=packingFields.every(has), isPlan=has(['codigo cliente del producto'])&&has(['cantidad solicitada']),
       isGeneric=has(materialCols)&&has(qtyCols);
     if(isPacking||isPlan||isGeneric){
       table=i; companyTable=isPacking;
       indices=row.flatMap((v,j)=>oneOf(v,dest)||(isPacking&&oneOf(v,receivingCompany))?[j]:[]);
       break;
     }
   }
   const declared=[];
   for(let i=0;i<(table<0?data.length:table);i++){
     for(let j=0;j<data[i].length;j++){
       const [label,same]=splitLabel(data[i][j]);
       if(!oneOf(label,dest)&&!(companyTable&&oneOf(label,receivingCompany)))continue;
       declared.push(evidence(same||data[i][j+1],source(s,i)));
     }
   }
   out.push(...declared);
   // Do not use another sheet's declaration to authorize a sheet with no adequate destination evidence.
   if(table<0){if(!declared.length)out.push(evidence('',cut(s.name||'Hoja')));continue;}
   if(!indices.length&&!declared.length){out.push(evidence('',source(s,table)));continue;}
   for(let i=table+1;i<data.length;i++)for(const v of data[i]){
     const [label,inline]=splitLabel(v);
     if(oneOf(label,dest)&&str(v).includes(':'))out.push(evidence(inline,source(s,i)));
   }
   if(indices.length){
     for(let i=table+1;i<data.length;i++){
       if(isBlank(data[i])||isFooter(data[i]))continue;
       for(const j of indices){
         const v=data[i][j];
         if(oneOf(v,dest)||(companyTable&&oneOf(v,receivingCompany)))continue;
         if(str(v)||!declared.length)out.push(evidence(v,source(s,i)));
       }
     }
   }
 }
 return {items:out,errors};
}
function destinationEvidenceFromText(input){
 const lines=String(input??'').split(/\r?\n/), items=[];
 // For a text document, do not infer destination from origin, address fragments, filenames or company mentions.
 for(let i=0;i<lines.length;i++){
   const [label,v]=splitLabel(lines[i]);
   if(oneOf(label,dest))items.push(evidence(v,'Texto · línea '+(i+1)));
 }
 return {items,errors:[]};
}
const result=(status,reasons,rows=[])=>({status,reasons:[...new Set(reasons)],rows});
const date=(v)=>{
 if(v instanceof Date){return Number.isFinite(+v)?date(v.toISOString().slice(0,10)):null;}
 let s=str(v);if(!s)return '';
 const m=s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
 if(m)s=m[3]+'-'+m[2].padStart(2,'0')+'-'+m[1].padStart(2,'0');
 if(!/^\d{4}-\d{2}-\d{2}$/.test(s)||s<'2020-01-01'||s>'2100-12-31')return null;
 const d=new Date(s+'T12:00:00Z');return Number.isFinite(+d)&&d.toISOString().slice(0,10)===s?s:null;
};
function review(kind,{market, evidence:proof, rows, existing=[]}={}){
 if(market!=='MX')return result('blocked',['Selecciona México antes de revisar el archivo.']);
 if(kind!=='transit')return result('blocked',['Usa la revisión de embarques para Control de importaciones.']);
 if(proof?.errors?.length)return result('blocked',proof.errors);
 const proofRows=Array.isArray(proof?.items)?proof.items:[];
 const foreign=proofRows.filter(r=>r.country&&r.country!=='MX');
 if(foreign.length)return result('blocked',foreign.map(r=>'El documento contiene otro destino en '+r.source+'.'));
 if(!proofRows.length||proofRows.some(r=>r.country!=='MX'))return result('review',['No se pudo demostrar que todo el documento corresponde a México. Revisa el país de destino en el documento.']);
 if(!Array.isArray(rows)||!rows.length||rows.length>4000)return result('blocked',['No se encontraron líneas válidas o el documento supera 4.000 líneas.']);
 if(rows.some(r=>!r||!str(r.factura)||!str(r.codigoMaterial)||typeof r.cantidad!=='number'||!Number.isFinite(r.cantidad)||r.cantidad<=0||r.cantidad>Number.MAX_SAFE_INTEGER||date(r.eta)===null||r.country&&country(r.country)!=='MX'))return result('blocked',['Hay líneas sin factura, artículo, cantidad válida, ETA válida o del país correcto.']);
 const invoices=new Set(rows.map(r=>str(r.factura).toUpperCase()));
 if(invoices.size!==1)return result('blocked',['Revisa una factura de tránsito por archivo.']);
 if(existing.some(r=>r?.country==='MX'&&invoices.has(str(r.factura).toUpperCase())))return result('review',['La factura ya existe en México. Revisa su ficha para evitar duplicar las cantidades.']);
 return result('ready',[],rows.map(r=>({...r,country:'MX',eta:date(r.eta)})));
}
const rowKey=r=>JSON.stringify([str(r.ref).toUpperCase(),str(r.bl).toUpperCase()]);
function reviewImports(sheets,{market,existing=[]}={}){
 if(market!=='MX')return result('blocked',['Selecciona México antes de revisar el archivo.']);
 const rows=[], blocking=[], held=[], seen=new Set(), priorByKey=new Map(), acceptedInput=[]; let total=0;
 for(const r of existing)if(r?.country==='MX')priorByKey.set(rowKey(r),r);
 for(const s of sheets??[]){
   if(instruction(s))continue;
   if(!Array.isArray(s?.rows)||s.rows.some(r=>!Array.isArray(r))){blocking.push('Hoja inválida.');continue;}
   if(!s.rows.some(r=>!isBlank(r)))continue;
   if(s.rows.length>2001){blocking.push(cut(s.name||'Hoja')+': demasiadas filas para revisar.');continue;}
   const m=s.rows.slice(0,60).map(r=>Object.fromEntries(Object.entries(cols).map(([k,a])=>[k,r.flatMap((v,i)=>oneOf(v,a)?[i]:[])])));
   const ix=m.findIndex(x=>x.country.length&&(x.ref.length||x.bl.length));
   if(ix<0){held.push(cut(s.name||'Hoja')+': no se encontró una columna explícita de país de destino y referencia o BL.');continue;}
   if(Object.values(m[ix]).some(a=>a.length>1)){blocking.push(source(s,ix)+': hay columnas duplicadas; unifica el encabezado.');continue;}
   for(let i=ix+1;i<s.rows.length;i++){
     const cells=s.rows[i];if(isBlank(cells)||isFooter(cells))continue;
     if(++total>250)return result('blocked',['El límite es de 250 embarques por revisión.']);
     const g=k=>cells[m[ix][k][0]], where=source(s,i);
     const rawCountry=country(g('country'));
     if(rawCountry&&rawCountry!=='MX'){blocking.push(where+': el embarque corresponde a otro país.');continue;}
     if(rawCountry!=='MX'){held.push(where+': falta confirmar México como país de destino.');continue;}
     const raw={country:'MX',ref:str(g('ref')),bl:str(g('bl'))};
     if((!raw.ref&&!raw.bl)||raw.ref.length>80||raw.bl.length>80||/[\x00-\x1f\x7f]/.test(raw.ref+raw.bl)){blocking.push(where+': referencia o BL inválidos.');continue;}
     const key=rowKey(raw), prior=priorByKey.get(key);
     if(seen.has(key)){blocking.push(where+': referencia y BL duplicados.');continue;}
     seen.add(key);
     const ref=raw.ref.toUpperCase(),bl=raw.bl.toUpperCase();
     if(!prior&&[...priorByKey.values(),...acceptedInput].some(x=>(ref&&str(x.ref).toUpperCase()===ref&&(!bl||!str(x.bl)))||(bl&&str(x.bl).toUpperCase()===bl&&(!ref||!str(x.ref))))){
       held.push(where+': posible duplicado con referencia o BL incompletos.');continue;
     }
     acceptedInput.push(raw);
     for(const f of ['origin','destination','notes']){
       const v=str(g(f));if(v.length>(f==='notes'?1500:140)){blocking.push(where+': campo demasiado largo: '+f);}
       raw[f]=v||str(prior?.[f]);
     }
     for(const f of ['etd','eta','received']){
       const incoming=date(g(f));if(incoming===null){blocking.push(where+': fecha inválida ('+f+'). Usa AAAA-MM-DD o DD/MM/AAAA.');}
       const past=str(prior?.[f]);
       if(incoming&&past&&incoming!==past)held.push(where+': la fecha '+f+' difiere del dato actual; revisa antes de reemplazarla.');
       raw[f]=incoming||past;
     }
     const cs=str(g('customs')), stage=cs?Object.hasOwn(statusLabels,n(cs))?statusLabels[n(cs)]:null:'';
     if(stage===null)blocking.push(where+': estado de aduana no reconocido.');
     if(stage&&prior?.customs&&stage!==prior.customs)held.push(where+': el estado aduanero difiere del dato actual; revísalo antes de reemplazarlo.');
     raw.customs=stage||str(prior?.customs);
     if(raw.etd&&((raw.eta&&raw.eta<raw.etd)||(raw.received&&raw.received<raw.etd)))blocking.push(where+': ETA y recepción no pueden preceder a la salida.');
     if(prior?.id)raw.id=prior.id;
     rows.push(raw);
   }
 }
 if(blocking.length)return result('blocked',[...blocking,...held]);
 if(held.length)return result('review',held);
 if(!rows.length)return result('blocked',['No se encontraron embarques de México.']);
 return result('ready',[],rows);
}
return Object.freeze({destinationEvidence,destinationEvidenceFromText,review,reviewImports});
});
