(function(root,f){const api=f();if(typeof module==='object'&&module.exports)module.exports=api;else root.JamaicaImportsDomain=api})(globalThis,function(){'use strict';
const stages={pendiente:'Pendiente de validar',en_aduana:'En aduana',liberado:'Liberado'};
const headers=['País de destino','Referencia','BL','Puerto de origen','Puerto de destino','ETD','ETA','Aduana','Recepción real','Notas'];
const fields=['country','ref','bl','origin','destination','etd','eta','customs','received','notes'];
const columns={
 country:['pais de destino','pais destino','destination country','mercado de destino'],ref:['referencia','referencia de embarque','shipment reference','embarque'],
 bl:['bl','b l','guia','sea waybill','bill of lading','awb'],origin:['puerto de origen','origen','pol','port of loading'],
 destination:['puerto de destino','destino','pod','port of discharge'],etd:['etd','salida','fecha de embarque'],
 eta:['eta','fecha estimada de llegada','llegada estimada'],customs:['aduana','estado en aduana','estado de aduana','customs'],
 received:['recepcion real','fecha de recepcion','recepcion real en almacen','warehouse receipt date'],notes:['notas','observaciones','notes']
};
const trim=x=>String(x??'').trim();
const norm=x=>trim(x).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]+/g,' ').trim();
const key=r=>JSON.stringify([trim(r.ref).toUpperCase(),trim(r.bl).toUpperCase()]);
const isJM=x=>['jm','jamaica'].includes(norm(x)), isRD=x=>['do','rd','republica dominicana','dominican republic'].includes(norm(x));
function parseDate(v){
 if(v instanceof Date&&Number.isFinite(+v))return parseDate(v.toISOString().slice(0,10));
 let s=trim(v);if(!s)return '';
 const dmy=s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
 if(dmy)s=dmy[3]+'-'+dmy[2].padStart(2,'0')+'-'+dmy[1].padStart(2,'0');
 if(!/^\d{4}-\d{2}-\d{2}$/.test(s)||s<'2020-01-01'||s>'2100-12-31')return null;
 const dt=new Date(s+'T12:00:00Z');return Number.isFinite(+dt)&&dt.toISOString().slice(0,10)===s?s:null;
}
function stage(v){const n=norm(v);return Object.fromEntries(Object.entries(stages).flatMap(([k,label])=>[[norm(k),k],[norm(label),k]]) )[n]||'';}
function validate(raw){
 const r=Object.fromEntries(fields.map(k=>[k,trim(raw[k])]));
 if(r.country!=='JM')return {error:'El país de destino debe ser Jamaica.'};
 if(!r.ref&&!r.bl)return {error:'Indica una referencia o un BL.'};
 if(r.ref.length>80||r.bl.length>80||/[\x00-\x1f\x7f]/.test(r.ref+r.bl)||r.origin.length>140||r.destination.length>140||r.notes.length>1500)return {error:'Un campo excede la longitud permitida o contiene un carácter no admitido.'};
 if(!Object.hasOwn(stages,r.customs))return {error:'Estado de aduana no reconocido.'};
 for(const k of ['etd','eta','received']){const v=parseDate(raw[k]);if(v===null)return {error:'Fecha inválida. Usa AAAA-MM-DD o DD/MM/AAAA.'};r[k]=v;}
 if(r.etd&&((r.eta&&r.eta<r.etd)||(r.received&&r.received<r.etd)))return {error:'ETA y recepción no pueden quedar antes de la salida.'};
 if(raw.id)r.id=trim(raw.id);
 return {row:r};
}
function parse(sheets,existing=[]){
 const errors=[],rows=[],seen=new Set(),oldByKey=new Map(existing.map(r=>[key(r),r]));let outside=0,recognized=0,total=0;
 for(const sh of sheets){
   if(['instrucciones','instructions','readme'].includes(norm(sh.name)))continue;
   const maps=sh.rows.slice(0,60).map(r=>Object.fromEntries(Object.entries(columns).map(([k,a])=>[k,r.findIndex(v=>a.includes(norm(v)))])));
   const header=maps.findIndex(m=>m.country>=0&&(m.ref>=0||m.bl>=0));
   if(header<0){if(sh.rows.some(r=>r.some(v=>trim(v))))errors.push(sh.name+': falta País de destino y Referencia o BL.');continue;}
   recognized++;const map=maps[header];
   for(let i=header+1;i<sh.rows.length;i++){
     const cells=sh.rows[i];if(!cells.some(v=>trim(v)))continue;
     if(++total>2000)return {rows:[],outside,errors:['El archivo tiene más de 2.000 líneas. Divide la carga.']};
     const get=k=>map[k]>=0?cells[map[k]]:'';
     const msg=sh.name+' · fila '+(i+1)+': ';
     if(isRD(get('country'))){outside++;continue}
     if(!isJM(get('country'))){errors.push(msg+'indica Jamaica (JM) o República Dominicana (RD).');continue}
     const raw={country:'JM',ref:trim(get('ref')),bl:trim(get('bl'))};
     const k=key(raw), prior=oldByKey.get(k);
     if(seen.has(k)){errors.push(msg+'Referencia y BL duplicados.');continue;}seen.add(k);
     if(!prior&&raw.ref&&raw.bl&&existing.some(x=>x.ref.toUpperCase()===raw.ref.toUpperCase()&&!x.bl)){
       errors.push(msg+'la referencia ya existe sin BL. Abre ese embarque y agrega el BL para no duplicarlo.');continue;
     }
     for(const name of ['origin','destination','etd','eta','received','notes']){const field=get(name);raw[name]=trim(field)?field:(prior?.[name]||'');}
     const status=get('customs');raw.customs=trim(status)?stage(status):(prior?.customs||'pendiente');if(prior)raw.id=prior.id;
     const result=validate(raw);if(result.error)errors.push(msg+result.error);else rows.push(result.row);
     if(rows.length>250)return {rows:[],outside,errors:['El límite es de 250 embarques Jamaica por carga.']};
   }
 }
 if(!recognized&&!errors.length)errors.push('No se encontró un encabezado de embarques con país de destino.');
 if(!rows.length&&!errors.length)errors.push('No hay embarques de Jamaica en el archivo.');
 return {rows,errors,outside};
}
return {stages,headers,fields,norm,key,parseDate,validate,parse};
});
