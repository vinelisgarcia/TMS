(function(root,f){const api=f();if(typeof module==='object'&&module.exports)module.exports=api;else root.Dispatch=api})(globalThis,function(){'use strict';
const countries={JM:{name:'Jamaica',city:'Kingston',tz:'America/Jamaica'},DO:{name:'República Dominicana',city:'Santo Domingo',tz:'America/Santo_Domingo'}};
const norm=x=>String(x??'').trim().normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]+/g,' ').trim();
const col={
 country:['pais de despacho','dispatch country','mercado de despacho'],date:['fecha de despacho','fecha despacho','dispatch date','delivery date'],customer:['cliente final','cliente de entrega','ship to name','final customer'],address:['direccion de entrega','ship to address','delivery address','destino de entrega'],order:['pedido','pedido sap','order','order number'],line:['linea','order line','line'],material:['material','codigo del material','sku','item code'],quantity:['cantidad','cantidad prevista','ordered quantity','qty'],unit:['unidad','unidad de medida','uom'],delivered:['entregado','cantidad entregada','delivered quantity'],route:['ruta','route'],truck:['camion','truck'],trip:['viaje','trip']};
const required=['date','customer','address','order','line','material','quantity','unit'];
const headers=['País de despacho','Fecha de despacho','Cliente final','Dirección de entrega','Pedido','Línea','Material','Cantidad','Unidad','Entregado','Ruta','Camión','Viaje'];
function country(v){return {'jm':'JM','jamaica':'JM','do':'DO','rd':'DO','republica dominicana':'DO','dominican republic':'DO'}[norm(v)]||''}
function day(v){
 if(v instanceof Date&&Number.isFinite(+v))return day([v.getUTCFullYear(),v.getUTCMonth()+1,v.getUTCDate()].map((x,i)=>String(x).padStart(i?2:4,'0')).join('-'));
 const s=String(v??'').trim();let m=s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
 if(!m){const a=s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);if(a)m=[s,a[3],a[2],a[1]];}
 if(!m)return '';const y=+m[1],mo=+m[2],d=+m[3];if(y<2020||y>2100)return '';
 const iso=[y,mo,d].map((n,i)=>String(n).padStart(i?2:4,'0')).join('-');
 const dt=new Date(iso+'T12:00:00Z');
 return Number.isFinite(+dt)&&dt.toISOString().slice(0,10)===iso?iso:'';
}
function shift(date,n){const d=new Date(date+'T12:00:00Z');d.setUTCDate(d.getUTCDate()+n);return d.toISOString().slice(0,10)}
function monday(d){return shift(d,-((new Date(d+'T12:00:00Z').getUTCDay()+6)%7))}
function today(tz,now=new Date()){const p=Object.fromEntries(new Intl.DateTimeFormat('en',{timeZone:tz,year:'numeric',month:'2-digit',day:'2-digit'}).formatToParts(now).map(x=>[x.type,x.value]));return p.year+'-'+p.month+'-'+p.day}
const field=(s,n)=>String(s??'').trim().slice(0,n);
const amount=v=>typeof v==='number'?v:/^\d+(?:[.,]\d+)?$/.test(String(v??'').trim())?Number(String(v).replace(',','.')):NaN;
const key=r=>JSON.stringify([r.country,(r.customerId||'').toUpperCase(),r.order.toUpperCase(),r.line.toUpperCase(),r.material.toUpperCase()]);
function parse(sheets){
 const stage=[],errors=[],seen=new Set();let recognized=0,lines=0;
 for(const sh of sheets){
   const assumed=country(sh.name);const find=sh.rows.slice(0,30).map(row=>Object.fromEntries(Object.entries(col).map(([k,a])=>[k,row.findIndex(v=>a.includes(norm(v)))])));
   const idx=find.findIndex(m=>required.every(k=>m[k]>=0)&&(m.country>=0||assumed));
   if(idx<0){if(!['instrucciones','instructions','readme'].includes(norm(sh.name))&&sh.rows.some(row=>row.some(v=>field(v,1))))errors.push(sh.name+': faltan encabezados de despacho o país explícito.');continue}
   recognized++;const map=find[idx];
   for(let i=idx+1;i<sh.rows.length;i++){
     const row=sh.rows[i];if(!row.some(v=>field(v,1)))continue;
     if(lines++>=3000)return {stage:[],errors:['El máximo es 3.000 líneas por carga. Divide el archivo.'],recognized};
     const get=k=>map[k]<0?'':row[map[k]];const rawCountry=field(get('country'),40);const market=rawCountry?country(rawCountry):assumed;
     const date=day(get('date'));const qty=amount(get('quantity'));const delivered=field(get('delivered'),40)?amount(get('delivered')):null;
     const rowData={country:market,date,customer:field(get('customer'),120),address:field(get('address'),180),order:field(get('order'),60),line:field(get('line'),40),material:field(get('material'),60),unit:field(get('unit'),20),quantity:qty,delivered,route:field(get('route'),80),truck:field(get('truck'),32),trip:field(get('trip'),32)};
     const ref=sh.name+' · fila '+(i+1);
     if(!market||(assumed&&rawCountry&&market!==assumed)){errors.push(ref+': país de despacho inválido o distinto de la pestaña.');continue}
     if(!date||!['customer','address','order','line','material','unit'].every(k=>rowData[k])||!Number.isFinite(qty)||qty<=0||qty>1e9){errors.push(ref+': revisa fecha, cliente final, dirección, pedido, línea, material, cantidad y unidad.');continue}
     if(delivered!==null&&(!Number.isFinite(delivered)||delivered<0||delivered>qty)){errors.push(ref+': entregado debe estar entre cero y la cantidad prevista.');continue}
     const k=key(rowData);if(seen.has(k)){errors.push(ref+': pedido, línea y material duplicados en el mismo país.');continue}seen.add(k);
     stage.push(rowData);
   }
 }
 if(!recognized&&!errors.length)errors.push('No se encontró una tabla de despachos.');
 if(!stage.length&&!errors.length)errors.push('El archivo no contiene líneas de despacho.');
 return {stage,errors,recognized}
}
function merge(old,rows){const m=new Map(old.map(r=>[key(r),r]));for(const row of rows)m.set(key(row),row);return [...m.values()]}
function classify(r){if(r.delivered===null)return 'Sin confirmación';if(r.delivered===r.quantity)return 'Entregado';if(r.delivered>0)return 'Entregado parcial';return 'Pendiente'}
return {countries,headers,norm,country,day,shift,monday,today,parse,merge,key,classify,required,col}
});
