(function(root,f){const api=f(typeof module==='object'&&module.exports?require('./domain.js'):root.Dispatch);if(typeof module==='object'&&module.exports)module.exports=api;else root.SapOrders=api})(globalThis,function(D){'use strict';
const header={
 warehouse:['id de almacen de expedicion','almacen de expedicion','codigo de almacen','id de almacen','almacen','ship from warehouse','warehouse code','warehouse'],
 customerId:['cliente codigo','id cliente','codigo cliente','cliente','destinatario de las mercancias descripcion','codigo'],
 customer:['nombre comercial','cliente descripcion','cliente nombre','nombre cliente','destinatario','destinatario de las mercancias','nombre'],
 order:['pedido de cliente','pedido del cliente','pedido cliente','pedido'], line:['posicion de pedido de cliente','linea de pedido del cliente','id de partida individual','posicion','linea'],
 material:['producto','articulo','material','sku'], qty:['cantidad solicitada','cantidad solicitada cliente','cant solicitada','cantidad'],
 pending:['cantidad pendiente de servir','cantidad pendiente','pendiente','cantidad abierta'], delivered:['cantidad entregada acumulada','cantidad entregada','cant entregada'],
 unit:['unidad de medida','unidad','uom'], date:['fecha de entrega','fecha entrega','delivery date','fecha'],shipDate:['fecha de envio planificada','fecha de despacho','planned shipping date'],
 address:['direccion de entrega','direccion del destinatario','ship to address'], route:['nombre de ruta','ruta'], truck:['camion','truck'], trip:['viaje','trip']};
const f=(v,max=140)=>String(v??'').trim().slice(0,max);
const idx=(row,aliases)=>{const a=row.map(D.norm);for(const alias of aliases){const i=a.indexOf(alias);if(i>=0)return i}return -1};
function labels(row){
 const normalized=row.map(v=>String(v??'').trim());
 return normalized.map((v,i)=>v||((normalized[i-1]||'')+' descripción'));
}
function find(rows){
 return rows.slice(0,80).findIndex(row=>idx(row,header.order)>=0&&idx(row,header.line)>=0&&idx(row,header.material)>=0);
}
function selectionCompany(rows,headerIndex){
 const matches=rows.slice(0,headerIndex).filter(r=>D.norm(r[0])==='empresa organizacion de ventas');
 if(matches.length!==1)return null;
 const cells=matches[0].slice(1).map(v=>String(v??'').trim()).filter(Boolean);
 if(cells.length!==1)return null;
 const match=cells[0].match(/^([A-Z0-9_]+)(?:\s+\([^()]+\))?$/i);
 return match?.[1]?.toUpperCase()||null;
}
function exportDate(rows){
 const h=find(rows);if(h<0)return '';
 const candidates=rows.slice(0,h).filter(r=>D.norm(r[0])==='enviados a las');
 if(candidates.length!==1)return '';
 const m=String(candidates[0][1]??'').trim().match(/^(\d{2})\.(\d{2})\.(\d{4})(?:\s|$)/);
 return m?D.day(m[3]+'-'+m[2]+'-'+m[1]):'';
}
function decimal(x){
 if(typeof x==='number')return Number.isFinite(x)?x:null;
 const s=f(x,50);if(!/^\d+(?:[.,]\d+)?$/.test(s))return null;
 return Number(s.replace(',','.'));
}
function parse(sheets,mode='plan'){
 const stage=[],errors=[],seen=new Set();let recognized=0,lines=0,ignored=0;
 for(const sh of sheets){
   const h=find(sh.rows);
   if(h<0){if(!['instrucciones','instructions','readme'].includes(D.norm(sh.name))&&sh.rows.some(r=>r.some(v=>f(v,1))))errors.push(sh.name+': no se reconoció una pestaña de pedidos SAP.');continue}
   recognized++;const map=Object.fromEntries(Object.entries(header).map(([key,aliases])=>[key,idx(labels(sh.rows[h]),aliases)]));
   const company=selectionCompany(sh.rows,h);
   if(map.warehouse<0&&company!=='JM500'){
      errors.push(sh.name+': no hay almacén por fila ni una selección exclusiva de empresa JM500 en el reporte SAP.');continue;
   }
   for(let row=h+1;row<sh.rows.length;row++){
     const cells=sh.rows[row];if(!cells.some(v=>f(v,1)))continue;
     if(++lines>3000)return {stage:[],errors:['El máximo es 3.000 líneas por carga. Divide el Excel.'],recognized,isSap:true};
     const val=k=>map[k]>=0?cells[map[k]]:'';
     const warehouse=map.warehouse<0?company:String(val('warehouse')??'').trim().toUpperCase(),ref=sh.name+' · fila '+(row+1);
     if(!warehouse){errors.push(ref+': falta el almacén de expedición.');continue}
     if(warehouse==='JM500_WH'){errors.push(ref+': JM500_WH no es el código de pedidos JM500.');continue}
     if(warehouse!=='JM500'){ignored++;continue}
     if(company&&company!=='JM500'){errors.push(ref+': el almacén JM500 no coincide con la empresa seleccionada en el reporte.');continue}
     const country=warehouse==='JM500'?'JM':'DO', customer=f(val('customer')), customerId=f(val('customerId'),70), order=f(val('order'),70), line=f(val('line'),40), material=f(val('material'),70);
     if(!customer||!customerId||!order||!line||!material){errors.push(ref+': falta cliente, pedido, línea o material.');continue}
     const deliveryRaw=val('delivered'),pendingRaw=val('pending'),qtyRaw=val('qty');
     const quantity=decimal(qtyRaw),delivered=decimal(deliveryRaw),sourcePending=decimal(pendingRaw);
     if(quantity===null||quantity<=0||quantity>1e9||
        (f(deliveryRaw)&&(delivered===null||delivered<0||delivered>quantity))||
        (f(pendingRaw)&&(sourcePending===null||sourcePending<0||sourcePending>quantity))){
       errors.push(ref+': revisa cantidad solicitada, entregada o pendiente.');continue;
     }
     if(delivered!==null&&sourcePending!==null&&Math.abs(quantity-delivered-sourcePending)>1e-6){errors.push(ref+': las cantidades entregada y pendiente no cuadran con la solicitada.');continue}
     const rawDate=mode==='control'?'':val('date'),date=D.day(rawDate),rawShipping=mode==='control'?'':val('shipDate'),shipDate=D.day(rawShipping);
     if(f(rawDate)&&!date){errors.push(ref+': revisa la fecha de entrega.');continue}
     if(f(rawShipping)&&!shipDate){errors.push(ref+': revisa la fecha de envío.');continue}
     const item={country,warehouse,date,shipDate,customer,customerId,address:f(val('address'),180),order,line,material,quantity,delivered,sourcePending,unit:f(val('unit'),20),route:f(val('route'),80),truck:f(val('truck'),32),trip:f(val('trip'),32)};
     const k=D.key(item);
     if(seen.has(k)){errors.push(ref+': pedido, cliente, línea y material duplicados dentro del país.');continue}seen.add(k);stage.push(item)
   }
 }
 if(!stage.length&&!errors.length)errors.push('El archivo no contiene líneas de pedidos con almacén JM500.');
 return {stage,errors,recognized,ignored,isSap:true};
}
return {find,parse,header,exportDate}
});
