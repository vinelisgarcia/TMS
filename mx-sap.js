/* México SAP intake preview. Read/parse only: this module cannot save or route data. */
(function(root, make) {
  const api = make();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.TMSSapMX = api;
})(globalThis, function() {
  'use strict';
  // Same SAP order header aliases as the existing Jamaica importer.
  const header = {
    warehouse:['id de almacen de expedicion','almacen de expedicion','codigo de almacen','id de almacen','almacen','ship from warehouse','warehouse code','warehouse'],
    country:['pais de despacho','dispatch country','mercado de despacho','pais de destino','destination country'],
    customerId:['cliente codigo','id cliente','codigo cliente','cliente','destinatario de las mercancias descripcion','codigo'],
    customer:['nombre comercial','cliente descripcion','cliente nombre','nombre cliente','destinatario','destinatario de las mercancias','nombre'],
    order:['pedido de cliente','pedido del cliente','pedido cliente','pedido'],
    line:['posicion de pedido de cliente','linea de pedido del cliente','id de partida individual','posicion','linea'],
    material:['producto','articulo','material','sku'],
    qty:['cantidad solicitada','cantidad solicitada cliente','cant solicitada','cantidad'],
    pending:['cantidad pendiente de servir','cantidad pendiente','pendiente','cantidad abierta'],
    delivered:['cantidad entregada acumulada','cantidad entregada','cant entregada','cant de entrega acumulada'],
    unit:['unidad de medida','unidad','uom'],
    date:['fecha de entrega','fecha entrega','delivery date','fecha'],
    shipDate:['fecha de envio planificada','fecha de despacho','planned shipping date'],
    address:['direccion de entrega','direccion del destinatario','ship to address'],
    route:['nombre de ruta','ruta'],truck:['camion','truck'],trip:['viaje','trip']
  };
  const limit=3000, maxSheets=20, maxFile=20*1024*1024;
  const str=v=>String(v??'').trim();
  const norm=v=>str(v).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]+/g,' ').trim();
  const code=v=>/^[a-z0-9_\-]{1,40}$/i.test(str(v))?str(v).toUpperCase():'';
  const tmx=v=>['mx','mexico','mexico mx','mx mexico','estados unidos mexicanos'].includes(norm(v));
  const foreignFixed=new Set(['JM500','JM500_WH']);
  const dateOk=v=> {
    const s=str(v);let m=s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
    if(!m){const a=s.match(/^(\d{1,2})[/.](\d{1,2})[/.](\d{4})$/);if(a)m=[s,a[3],a[2],a[1]];}
    if(!m||+m[1]<2020||+m[1]>2100)return '';
    const iso=[m[1],m[2].padStart(2,'0'),m[3].padStart(2,'0')].join('-');
    const d=new Date(iso+'T12:00Z');
    return Number.isFinite(+d)&&d.toISOString().slice(0,10)===iso?iso:'';
  };
  const day=v=>v instanceof Date&&Number.isFinite(+v)?dateOk(v.toISOString().slice(0,10)):dateOk(v);
  const labelRow=r=>r.map((v,i)=>str(v)||(str(r[i-1])+' descripción'));
  const pos=(r,aliases)=>{const n=r.map(norm);for(const a of aliases){const i=n.indexOf(a);if(i!==-1)return i}return -1};
  const find=rows=>rows.slice(0,80).findIndex(r=>['order','line','material'].every(k=>pos(r,header[k])>=0));
  const isRow=r=>Array.isArray(r)&&r.some(v=>str(v));
  const rangeKey=r=>[r.country,r.warehouse,r.customerId,r.order,r.line,r.material];
  const key=r=>JSON.stringify(rangeKey(r).map(v=>str(v).toUpperCase()));
  function context(rows,i){
    const companies=rows.slice(0,i).filter(r=>norm(r[0])==='empresa organizacion de ventas');
    if(!companies.length)return {company:'',malformed:false};
    if(companies.length!==1)return {company:'',malformed:true};
    const v=companies[0].slice(1).map(str).filter(Boolean);
    if(v.length!==1)return {company:'',malformed:true};
    // A SAP export with one specific selection: code, optionally followed by display name.
    const m=v[0].match(/^([A-Z0-9_\-]{1,40})(?:\s+\([^();]+\))?$/i);
    return m?{company:code(m[1]),malformed:false}:{company:'',malformed:true};
  }
  function sourceDate(rows,i){
    const candidates=rows.slice(0,i).filter(r=>norm(r[0])==='enviados a las');
    if(candidates.length!==1)return '';
    const m=str(candidates[0][1]).match(/^(\d{2}\.\d{2}\.\d{4})(?:\s|$)/);
    return m?day(m[1]):'';
  }
  function sourceError(name,s){return 'Pestaña '+name+': '+s;}
  function inspect(sheets){
    const tables=[],errors=[],counts=new Map(),organizations=new Map(),dates=new Set();
    if(!Array.isArray(sheets)||!sheets.length||sheets.length>maxSheets)
      return {tables,errors:['El archivo debe tener de 1 a 20 pestañas.'],dates,counts,organizations};
    let count=0;
    for(const [sheetIndex,s] of sheets.entries()){
      if(!s||!Array.isArray(s.rows)){errors.push('Pestaña inválida.');continue;}
      const name=str(s.name).slice(0,80)||String(sheetIndex+1);
      if(s.hidden&&s.rows.some(isRow)){errors.push(sourceError(name,'contiene datos ocultos; expórtalos o retíralos antes de continuar.'));continue;}
      const idx=find(s.rows);
      if(idx<0){
        if(s.rows.some(isRow)&&!['instrucciones','instructions','readme'].includes(norm(name)))
          errors.push(sourceError(name,'no se reconocieron los encabezados de pedidos SAP.'));
        continue;
      }
      const row=labelRow(s.rows[idx]),m=Object.fromEntries(Object.entries(header).map(([k,a])=>[k,pos(row,a)]));
      const {company,malformed}=context(s.rows,idx);
      const date=sourceDate(s.rows,idx);if(date)dates.add(date);
      if(malformed)errors.push(sourceError(name,'la selección de empresa en SAP es ambigua.'));
      if(['warehouse','country'].some(k=>row.filter(v=>header[k].includes(norm(v))).length>1)){
        errors.push(sourceError(name,'hay varias columnas que definen almacén o destino.'));continue;
      }
      if(['customerId','customer','qty'].some(k=>m[k]<0)){
        errors.push(sourceError(name,'faltan encabezados de cliente o cantidad solicitada.'));continue;
      }
      const data=[];
      for(let i=idx+1;i<s.rows.length;i++){
        const cells=s.rows[i];if(!isRow(cells))continue;
        if(++count>limit)return {tables:[],errors:['El máximo es 3.000 líneas por carga. Divide el archivo.'],dates,counts,organizations};
        const w=m.warehouse<0?'':code(cells[m.warehouse]);
        if(w)counts.set(w,(counts.get(w)||0)+1);
        if(company)organizations.set(company,(organizations.get(company)||0)+1);
        data.push({cells,index:i+1,warehouse:w});
      }
      tables.push({name,company,hasWarehouse:m.warehouse>=0,m,data});
    }
    if(!tables.length&&!errors.length)errors.push('No se encontró una tabla de pedidos SAP.');
    return {tables,errors,dates,counts,organizations};
  }
  function countList(map){return [...map].sort(([a],[b])=>a.localeCompare(b)).map(([code,count])=>({code,count}));}
  function discover(sheets){
    const {errors,counts,organizations,dates}=inspect(sheets);
    return {warehouses:countList(counts),companies:countList(organizations),errors,exportDate:dates.size===1?[...dates][0]:''};
  }
  function decimal(x) {
    if(typeof x==='number')return Number.isFinite(x)?x:null;
    return /^\d+(?:[.,]\d+)?$/.test(str(x))?Number(str(x).replace(',','.')):null;
  }
  function id(v,n){
    if(typeof v==='number'&&(!Number.isSafeInteger(v)||v<0||v>=1e15))return '';
    const s=str(v);
    return s&&s.length<=n&&!/[\u0000-\u001f\u007f]/.test(s)?s:'';
  }
  function parse(sheets,{approvedWarehouses=[],warehouse='',mode='plan',companyToWarehouse={}}={}){
    const {tables,errors,counts,organizations,dates}=inspect(sheets);
    const warehouses=countList(counts),companies=countList(organizations),selected=code(warehouse),stage=[],warnings=[];
    const approved=new Set(Array.isArray(approvedWarehouses)?approvedWarehouses.map(code).filter(x=>x&&!foreignFixed.has(x)):[]);
    const mapped=Object.create(null);
    if(companyToWarehouse&&typeof companyToWarehouse==='object'&&!Array.isArray(companyToWarehouse)){
      for(const [k,v] of Object.entries(companyToWarehouse)){
        const org=code(k),wh=code(v);
        if(!org||foreignFixed.has(org)||!approved.has(wh))continue;
        if(Object.hasOwn(mapped,org)&&mapped[org]!==wh)errors.push('Hay más de un almacén configurado para la misma empresa SAP.');
        else mapped[org]=wh;
      }
    }
    const result=(ignored=0,excluded=[])=>({stage:errors.length?[]:stage,approvedWarehouse:selected,mode,errors,warnings,warehouses,companies,ignored,excluded,exportDate:dates.size===1?[...dates][0]:'',recognized:tables.length,valid:!errors.length&&stage.length>0});
    if(!['plan','control'].includes(mode))errors.push('Elige Programación o Control Diario.');
    if(!selected||!approved.has(selected))errors.push('Selecciona un almacén de México incluido en la configuración aprobada.');
    if(errors.length)return result();
    if(dates.size>1&&mode==='control'){errors.push('Las pestañas muestran fechas distintas de exportación SAP.');return result();}
    const seen=new Set(),exclusions=new Map();
    let ignored=0;
    for(const t of tables){
      const {m,company,hasWarehouse,data,name}=t, fallback=mapped[company]||'';
      if(!hasWarehouse&&(!company||!fallback)){
        errors.push(sourceError(name,'sin almacén por fila. Falta una correspondencia aprobada entre la empresa SAP y el almacén.'));continue;
      }
      for(const row of data){
        const ref='Pestaña '+name+' · fila '+row.index;
        const w=hasWarehouse?row.warehouse:fallback;
        if(!w){errors.push(ref+': falta un almacén de expedición válido.');continue;}
        if(w!==selected){ignored++;exclusions.set(w,(exclusions.get(w)||0)+1);continue;}
        const val=k=>m[k]<0?'':row.cells[m[k]];
        if(foreignFixed.has(company)||(fallback&&fallback!==w)||(str(val('country'))&&!tmx(val('country')))){
          errors.push(ref+': el almacén seleccionado contradice el país o empresa indicado en SAP.');continue;
        }
        const customerId=id(val('customerId'),70),order=id(val('order'),70),line=id(val('line'),40),material=id(val('material'),70),customer=str(val('customer')).slice(0,140);
        if(!customerId||!customer||!order||!line||!material){errors.push(ref+': falta cliente, pedido, posición o material válido.');continue;}
        const quantity=decimal(val('qty')),delivered=decimal(val('delivered')),sourcePending=decimal(val('pending'));
        if(quantity===null||quantity<=0||quantity>1e9||(str(val('delivered'))&&(delivered===null||delivered<0||delivered>quantity))||
          (str(val('pending'))&&(sourcePending===null||sourcePending<0||sourcePending>quantity))||
          (delivered!==null&&sourcePending!==null&&Math.abs(quantity-delivered-sourcePending)>1e-6)){
          errors.push(ref+': cantidades solicitada, entregada o pendiente inválidas o incongruentes.');continue;
        }
        const date=mode==='control'?'':day(val('date')),shipDate=mode==='control'?'':day(val('shipDate'));
        if(mode==='plan'&&((str(val('date'))&&!date)||(str(val('shipDate'))&&!shipDate))){
          errors.push(ref+': fecha de entrega o despacho inválida.');continue;
        }
        const item={country:'MX',warehouse:w,customerId,customer,order,line,material,quantity,delivered,sourcePending,
          date,shipDate,address:str(val('address')).slice(0,180),unit:str(val('unit')).slice(0,20),
          route:mode==='plan'?str(val('route')).slice(0,80):'',truck:mode==='plan'?str(val('truck')).slice(0,32):'',trip:mode==='plan'?str(val('trip')).slice(0,32):''};
        const k=key(item);
        if(seen.has(k)){errors.push(ref+': la combinación de almacén, cliente, pedido, posición y material está duplicada.');continue;}
        seen.add(k);stage.push(item);
      }
    }
    if(ignored)warnings.push(ignored+' líneas de otros almacenes quedaron fuera. Carga cada almacén por separado.');
    if(!stage.length&&!errors.length)errors.push('El archivo no contiene pedidos del almacén seleccionado.');
    return result(ignored,countList(exclusions));
  }
  const pending=r=>r.sourcePending??(r.delivered==null?null:r.quantity-r.delivered);
  function previewControl(parsed,planned,{date,lastDate,today}={}){
    const rows=[],errors=[...(parsed?.errors||[])],warnings=[...(parsed?.warnings||[])];
    const finish=()=>({rows:errors.length?[]:rows,errors,warnings,date,valid:!errors.length&&rows.length>0,ignored:parsed?.ignored||0});
    if(parsed?.mode!=='control'||!parsed?.valid){errors.push('Primero valida la carga de Control Diario del almacén elegido.');return finish();}
    if(day(date)!==date||day(today)!==today||date>today||(lastDate&&(day(lastDate)!==lastDate||date<lastDate))){
      errors.push('Selecciona una fecha de control válida, no futura ni anterior al último control.');return finish();
    }
    const known=new Map();
    for(const p of Array.isArray(planned)?planned:[]){
      if(p?.country!=='MX'||p.warehouse!==parsed.approvedWarehouse)continue;
      if(known.has(key(p)))errors.push('Hay una línea duplicada en el plan de ese almacén.');
      known.set(key(p),p);
    }
    if(!known.size)errors.push('Primero carga la programación de ese almacén.');
    if(errors.length)return finish();
    let noProof=0;
    for(const r of parsed.stage){
      if(r?.country!=='MX'||r.warehouse!==parsed.approvedWarehouse){errors.push('Una línea no corresponde al país o almacén del control.');continue;}
      const previous=known.get(key(r)), label=r.order+' / '+r.line+' · '+r.material;
      if(!previous){warnings.push(label+': no está en la programación del almacén.');continue;}
      if(previous.quantity!==r.quantity||(previous.unit&&r.unit&&norm(previous.unit)!==norm(r.unit))){
        errors.push(label+': cambió la cantidad o unidad solicitada.');continue;
      }
      if(r.sourcePending===null&&r.delivered===null){warnings.push(label+': sin cantidad entregada ni pendiente explícita.');continue;}
      const prior=previous.lastConfirmedDelivered??previous.delivered??null, pNext=pending(r);
      if((prior!==null&&r.delivered!==null&&r.delivered<prior)||(prior!==null&&pNext!==null&&prior+pNext>r.quantity+1e-6)){
        errors.push(label+': el control contradice entregas acumuladas previamente registradas.');continue;
      }
      const oldPending=previous.controlDate===date?previous.previousPending??null:pending(previous);
      if(r.delivered===null)noProof++;
      // Deliberately exclude schedule fields from the patch.
      const patch={country:'MX',warehouse:r.warehouse,customerId:r.customerId,order:r.order,line:r.line,material:r.material,
        delivered:r.delivered,sourcePending:r.sourcePending,lastConfirmedDelivered:r.delivered??prior,previousPending:oldPending,controlDate:date};
      rows.push({row:r,oldPending,newPending:pNext,patch});
    }
    if(noProof)warnings.push(noProof+' líneas no informan cantidad entregada; la entrega de este control queda por verificar.');
    if(!rows.length&&!errors.length)errors.push('No hay líneas programadas con cantidades de control para actualizar.');
    return finish();
  }
  function read(buffer,XLSX) {
    if(!XLSX?.read||!XLSX?.utils||!XLSX?.SSF)throw Error('El lector de archivos SAP no está disponible.');
    const bytes=buffer instanceof Uint8Array?buffer:new Uint8Array(buffer);
    if(!bytes.length||bytes.length>maxFile)throw Error('Selecciona un Excel o XML de SAP de hasta 20 MB.');
    const wb=XLSX.read(bytes,{type:'array',cellDates:false,cellNF:true});
    if(!wb.SheetNames?.length||wb.SheetNames.length>maxSheets)throw Error('El archivo debe tener de 1 a 20 pestañas.');
    const date1904=wb.Workbook?.WBProps?.date1904===true||wb.Workbook?.WBProps?.date1904===1;
    return wb.SheetNames.map((name,sheetIndex)=>{
      const sheet=wb.Sheets[name],hidden=!!wb.Workbook?.Sheets?.[sheetIndex]?.Hidden;
      if(!sheet?.['!ref'])return {name,rows:[],hidden};
      const range=XLSX.utils.decode_range(sheet['!ref']);
      if(range.e.r-range.s.r>=4080||range.e.c-range.s.c>=101)throw Error('Pestaña '+name+': rango demasiado grande.');
      const rows=XLSX.utils.sheet_to_json(sheet,{header:1,defval:'',raw:true,blankrows:true}),h=find(rows);
      if(h<0)return {name,rows,hidden};
      const labels=labelRow(rows[h]);
      const ids=new Set(['warehouse','customerId','order','line','material'].map(k=>pos(labels,header[k])).filter(x=>x>=0));
      const dates=new Set(['date','shipDate'].map(k=>pos(labels,header[k])).filter(x=>x>=0));
      for(let i=h+1;i<rows.length;i++)for(const c of [...ids,...dates]){
        const cell=sheet[XLSX.utils.encode_cell({r:i+range.s.r,c:c+range.s.c})];
        if(!cell)continue;
        if(ids.has(c)&&cell.t==='n'&&/^0\d+$/.test(String(cell.w)))rows[i][c]=cell.w;
        if(dates.has(c)&&cell.t==='n'&&XLSX.SSF.is_date(cell.z||'')){
          const d=XLSX.SSF.parse_date_code(cell.v,{date1904});
          if(d)rows[i][c]=[d.y,d.m,d.d].map((n,j)=>String(n).padStart(j?2:4,'0')).join('-');
        }
      }
      return {name,rows,hidden};
    });
  }
  return Object.freeze({read,discover,parse,previewControl,key,pending,day});
});
