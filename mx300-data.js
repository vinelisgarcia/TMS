/* Exact MX300 SAP intake for the approved dispatch pilot. No data storage or external requests. */
(function(root, factory){
  const node=typeof module==='object'&&module.exports;
  const api=factory(node?require('../mx-pilot-sap/mx-sap.js'):root.TMSSapMX);
  if(node)module.exports=api;else root.TMSMX300Data=api;
})(globalThis,function(M){
  'use strict';
  const warehouse='MX300', country='MX', parserOptions=Object.freeze({
    approvedWarehouses:Object.freeze([warehouse]),warehouse,companyToWarehouse:Object.freeze({MX300:warehouse})
  });
  const str=v=>String(v??'').trim();
  const normalize=v=>str(v).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]+/g,' ').trim();
  const collator=new Intl.Collator('es-MX',{numeric:true,sensitivity:'base'});
  function alignReportMetadata(sheets){
    return sheets.map(sh=>{
      const h=sh.rows.slice(0,80).findIndex(r=>r.some(c=>normalize(c)==='pedido de cliente')&&r.some(c=>normalize(c)==='posicion de pedido de cliente'));
      if(h<0)return sh;
      return {...sh,rows:sh.rows.map((r,i)=>{
        if(i>=h)return r;
        const first=r.findIndex(v=>str(v));
        if(first>0&&['empresa organizacion de ventas','enviados a las'].includes(normalize(r[first])))return r.slice(first);
        return r;
      })};
    });
  }
  function intake(bytes,XLSX,mode){
    const blocked=(errors)=>({valid:false,stage:[],mode,errors,warnings:[],warehouse,exportDate:''});
    if(!M)return {parsed:blocked(['No se cargó el lector de pedidos SAP.']),sheets:[]};
    let sheets;
    try{sheets=alignReportMetadata(M.read(bytes,XLSX));}
    catch(e){return {parsed:blocked([e?.message||'No se pudo leer el informe SAP.']),sheets:[]};}
    const source=M.discover(sheets);
    if(source.errors.length)return {parsed:blocked(source.errors),sheets:[]};
    if(source.warehouses.some(w=>w.code!==warehouse)||source.companies.some(c=>c.code!==warehouse)){
      return {parsed:blocked(['La selección SAP contiene otro almacén o empresa. Este piloto solo admite un archivo exclusivo de MX300.']),sheets:[]};
    }
    if(![...source.warehouses,...source.companies].some(e=>e.code===warehouse)){
      return {parsed:blocked(['El archivo no identifica explícitamente la empresa o el almacén MX300.']),sheets:[]};
    }
    const parsed=M.parse(sheets,{...parserOptions,mode});
    if(parsed.ignored||parsed.stage.some(r=>r.country!==country||r.warehouse!==warehouse)){
      return {parsed:blocked(['Hay filas fuera del almacén MX300. No se tomará ninguna.']),sheets:[]};
    }
    return {parsed:{...parsed,warehouse},sheets};
  }
  const explicitMxnFormat=/^#,##0\.00\\ "MXN"$/;
  function attachPositiveMxn(bytes,XLSX,sheets,rows){
    // SAP's exact label and explicit MXN display format, not a guessed workbook currency.
    // Amount is only informative and positive. Negative adjustments/unknowns are not netted.
    const fields=['pedido de cliente','posicion de pedido de cliente','producto','cliente','importe confirmado no entregado'];
    let wb;
    if(!sheets.some(s=>s.rows.slice(0,80).some(r=>fields.every(x=>r.map(normalize).includes(x)))))return rows;
    try{wb=XLSX.read(bytes instanceof Uint8Array?bytes:new Uint8Array(bytes),{type:'array',cellNF:true,cellDates:false});}
    catch(_){return rows;}
    const amounts=new Map();
    for(const s of sheets){
      const h=s.rows.slice(0,80).findIndex(r=>fields.every(x=>r.map(normalize).includes(x)));
      const src=wb.Sheets[s.name];if(h<0||!src?.['!ref'])continue;
      const labels=s.rows[h].map(normalize);
      if(fields.some(x=>labels.filter(v=>v===x).length!==1))continue;
      const [order,line,material,customerId,amount]=fields.map(x=>labels.indexOf(x));
      const {s:start}=XLSX.utils.decode_range(src['!ref']);
      for(let i=h+1;i<s.rows.length;i++){
        const r=s.rows[i], cell=src[XLSX.utils.encode_cell({r:start.r+i,c:start.c+amount})];
        if(cell?.t!=='n'||cell.f||!explicitMxnFormat.test(cell.z||'')||!Number.isFinite(cell.v)||cell.v<=0)continue;
        // Use displayed numeric precision, as the format explicitly displays two decimals.
        const cents=Math.round((cell.v+Number.EPSILON)*100);
        if(!Number.isSafeInteger(cents)||cents<=0)continue;
        const k=M.key({country,warehouse,customerId:r[customerId],order:r[order],line:r[line],material:r[material]});
        if(!amounts.has(k))amounts.set(k,cents);
        else amounts.set(k,null);
      }
    }
    return rows.map(r=>{
      const cents=amounts.get(M.key(r));
      return M.pending(r)>0&&Number.isSafeInteger(cents)?{...r,confirmedPendingMxnCents:cents}:r;
    });
  }
  function cards(rows){
    const groups=new Map();
    for(const row of Array.isArray(rows)?rows:[]){
      if(row?.country!==country||row.warehouse!==warehouse||!str(row.customerId)||!str(row.customer))continue;
      const key=JSON.stringify([country,warehouse,str(row.customerId).toUpperCase(),str(row.address),
        str(row.date),str(row.route),str(row.truck),str(row.trip)]);
      if(!groups.has(key)){
        groups.set(key,{key,country,warehouse,customerId:row.customerId,customer:row.customer,
          address:str(row.address),date:str(row.date),route:str(row.route),truck:str(row.truck),trip:str(row.trip),
          rows:[],orders:new Set(),pendingLines:0,confirmedPendingMxnCents:0,confirmedAmountLines:0});
      }
      const g=groups.get(key);
      g.rows.push(row);g.orders.add(row.order);
      if(M.pending(row)>0)g.pendingLines++;
      if(Number.isSafeInteger(row.confirmedPendingMxnCents)&&row.confirmedPendingMxnCents>0&&M.pending(row)>0){
        g.confirmedPendingMxnCents+=row.confirmedPendingMxnCents;g.confirmedAmountLines++;
      }
    }
    return Array.from(groups.values()).map(g=>{
      const verified=g.confirmedAmountLines>0&&Number.isSafeInteger(g.confirmedPendingMxnCents);
      return {...g,orders:[...g.orders].sort(collator.compare),confirmedPendingMxnCents:verified?g.confirmedPendingMxnCents:null,
        confirmedPendingMxn:verified?g.confirmedPendingMxnCents/100:null};
    }).sort((a,b)=>collator.compare(a.customer,b.customer)||collator.compare(a.customerId,b.customerId)||a.key.localeCompare(b.key));
  }
  function parsePlan(bytes,XLSX){
    const {parsed,sheets}=intake(bytes,XLSX,'plan');
    const stage=parsed.valid?attachPositiveMxn(bytes,XLSX,sheets,parsed.stage):[];
    return {...parsed,stage,cards:cards(stage),summary:{
      lines:stage.length,orders:new Set(stage.map(r=>str(r.order).toUpperCase())).size,
      customers:new Set(stage.map(r=>str(r.customerId).toUpperCase())).size,
      pendingLines:stage.filter(r=>M.pending(r)>0).length,datedLines:stage.filter(r=>r.date).length
    }};
  }
  function parseControl(bytes,XLSX,planned,options={}){
    const {parsed}=intake(bytes,XLSX,'control');
    if(!parsed.valid)return {rows:[],valid:false,errors:parsed.errors,warnings:parsed.warnings,date:options.date,warehouse,exportDate:parsed.exportDate};
    const review=M.previewControl(parsed,planned,options);
    return {...review,warehouse,exportDate:parsed.exportDate};
  }
  return Object.freeze({warehouse,country,parsePlan,parseControl,cards});
});
