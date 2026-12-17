const test=require('node:test'),a=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const root=path.join(__dirname,'..'),dom=require('../jamaica-dispatch/domain'),sap=require('../jamaica-dispatch/sap-orders');
const headers=['Almacén','Cliente','Nombre Comercial','Pedido de cliente','Posición de pedido de cliente','Producto','Cantidad solicitada','Unidad','Cantidad entregada','Cantidad pendiente de servir','Fecha de envío planificada','Fecha de entrega'];
const jam=[' jm500 ','001','Hotel demo','00001','01','MAT01',10,'UND',4,6,'2026-12-18','2026-12-21'];
const rd=['DO001',...jam.slice(1)];
const sh=(...items)=>[{name:'Pedidos',rows:[headers,...items]}];
test('SAP: only JM500 goes to Jamaica, retains both dates and explicit delivery counts',()=>{
 const result=sap.parse(sh(jam,rd));a.deepEqual(result.errors,[]);a.equal(result.ignored,1);
 a.deepEqual(result.stage.map(x=>[x.country,x.warehouse,x.order,x.date,x.shipDate,x.delivered,x.sourcePending]),[['JM','JM500','00001','2026-12-21','2026-12-18',4,6]]);
 a.notEqual(dom.monday(result.stage[0].date),dom.monday(result.stage[0].shipDate));
});
test('SAP: shipping never substitutes delivery, and missing shipment date preserves explicit delivery',()=>{
 const a1=jam.slice();a1[11]='';const b1=jam.slice();b1[10]='';b1[3]='00002';
 const {stage,errors}=sap.parse(sh(a1,b1));a.deepEqual(errors,[]);a.deepEqual(stage.map(x=>[x.date,x.shipDate]),[['','2026-12-18'],['2026-12-21','']]);
});
test('SAP: invalid or absent warehouse, duplicates and contradictory quantities block a write',()=>{
 for(const bad of ['', 'JM500_WH'])a.ok(sap.parse(sh([bad,...jam.slice(1)])).errors.length);
 a.match(sap.parse(sh(jam,jam)).errors[0],/duplicados/);
 const amounts=jam.slice();amounts[9]=2;a.match(sap.parse(sh(amounts)).errors[0],/no cuadran/);
});
test('RD planner rejects JM500 before changing the calendar but accepts the legacy parser path for RD',()=>{
 const source=fs.readFileSync(path.join(root,'tms-v2.js'),'utf8');
 const pre=source.slice(source.indexOf('  function parseSAPRows('),source.indexOf('    const items = [];',source.indexOf('  function parseSAPRows(')));
 function invoke(rows){
   const context={XLSX:{utils:{sheet_to_json:()=>[]},read(){return {SheetNames:['S'],Sheets:{S:{}}}}},extraerFechaDeNombreArchivo:()=>'',fechaToStr:()=>'',rowsFromWorksheet:()=>rows,text:x=>String(x??'').trim(),normKey:x=>dom.norm(x).replaceAll(' ','')};
   return vm.runInNewContext(pre+'\n return rows.length;\n} parseSAPRows(new ArrayBuffer(0),"example.xlsx","plan")',context);
 }
 a.equal(invoke([{Almacén:'RD001'}]),1);a.equal(invoke([{Cliente:'legacy'}]),1);
 a.throws(()=>invoke([{Almacén:'DO001'},{'ID de almacén de expedición':' jm500 '}]),/no se modificó el calendario RD/);
 a.ok(source.indexOf('const parsed = parseSAPRows(event.target.result')<source.indexOf("pushUndoState(isPlan ? 'importar planificación semanal'"));
});
test('Country controller keeps the owner gate and calls the new Control RPC only from Jamaica',async ()=>{
 const mk=()=>({hidden:true,contentWindow:{},ev:{},attrs:{},getAttribute(k){return this.attrs[k]},removeAttribute(k){delete this.attrs[k]},setAttribute(k,v){this.attrs[k]=v},addEventListener(k,v){this.ev[k]=v}});
 const ids=Object.fromEntries(['dispatchCountryTabs','dispatchPanelDO','dispatchPanelJM','jmDispatchFrame','dispatchRDLocal','calendario'].map(k=>[k,mk()]));
 ids.calendario.classList={contains:name=>name==='active'};
 const country=mk();country.dataset={market:'JM'};
 ids.dispatchCountryTabs.querySelectorAll=()=>[country];
 const w={},calls=[],p={rol:'Admin',activo:true,email:'another@example.invalid'};
 vm.runInNewContext(fs.readFileSync(path.join(root,'tms-country-tabs.js'),'utf8'),{window:w,URL,location:{href:'https://fixture.invalid/?modulo=rutas&pais=JM'},APP:{currentUserProfile:p},document:{getElementById:k=>ids[k]},SB:{rpc:async (...v)=>{calls.push(v);return {data:{revision:0,rows:[]}}}}});
 const b=w.TMSJamaicaDispatch, frame=ids.jmDispatchFrame;
 a.equal(ids.dispatchCountryTabs.hidden,true);await a.rejects(b.control(frame.contentWindow,0,'2026-12-16',[]),/No tienes acceso/);
 p.email='vinelis.garcia@hbyalvarez.com';b.refresh();a.equal(ids.dispatchCountryTabs.hidden,false);
 country.ev.click();a.equal(ids.dispatchPanelJM.hidden,false);await a.rejects(b.read({}),/No tienes acceso/);
 await b.read(frame.contentWindow);await b.control(frame.contentWindow,0,'2026-12-16',[]);
 a.deepEqual(calls.map(c=>c[0]),['tms_jm_dispatch_read','tms_jm_dispatch_control']);
 p.activo=false;b.refresh();a.equal(ids.dispatchCountryTabs.hidden,true);a.equal(frame.attrs.src,undefined);a.equal(calls.length,2);
});
