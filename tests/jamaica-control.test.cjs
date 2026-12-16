const test=require('node:test'),a=require('node:assert/strict'),SAP=require('../jamaica-dispatch/sap-orders'),C=require('../jamaica-dispatch/control');
const headers=['ID de almacén de expedición','Cliente','','Pedido de cliente','Posición de pedido de cliente','Producto','Cantidad solicitada','Cantidad Facturada','Cantidad entregada acumulada','Cantidad pendiente de servir','Fecha de entrega','Fecha de envío planificada','Unidad de medida'];
const make=(wh,delivered,pending,shipping='18/12/2026')=>[wh,'000123','Cliente demo','00010','001','A',10,9,delivered,pending,'21/12/2026',shipping,'UND'];
const sh=(...rows)=>[{name:'Pedidos SAP',rows:[['Exportación SAP'],headers,...rows]}];
const day='2026-12-16', priorDate='2026-12-15';
const plan=SAP.parse(sh(make('JM500','',10),make('RD100','',10)));
test('Both modes accept the same SAP-shaped workbook incl. generated adjacent descriptions; only JM500 is selected',()=>{
 a.deepEqual(plan.errors,[]);a.equal(plan.ignored,1);a.equal(plan.stage[0].customer,'Cliente demo');
 a.equal(plan.stage[0].customerId,'000123');a.equal(plan.stage[0].date,'2026-12-21');a.equal(plan.stage[0].delivered,null);
 const d=SAP.parse(sh(make('JM500',4,6),make('RD100',4,6)),'control');
 a.deepEqual(d.errors,[]);a.equal(d.ignored,1);a.equal(d.stage[0].date,'');a.equal(d.stage[0].shipDate,'');
 const x=C.preview(d,plan.stage,day,null,day);a.deepEqual(x.errors,[]);
 a.deepEqual(x.rows.map(r=>[r.oldPending,r.row.delivered,r.newPending]),[[10,4,6]]);
});
test('Pending can change without inferring delivery; invoicing never counts as delivery',()=>{
 const d=SAP.parse(sh(make('JM500','',6)),'control');
 const x=C.preview(d,plan.stage,day,null,day);a.equal(x.rows[0].row.delivered,null);
});
test('A closed date stays closed, absent lines not updated, and repeated same-date corrections retain baseline',()=>{
 const d=SAP.parse(sh(make('JM500',5,5)),'control'),plus={...plan.stage[0],controlDate:day,previousPending:10,delivered:4,sourcePending:6};
 a.ok(C.preview(d,[plus],priorDate,day,day).errors.length);
 a.equal(C.preview(d,[plus],day,day,day).rows[0].oldPending,10);
 const unrelated={...plus,order:'999'};
 a.ok(C.preview(d,[unrelated],day,day,day).warnings.length);
 a.equal(C.preview(d,[unrelated],day,day,day).rows.length,0);
});
const meta=(value)=>[['Empresa (Organización de ventas)',value],['Enviados a las:','16.12.2026 15:59:28 UTC-4']];
const sample=(setup)=>[{name:'Exportac. SAP',rows:[...setup,headers.slice(1),make('JM500','',10).slice(1)]}];
test('SAP export company selection substitutes row warehouse only when explicitly and solely JM500',()=>{
 const single=sample(meta('JM500 (Empresa de prueba)'));
 a.equal(SAP.parse(single).stage[0].warehouse,'JM500');
 a.equal(SAP.exportDate(single[0].rows),'2026-12-16');
 for(const bad of ['JM500_WH (Empresa de prueba)','JM500 (Jamaica); RD100 (RD)','RD100 (RD)','', 'JM50099 (Otro)']){
   const result=SAP.parse(sample(meta(bad)));a.equal(result.stage.length,0);a.equal(result.errors.length,1);
 }
 a.equal(SAP.parse(sample([...meta('JM500'),...meta('RD100')])).stage.length,0);
});
test('Legacy RD function blocks Jamaica metadata before reading any shipment rows',()=>{
 const fs=require('fs'),vm=require('vm');
 const source=fs.readFileSync(require('path').join(__dirname,'../tms-v2.js'),'utf8');
 const start=source.indexOf('  function parseSAPRows('), end=source.indexOf('    const items = [];',start);
 const pre=source.slice(start,end),normKey=x=>String(x).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]/g,'');
 function invoke(rows){
   const context={XLSX:{read(){return {SheetNames:['S'],Sheets:{S:{}}}},utils:{sheet_to_json:()=>rows}},extraerFechaDeNombreArchivo:()=>'',fechaToStr:()=>'',rowsFromWorksheet:()=>[{Cliente:'prueba'}],text:x=>String(x??'').trim(),normKey};
   return vm.runInNewContext(pre+'\n return rows.length;\n} parseSAPRows(new ArrayBuffer(0),"ejemplo.xml","plan")',context);
 }
 a.throws(()=>invoke(sample(meta('JM500 (Jamaica)'))[0].rows),/No se modificó el calendario RD/);
 a.equal(invoke(sample(meta('RD100 (RD)'))[0].rows),1);
});
