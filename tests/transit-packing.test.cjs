const test=require('node:test'),a=require('node:assert/strict'),fs=require('node:fs'),path=require('node:path'),vm=require('node:vm');
const root=path.resolve(__dirname,'..'), src=fs.readFileSync(path.join(root,'tms-v2.js'),'utf8'),D=require('../tms-domain');
const XLSX=require(process.env.TMS_XLSX||'../vendor/xlsx-0.18.5.min.js');
const fn=name=>{
 const pos=src.indexOf('function '+name+'(');if(pos<0)throw Error(name);const start=src.lastIndexOf('\n',pos)+1;
 return src.slice(start,src.indexOf('\n  }',pos)+4);
};
const context={XLSX,TMSDomain:D,window:{},CURRENT_YEAR:2026,readArrayBufferFile:async f=>f.bytes};
vm.createContext(context);
vm.runInContext(['nowIso','stripAccents','normKey','text','num','normalizeRow','pickField','parseImportBulkDate','normalizeTransitMaterial','parseTransitRowsFromObjects','transitMaterialIdentity','transitEntryHeader','parseTransitEntryRows','consolidateTransitEntryRows','parseTransitMaterialsFromText','parseTransitMaterialsFile'].map(fn).join('\n'),context);
const packingSandbox={module:{exports:{}}};
vm.runInNewContext(fs.readFileSync(path.join(root,'tms-audit-ui.js'),'utf8').split('/* TMS audit interface */')[0],packingSandbox);
const P=packingSandbox.module.exports;
const {checkOverlap:overlap,prompt}=P;
const legacy=context.parseTransitMaterialsFile;
const parse=async(file,defaults)=>await P.read(file,defaults,XLSX)||legacy(file,defaults);
const names=['ALBARAN','NPI','PEDIDO_CLIENTE','PEDIDO','CLIENTE','CAJAS_ID','ARTICULO','NOMBRE','EAN','CANTIDAD','PAIS'];
const material=(country,code,units,box='PALLET-1')=>['DOC','','','','ALVAREZ '+country,box,code,'Ejemplo','',units,'CN'];
function excel(rows){
 const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(rows),'Ejemplo');
 const bytes=XLSX.write(wb,{type:'buffer',bookType:'xlsx'});return {name:'ejemplo.xlsx',bytes,arrayBuffer:async()=>bytes};
}
const source=(...rows)=>excel([['Packing List ESF3-1000000-2026'],[],[],names,...rows]);
test('Packing Excel: aggregate pallet rows, ignore subtotals and origin, keep unassigned customer and no invented ETA',async()=>{
 const rows=await parse(source(material('JAMAICA','0012',3),['','','','','','Total PALLET-1'],material('JAMAICA','0012',4,'PALLET-2'),['','','','','','','','INCOTERM EXW']), {country:'JM'});
 a.equal(rows.length,1);a.equal(rows[0].codigoMaterial,'0012');a.equal(rows[0].cantidad,7);a.equal(rows[0].cliente,'');a.equal(rows[0].eta,'');a.equal(rows[0].packingList.lineas,2);
 a.match(prompt(rows,'Jamaica'),/2 líneas del archivo · 1 referencias · 7 unidades/);
 a.throws(()=>overlap(rows,rows),/ya está cargada/);
 a.throws(()=>overlap(rows,[{factura:'esf310000002026'}]),/ya está cargada/);
 a.throws(()=>overlap([{factura:'ESF3-1000000-2026'}],rows),/ya está cargada/);
});
test('Country mismatch, invalid rows, conflicting dates and missing invoice fail before saving',async()=>{
 await a.rejects(parse(source(material('DOMINICANA',12,3)),{country:'JM'}),/República Dominicana/);
 await a.rejects(parse(source(material('JAMAICA',12,3),material('DOMINICANA',13,3)),{country:'JM'}),/mezcla destinos/);
 await a.rejects(parse(source(material('JAMAICA',12,'2.3.4')),{country:'JM'}),/cantidad válida/);
 await a.rejects(parse(source(material('JAMAICA',12,3)),{country:'JM',factura:'OTRA'}),/no coincide/);
 await a.rejects(parse(excel([names,material('JAMAICA',12,3)]),{country:'JM'}),/número de factura/);
 const date=excel([['ESF3-1000000-2026'],['ETA',46389],names,material('DOMINICANA',12,3)]);
 const r=await parse(date,{country:'DO',cliente:'CLI01'});
 a.equal(r[0].eta,'2027-01-02');a.equal(r[0].cliente,'CLI01');
 await a.rejects(parse(date,{country:'DO',eta:'2027-01-03'}),/ETA del formulario/);
});
test('Legacy invoice and entry sheet still import',async()=>{
 const invoice=await parse(excel([['Referencia','Descripción','Cantidad','Factura'],['LEG01','Ejemplo',2,'FACT-1']]),{country:'JM'});
 const template=await parse(excel([['Código cliente del producto','Descripción producto','Cantidad solicitada','Factura No.'],['LEG02','Ejemplo',3,'FACT-2']]),{country:'DO'});
 a.equal(invoice[0].codigoMaterial,'LEG01');a.equal(invoice[0].cantidad,2);a.equal(template[0].codigoMaterial,'LEG02');a.equal(template[0].cantidad,3);a.ok(template[0].entradaMercancia);a.doesNotThrow(()=>overlap(invoice,invoice));
});
test('Actual dashboard import actions confirm and isolate Jamaica and RD writes',async()=>{
 const load=name=>fs.readFileSync(path.join(root,name),'utf8');
 const scope={...context,confirm:()=>accept,alert:msg=>notices.push(msg)};
 const APP={currentUserProfile:{rol:'Admin',activo:true,email:'qa@example.invalid'},transitMaterials:[]};
 const events={},fields={},node=()=>({innerHTML:'',value:'',files:[],classList:{contains(){return false},add(){},remove(){}},setAttribute(){},toggleAttribute(){}});
 const document={getElementById(id){return fields[id]??=node()},addEventListener(n,cb){events[n]=cb},querySelector(){return null},body:{appendChild(){}}};
 let server={revision:0,rows:[]},accept=false;const writes=[],notices=[];
 const SB={async rpc(name,args){
  if(name.endsWith('_save')){a.equal(args.p_expected_revision,server.revision);writes.push('JM');server={revision:server.revision+1,rows:args.p_rows};}
  return {data:server};
 }};
 const window={TMSDomain:D,TMSTransitPacking:P,addEventListener(){},scheduleAutoSave(){writes.push('DO')},renderCalendario(){},construirQueueSemana(){}};
 Object.assign(scope,{window,APP,document,SB,hasPermission:()=>true,pushUndoState(){},construirQueueSemana(){},renderCalendario(){},scheduleAutoSave:window.scheduleAutoSave,renderMaterialesTransito:()=>window.renderMaterialesTransito(),clearTimeout(){},setTimeout(){return 1;}});
 vm.createContext(scope);
 vm.runInContext(['ensureTransitMaterials','upsertTransitMaterials','importarMaterialesTransito'].map(fn).join('\n'),scope);
 window.TMSAuditCore={hasPermission:()=>true,pushUndoState(){},parseTransitMaterialsFile:legacy,transitMaterialIdentity:context.transitMaterialIdentity};
 scope.globalThis=window;
 vm.runInContext(load('tms-jm-transit.js').replace(/^function allowed\(\).*$/m,"function allowed(){return APP.currentUserProfile.email==='qa@example.invalid';}"),scope);vm.runInContext(load('tms-audit-ui.js'),scope);
 const click=(audit,value)=>events.click({target:{closest:()=>({dataset:{audit,value}})}});
 window.renderMaterialesTransito();
 a.match(fields.materialesTransitoMount.innerHTML,/Factura, planilla o packing list/);
 const fixture=(country)=> source(material(country,'00021',3));
 const formats=[['JM','JAMAICA',()=>click('import-jm-transit')],['DO','DOMINICANA',()=>window.importarMaterialesTransito()]];
 for (const [market,country,importFile] of formats){
  await click('transit-market',market);
  fields.transitFile??=node();fields.transitFile.files=[fixture(country)];
  for (const field of ['transitFactura','transitEta','transitCliente']) fields[field]??=node();
  const prior=writes.length;
  accept=false;await importFile();a.equal(writes.length,prior);
  accept=true;await importFile();a.equal(writes.length,prior+1,fields.transitStatus.textContent);
  const saved=market==='JM'?server.rows:APP.transitMaterials;
  a.equal(saved.length,1);a.equal(saved[0].cantidad,3);a.equal(saved[0].codigoMaterial,'00021');
  await importFile();a.equal(writes.length,prior+1,fields.transitStatus.textContent);
  a.match(fields.transitStatus.textContent,/ya está cargada/);
 }
 a.deepEqual(writes,['JM','DO']);
});
