const test=require('node:test'),a=require('node:assert/strict'),vm=require('node:vm'),fs=require('node:fs');
const D=require('../inventory-domain.js');
const day='2026-12-17';
const line=(code,quantity,unit='UND',warehouses=['1015'])=>({code,quantity,unit,warehouses,totalValueDop:quantity*2});
const pair=(date=day,ctHash='ct',adHash='ad',quantity=7)=>[
 {source:'ct',asOf:date,semanticHash:ctHash,valid:true,quantityBasis:'quantity',materials:[line('01',5),line('02',10),line('03',1)],totals:{quantity:16}},
 {source:'ad',asOf:date,semanticHash:adHash,valid:true,quantityBasis:'quantity',stockTypes:['Almacén externo'],materials:[line('01',quantity),line('02',10,'CAJ'),line('04',8)],totals:{quantity:quantity+18,totalValueDop:50}},
];
test('Counts codes once, preserves denominator and tracks incompatible units separately',()=>{
 const p=D.reconciliationPoint(...pair());
 a.equal(p.materials,4);a.equal(p.differences,3);a.equal(p.unitConflicts,1);
 const [ct,ad]=pair();a.equal(D.reconciliationPoint(ct,{...ad,asOf:'2026-12-16'}),null);
 a.equal(D.reconciliationPoint(ct,{...ad,quantityBasis:'available'}),null);
 a.equal(D.reconciliationPoint(ct,{...ad,valid:false}),null);
 a.equal(D.reconciliationPoint(ct,null),null);
 a.equal(D.reconciliationPoint(...pair('2026-02-30')),null);
});
test('Same day correction replaces count, scope changes are distinguishable, dates do not fabricate intermediate cuts',()=>{
 const first=D.reconciliationPoint(...pair('2026-12-15','c0','a0'));
 const initial=D.reconciliationPoint(...pair(day,'c1','a1'));
 const revised=D.reconciliationPoint(...pair(day,'c1','a2',5));
 const other=pair();other[1].stockTypes=['Otro'];const change=D.reconciliationPoint(...other);
 const history=D.reconciliationHistory([initial,first,initial],revised);
 a.deepEqual(history.map(p=>[p.date,p.differences]),[['2026-12-15',3],[day,2]]);
 a.notEqual(change.scope,revised.scope);a.equal(D.reconciliationHistory(history,change).length,3);
 a.equal(D.reconciliationHistory(history,{...revised,differences:900}).length,2);
});
test('Renders real differences count, first cut, hidden details, and does not persist on open',async()=>{
 const [ct,ad]=pair();const calls=[];let config;
 const mount={innerHTML:''};
 const document={getElementById:id=>id==='inventoryMount'?mount:null,addEventListener(){}};
 const window={InventoryDomain:D,InventoryCountDomain:{priorities:()=>({positive:[],negative:[],mandatory:[],unvalued:[]})},TMSAuditCore:{hasPermission:()=>true},addEventListener(){},SB:{auth:{getUser:async()=>({data:{user:{id:'qa'}}})}},TMSSessionSync:{create(options){config=options;return {getState:()=>({phase:'synced',revision:4}),start:async()=>options.applySnapshot({tables:{tms_inventory_state:[{payload:{settings:{},sources:{ct,ad},cases:{}}}]}}),markDirty:()=>calls.push('dirty'),save:()=>calls.push('save')};}}};
 vm.runInNewContext(fs.readFileSync(require.resolve('../tms-inventory.js'),'utf8'),{window,document});
 await window.TMSInventory.open();
 a.match(mount.innerHTML,/Evolución de diferencias CT \/ AD/);
 a.match(mount.innerHTML,/Primer corte comparable disponible/);
 a.match(mount.innerHTML,/<strong>3<\/strong> de 4 · 1 por revisar/);
 a.match(mount.innerHTML,/<summary>Detalles del reporte<\/summary>/);
 a.match(mount.innerHTML,/<summary>Método y herramientas<\/summary>/);
 a.doesNotMatch(mount.innerHTML,/Movimientos y trazabilidad AD/);
 a.equal(config.capture().tms_inventory_state[0].payload.settings.reconciliationHistory,undefined);
 a.deepEqual(calls,[]);
});
