const test=require('node:test'),a=require('node:assert/strict');
const W=require('../jamaica-dispatch/stop-workflow'),R=require('../jamaica-dispatch/stop-report');
const base={country:'JM',warehouse:'JM500',customerId:'0001',customer:'Hotel <Uno>',address:'Montego Bay',order:'0002',line:'010',material:'0003',quantity:12,sourcePending:10,delivered:null,date:'',unit:'UND'};
test('First assignment keeps a SAP pending balance unknown for delivery; a dated or controlled stop cannot be rewritten',()=>{
 for(const [row,ok] of [[base,true],[{...base,date:'2026-12-17'},false],[{...base,controlDate:'2026-12-17'},false],[{...base,delivered:2},false],[{...base,warehouse:'DO001'},false]])a.equal(W.canMove({lines:[row]}),ok);
 a.equal(W.pending(base),10);a.equal(W.pending({...base,sourcePending:null}),null);
});
test('Matching uses active Jamaica exact references, client and optional destination/order; does not assign unknown stock',()=>{
 const row={pais:'JM',codigoMaterial:'0003',cantidad:5,factura:'F01',cliente:'0001',unidad:'UND'};
 const rows=[row,row,{...row,factura:'F02',cliente:''},{...row,factura:'RD',pais:'DO'},{...row,factura:'REC',recibido:true,estado:'recibido'},{...row,factura:'DIF',cliente:'001'},{...row,factura:'CUS',codigoMaterial:'3'},{...row,factura:'DES',destino:'Kingston'},{...row,factura:'PED',pedidoCliente:'2'}];
 const view=W.inspect({lines:[base]},W.matchIndex(rows));
 a.deepEqual(view.map(r=>r.invoice),['F01','F02']);
 a.equal(view[1].scope,'Sin cliente asignado');
 a.ok(view.every(r=>!Object.hasOwn(r,'quantity')));
 a.equal(W.inspect({lines:[{...base,sourcePending:0}]},W.matchIndex(rows)).length,0);
});
test('Report preserves unknown delivery and cannot mix customers or print RD amounts',()=>{
 const g={...base,lines:[base,{...base,material:'MAT',line:'20',delivered:0,unit:'CAJA'}]};
 const r=R.build(g,{status:'Sin confirmación',transitStatus:'Tránsito no disponible'});
 const html=R.render(r);a.match(html,/Hotel &lt;Uno&gt;/);a.match(html,/Sin confirmar/);a.match(html,/0 CAJA/);a.match(html,/Tránsito no disponible/);a.doesNotMatch(html,/RD\$|DOP/);
 a.throws(()=>R.build({...g,lines:[base,{...base,customerId:'0009'}]}),/ficha de Jamaica/);
});
