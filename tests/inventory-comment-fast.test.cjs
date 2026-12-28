const test=require('node:test'),a=require('node:assert/strict'),N=require('../inventory-comments-domain.js'),D=require('../inventory-domain.js'),F=require('../inventory-comment-save.js');
const ct=D.consolidate([['Material','Descripción','Cantidad','Unidad'],['00042','Ficticio',10,'UND']],{source:'ct'});
const snapshot={tms_inventory_state:[{id:true,payload:{version:1,sources:{ct,ad:null},cases:{},settings:{sameScope:true}}}]};
const note={code:'00042',text:'Nota de prueba',id:'029d4dd4-fb96-4363-ba00-752bfadbd750',by:'editor@example.invalid',at:'2026-12-28T19:00:00.000Z'};
function append(base){const next=structuredClone(base);N.appendManual(next.tms_inventory_state[0].payload,note);return next;}
test('only one exact manual append sends a small RPC',()=>{const captured=append(snapshot),result=F.select({base:snapshot,captured,payload:captured,revision:7});a.equal(result.name,'tms_inventory_append_manual_comment');a.equal(result.args.p_code,'00042');a.equal(result.args.p_expected_revision,7);a.ok(JSON.stringify(result).length<500);a.equal(result.args.p_note,note.text);});
test('cannot silently drop unrelated writes, changed/deleted notes or multiple appended entries',()=>{const captured=append(snapshot),call=(base,captured)=>F.select({base,captured,payload:captured,revision:7});captured.tms_inventory_state[0].payload.settings.sameScope=false;a.equal(call(snapshot,captured),null);const prior=append(snapshot),later=structuredClone(prior);N.appendManual(later.tms_inventory_state[0].payload,{...note,id:'second'});a.ok(call(prior,later));later.tms_inventory_state[0].payload.articleComments.manualByCode['00042'][0].text='Changed';a.equal(call(prior,later),null);a.equal(call(snapshot,later),null);});
test('owner may edit and soft-delete; another actor cannot change note',()=>{
 const prior=append(snapshot),changed=structuredClone(prior),actor={id:'editor',email:note.by},other={id:'other',email:'other@example.invalid'};
 const arg={code:'00042',id:note.id,action:'edit',text:'Texto actualizado',actionId:'action-edit',at:'2026-12-29T08:00:00.000Z'};
 a.throws(()=>N.changeManual(changed.tms_inventory_state[0].payload,{...arg,actor:other}),/propios/);
 a.equal(N.changeManual(changed.tms_inventory_state[0].payload,{...arg,actor}),true);
 a.equal(F.select({base:prior,captured:changed,payload:changed,revision:8}).name,'tms_inventory_manage_manual_comment');
 const deleted=structuredClone(changed);a.equal(N.changeManual(deleted.tms_inventory_state[0].payload,{...arg,action:'delete',actionId:'action-delete',actor}),true);
 a.equal(F.select({base:changed,captured:deleted,payload:deleted,revision:9}).args.p_action,'delete');
 a.equal(N.index(deleted.tms_inventory_state[0].payload)['00042'],undefined);
 a.equal(N.manual(deleted.tms_inventory_state[0].payload,'00042',true)[0].history[0].text,note.text);
});
