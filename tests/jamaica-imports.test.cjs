const {test}=require('node:test'),a=require('node:assert/strict'),D=require('../jamaica-imports/domain');
const j=['JM','0001','BL1','Valencia','Kingston','2026-12-18','2026-12-23','En aduana','',''];
const rd=['RD','0001','BL1','Valencia','Caucedo','2026-12-18','2026-12-24','','',''];
const sheet=(...rows)=>[{name:'Embarques',rows:[D.headers,...rows]}];
test('Same BL in RD and Jamaica: only explicit Jamaica is staged',()=>{const r=D.parse(sheet(j,rd));a.equal(r.outside,1);a.deepEqual(r.errors,[]);a.equal(r.rows[0].country,'JM');a.equal(r.rows[0].ref,'0001');a.equal(r.rows[0].received,'');a.equal(r.rows[0].customs,'en_aduana');});
test('Blank statuses or milestones in repeat sheets never regress saved values',()=>{const stage=D.parse(sheet(j)).rows[0],old={...stage,id:'record-a',customs:'liberado',received:'2026-12-22',notes:'Confirmado'};const newer=j.slice();newer[7]='';const r=D.parse(sheet(newer),[old]);a.deepEqual(r.errors,[]);a.equal(r.rows[0].customs,'liberado');a.equal(r.rows[0].received,'2026-12-22');a.equal(r.rows[0].notes,'Confirmado');a.equal(r.rows[0].id,'record-a');});
test('Missing or unknown country is never inferred, including a Kingston destination',()=>{const x=j.slice();x[0]='';a.match(D.parse(sheet(x)).errors[0],/indica Jamaica/);const y=j.slice();y[0]='Estados Unidos';a.equal(D.parse(sheet(y)).rows.length,0);});
test('Dates validated; ETA never fills reception, and real reception can precede ETA',()=>{const x=j.slice();x[8]='2026-12-22';a.equal(D.parse(sheet(x)).rows[0].received,'2026-12-22');x[8]='2026-12-17';a.match(D.parse(sheet(x)).errors[0],/antes de la salida/);x[8]='2026-02-29';a.match(D.parse(sheet(x)).errors[0],/Fecha inválida/);});
test('Duplicate or possibly re-keyed records are sent to review',()=>{a.match(D.parse(sheet(j,j)).errors[0],/duplicados/);a.match(D.parse(sheet(j),[{ref:'0001',bl:''}]).errors[0],/ya existe sin BL/);});
test('Live workspaces expose Importaciones and both country switches while preserving legacy mounts',()=>{
 const f=require('node:fs'),path=require('node:path'),vm=require('node:vm'),root=path.resolve(__dirname,'..');
 const js=f.readFileSync(path.join(root,'tms-modules.js'),'utf8'),html=f.readFileSync(path.join(root,'index.html'),'utf8');
 for(const [module,view] of [['importaciones','importaciones'],['importaciones','materialesTransito'],['rutas','calendario']]){
  const w={addEventListener(){}}; vm.runInNewContext(js,{window:w,URL,location:{href:'https://example.invalid/?modulo='+module}});
  a.equal(w.TMSModuleContains(view),true);
 }
 for(const id of ['dispatchCountryTabs','importsCountryTabs','calContainer','importacionesMount','jmDispatchFrame','jmImportsFrame']){
  a.equal(html.split('id="'+id+'"').length,2,id);
 }
 a.match(html,/tms-modules\.js\?v=phase1-refinamiento-v3/);
});
