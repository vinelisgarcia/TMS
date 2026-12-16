const test=require('node:test'), a=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const root=path.resolve(__dirname,'..'),D=require('../tms-domain');
const script=n=>fs.readFileSync(path.join(root,n),'utf8');
const make=(country)=>({id:country+'-1',pais:country,factura:'FACT-001',codigoMaterial:'DEMO09',cantidad:7,eta:'2026-12-20'});
function fixture(owner=true){
 const callbacks={},nodes=Object.create(null),cl=()=>({add(){},remove(){}});
 const APP={currentUserProfile:{rol:'Admin',activo:true,email:owner?'vinelis.garcia@hbyalvarez.com':'other@example.invalid'},transitMaterials:[make('DO')]};
 const document={getElementById(id){return nodes[id]??(nodes[id]={innerHTML:'',value:'',files:[],classList:cl(),setAttribute(){},toggleAttribute(){}})},addEventListener(name,cb){callbacks[name]=cb},querySelector(){return null},body:{appendChild(){}}};
 const calls=[];let data={revision:0,rows:[make('JM')]},rdSaves=0;
 const window={TMSDomain:D,TMSAuditCore:{hasPermission:()=>true,pushUndoState(){},parseTransitMaterialsFile:async()=>[{...make('JM'),id:'JM-2',factura:'FACT-002'}],transitMaterialIdentity:r=>JSON.stringify([D.invoiceKey(r),r.codigoMaterial,r.eta])},
   addEventListener(){},scheduleAutoSave(){rdSaves++}, renderCalendario(){}, renderComercial(){}, actualizarDashboard(){}};
 const SB={async rpc(name,args){calls.push({name,args});if(name.endsWith('_save')){if(args.p_expected_revision!==data.revision)return {error:{code:'40001'}};data={revision:data.revision+1,rows:args.p_rows};}return {data};}};
 const ctx=vm.createContext({window,document,SB,APP,confirm:()=>true,clearTimeout(){},setTimeout(){return 1;}});
 vm.runInContext(script('tms-jm-transit.js'),ctx);vm.runInContext(script('tms-audit-ui.js'),ctx);
 function click(action, props={}){return callbacks.click({target:{closest:()=>({dataset:{audit:action,...props}})}});}
 return {APP,window,document,click,calls,saveCount:()=>rdSaves,server:()=>data};
}
test('Jamaica tab shares invoice UI but never mutates an identical RD invoice; import, receive and account verified',async()=>{
 const f=fixture(),initial=JSON.stringify(f.APP.transitMaterials);
 f.window.renderMaterialesTransito();let mount=f.document.getElementById('materialesTransitoMount');
 a.match(mount.innerHTML,/República Dominicana/);a.match(mount.innerHTML,/Jamaica/);
 await f.click('transit-market',{value:'JM'});
 a.match(mount.innerHTML,/FACT-001/);
 a.match(mount.innerHTML,/import-jm-transit/);
 f.document.getElementById('transitFile').files=[{name:'planilla-ficticia.xlsx'}];await f.click('import-jm-transit');
 a.match(mount.innerHTML,/FACT-002/);
 await f.click('receive-invoice',{value:'receive',invoice:'FACT-001'});
 a.equal(D.transitState(f.server().rows[0]),'received');
 await f.click('transit-tab',{value:'received'});
 a.match(mount.innerHTML,/Marcar contabilizada en SAP/);
 await f.click('account-invoice',{value:'account',invoice:'FACT-001'});
 a.equal(D.transitState(f.server().rows[0]),'accounted');
 await f.click('transit-market',{value:'DO'});
 a.match(mount.innerHTML,/importarMaterialesTransito/);
 a.equal(JSON.stringify(f.APP.transitMaterials),initial);a.equal(f.saveCount(),0);
});
test('Control de importaciones and Jamaica invoices remain pilot-only; losing the role cannot mutate RD from a stale JM screen',async()=>{
 const unknown=fixture(false);unknown.window.TMSJamaicaTransit.refreshAccess();unknown.window.renderMaterialesTransito();
 a.equal(unknown.document.getElementById('nav-importaciones').hidden,true);
 await unknown.click('transit-market',{value:'JM'});a.equal(unknown.calls.length,0);
 const f=fixture();f.window.TMSJamaicaTransit.refreshAccess();
 a.equal(f.document.getElementById('nav-importaciones').hidden,false);
 await f.click('transit-market',{value:'JM'});f.APP.currentUserProfile.activo=false;
 await f.click('receive-invoice',{value:'receive',invoice:'FACT-001'});
 a.equal(D.transitState(f.APP.transitMaterials[0]),'active');
 a.equal(f.calls.length,1);
});
