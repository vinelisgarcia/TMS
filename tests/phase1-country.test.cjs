const assert=require('node:assert/strict'), fs=require('node:fs'),vm=require('node:vm');
function f(initial,owner=false){
 const signals={}, ready={rol:'Admin',activo:true,email:'vinelis.garcia@hbyalvarez.com'}, no={rol:'Sin perfil',activo:true,email:''};
 const cls=(active=false)=>({active,contains(k){return k==='active'&&this.active}});
 const mk=()=>({hidden:true,contentWindow:{},ev:{},attrs:{},classList:cls(),getAttribute(k){return this.attrs[k]},removeAttribute(k){delete this.attrs[k]},setAttribute(k,v){this.attrs[k]=v},addEventListener(k,v){this.ev[k]=v}});
 const ids={calendario:mk(),importaciones:mk()};
 for(const section of ['dispatch','imports']){
  for(const key of ['CountryTabs','PanelDO','PanelJM','RDLocal'])ids[section+key]=mk();
  const bs=['JM','DO'].map(m=>({...mk(),dataset:{market:m}}));ids[section+'CountryTabs'].querySelectorAll=()=>bs;ids[section+'CountryTabs'].buttons=bs;
 }
 ids.jmDispatchFrame=mk();ids.jmImportsFrame=mk();
 const rpcs=[],w={addEventListener(n,cb){(signals[n]??=[]).push(cb)},dispatchEvent(e){for(const f of signals[e.type]||[])f(e)},TMSAuditCore:{hasUnsubmittedDraft:()=>dirty},alert(){warn++}};
 let dirty=false,warn=0;const APP={currentUserProfile:owner?ready:no},location={href:'https://fixture.invalid/'+initial};
 const history={state:{},replaceState(_,__,url){location.href=String(url);}};
 vm.runInNewContext(fs.readFileSync(require('node:path').join(__dirname,'..','tms-country-tabs.js'),'utf8'),{APP,window:w,document:{getElementById:id=>ids[id],body:{classList:cls()}},URL,location,history,CustomEvent:class{constructor(type,{detail}){this.type=type;this.detail=detail}},SB:{rpc:async (...args)=>{rpcs.push(args);return {data:{revision:0,rows:[]}}}}});
 return {ids,ready,no,APP,w,c:w.TMSCountryContext,rpcs,location,setDirty:v=>{dirty=v},warn:()=>warn};
}
(async()=>{
 const a=f('?modulo=rutas&pais=JM');a.ids.calendario.classList.active=true;
 a.w.TMSJamaicaDispatch.refresh();
 assert.equal(a.c.get(),'DO');assert.equal(a.ids.jmDispatchFrame.attrs.src,undefined);
 a.APP.currentUserProfile=a.ready;a.w.TMSJamaicaDispatch.refresh();
 assert.equal(a.c.get(),'JM');assert.match(a.ids.jmDispatchFrame.attrs.src,/jamaica-dispatch/);assert.equal(a.ids.jmImportsFrame.attrs.src,undefined);
 await assert.rejects(a.w.TMSJamaicaDispatch.read({}),/No tienes acceso/);
 await a.w.TMSJamaicaDispatch.read(a.ids.jmDispatchFrame.contentWindow);assert.equal(a.rpcs[0][0],'tms_jm_dispatch_read');
 a.location.href='https://fixture.invalid/?modulo=comercial&pais=JM';
 a.w.TMSJamaicaDispatch.refresh();
 assert.equal(a.w.TMSJamaicaDispatch.readOnly(a.ids.jmDispatchFrame.contentWindow),true);
 await a.w.TMSJamaicaDispatch.read(a.ids.jmDispatchFrame.contentWindow);
 const before=a.rpcs.length;
 await assert.rejects(a.w.TMSJamaicaDispatch.save(a.ids.jmDispatchFrame.contentWindow,0,'schedule',[]),/solo consulta/);
 await assert.rejects(a.w.TMSJamaicaDispatch.control(a.ids.jmDispatchFrame.contentWindow,0,'2026-12-16',[]),/solo consulta/);
 assert.equal(a.rpcs.length,before);
 a.location.href='https://fixture.invalid/?modulo=rutas&pais=JM';
 a.w.TMSJamaicaDispatch.refresh();
 assert.equal(a.w.TMSJamaicaDispatch.readOnly(a.ids.jmDispatchFrame.contentWindow),false);
 await a.w.TMSJamaicaDispatch.save(a.ids.jmDispatchFrame.contentWindow,0,'schedule',[]);
 assert.equal(a.rpcs.at(-1)[0],'tms_jm_dispatch_save');
 a.ids.calendario.classList.active=false;a.ids.importaciones.classList.active=true;a.w.TMSJamaicaDispatch.refresh();
 assert.match(a.ids.jmImportsFrame.attrs.src,/jamaica-imports/);assert.equal(a.ids.importsPanelJM.hidden,false);
 a.ids.jmImportsFrame.contentWindow.TMSJamaicaImportDraft=()=>true;
 assert.equal(a.c.canChange(),false);
 const leave={prevented:false,preventDefault(){this.prevented=true}};
 a.w.dispatchEvent({type:'beforeunload',...leave,preventDefault(){leave.prevented=true}});
 assert.equal(leave.prevented,true);
 a.ids.jmImportsFrame.contentWindow.TMSJamaicaImportDraft=()=>false;
 assert.equal(a.c.canChange(),true);
 a.setDirty(true);assert.equal(a.c.set('DO'),false);assert.equal(a.c.get(),'JM');assert.equal(a.warn(),1);
 a.setDirty(false);a.ids.importsCountryTabs.buttons[1].ev.click();assert.equal(a.c.get(),'DO');assert.equal(a.ids.importsPanelJM.hidden,true);
 assert.match(a.location.href,/pais=DO/);
 assert.equal(a.c.set('JM'),true);a.APP.currentUserProfile=a.no;a.w.TMSJamaicaDispatch.refresh();
 assert.equal(a.c.get(),'DO');assert.doesNotMatch(a.location.href,/pais=JM/);
 assert.equal(a.ids.jmDispatchFrame.attrs.src,undefined);assert.equal(a.ids.jmImportsFrame.attrs.src,undefined);
 await assert.rejects(a.w.TMSJamaicaImports.read(a.ids.jmImportsFrame.contentWindow),/No tienes acceso/);
 console.log('Pass: deep link, deferred profile, lazy frames, allowed bridge, country retention, drafts and revocation.');
})().catch(e=>{console.error(e);process.exitCode=1});
