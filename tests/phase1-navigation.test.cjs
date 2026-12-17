const {runInNewContext}=require('node:vm');
const fs=require('node:fs');
const assert=require('node:assert/strict');
function fixture(initial, pilot=false){
  const winEvents={},docEvents={}, nodes={};
  let active='', alerts=0, dirty=false, files=[];
  const location=new URL(initial,'https://fixture.test');
  const allowed=new Set();
  const APP={currentUserProfile:{rol:'Sin perfil'}};
  const make=()=>{
    const listeners={};
    const classes=new Set();
    const node={style:{},dataset:{},classList:{add:s=>classes.add(s),remove:s=>classes.delete(s),toggle(s,value){if(value)classes.add(s);else classes.delete(s)},contains:s=>classes.has(s)},
      setAttribute(){},replaceChildren(){this.innerHTML=""},appendChild(){},prepend(n){nodes[n.id]=n},insertBefore(n){nodes[n.id]=n},focus(){},getClientRects:()=>[{}],open:false,showModal(){this.open=true;},close(){this.open=false;},
      querySelector:()=>make(),querySelectorAll(selector){if(selector.includes('type="file"'))return [{files}];return []},addEventListener(n,fn){listeners[n]=fn},
    };
    return node
  };
  const get=id=>nodes[id]??(nodes[id]=make());
  const homeSelector='.view.active';
  const document={getElementById:get,createElement:make,body:make(),
    querySelector(s){if(s===homeSelector) return active?{id:active}:null;return null},
    querySelectorAll(){return []},addEventListener(n,fn){(docEvents[n]??=[]).push(fn)}
  };
  const entries=[{url:location.href,state:null}]; let index=0;
  const history={get state(){return entries[index].state},replaceState(state,_,url=location.href){location.href=new URL(url,location.href);entries[index]={url:location.href,state}},
    pushState(state,_,url){index++;entries.splice(index);this.replaceState(state,_,url)},
    go(n){index+=n;location.href=entries[index].url;winEvents.popstate({state:entries[index].state})}
  };
  const window={TMSAuditCore:{hasPermission:n=>allowed.has(n),hasUnsubmittedDraft:()=>dirty},addEventListener(n,fn){winEvents[n]=fn},alert(){alerts++},
    cambiarVista(id){active=id;winEvents['tms-permissions-changed']()}
  };
  let selection = 'DO';
  if (pilot) window.TMSCountryContext = {
    allowed:()=>APP.currentUserProfile.rol === 'Operador',
    get:()=>selection,
    set(value){if (selection !== value) { selection=value; winEvents['tms-country-context-changed']?.({detail:{market:value}}); }}
  };
  runInNewContext(fs.readFileSync(require('node:path').join(__dirname,'..','tms-modules.js'),'utf8'),{URL,window,document,history,location,APP});
  winEvents.DOMContentLoaded();
  return {location,history,document,window,allowed,
    selectCountry(value){(docEvents.click||[]).forEach(fn=>fn({target:{closest:(s)=>s.includes('[data-tms-market]')?{dataset:{tmsMarket:value}}:null}}));},
    get market(){return selection;},
    login(){APP.currentUserProfile.rol='Operador';for(const id of ['dashboard','calendario','inventario','importar','comercial'])allowed.add(id);if(pilot){allowed.add('materialesTransito'); if(location.searchParams.get('pais')==='JM')window.TMSCountryContext.set('JM');}winEvents['tms-permissions-changed']()},
    click(id,metaKey=false){let prevented=false;(docEvents.click||[]).forEach(fn=>fn({target:{closest:(s)=>s.includes('[data-tms-module]')?{dataset:{tmsModule:id}}:null},button:0,metaKey,preventDefault(){prevented=true}}));return prevented},
    setDirty(flag){dirty=flag}, setFile(file){files=[file]}, get alerts(){return alerts},get active(){return active}
  };
}
const f=fixture('/?modulo=rutas&example=1');
assert(f.document.body.classList.contains('module-home'));
f.login();
assert.equal(f.active,'dashboard');
assert.doesNotMatch(f.document.getElementById("moduleHome").innerHTML, /Abrir en otra pestaña/); assert.match(f.document.getElementById("tmsWorkspaceRail").innerHTML, />Hoy</);
assert.doesNotMatch(f.document.getElementById('moduleHome').innerHTML,/data-tms-module="importaciones"/);
f.window.cambiarVista('calendario');
f.click(null); assert.equal(f.location.search,'?example=1');
assert(!f.click('inventarios',true));
f.click('inventarios');assert.equal(f.active,'inventario');
f.history.go(-1);assert.equal(f.location.search,'?example=1');
f.history.go(-1);assert.equal(f.active,'calendario');
f.history.go(2);assert.equal(f.active,'inventario');
f.setDirty(true);f.click(null);assert.match(f.location.search,/inventarios/);f.history.go(-1);assert.match(f.location.search,/inventarios/);assert.equal(f.alerts,2);
f.setDirty(false);f.click(null);f.click('rutas'); f.window.cambiarVista('importar');
assert(f.document.getElementById('sapModuleDialog').open);
f.setFile('example.xlsx');f.history.go(-1);assert.match(f.location.search,/rutas/);assert(f.document.getElementById('sapModuleDialog').open);
const unauthorized=fixture('/?modulo=importaciones');unauthorized.login();
assert.equal(unauthorized.location.search,'');
assert(unauthorized.document.body.classList.contains('module-home'));
const invalid=fixture('/?modulo=constructor');invalid.login();assert(invalid.document.body.classList.contains('module-home'));
console.log('Pass: permission-filtered landing + deep links, same-tab home, back/forward, protected drafts and SAP file, native new-tab semantics, nested render events.');

const pilot=fixture('/',true);assert.doesNotMatch(pilot.document.getElementById('moduleHome').innerHTML||'', /País de operación/);
pilot.login();assert.match(pilot.document.getElementById('moduleHome').innerHTML,/País de operación/);
assert.doesNotMatch(pilot.document.getElementById('moduleHome').innerHTML,/Módulos generales/);
assert.match(pilot.document.getElementById('moduleHome').innerHTML,/>Inicio</);
pilot.selectCountry('JM');assert.equal(pilot.market,'JM');assert.equal(pilot.location.searchParams.get('pais'),'JM');
pilot.click('rutas');assert.equal(pilot.active,'calendario');assert.equal(pilot.location.searchParams.get('pais'),'JM');
pilot.window.cambiarVista('dashboard');assert.equal(pilot.active,'calendario');
pilot.history.go(-1);assert.equal(pilot.market,'JM');
pilot.history.go(-1);assert.equal(pilot.market,'DO');
pilot.history.go(1);assert.equal(pilot.market,'JM');
pilot.click('inventarios');assert.equal(pilot.active,'inventario');assert.equal(pilot.location.searchParams.get('pais'),null);
pilot.click(null);assert.equal(pilot.location.searchParams.get('pais'),'JM');
pilot.setDirty(true);pilot.selectCountry('DO');assert.equal(pilot.market,'JM');
pilot.setDirty(false);pilot.click('importaciones');assert.equal(pilot.active,'materialesTransito');
const jamaicaLink=fixture('/?modulo=rutas&pais=JM',true);jamaicaLink.login();assert.equal(jamaicaLink.active,'calendario');
const rejected=fixture('/?modulo=rutas&pais=JM');rejected.login();assert.equal(rejected.active,'dashboard');
console.log('Pass: Jamaica pilot, country history, safe draft switch, routes start in calendar, unrelated modules unaffected.');
const comercial=fixture('/',true);comercial.login();comercial.click('comercial');
assert.equal(comercial.active,'comercial');
comercial.click(null);comercial.selectCountry('JM');comercial.click('comercial');
assert.equal(comercial.active,'calendario');
assert.equal(comercial.location.searchParams.get('pais'),'JM');
comercial.window.cambiarVista('comercial');assert.equal(comercial.active,'calendario');
const comercialDeep=fixture('/?modulo=comercial&pais=JM',true);comercialDeep.login();
assert.equal(comercialDeep.active,'calendario');
const comercialRestricted=fixture('/?modulo=comercial&pais=JM');comercialRestricted.allowed.add('comercial');comercialRestricted.login();
assert.equal(comercialRestricted.active,'comercial');
console.log('Pass: Hoy and native modified-click; Comercial RD table, Jamaica calendar only, deep-link and denied pilot.');

const today=fixture('/',true);
let mountCount=0, cleaned=0, actualMarket;
today.window.TMSToday={mount(_,opts){actualMarket=opts.market;mountCount++},unmount(){cleaned++}};
today.login();assert.equal(mountCount,0);
today.click('hoy');assert.equal(today.location.searchParams.get('modulo'),'hoy');assert.equal(mountCount,1);assert.equal(actualMarket,'DO');
today.selectCountry('JM');assert.equal(actualMarket,'JM');assert.equal(mountCount,2);assert.equal(cleaned,1);assert.equal(today.location.searchParams.get('pais'),'JM');
today.click(null);assert.equal(cleaned,2);assert.equal(mountCount,2);
today.history.go(-1);assert.equal(mountCount,3);assert.equal(actualMarket,'JM');
console.log('Pass: distinct Hoy entry/mount and cleanup, country preference and history from Hoy.');
const paths=fixture('/',true);
paths.login();paths.allowed.add('prioridades');paths.window['noop']=null;
paths.click('rutas');paths.window.cambiarVista('prioridades');assert.equal(paths.active,'prioridades');
paths.click(null);paths.selectCountry('JM');paths.click('importaciones');assert.equal(paths.active,'materialesTransito');
paths.setDirty(true);paths.click('hoy');assert.equal(paths.location.searchParams.get('modulo'),'importaciones');
paths.setDirty(false);paths.click('hoy');assert.equal(paths.location.searchParams.get('modulo'),'hoy');
console.log('Pass: Prioridades route remains available, Jamaica import remains country-scoped and draft guard protects transition to Hoy.');
