const assert=require('node:assert/strict');
const {runInNewContext}=require('node:vm');
const fs=require('node:fs');
const tick=()=>new Promise(resolve=>setImmediate(resolve));
class Node{
 constructor(){this.children=[];this.isConnected=true;}
 appendChild(n){this.children.push(n);}
 setAttribute(){}
 replaceChildren(){this.children=[];}
 toString(){return [this.textContent,...this.children].join(' ');}
}
(async()=>{
 let allow=true,pilot=true,market='DO',queries=[],payload,expire;
 const mount=new Node(), window={TMSAuditCore:{hasPermission:(area,perm)=>allow&&area==='calendario'&&perm==='ver'},
   TMSCountryContext:{allowed:()=>pilot,get:()=>market}};
 const badge={textContent:'Cargando datos compartidos…',title:''};
 const APP={planLoaded:true,controlLoaded:true,controlFecha:'2026-12-16',rutas:{'2026-12-17':{T1:[{partialRouteScopes:['same']},{partialRouteScopes:['same'],deliveryStatus:'Por verificar'}]}}};
 const document={createElement:()=>new Node(),getElementById:id=>id==='tmsSyncBadge'?badge:null};
 const FakeDate=class extends Date {constructor(v){super(v??'2026-12-17T04:30:00Z');}};
 runInNewContext(fs.readFileSync(require('node:path').join(__dirname,'..','tms-today.js'),'utf8'),{window,document,APP,Date:FakeDate,setTimeout:(fn,delay)=>{assert.equal(delay,9000);expire=fn;return 1;},clearTimeout:()=>{},SB:{rpc(name){queries.push(name);return payload;}}});
 const show=(m=market)=>{market=m;window.TMSToday.mount(mount,{market});};
 show();
 assert.match(String(mount),/2026-12-17/);
 assert.doesNotMatch(String(mount),/programados: 0/);
 badge.textContent='Sincronizado';badge.title='Versión compartida 1';show();
 assert.match(String(mount),/Grupos de entrega programados: 2/);
 assert.match(String(mount),/Rutas con entrega parcial: 1/);
 assert.match(String(mount),/Grupos por confirmar o verificar: 1/);
 payload={data:{revision:0,controlDate:'2026-12-16',rows:[
   {country:'JM',warehouse:'JM500',date:'2026-12-16',quantity:5,delivered:2,customerId:'A'},
   {country:'JM',warehouse:'JM500',date:'2026-12-16',quantity:5,delivered:null,customerId:'B'},
   {country:'DO',warehouse:'DO500',date:'2026-12-16',quantity:5,delivered:2,customerId:'C'},
   {country:'JM',warehouse:'OTHER',date:'2026-12-16',quantity:5,delivered:2,customerId:'D'}
 ]}};
 show('JM');show('JM');await tick();
 assert.deepEqual(queries,['tms_jm_dispatch_read']);
 assert.match(String(mount),/Jamaica · Kingston · 2026-12-16/);
 assert.match(String(mount),/Paradas programadas: 2/);
 assert.match(String(mount),/Paradas con entrega parcial: 1/);
 assert.match(String(mount),/Paradas por confirmar o verificar: 1/);
 pilot=false;show('JM');assert.doesNotMatch(String(mount),/Paradas programadas:/);
 pilot=true;payload={error:{message:'Offline'}};show('JM');await tick();
 assert.match(String(mount),/No se pudo consultar/);
 assert.doesNotMatch(String(mount),/programadas: 0/);
 allow=false;show('JM');assert.match(String(mount),/No tienes acceso/);
 window.TMSToday.unmount(mount);assert.equal(mount.children.length,0);
 allow=true;payload=new Promise(()=>{});show('JM');await tick();
 assert.match(String(mount),/Consultando el calendario/);
 expire();await tick();assert.match(String(mount),/No se pudo consultar/);
 window.TMSToday.unmount(mount);
 assert.deepEqual(new Set(queries),new Set(['tms_jm_dispatch_read']));
 console.log('Pass: real sources; Santiago/Kingston civil-day boundary; pilot/role; readiness; deduped read RPC; partial and unknown; no mixed-country rows.');
})().catch(e=>{console.error(e);process.exitCode=1;});
