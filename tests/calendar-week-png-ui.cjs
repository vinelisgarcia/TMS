// Synthetic routes only; verifies the actual download button without writing an inventory or schedule.
const {chromium}=require(process.env.TMS_PLAYWRIGHT||'playwright');
const assert=require('node:assert/strict'), fs=require('node:fs');
(async()=>{
 const browser=await chromium.launch({headless:true});
 try{
  const page=await browser.newPage({viewport:{width:1440,height:980}}), errors=[];
  page.on('pageerror',error=>errors.push(error.message));
  page.on('dialog',dialog=>dialog.dismiss());
  await page.route('**/*.supabase.co/**',route=>route.fulfill({status:503,body:'{}'}));
  const url=new URL(process.env.TMS_TEST_URL||'http://127.0.0.1:8766');url.searchParams.set('modulo','rutas');
  await page.goto(url.href,{waitUntil:'networkidle'});
  await page.evaluate(()=>{
   const user={id:'11111111-1111-4111-8111-111111111111',email:'png-calendar@example.invalid'};
   const profile={id:'test-admin',userId:user.id,authUserId:user.id,nombre:'Fixture',email:user.email,rol:'Admin',activo:true,permisos_por_modulo:{}};
   window.__writes=0;
   SB.auth.getUser=async()=>({data:{user},error:null});
   SB.rpc=async(name)=>{if(name==='tms_save_snapshot')window.__writes++;return {data:null,error:null};};
   SB.channel=()=>({on(){return this;},subscribe(){return this;}});SB.removeChannel=async()=>{};
   APP.userProfiles=[profile];APP.currentUserProfile=profile;
   mostrarApp(user);window.dispatchEvent(new Event('tms-permissions-changed'));
   const base={clienteId:'C1',clienteNombre:'Hotel Costa Azul',pedidoCliente:'PN-1',lineaPedidoCliente:'1',articulo:'A',descripcionArticulo:'Material A',cantidadSolicitada:5,cantidadSolicitadaOriginal:5,cantidadPendiente:5,cantidadFacturada:0,montoPlanificado:183475,nota:'INTERNAL_SECRET',rutaNombre:'MONTE PLATA',zona:'MONTE PLATA',fechaPlanificada:'02/11/2026',camionAsignado:'CAMION 1',tripId:'1'};
   Object.assign(APP,{planLoaded:true,planFecha:'02/11/2026',lineItems:[
    base,{...base,clienteId:'C2',clienteNombre:'Restaurante La Terraza',pedidoCliente:'PN-2'},
    {...base,clienteId:'C3',clienteNombre:'Hotel Vista Clara',pedidoCliente:'PN-3',fechaPlanificada:'03/11/2026',camionAsignado:'CAMION 2',rutaNombre:'SANTO DOMINGO'},
    {...base,clienteId:'C4',clienteNombre:'Grupo Bahía',pedidoCliente:'PN-4',fechaPlanificada:'05/11/2026',rutaNombre:'PUERTO PLATA'},
    {...base,clienteId:'C5',clienteNombre:'Cocina Central',pedidoCliente:'PN-5',fechaPlanificada:'05/11/2026',rutaNombre:'PUERTO PLATA'},
    {...base,clienteId:'C6',clienteNombre:'Hotel Palma Real',pedidoCliente:'PN-6',fechaPlanificada:'06/11/2026',camionAsignado:'CAMION 2',rutaNombre:'PUNTA CANA'},
    {...base,clienteId:'C7',clienteNombre:'Cliente otra semana',pedidoCliente:'PN-7',fechaPlanificada:'09/11/2026'}
   ]});
   APP.planLineItems=APP.lineItems.map(row=>({...row}));
   TMSAuditCore.rebuildDerivedState();cambiarVista('calendario',document.getElementById('nav-calendario'));renderCalendario();
   const real=CalendarWeekImage.download;window.__pngSnapshots=[];
   CalendarWeekImage.download=snapshot=>{window.__pngSnapshots.push(snapshot);return real(snapshot);};
  });
  const exportWeek=async(number)=>{
   const dl=page.waitForEvent('download');
   await page.getByRole('button',{name:`Exportar semana ${number} en PNG`,exact:true}).click();
   const event=await dl,bytes=fs.readFileSync(await event.path());
   assert.equal(bytes.subarray(0,8).toString('hex'),'89504e470d0a1a0a');
   assert.equal(bytes.readUInt32BE(16),1680);
   assert.ok(bytes.readUInt32BE(20)>500);
   return {name:event.suggestedFilename(),bytes};
  };
  const sample=await exportWeek(1);
  assert.equal(sample.name,'TMS-despachos-semana-2026-11-02.png');
  if(process.env.TMS_PNG_SAMPLE)fs.writeFileSync(process.env.TMS_PNG_SAMPLE,sample.bytes);
  let payload=await page.evaluate(()=>window.__pngSnapshots.at(-1));
  let json=JSON.stringify(payload);
  assert.match(json,/Hotel Costa Azul/);assert.doesNotMatch(json,/Cliente otra semana|183475|INTERNAL_SECRET/);
  assert.equal(payload.filtered,false);
  await page.setViewportSize({width:390,height:900});
  assert.equal(await page.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1),true);
  await page.locator('#calSearch').fill('Costa Azul');
  await exportWeek(1);
  payload=await page.evaluate(()=>window.__pngSnapshots.at(-1));
  assert.deepEqual(payload.days.flatMap(day=>day.lanes.flatMap(lane=>lane.groups.map(group=>group.name))),['Hotel Costa Azul']);
  assert.equal(payload.filtered,true);
  await page.locator('#calSearch').fill('');
  const second=await exportWeek(2);
  assert.equal(second.name,'TMS-despachos-semana-2026-11-09.png');
  payload=await page.evaluate(()=>window.__pngSnapshots.at(-1));
  assert.deepEqual(payload.days.flatMap(day=>day.lanes.flatMap(lane=>lane.groups.map(group=>group.name))),['Cliente otra semana']);
  await page.evaluate(()=>{APP.currentUserProfile={...APP.currentUserProfile,rol:'Prueba sin calendario'};APP.rolePermissions['Prueba sin calendario']={calendario:{ver:false}};});
  const before=await page.evaluate(()=>window.__pngSnapshots.length);
  await page.evaluate(()=>exportarSemanaCalendarioPNG(0));
  assert.equal(await page.evaluate(()=>window.__pngSnapshots.length),before);
  assert.equal(await page.evaluate(()=>window.__writes),0);
  assert.deepEqual(errors,[]);
  console.log('PASS: weekly PNG from actual TMS button at desktop/mobile, two separate weeks, active filter, privacy exclusions, role check, and no writes.');
 }finally{await browser.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
