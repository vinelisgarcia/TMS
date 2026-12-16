// Synthetic files only. No production network calls or writes.
const assert=require('node:assert/strict');
const fs=require('node:fs/promises');
const playwright=require(process.env.TMS_PLAYWRIGHT || 'playwright');
(async()=>{
 const browser=await playwright[process.env.TMS_TEST_ENGINE || 'chromium'].launch({headless:true});
 const page=await browser.newPage({viewport:{width:1360,height:1000}});
 const url=process.env.TMS_TEST_URL || 'http://127.0.0.1:8766';
 const errors=[];
 if(process.env.TMS_SUPABASE_UMD) await page.route('https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2',r=>r.fulfill({path:process.env.TMS_SUPABASE_UMD,contentType:'text/javascript'}));
 await page.route('**/*',r=>{const requested=r.request().url();return requested.startsWith(url+'/') ? r.continue() : requested==='https://cdn.jsdelivr.net/npm/@supabase/supabase-js@2' ? r.fallback() : r.abort();});
 page.on('pageerror',error=>errors.push(error.message));
 try {
  await page.goto(url,{waitUntil:'load'});
  await page.waitForFunction(()=>window.TMSCalendarReports && window.TMSAuditCore);
  const bytes=await page.evaluate(()=>{
   const user={id:'11111111-1111-4111-8111-111111111111',email:'route-test@example.invalid'};
   APP.currentUserProfile={userId:user.id,email:user.email,nombre:'Prueba',rol:'Admin',activo:true};
   APP.userProfiles=[APP.currentUserProfile];
   mostrarApp(user);
   window.guardarEnSupabase=async()=>{};
   const plan={clienteId:'C1',clienteNombre:'Hotel Costa',pedidoCliente:'0001',lineaPedidoCliente:'01',articulo:'A-01',descripcionArticulo:'Copa antigua',cantidadSolicitada:10,cantidadSolicitadaOriginal:10,cantidadPendienteServir:10,cantidadPendiente:10,cantidadFacturada:0,entregaSap:{pendiente:10,entregada:0},montoPlanificado:1000,rutaNombre:'NORTE',zona:'NORTE',fechaPlanificada:'30/11/2026',camionAsignado:'CAMION 1'};
   Object.assign(APP,{planLoaded:true,planFecha:'30/11/2026',lineItems:[plan,{...plan,articulo:'A-02',lineaPedidoCliente:'02'}],controlLineItems:[],controlLoaded:false});
   APP.planLineItems=APP.lineItems.map(row=>({...row}));
   TMSAuditCore.rebuildDerivedState();
   const ws=XLSX.utils.aoa_to_sheet([
    ['Cliente','Nombre Comercial','Pedido de cliente','Posición de pedido de cliente','Producto','Producto descripción','Cantidad solicitada','Cantidad pendiente de servir','Cantidad entregada','Importe confirmado no entregado'],
    ['C1','Hotel Costa','0001','01','A-01','Copa actualizada',10,7,3,700]
   ]);
   const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'01.12.2026');
   return Array.from(new Uint8Array(XLSX.write(wb,{type:'array',bookType:'xlsx'})));
  });
  await page.locator('#ctrlFile').setInputFiles({name:'Control 01.12.2026.xlsx',mimeType:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',buffer:Buffer.from(bytes)});
  await page.waitForFunction(()=>APP.controlLoaded && APP.lineItems[0].controlEntrega?.delivered === 3);
  assert.equal(await page.evaluate(()=>APP.rutas['30/11/2026']['CAMION 1'][0].routePartial),true);
  await page.evaluate(()=>abrirDespachoCalendario('30/11/2026','CAMION 1',0));
  const detail=page.locator('#calendarDispatchDialog');
  assert.match(await detail.innerText(),/Entregado parcial/);
  assert.match(await detail.innerText(),/Antes: 10/);
  assert.match(await detail.innerText(),/No figura en el control/);
  await detail.locator('[data-calendar-report]').click();
  const report=page.locator('#calendarReportDialog');
  assert.match(await report.innerText(),/Entregado según SAP/);
  assert.match(await report.innerText(),/Pendiente de servir/);
  const dl=page.waitForEvent('download');await report.locator('[data-exec-format="xlsx"]').click();
  const downloaded=await dl;
  const raw=await fs.readFile(await downloaded.path());
  const rows=await page.evaluate(bytes=>{const w=XLSX.read(new Uint8Array(bytes),{type:'array'});return XLSX.utils.sheet_to_json(w.Sheets.Pedidos,{range:4,defval:''});},[...raw]);
  assert.equal(rows[0]['Entregado según SAP'],3);
  assert.equal(rows[0]['Pendiente de servir'],7);
  assert.equal(rows[1]['Entregado según SAP'],'');
  assert.match(rows[1]['Estado del control'],/Por verificar/);
  const dlPdf=page.waitForEvent('download');await report.locator('[data-exec-format="pdf"]').click();
  const pdf=await dlPdf;
  assert.ok((await fs.readFile(await pdf.path())).subarray(0,5).equals(Buffer.from('%PDF-')));
  assert.deepEqual(errors,[]);
 } catch(error) { console.error(errors); throw error; } finally {await browser.close();}
})().catch(error=>{console.error(error);process.exitCode=1;});
