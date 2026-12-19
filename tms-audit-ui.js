(function(root){
  'use strict';
  const CURRENT_YEAR=new Date().getFullYear();
  function stripAccents(value) {
    return String(value || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  }

  function normKey(value) {
    return stripAccents(value).toLowerCase().replace(/[^a-z0-9]+/g, '');
  }

  function text(value) {
    return String(value == null ? '' : value).trim();
  }

  function num(value) {
    if (typeof value === 'number') return Number.isFinite(value) ? value : 0;
    let raw = String(value ?? '').trim().replace(/[^0-9,.-]/g, '');
    if (raw.includes(',') && raw.includes('.')) {
      raw = raw.lastIndexOf(',') > raw.lastIndexOf('.') ? raw.replace(/\./g, '').replace(',', '.') : raw.replace(/,/g, '');
    } else if (raw.includes(',')) {
      raw = /^-?\d{1,3}(,\d{3})+$/.test(raw) ? raw.replace(/,/g, '') : raw.replace(',', '.');
    }
    const parsed = Number(raw);
    return Number.isFinite(parsed) ? parsed : 0;
  }

  function parseImportBulkDate(value) {
    const raw = text(value).replace(/\.$/, '');
    if (!raw || raw === '-') return '';
    const slash = raw.match(/^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{2,4})$/);
    if (slash) {
      const year = slash[3].length === 2 ? '20' + slash[3] : slash[3];
      return `${year}-${String(slash[2]).padStart(2, '0')}-${String(slash[1]).padStart(2, '0')}`;
    }
    const monthMap = {
      ene: 1, enero: 1, jan: 1,
      feb: 2, febrero: 2,
      mar: 3, marzo: 3,
      abr: 4, abril: 4, apr: 4,
      may: 5, mayo: 5,
      jun: 6, junio: 6,
      jul: 7, julio: 7,
      ago: 8, agosto: 8, aug: 8,
      sep: 9, sept: 9, septiembre: 9,
      oct: 10, octubre: 10,
      nov: 11, noviembre: 11,
      dic: 12, diciembre: 12, dec: 12
    };
    const monthText = stripAccents(raw.toLowerCase()).match(/^(\d{1,2})\s*[-/ ]\s*([a-z]+)(?:\s*[-/ ]\s*(\d{2,4}))?$/);
    if (monthText) {
      const month = monthMap[monthText[2]];
      if (!month) return raw;
      const year = monthText[3] ? (monthText[3].length === 2 ? '20' + monthText[3] : monthText[3]) : String(CURRENT_YEAR);
      return `${year}-${String(month).padStart(2, '0')}-${String(monthText[1]).padStart(2, '0')}`;
    }
    return raw;
  }

  function normalizeTransitMaterial(raw) {
    const codigoMaterial = text(raw.codigoMaterial || raw.material || raw.articulo);
    const cantidad = num(raw.cantidad);
    if (!codigoMaterial || cantidad <= 0) return null;
    const factura = text(raw.factura);
    const eta = parseImportBulkDate(raw.eta);
    const importMatch = null; // Factura y ETA se gestionan directamente en Materiales en tránsito.
    return {
      id: 'tm-' + (typeof crypto!=='undefined' && crypto.randomUUID ? crypto.randomUUID() : Date.now().toString(36)+'-'+Math.random().toString(36).slice(2)),
      factura,
      eta: eta || (importMatch && importMatch.eta) || '',
      codigoMaterial,
      descripcion: text(raw.descripcion),
      cantidad,
      cliente: text(raw.cliente),
      importacionId: importMatch ? importMatch.id : '',
      createdAt: new Date().toISOString(),
      updatedAt: new Date().toISOString()
    };
  }

  function transitPackingHeader(matrix) {
    const fields={code:['articulo','article','itemcode','referencia'],description:['nombre','descripcion','description'],quantity:['cantidad','quantity','qty'],box:['cajasid','boxid','packageid'],client:['cliente','customer']};
    for(let row=0;row<Math.min(matrix.length,60);row++){
      const labels=matrix[row].map(normKey),mapping={};
      for(const [key,aliases] of Object.entries(fields)){
        const index=labels.findIndex(label=>aliases.includes(label));
        if(index>=0)mapping[key]=index;
      }
      if(['code','description','quantity','box'].every(key=>mapping[key]!==undefined))return {row,mapping};
    }
    return null;
  }

  function parseTransitPackingRows(matrix,header,defaults,source,XLSX) {
    const preamble=matrix.slice(0,header.row);
    const invoices=[...new Set(preamble.flat().flatMap(value=>text(value).toUpperCase().match(/\bESF\d+-\d+-\d{4}\b/g)||[]))];
    if(invoices.length>1)throw Error('El packing list contiene más de una factura en el encabezado. Carga un archivo por factura.');
    const manual=text(defaults.factura).toUpperCase(),invoice=invoices[0]||manual;
    if(!invoice)throw Error('No encontré el número de factura en el packing list. Indícalo en el formulario.');
    if(invoices.length&&manual&&normKey(manual)!==normKey(invoice))throw Error('La factura del formulario no coincide con la del packing list.');
    const rawEtas=preamble.flatMap(row=>row.flatMap((val,index)=>['eta','llegadaestimada','estimatedarrival'].includes(normKey(val))&&text(row[index+1])?[row[index+1]]:[]));
    const etas=[...new Set(rawEtas.map(value=>{
      if(typeof value==='number'){
        const d=XLSX.SSF.parse_date_code(value,{date1904:!!source.date1904});
        if(!d)throw Error('La ETA del packing list no es válida.');
        return `${d.y}-${String(d.m).padStart(2,'0')}-${String(d.d).padStart(2,'0')}`;
      }
      return parseImportBulkDate(value);
    }).filter(Boolean))];
    if(etas.length>1)throw Error('El packing list contiene más de una ETA.');
    const eta=etas[0]||parseImportBulkDate(defaults.eta)||'';
    if(eta){const d=new Date(eta+'T12:00:00Z');if(!/^\d{4}-\d{2}-\d{2}$/.test(eta)||!Number.isFinite(d.getTime())||d.toISOString().slice(0,10)!==eta)throw Error('La ETA del packing list no es válida.');}
    if(etas[0]&&defaults.eta&&parseImportBulkDate(defaults.eta)!==etas[0])throw Error('La ETA del formulario no coincide con la del packing list.');
    const map=header.mapping,group=new Map(),countries=new Set();
    let lines=0;
    for(let i=header.row+1;i<matrix.length;i++){
      const row=matrix[i]||[],get=key=>row[map[key]], raw=get('code'),code=text(raw),qty=get('quantity'),box=text(get('box')),description=text(get('description'));
      if(/^(articulo|article|itemcode|referencia)$/.test(normKey(code))&&/^(cantidad|quantity|qty)$/.test(normKey(qty)))continue;
      if(!code&&/^(?:(?:sub)?total(?:\s|$)|grand total(?:\s|$))/i.test(box||text(row.find(value=>text(value)))))continue;
      if(!code&&!text(qty)&&!box&&(!description||/^incoterm\b/i.test(description)))continue;
      const where=`Hoja ${source.sheet}, fila ${i+1}`;
      if(!code || (typeof raw==='number'&&!Number.isSafeInteger(raw)))throw Error(`${where}: falta un código de artículo válido.`);
      if(!text(qty)|| (typeof qty!=='number'&&!/^[+]?(?:\d+(?:[.,]\d+)?|\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d{1,3}(?:\.\d{3})+(?:,\d+)?)$/.test(text(qty))))throw Error(`${where}: falta una cantidad válida.`);
      const value=num(qty);
      if(!Number.isFinite(value)||value<=0||value>Number.MAX_SAFE_INTEGER)throw Error(`${where}: la cantidad debe ser mayor que cero.`);
      // CLIENTE is the receiving Alvarez entity here, not the assigned final customer.
      // PAIS is the item's origin, not the destination.
      const company=normKey(get('client'));
      if(company==='alvarezjamaica')countries.add('JM');
      if(company==='alvarezdominicana')countries.add('DO');
      const key=code.toUpperCase(),prior=group.get(key);
      if(prior){prior.cantidad=Math.round((prior.cantidad+value)*1e10)/1e10;prior.packingList.lineas++;}
      else{const material=normalizeTransitMaterial({factura:invoice,eta,codigoMaterial:code,descripcion:description,cantidad:value,cliente:defaults.cliente});material.packingList={lineas:1};group.set(key,material);}
      lines++;
    }
    if(countries.size>1)throw Error('El packing list mezcla destinos de Jamaica y República Dominicana.');
    const country=[...countries][0];
    if(country && defaults.country && country!==defaults.country)throw Error(`Este packing list corresponde a ${country==='JM'?'Jamaica':'República Dominicana'}. Cambia de país antes de cargarlo.`);
    if(!lines)throw Error('No encontré líneas de materiales en el packing list.');
    return [...group.values()];
  }

  function checkTransitPackingOverlap(existing, incoming) {
    const keys=new Map(existing.map(row=>[normKey(row.factura),{packing:false}]));
    existing.forEach(row=>{if(row.packingList)keys.set(normKey(row.factura),{packing:true});});
    for(const row of incoming){
      const prior=keys.get(normKey(row.factura));
      if(prior&&(row.packingList||prior.packing))throw Error(`La factura ${row.factura} ya está cargada. Revisa su ficha para no contar los materiales dos veces.`);
    }
  }

  function transitPackingPrompt(rows,country) {
    const count=rows.reduce((sum,row)=>sum+row.packingList.lineas,0),total=rows.reduce((sum,row)=>sum+row.cantidad,0);
    return `Packing list · ${country}\nFactura: ${rows[0].factura}\n${count} líneas del archivo · ${rows.length} referencias · ${total.toLocaleString('es-DO')} unidades\nETA: ${rows[0].eta||'Sin ETA'}\n\n¿Confirmas la importación?`;
  }
  async function read(file,defaults,XLSX) {
    if(!/\.(xlsx|xls|xml|csv)$/i.test(file.name||''))return null;
    const wb=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:false,cellNF:true,raw:true});
    const packings=[];
    let entry=false;
    for(const name of wb.SheetNames){
      const sheet=wb.Sheets[name],matrix=XLSX.utils.sheet_to_json(sheet,{header:1,defval:'',raw:true,range:0});
      if(matrix.slice(0,60).some(row=>row.map(normKey).includes('codigoclientedelproducto')&&row.map(normKey).includes('cantidadsolicitada')))entry=true;
      const header=transitPackingHeader(matrix);
      if(!header)continue;
      for(let row=header.row+1;row<matrix.length;row++){
        const column=header.mapping.code,value=matrix[row]?.[column],cell=sheet[XLSX.utils.encode_cell({r:row,c:column})];
        if(Number.isSafeInteger(value)&&/^0{2,}$/.test(cell?.z||''))matrix[row][column]=String(value).padStart(cell.z.length,'0');
      }
      packings.push({matrix,header,source:{sheet:name,date1904:wb.Workbook?.WBProps?.date1904}});
    }
    if(!packings.length)return null;
    if(packings.length!==1||entry)throw Error('Carga un solo packing list por archivo, sin mezclarlo con planillas de entrada.');
    const p=packings[0];return parseTransitPackingRows(p.matrix,p.header,defaults,p.source,XLSX);
  }
  const api=Object.freeze({read,checkOverlap:checkTransitPackingOverlap,prompt:transitPackingPrompt});
  if(typeof module==='object'&&module.exports)module.exports=api;
  else root.TMSTransitPacking=api;
})(globalThis);

/* TMS audit interface */
(function () {
  'use strict';
  const D = window.TMSDomain;
  const core = () => window.TMSAuditCore;
  const escape = value => String(value ?? '').replace(/[&<>"']/g, char => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[char]));
  const money = (value, currency = 'USD') => value === null || value === undefined ? 'Pendiente' : new Intl.NumberFormat('es-DO', { style: 'currency', currency, maximumFractionDigits: 2 }).format(value);
  const localDate = () => { const d = new Date(); return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`; };
  const settings = () => (APP.costSettings = APP.costSettings || {});
  function can(module, action = 'editar') { return core() && core().hasPermission(module, action); }
  function save(label) {
    window.scheduleAutoSave();
    toast(label);
  }
  function toast(message) {
    let el = document.getElementById('auditToast');
    if (!el) { el = document.createElement('div'); el.id = 'auditToast'; el.setAttribute('role', 'status'); document.body.appendChild(el); }
    el.textContent = message; el.classList.add('visible');
    clearTimeout(window._auditToastTimer); window._auditToastTimer = setTimeout(() => el.classList.remove('visible'), 4000);
  }
  function refresh() {
    window.renderMaterialesTransito(); window.renderCalendario(); window.renderComercial(); window.actualizarDashboard();
  }
  const jt=()=>window.TMSJamaicaTransit;
  let market='DO';
  const countryCtx=()=>window.TMSCountryContext;
  const jmUi={tab:'active',query:''};
  const isJm=()=>market==='JM'&&jt()?.allowed()&&countryCtx()?.get()!=='MX';
  const isMx=()=>countryCtx()?.get()==='MX';
  const transitRows=()=>isMx()?[]:market==='JM'?(jt()?.snapshot()?.rows||[]):(APP.transitMaterials||[]);
  const matchesInvoice=(row,invoice)=>D.invoiceKey(row)===D.invoiceKey({factura:invoice});
  const revision=()=>isJm()?jt().snapshot()?.revision:null;
  const editTransit=()=>!isMx()&&can('materialesTransito')&&(market!=='JM'||(isJm()&&!jt().busy()&&!!jt().snapshot()));
  async function updateTransit(next,label,expected,origin){
    if(isMx()||origin!==market||(!isJm()&&origin==='JM'))throw Error('Cambió el país de la vista. Abre la factura de nuevo.');
    if(isJm()){await jt().write(next,expected);transitView();toast(label);}
    else{core().pushUndoState(label);APP.transitMaterials=next;refresh();save(label);}
  }
  async function loadJm(){
    const pending=jt().load();transitView();
    try{await pending;}catch(error){toast(error.message);}finally{transitView();}
  }
  const packing=()=>window.TMSTransitPacking;
  const transitDefaults=country=>Object.fromEntries([...Object.entries({factura:'transitFactura',eta:'transitEta',cliente:'transitCliente'}).map(([key,id])=>[key,document.getElementById(id).value.trim()]),['country',country]]);
  async function readTransitFile(file,defaults){
    // The original parser remains the source of truth for invoices and entry sheets.
    const items=packing()?await packing().read(file,defaults,XLSX):null;
    return items||core().parseTransitMaterialsFile(file,defaults);
  }

  let rdImportBusy=false;
  async function importRd(){
    if(market!=='DO'||['JM','MX'].includes(countryCtx()?.get())||!can('materialesTransito','importar')||rdImportBusy)return;
    const file=document.getElementById('transitFile').files?.[0];
    if(!file)return toast('Selecciona una factura, planilla o packing list.');
    const defaults=transitDefaults('DO'),status=document.getElementById('transitStatus');
    rdImportBusy=true;
    if(status)status.textContent='Procesando archivo…';
    try{
      const rows=await readTransitFile(file,defaults);
      if(!rows.length)throw Error('No encontré referencias y cantidades en el archivo.');
      if(market!=='DO'||['JM','MX'].includes(countryCtx()?.get())||!can('materialesTransito','importar'))throw Error('Cambió el país o tu acceso. Selecciona el archivo de nuevo.');
      const existing=transitRows();
      packing()?.checkOverlap(existing,rows);
      if(rows[0].packingList&&!confirm(packing().prompt(rows,'República Dominicana')))return;
      const identity=core().transitMaterialIdentity,next=[...existing],indices=new Map();
      next.forEach((row,i)=>{if(!indices.has(identity(row)))indices.set(identity(row),i);});
      let created=0,updated=0;
      for(const row of rows){
        const key=identity(row),i=indices.get(key);
        if(i!==undefined){const prior=next[i];next[i]={...prior,...row,id:prior.id||row.id,createdAt:prior.createdAt||row.createdAt};updated++;}
        else {indices.set(key,next.length);next.push(row);created++;}
      }
      core().pushUndoState('importar materiales en tránsito');
      APP.transitMaterials=next;
      window.construirQueueSemana();
      window.renderMaterialesTransito();
      window.renderCalendario();
      const missing=rows.filter(row=>!row.eta).length;
      save(`${created} nuevas · ${updated} actualizadas${missing?' · '+missing+' sin ETA':''}.`);
    }catch(error){if(status)status.textContent=error.message;toast(error.message);}
    finally{rdImportBusy=false;if(status?.textContent==='Procesando archivo…')status.textContent='';}
  }

  async function importJm(){
    if(!isJm()||!can('materialesTransito','importar')||!jt().snapshot()||jt().busy())return;
    const expected=revision(),file=document.getElementById('transitFile').files?.[0];
    if(!file)return toast('Selecciona una factura, planilla o packing list para Jamaica.');
    const defaults=transitDefaults('JM');
    const status=document.getElementById('transitStatus');
    try{
      const rows=await readTransitFile(file,defaults);
      if(!rows.length||rows.some(row=>!row.factura))throw Error('Cada línea de Jamaica necesita factura, referencia y cantidad.');
      if(!isJm()||expected!==revision())throw Error('Cambió el país o la información de Jamaica. Selecciona el archivo nuevamente.');
      packing()?.checkOverlap(transitRows(),rows);
      const identity=core().transitMaterialIdentity, merged=new Map(transitRows().map(r=>[identity(r),r])),seen=new Set();
      for(const row of rows){
        const key=identity(row),prior=merged.get(key);
        if(seen.has(key))throw Error('Hay líneas repetidas en la factura. Revisa las cantidades antes de cargar.');
        if(!prior&&transitRows().some(r=>matchesInvoice(r,row.factura)&&!D.activeTransit(r)))throw Error('La factura '+row.factura+' ya fue recibida. Revisa su ficha antes de añadir líneas.');
        if(prior&&!D.activeTransit(prior))throw Error('La factura '+row.factura+' ya fue recibida. No se cambió su cantidad.');
        seen.add(key);
        merged.set(key,{...prior,...row,pais:'JM',id:prior?.id||row.id,createdAt:prior?.createdAt||row.createdAt});
      }
      if(!confirm(rows[0].packingList?packing().prompt(rows,'Jamaica'):'¿Importar '+rows.length+' líneas en Jamaica? No se cambiarán las facturas de RD.'))return;
      await updateTransit([...merged.values()],rows.length+' líneas guardadas en Jamaica.',expected,'JM');
    }catch(error){if(status)status.textContent=error.message;toast(error.message);}
  }
  function exportJm(){
    if(!isJm()||!jt().snapshot())return;
    const rows=transitRows().map(r=>({País:'Jamaica',Factura:r.factura,Referencia:r.codigoMaterial,Descripción:r.descripcion,Cantidad:r.cantidad,Cliente:r.cliente,ETA:r.eta,Estado:{active:'En tránsito',received:'Recibido',accounted:'Contabilizado'}[D.transitState(r)],Recepción:r.receivedAt||'','Recibido por':r.receivedBy||'','Contabilización SAP':r.accountedAt||'','Contabilizado por':r.accountedBy||'',Nota:r.invoiceNote||''}));
    const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(rows),'Jamaica');XLSX.writeFile(wb,'Materiales_en_transito_Jamaica.xlsx');
  }
  function transitActive(){
    return !document.body?.classList?.contains('module-home')&&!!document.getElementById('materialesTransito')?.classList?.contains?.('active');
  }
  function loadJmIfVisible(){
    if(!transitActive()||!isJm()||jt().snapshot()||jt().busy()||jt().error())return;
    void loadJm();
  }
  window.addEventListener('tms-country-context-changed',()=>{
    if(transitActive())transitView();
    else if(!countryCtx()?.allowed())market='DO';
  });
  function transitView() {
    const mount = document.getElementById('materialesTransitoMount');
    if (!mount || isMx()) return;
    if(countryCtx())market=countryCtx().get();
    if(market==='JM'&&!jt()?.allowed())market='DO';
    const jm=isJm(), state=jm?jt().snapshot():null;
    const mxTab=countryCtx()?.allowedFor?.('MX')?'<button type="button" class="country-tab" data-audit="transit-market" data-value="MX" aria-label="México" aria-pressed="false"><span class="country-dot mx" aria-hidden="true"></span> <span class="calendar-market-long">México</span><span class="calendar-market-short" aria-hidden="true">México</span> <small>MX</small></button>':'';
    const switcher=jt()?.allowed()?'<div class="country-tabs mx-calendar-markets" role="group" aria-label="País de materiales en tránsito"><button type="button" class="country-tab" data-audit="transit-market" data-value="JM" aria-label="Jamaica" aria-pressed="'+jm+'"><span class="country-dot jm" aria-hidden="true"></span> <span class="calendar-market-long">Jamaica</span><span class="calendar-market-short" aria-hidden="true">Jamaica</span> <small>JM</small></button><button type="button" class="country-tab" data-audit="transit-market" data-value="DO" aria-label="República Dominicana" aria-pressed="'+!jm+'"><span class="country-dot rd" aria-hidden="true"></span> <span class="calendar-market-long">República Dominicana</span><span class="calendar-market-short" aria-hidden="true">RD</span> <small>RD</small></button>'+mxTab+'</div>':'';
    mount.toggleAttribute('data-jm-transit',jm);
    if(jm&&(jt().busy()||!state)){
      mount.innerHTML=switcher+'<p role="status">'+escape(jt().busy()?'Cargando materiales de Jamaica…':jt().error()||'No se han cargado los materiales.')+'</p><button type="button" class="btn btn-outline" data-audit="reload-jm-transit" '+(jt().busy()?'disabled':'')+'>Actualizar</button>';
      loadJmIfVisible();
      return;
    }
    const query = String(jm?jmUi.query:APP.auditTransitSearch||'').toLowerCase();
    const selectedTab=jm?jmUi.tab:APP.auditTransitTab;
    const tab = ['active','received','accounted'].includes(selectedTab) ? selectedTab : 'active';
    const received = tab === 'received', accounted = tab === 'accounted';
    const all = transitRows();
    const filtered = all.filter(row => D.transitState(row) === tab && (!query || [row.factura, row.codigoMaterial, row.descripcion, row.cliente].some(value => String(value || '').toLowerCase().includes(query))));
    const invoices = new Map();
    filtered.forEach(row => {
      const id = row.factura ? D.invoiceKey(row) : `unidentified-${row.id}`;
      if (!invoices.has(id)) invoices.set(id, { invoice: row.factura || '', rows: [] });
      invoices.get(id).rows.push(row);
    });
    mount.innerHTML = switcher+`<div class="audit-module-head"><div><p class="audit-eyebrow">Disponibilidad futura</p><h2>Materiales en tránsito</h2><p>Facturas, referencias y llegada estimada en un solo lugar.</p></div><div class="audit-actions">${jm?'<button type="button" class="btn btn-outline" data-audit="reload-jm-transit">Actualizar Jamaica</button>':''}<button class="btn btn-outline" ${jm?'data-audit="export-jm-transit"':'onclick="exportarMaterialesTransitoExcel()"'}>Exportar Excel</button></div></div>
      ${can('materialesTransito') || can('materialesTransito','importar') ? `<section class="card"><div class="card-title">Importar materiales en tránsito</div><div class="audit-form-grid">
      <label>Factura<input id="transitFactura" placeholder="Si el archivo no la incluye" class="form-control"></label>
      <label>Llegada estimada<input id="transitEta" type="date" class="form-control"></label>
      <label>Cliente asignado, si aplica<input id="transitCliente" placeholder="Código o nombre exacto" class="form-control"></label>
      <label>Factura, planilla o packing list<input id="transitFile" type="file" accept=".xlsx,.xls,.xml,.csv,.txt,.pdf" class="form-control"></label></div>
      <p class="audit-caption">Para packing list, usa Excel. Se lee la factura y la ETA cuando figuran en el archivo; si falta la ETA, puedes indicarla aquí.</p><div class="audit-actions"><button class="btn btn-primary" ${jm?'data-audit="import-jm-transit"':'onclick="importarMaterialesTransito()"'}>Importar materiales</button><span id="transitStatus" role="status"></span></div></section>` : ''}
      <div class="audit-stat-grid"><article><span>Facturas en tránsito</span><strong>${new Set(all.filter(D.activeTransit).map(D.invoiceKey).filter(Boolean)).size}</strong></article><article><span>Referencias en tránsito</span><strong>${new Set(all.filter(D.activeTransit).map(row=>D.key(row.codigoMaterial))).size}</strong></article><article><span>Recibidas · pendientes de contabilizar</span><strong>${new Set(all.filter(row=>D.transitState(row)==='received').map(D.invoiceKey).filter(Boolean)).size}</strong></article><article><span>Facturas contabilizadas</span><strong>${new Set(all.filter(row=>D.transitState(row)==='accounted').map(D.invoiceKey).filter(Boolean)).size}</strong></article></div>
      <div class="audit-toolbar"><div class="audit-tabs"><button data-audit="transit-tab" data-value="active" aria-pressed="${tab==='active'}">En tránsito</button><button data-audit="transit-tab" data-value="received" aria-pressed="${received}">Recibido</button><button data-audit="transit-tab" data-value="accounted" aria-pressed="${accounted}">Contabilizado</button></div><label class="audit-search">Buscar<input id="auditTransitSearch" type="search" value="${escape(query)}" placeholder="Factura, referencia o cliente"></label></div>
      <div class="audit-invoices">${[...invoices.entries()].map(([id, group]) => {
        const dates = [...new Set(group.rows.map(row=>row.eta).filter(Boolean))].sort();
        const receipt = group.rows.find(row=>row.receivedAt);
        const accounting = group.rows.find(row=>row.accountedAt);
        const note = group.rows.find(row=>row.invoiceNote)?.invoiceNote || '';
        const noteInfo = group.rows.find(row=>row.invoiceNote)?.invoiceNoteAt || '';
        return `<article class="card audit-invoice"><header><div><span class="audit-eyebrow">${accounted ? 'Contabilizado en SAP' : received ? 'Recibido · pendiente de contabilizar' : 'Factura de importación'}</span><h3>${escape(group.invoice || 'Factura sin identificar')}</h3><p>${group.rows.length} líneas · ${accounted ? `Contabilización SAP: ${escape((accounting?.accountedAt || '').slice(0,10) || 'fecha no registrada')}` : received ? `Recepción: ${escape((receipt?.receivedAt || '').slice(0,10) || 'fecha no registrada')}` : `ETA ${escape(dates.join(' / ') || 'por confirmar')}`}</p></div>${can('materialesTransito') && group.invoice ? `<div class="audit-invoice-actions">${!received&&!accounted?`<button class="btn btn-outline" data-audit="edit-invoice-eta" data-invoice="${escape(group.invoice)}">Editar ETA</button>`:''}${received ? `<button class="btn btn-outline" data-audit="edit-invoice-note" data-invoice="${escape(group.invoice)}">${note ? 'Editar nota' : 'Agregar nota'}</button>` : ''}${accounted ? `<button class="btn btn-outline" data-audit="account-invoice" data-invoice="${escape(group.invoice)}" data-value="revert">Quitar marca de contabilización</button>` : `${received ? `<button class="btn btn-primary" data-audit="account-invoice" data-invoice="${escape(group.invoice)}" data-value="account">Marcar contabilizada en SAP</button>` : ''}<button class="btn ${received ? 'btn-outline' : 'btn-primary'}" data-audit="receive-invoice" data-invoice="${escape(group.invoice)}" data-value="${received ? 'reopen' : 'receive'}">${received ? 'Volver a tránsito' : 'Marcar factura recibida'}</button>`}</div>` : ''}</header>
          ${note ? `<div class="audit-invoice-note"><strong>Nota de la factura</strong><p>${escape(note).replace(/\n/g, '<br>')}</p>${noteInfo ? `<small>Actualizada: ${escape(noteInfo.slice(0,10))}</small>` : ''}</div>` : ''}<details><summary>Ver materiales</summary><div class="table-wrap"><table class="data-table"><thead><tr><th>Referencia</th><th>Descripción</th><th>Cantidad</th><th>Cliente</th><th>ETA</th></tr></thead><tbody>${group.rows.map(row=>`<tr><td>${escape(row.codigoMaterial)}</td><td>${escape(row.descripcion)}</td><td>${Number(row.cantidad).toLocaleString('es-DO')}</td><td>${escape(row.cliente || 'Sin asignación exclusiva')}</td><td>${escape(row.eta || 'Pendiente')}</td></tr>`).join('')}</tbody></table></div></details>${receipt ? `<small>Recepción: ${escape(receipt.receivedAt.slice(0,10))} · ${escape(receipt.receivedBy || 'usuario autorizado')}</small>` : ''}${accounted ? `<small>Contabilización de la factura en SAP: ${escape((accounting?.accountedAt || '').slice(0,10) || 'fecha no registrada')} · ${escape(accounting?.accountedBy || 'usuario autorizado')}</small>` : ''}</article>`;
      }).join('') || `<div class="audit-empty">${accounted ? 'Todavía no hay facturas contabilizadas.' : received ? 'Todavía no hay facturas recibidas pendientes de contabilizar.' : 'No hay facturas activas para esta búsqueda.'}</div>`}</div>`;
  }
  window.renderMaterialesTransito = transitView;
  window.importarMaterialesTransito = importRd;

  function openInvoiceEtaEditor(invoice, restoredValue) {
    if(!editTransit())return toast('Tu perfil no puede editar la ETA.');
    const origin=market,expected=revision(),dialogId=isJm()?'jmTransitEtaDialog':'transitEtaDialog';
    const rows=()=>transitRows().filter(row=>matchesInvoice(row,invoice));
    const materials=rows();
    if(!materials.length || !materials.some(D.activeTransit))return toast('Selecciona una factura en tránsito.');
    document.getElementById(dialogId)?.remove();
    const modal=document.createElement('dialog');modal.id=dialogId;modal.className='calendar-dispatch-dialog audit-eta-dialog';modal.dataset.invoice=invoice;modal.setAttribute('aria-labelledby','transitEtaTitle');
    const original=JSON.stringify(materials.map(row=>[row.id,row.eta||''])),dates=[...new Set(materials.map(row=>row.eta||''))];
    modal.innerHTML=`<form id="transitEtaForm"><h2 id="transitEtaTitle">Editar ETA</h2><p>Factura <strong>${escape(invoice)}</strong> · ${materials.length} líneas</p><label for="transitInvoiceEta">Nueva llegada estimada<input id="transitInvoiceEta" class="form-control" type="date" required></label><p>La fecha se aplicará a todos los materiales de esta factura.</p><p id="transitEtaError" role="alert" hidden></p><div class="modal-actions"><button type="button" class="btn btn-outline" data-eta-cancel>Cancelar</button><button type="submit" class="btn btn-primary">Guardar ETA</button></div></form>`;
    document.body.appendChild(modal);const input=modal.querySelector('#transitInvoiceEta');input.value=restoredValue??(dates.length===1?dates[0]:'');
    modal.addEventListener('close',()=>modal.remove());
    modal.querySelector('[data-eta-cancel]').onclick=()=>{modal.close();modal.remove();if(origin==='DO')window.scheduleAutoSave();};
    modal.querySelector('form').onsubmit=async event=>{
      event.preventDefault();
      try{
        if(!can('materialesTransito'))throw new Error('Tu perfil no puede editar la ETA.');
        if(JSON.stringify(rows().map(row=>[row.id,row.eta||'']))!==original)throw new Error('La factura cambió en otra sesión. Cierra y vuelve a abrir el editor para revisar la ETA actual.');
        const all=transitRows(),next=D.updateInvoiceEta(all,invoice,input.value,(APP.currentUserProfile||{}).email||'Administrador',new Date().toISOString());
        if(next.some((row,index)=>row!==all[index]))await updateTransit(next,'ETA actualizada para todos los materiales de la factura.',expected,origin);
        modal.close();modal.remove();
      }catch(error){const message=modal.querySelector('#transitEtaError');message.textContent=error.message;message.hidden=false;}
    };
    modal.showModal();input.focus();
  }
  window.TMSTransitEtaEditor={open:(...args)=>{if(!isJm())openInvoiceEtaEditor(...args);}};

  function openInvoiceNoteEditor(invoice, restoredValue) {
    if (!editTransit()) return toast('Tu perfil no puede editar notas.');
    const origin=market,expected=revision(),dialogId=isJm()?'jmTransitNoteDialog':'transitNoteDialog';
    const rows=()=>transitRows().filter(row=>matchesInvoice(row,invoice));
    const materials = rows();
    if (!materials.some(row => D.transitState(row) === 'received')) return toast('Selecciona una factura recibida pendiente de contabilizar.');
    const original = JSON.stringify(materials.map(row => [row.id, row.invoiceNote || '', D.transitState(row)]));
    document.getElementById(dialogId)?.remove();
    const modal = document.createElement('dialog'); modal.id=dialogId; modal.className='calendar-dispatch-dialog audit-eta-dialog'; modal.dataset.invoice=invoice;
    modal.innerHTML = `<form><h2>Nota de la factura</h2><p>Factura <strong>${escape(invoice)}</strong> · pendiente de contabilizar</p><label for="transitInvoiceNote">Observación<textarea id="transitInvoiceNote" class="form-control" rows="4" maxlength="2000" placeholder="Escribe aquí la nota de seguimiento"></textarea></label><p>La nota quedará visible en la ficha. Déjala vacía para eliminarla.</p><p role="alert" hidden></p><div class="modal-actions"><button type="button" class="btn btn-outline" data-note-cancel>Cancelar</button><button type="submit" class="btn btn-primary">Guardar nota</button></div></form>`;
    document.body.appendChild(modal); const input = modal.querySelector('textarea'); input.value = restoredValue ?? (materials.find(row=>row.invoiceNote)?.invoiceNote || '');
    modal.addEventListener('close',()=>modal.remove());
    modal.querySelector('[data-note-cancel]').onclick=()=>modal.close();
    modal.querySelector('form').onsubmit=async event=>{
      event.preventDefault();
      try {
        if (!can('materialesTransito')) throw new Error('Tu perfil no puede editar notas.');
        if (JSON.stringify(rows().map(row => [row.id, row.invoiceNote || '', D.transitState(row)])) !== original) throw new Error('La factura cambió en otra sesión. Cierra y vuelve a abrir la ficha.');
        const note=input.value.trim(), at=new Date().toISOString(), by=(APP.currentUserProfile||{}).email||'Usuario';
        if (materials.some(row => (row.invoiceNote || '') !== note)) {
          const next=transitRows().map(row=>matchesInvoice(row,invoice)?{...row,invoiceNote:note,invoiceNoteAt:note?at:'',invoiceNoteBy:note?by:''}:row);
          await updateTransit(next,'Nota de factura actualizada.',expected,origin);
        }
        modal.close(); transitView();
      } catch(error) {const message=modal.querySelector('[role="alert"]');message.textContent=error.message;message.hidden=false;}
    };
    modal.showModal(); input.focus();
  }


  window.TMSTransitNoteEditor={open:(...args)=>{if(!isJm())openInvoiceNoteEditor(...args);}};

  function billForTrip(trip) {
    const rows = (settings().actualInvoices || []).filter(row=>row.tripKey===trip.id && (trip.orderRefs || []).includes(D.key(row.customer)+'|'+D.key(row.order)));
    if (!rows.length) return null;
    if (rows.some(row=>!['DOP','USD'].includes(row.currency) || (row.currency==='USD' && !trip.fx))) return null;
    return rows.reduce((sum,row)=>sum+row.amount*(row.currency==='USD'?trip.fx:1),0);
  }
  function costRows() {
    const from = (document.getElementById('auditCostFrom') || {}).value || '';
    const to = (document.getElementById('auditCostTo') || {}).value || '';
    return D.calculateTrips(APP).filter(row=>(!from || row.date>=from)&&(!to || row.date<=to));
  }
  function preparationRows() {
    const from=(document.getElementById('auditCostFrom') || {}).value || '';
    const to=(document.getElementById('auditCostTo') || {}).value || '';
    return D.warehouseCosts(APP).filter(row=>(!from || row.date>=from)&&(!to || (row.date && row.date<=to)));
  }
  function renderCostDashboard(targetId = 'auditCostsBody') {
    const mount = document.getElementById(targetId); if (!mount) return;
    const trips = costRows();
    const complete = trips.filter(row=>row.usd!==null);
    const totalUsd = complete.reduce((sum,row)=>sum+row.usd,0);
    const executed = trips.filter(row=>row.executed);
    const prep = preparationRows();
    const prepared = prep.filter(row=>row.prepared);
    const preparationTotal = settings().preparationRateUsd===null || settings().preparationRateUsd===undefined || settings().preparationRateUsd==='' ? null : prepared.reduce((sum,row)=>sum+(row.usd || 0),0);
    const actualMissing = !settings().actualInvoices || !settings().actualInvoices.length;
    const allTrips=D.calculateTrips(APP);
    const unmatchedBills=(settings().actualInvoices || []).filter(bill=>!allTrips.some(trip=>trip.id===bill.tripKey && (trip.orderRefs || []).includes(D.key(bill.customer)+'|'+D.key(bill.order)))).length;
    mount.innerHTML = `<div class="audit-stat-grid"><article><span>Salidas programadas</span><strong>${trips.length}</strong></article><article><span>Costo previsto USD${complete.length!==trips.length ? ' · parcial' : ''}</span><strong>${money(totalUsd)}</strong></article><article><span>Salidas confirmadas</span><strong>${executed.length}</strong></article><article><span>Solicitudes preparadas</span><strong>${prepared.length}</strong></article><article><span>Preparación USD</span><strong>${money(preparationTotal)}</strong></article></div>
      <div class="audit-notice">${actualMissing ? 'Facturación real pendiente: adjunta el reporte SAP. No se utiliza una estimación como importe facturado.' : 'La comparación utiliza importes SAP vinculados a cliente, pedido, fecha de despacho, camión y salida.'} ${unmatchedBills ? unmatchedBills+' líneas facturadas sin salida/pedido coincidente; no se incluyen en la comparación.' : ''} ${trips.some(row=>!row.fx) ? 'Falta tipo de cambio para una o más fechas.' : ''}</div>
      <div class="audit-chart-wrap"><canvas id="${targetId}Chart" aria-label="Costos diarios de transporte y facturación real"></canvas></div>
      <div class="table-wrap"><table class="data-table audit-cost-table"><thead><tr><th>Fecha / salida</th><th>Ruta / clientes</th><th>Vehículo</th><th>Transporte USD</th><th>Transporte RD$</th><th>Facturado RD$</th><th>Transporte / facturado</th><th>Estado</th></tr></thead><tbody>${trips.map(row=> {
        const billed = billForTrip(row);
        return `<tr><td>${escape(row.date)}<br>${escape(row.truck)} · ${escape(row.trip)}</td><td>${escape(row.routes.join(' + '))}<br><small>${row.clients.length} clientes · ${row.requests} solicitudes</small><details><summary>Desglose</summary>${row.clients.map((client,index)=>`<p>${escape(client.name || client.code)} · ${index ? 'Adicional' : 'Base'}: ${money(client.charge)}</p>`).join('')}</details></td><td>${escape(({large:'Grande · 12 PAL',small:'Pequeño · 4 PAL',container:'Contenedor'})[row.vehicle] || 'Por configurar')}</td><td>${money(row.usd)}</td><td>${money(row.dop,'DOP')}</td><td>${money(billed,'DOP')}</td><td>${row.dop!==null&&billed>0 ? (row.dop/billed*100).toFixed(1)+'%' : billed===0 ? 'Sin facturación' : 'Pendiente'}</td><td>${row.lockedAt ? '<span class="badge badge-ok">Salida confirmada</span>' : `<span class="badge badge-outline">Previsto</span>${(can('calendario') || can('configuracion'))&&row.usd!==null ? `<button class="btn btn-outline btn-sm" data-audit="lock-trip" data-key="${escape(row.id)}">Confirmar salida y tarifa</button>` : ''}`}<small>${escape(row.issues.join(' · '))}</small></td></tr>`;
      }).join('') || '<tr><td colspan="8">Aún no hay salidas para este período. Programa pedidos desde la cola.</td></tr>'}</tbody></table></div>
      <div class="audit-caption">Tarifario CT agosto 2026 · USD. La base corresponde al destino más costoso; los demás clientes generan su adicional. Preparación: ${settings().preparationRateUsd===undefined || settings().preparationRateUsd===null || settings().preparationRateUsd==='' ? 'tarifa pendiente de validar' : money(Number(settings().preparationRateUsd))+' por solicitud única'}. ${prep.filter(row=>row.partial).length} solicitudes parcialmente preparadas.</div>`;
    const canvas = document.getElementById(targetId+'Chart');
    if (typeof Chart === 'undefined' || !canvas) return;
    window._auditCharts = window._auditCharts || {};
    if (window._auditCharts[targetId]) window._auditCharts[targetId].destroy();
    const dates = [...new Set(trips.map(row=>row.date))];
    const daily = date => trips.filter(row=>row.date===date);
    const datasets = [
      {label:'Costo transporte previsto USD',data:dates.map(date=>{const rows=daily(date);return rows.some(row=>row.usd===null)?null:rows.reduce((sum,row)=>sum+row.usd,0);}),backgroundColor:'#596cda',borderRadius:6,yAxisID:'usd'},
      {label:'Costo transporte ejecutado USD',data:dates.map(date=>{const rows=daily(date).filter(row=>row.executed);return rows.some(row=>row.usd===null)?null:rows.reduce((sum,row)=>sum+row.usd,0);}),backgroundColor:'#29a990',borderRadius:6,yAxisID:'usd'}
    ];
    if (!actualMissing) datasets.push({type:'line',label:'Facturado real RD$',data:dates.map(date=>{const values=daily(date).map(billForTrip);return values.some(value=>value===null)?null:values.reduce((a,b)=>a+b,0);}),borderColor:'#c57925',yAxisID:'dop',spanGaps:false});
    window._auditCharts[targetId] = new Chart(canvas,{type:'bar',data:{labels:dates,datasets},options:{responsive:true,maintainAspectRatio:false,plugins:{legend:{position:'bottom'}},scales:{usd:{position:'left',title:{display:true,text:'USD · transporte'},beginAtZero:true},dop:{position:'right',display:!actualMissing,title:{display:true,text:'RD$ · facturación'},grid:{drawOnChartArea:false}}}}});
  }
  function ensureDashboard() {
    const dashboard = document.getElementById('dashboard'); if (!dashboard) return;
    if (!document.getElementById('auditCostPanel')) {
      const panel = document.createElement('section');panel.className='card audit-cost-panel';panel.id='auditCostPanel';
      panel.innerHTML=`<div class="audit-module-head"><div><p class="audit-eyebrow">Control de costos</p><h2>Transporte y facturación</h2><p>De la programación a la salida real, con tarifas verificables.</p></div><button class="btn btn-outline" data-audit="export-costs">Exportar Excel</button></div><div class="audit-toolbar"><label>Desde<input type="date" id="auditCostFrom" class="form-control"></label><label>Hasta<input type="date" id="auditCostTo" class="form-control"></label></div><div id="auditCostsBody"></div>`;
      const old = document.getElementById('dashReportPanel');dashboard.insertBefore(panel,old || dashboard.firstChild);
    }
    if(!document.getElementById('auditMoreDashboard')){
      const more=document.createElement('details');more.id='auditMoreDashboard';more.className='card';more.innerHTML='<summary>Más indicadores y reportes</summary>';dashboard.appendChild(more);
      const secondary=dashboard.querySelector('.kpi-row');if(secondary)more.appendChild(secondary);
      const donut=document.getElementById('chartCamiones');if(donut)more.appendChild(donut.closest('.chart-card'));
      const report=document.getElementById('dashReportPanel');if(report)more.appendChild(report);
    }
    renderCostDashboard();
  }
  const oldDashboard = window.actualizarDashboard;
  window.actualizarDashboard = function () { oldDashboard(); ensureDashboard(); };

  function ensureConfig() {
    const config = document.getElementById('configClientes'); if (!config) return;
    const legacyCost=document.getElementById('warehouseCostInput');if(legacyCost)legacyCost.closest('.card').hidden=true;
    document.querySelectorAll('#configExtrasMount input[id^="routeCost_"]').forEach(input=>{
      input.closest('td').hidden=true;const table=input.closest('table');if(table&&table.tHead)table.tHead.rows[0].cells[2].hidden=true;
    });
    const catalog=document.querySelector('#configExtrasMount .card-title');
    if(catalog){catalog.textContent='Catálogo de rutas';const note=catalog.closest('.card').querySelector('.config-help-note');if(note)note.textContent='Configura las rutas y sus días de operación. Asigna cada cliente desde su ficha; las tarifas se definen en la configuración de costos.';}
    if (!document.getElementById('auditCreateClient')) {
      const card=document.createElement('section');card.id='auditCreateClient';card.className='card';
      card.innerHTML=`<div class="card-title">Crear cliente desde cero</div><div class="audit-form-grid"><label>Código SAP<input id="auditClientCode" class="form-control" placeholder="Código único"></label><label>Nombre<input id="auditClientName" class="form-control" placeholder="Nombre del cliente"></label></div><div class="audit-actions"><button class="btn btn-primary" data-audit="create-client">Crear y configurar ruta</button></div>`;
      const grid=config.querySelector('.config-grid');config.insertBefore(card,grid);
    }
    if (!document.getElementById('auditTariffConfig')) {
      const card=document.createElement('section');card.id='auditTariffConfig';card.className='card';config.appendChild(card);
    }
    const s=settings();
    const zones=Object.entries(D.rates).map(([id,row])=>`<option value="${id}">${escape(row.label)}</option>`).join('');
    const routes=(APP.routeConfigs || []).map(route=>route.nombre || route.zona).filter(Boolean);
    const clients=Object.values(APP.clienteConfig || {});
    document.getElementById('auditTariffConfig').innerHTML=`<div class="audit-module-head"><div><p class="audit-eyebrow">Tarifario CT · USD · Agosto 2026</p><h2>Costos de transporte y preparación</h2><p>Configura vehículos y zonas. Los importes sin confirmar permanecen pendientes.</p></div></div>
      <div class="audit-form-grid">${['CAMION 1','CAMION 2','CAMION 3'].map(truck=>`<label>${escape(truck)}<select class="form-control" data-cost-vehicle="${truck}"><option value="">Seleccionar tipo</option><option value="large">Grande · 12 paletas</option><option value="small">Pequeño · 4 paletas</option><option value="container">Contenedores</option></select></label>`).join('')}<label>Preparación por solicitud · USD<input type="number" min="0" step="0.01" id="auditPreparationRate" class="form-control" value="${escape(s.preparationRateUsd ?? '')}" placeholder="Pendiente de validar con CT"></label></div>
      <details class="audit-config-section" open><summary>Zona tarifaria de cada ruta</summary><div class="audit-form-grid">${routes.map((route,index)=>`<label>${escape(route)}<select class="form-control" data-cost-route="${index}"><option value="">Seleccionar zona tarifaria</option>${zones}</select></label>`).join('') || '<p>Crea primero las rutas en el catálogo de configuración.</p>'}</div></details>
      <details class="audit-config-section"><summary>Excepciones de paradas por cliente</summary><div class="audit-form-grid">${clients.map((client,index)=>`<label>${escape(client.nombreCliente || client.codigoCliente)}<select class="form-control" data-cost-stop="${index}"><option value="standard">Parada adicional estándar</option><option value="bahia">Bahía Príncipe La Romana</option></select></label>`).join('') || '<p>Configura los clientes para identificar excepciones.</p>'}</div></details>
      <div class="audit-actions"><button class="btn btn-primary" data-audit="save-tariffs">Guardar configuración tarifaria</button></div>
      <div class="audit-divider"></div><div class="card-title">Tipo de cambio por fecha de servicio</div><div class="audit-form-grid"><label>Fecha<input type="date" id="auditFxDate" class="form-control" value="${localDate()}"></label><label>RD$ por USD<input type="number" min="0.01" step="0.0001" id="auditFxRate" class="form-control" placeholder="Tasa aplicable al día"></label></div><div class="audit-actions"><button class="btn btn-outline" data-audit="save-fx">Guardar tipo de cambio</button></div>
      <details class="audit-config-section"><summary>Tarifas de referencia</summary><div class="table-wrap"><table class="data-table"><thead><tr><th>Destino</th><th>Grande USD</th><th>Pequeño USD</th><th>Contenedor USD</th></tr></thead><tbody>${Object.values(D.rates).map(row=>`<tr><td>${escape(row.label)}</td><td>${row.large}</td><td>${row.small}</td><td>${row.container}</td></tr>`).join('')}<tr><td>Adicional estándar</td><td>125</td><td>75</td><td>No aplica</td></tr><tr><td>Adicional Bahía Príncipe</td><td>150</td><td>175</td><td>No aplica</td></tr></tbody></table></div></details>
      <div class="audit-divider"></div><div class="card-title">Facturación efectiva de SAP</div><p class="audit-caption">Carga Excel o CSV con: Fecha despacho (AAAA-MM-DD), Camión, Salida, Cliente, Pedido, Factura, Moneda (DOP o USD) e Importe. Debe contener importes de línea, no totales de factura repetidos. Los registros sin identificación completa se rechazan.</p><label class="audit-file-label">Reporte de facturación<input type="file" id="auditBillingFile" accept=".xlsx,.xls,.csv"></label><div id="auditBillingStatus" role="status">${(s.actualInvoices || []).length} líneas cargadas.</div>`;
    document.querySelectorAll('[data-cost-vehicle]').forEach(el=>{el.value=(s.vehicles || {})[el.dataset.costVehicle] || '';});
    document.querySelectorAll('[data-cost-route]').forEach(el=>{el.value=(s.routeZones || {})[routes[Number(el.dataset.costRoute)]] || '';});
    document.querySelectorAll('[data-cost-stop]').forEach(el=>{el.value=(s.clientStops || {})[clients[Number(el.dataset.costStop)].codigoCliente] || 'standard';});
  }
  const oldConfig=window.renderConfigClientes;
  window.renderConfigClientes=function(){oldConfig();ensureConfig();};
  const oldNote=window.abrirNotaModal;
  window.abrirNotaModal=function(fecha,camion,index,options){
    oldNote(fecha,camion,index,options);
    const box=document.querySelector('#notaModal .modal-box');
    if (!box) return;
    if (!document.getElementById('auditTripInput')) {
      const label=document.createElement('label');label.className='audit-trip-field';label.innerHTML='Número de salida del camión ese día<input id="auditTripInput" class="form-control" placeholder="1" maxlength="30">';box.insertBefore(label,box.querySelector('.modal-actions'));
    }
    const group=APP.rutas[fecha]&&APP.rutas[fecha][camion]&&APP.rutas[fecha][camion][index];
    document.getElementById('auditTripInput').value=group&&group.items[0]&&group.items[0].tripId || '1';
  };
  window.generarReporte=function(){const output=document.getElementById('reporteOutput');if(!output)return;output.innerHTML='<div id="auditCostsReport"></div>';renderCostDashboard('auditCostsReport');};
  window.exportarReporteExcel=exportCosts;
  function exportCosts(){
    const rows=costRows().map(row=>({Fecha:row.date,Camion:row.truck,Salida:row.trip,Rutas:row.routes.join(', '),Clientes:row.clients.length,TransporteUSD:row.usd,TipoCambio:row.fx,TransporteDOP:row.dop,FacturadoRealDOP:billForTrip(row),Estado:row.executed?'Confirmada':'Prevista',Pendientes:row.issues.join('; ')}));
    if(!rows.length)return toast('No hay salidas para exportar.');
    const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(rows),'Transporte');XLSX.utils.book_append_sheet(wb,XLSX.utils.json_to_sheet(preparationRows()),'Preparacion');XLSX.writeFile(wb,'TMS Costos Transporte.xlsx');
  }
  async function importBilling(file){
    if(!file||!can('configuracion'))return;
    const wb=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:true});
    const source=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{defval:''});
    const value=(row,label)=>{const name=Object.keys(row).find(name=>D.key(name)===D.key(label));return name?row[name]:'';};
    const rows=[];const errors=[];
    source.forEach((row,index)=>{
      const dateValue=value(row,'Fecha despacho');
      const date=dateValue instanceof Date?`${dateValue.getFullYear()}-${String(dateValue.getMonth()+1).padStart(2,'0')}-${String(dateValue.getDate()).padStart(2,'0')}`:D.isoDate(String(dateValue));
      const truck=String(value(row,'Camion')).trim().toUpperCase();const trip=String(value(row,'Salida') || '1').trim();
      const amount=value(row,'Importe');const currency=String(value(row,'Moneda')).trim().toUpperCase();
      const invoice=String(value(row,'Factura')).trim();const customer=String(value(row,'Cliente')).trim();const order=String(value(row,'Pedido')).trim();
      if(!date||!truck||!invoice||!customer||!order||!['USD','DOP'].includes(currency)||amount===''||!Number.isFinite(Number(amount))){errors.push(index+2);return;}
      const reference=String(value(row,'Referencia')).trim(),position=String(value(row,'Linea')).trim();
      rows.push({date,truck,trip,tripKey:[date,truck,trip].join('|'),amount:Number(amount),currency,invoice,customer,order,reference,position,source:file.name,sourceLine:index+2});
    });
    if(errors.length||!rows.length)throw new Error(`No se cargó el archivo. Revisa ${errors.length ? 'las filas '+errors.slice(0,12).join(', ') : 'sus columnas y datos'}.`);
    const identity=row=>JSON.stringify([row.invoice,row.customer,row.order,row.reference||'',row.position||'',row.date,row.truck,row.trip]);
    const unique=new Set(rows.map(identity));
    if(unique.size!==rows.length)throw new Error('Hay líneas idénticas. Revisa que no se repitan importes de factura.');
    core().pushUndoState('cargar facturación real');
    const merged=new Map((settings().actualInvoices || []).map(row=>[identity(row),row]));rows.forEach(row=>merged.set(identity(row),row));settings().actualInvoices=[...merged.values()];
    save(`Facturación cargada: ${rows.length} líneas.`);ensureDashboard();ensureConfig();
  }
  function retireModules(){
    ['rutas','almacen'].forEach(id=>{
      const nav=document.getElementById('nav-'+id);if(nav)nav.remove();
      const option=document.querySelector(`#mobileModuleSelect option[value="${id}"]`);if(option)option.remove();
    });
    jt()?.refreshAccess();
    const routes=document.getElementById('rutas');if(routes)routes.hidden=true;
    const warehouse=document.getElementById('almacen');if(warehouse)warehouse.hidden=true;
  }
  const oldView=window.cambiarVista;
  window.cambiarVista=function(id,button){
    if(id==='importaciones'&&!jt()?.allowed())id='materialesTransito';
    if(id==='rutas')id='configClientes';
    if(id==='almacen')id='solicitudesAlmacen';
    oldView(id,document.getElementById('nav-'+id) || button);
    const content=document.getElementById('content');if(content)content.scrollTop=0;
    if(innerWidth<=900)window.scrollTo(0,0);
    if(id==='dashboard')ensureDashboard();if(id==='configClientes')ensureConfig();
  };
  document.addEventListener('click',async event=>{
    const button=event.target.closest('[data-audit]');if(!button)return;
    const action=button.dataset.audit;
    if(action==='transit-market'){
      if(!jt()?.allowed())return;
      if(countryCtx()){
        if(!countryCtx().set(button.dataset.value))return;
        document.querySelector('.country-tab[data-audit="transit-market"][data-value="'+button.dataset.value+'"]')?.focus();
      }else{
        market=button.dataset.value==='JM'?'JM':'DO';
        if(isJm()&&!jt().snapshot()&&!jt().busy())await loadJm();else transitView();
      }
      return;
    }
    if(action==='reload-jm-transit'&&isJm())return loadJm();
    if(action==='export-jm-transit')return exportJm();
    if(action==='import-jm-transit')return importJm();
    if(action==='edit-invoice-eta')openInvoiceEtaEditor(button.dataset.invoice);
    if(action==='edit-invoice-note')openInvoiceNoteEditor(button.dataset.invoice);
    if(action==='transit-tab'){const tab=['received','accounted'].includes(button.dataset.value)?button.dataset.value:'active';if(isJm())jmUi.tab=tab;else APP.auditTransitTab=tab;transitView();}
    if(action==='receive-invoice'){
      if(!editTransit())return toast('Tu perfil no puede confirmar recepciones.');
      const received=button.dataset.value==='receive';
      if(!confirm(`${received?'Confirmar recepción de todas las líneas de':'Volver a tránsito todas las líneas de'} la factura ${button.dataset.invoice}?`))return;
      try{
        const next=D.receiveInvoice(transitRows(),button.dataset.invoice,received,(APP.currentUserProfile || {}).email || 'Administrador',new Date().toISOString());
        await updateTransit(next,received?'Factura recibida.':'Factura devuelta a tránsito.',revision(),market);
      }catch(error){toast(error.message);}
    }
    if(action==='account-invoice'){
      if(!editTransit())return toast('Tu perfil no puede actualizar la contabilización de facturas.');
      const accounted=button.dataset.value==='account';
      if(!confirm(accounted?`¿Confirmar que la factura ${button.dataset.invoice} ya fue contabilizada en SAP?`:`¿Quitar la marca de contabilización de la factura ${button.dataset.invoice}? La recepción de la mercancía se conserva.`))return;
      try{
        const next=D.accountInvoice(transitRows(),button.dataset.invoice,accounted,(APP.currentUserProfile || {}).email || 'Administrador',new Date().toISOString());
        await updateTransit(next,accounted?'Factura marcada como contabilizada en SAP.':'Marca de contabilización retirada. La factura sigue recibida.',revision(),market);
      }catch(error){toast(error.message);}
    }
    if(action==='create-client'){
      if(!can('configuracion'))return;
      const code=document.getElementById('auditClientCode').value.trim(),name=document.getElementById('auditClientName').value.trim();
      if(!code||!name)return toast('Completa el código SAP y el nombre.');
      if(!/^[a-z0-9_.-]+$/i.test(code))return toast('El código SAP debe contener letras, números, puntos o guiones.');
      if(APP.clienteConfig[code])return toast('Ese cliente ya existe. Búscalo en la configuración.');
      core().pushUndoState('crear configuración de cliente');APP.clienteConfig[code]={...core().getClienteConfigV2(code,name),nombreCliente:name,codigoCliente:code};APP.configClienteSel=code;const search=document.getElementById('configSearch'),filter=document.getElementById('configRouteFilter');if(search)search.value='';if(filter)filter.value='';window.renderConfigClientes();save('Cliente creado. Asigna su ruta y recepción.');if(window.matchMedia('(max-width:900px)').matches)document.getElementById('configEditor')?.scrollIntoView({block:'start',behavior:'smooth'});
    }
    if(action==='save-tariffs'){
      if(!can('configuracion'))return;
      const preparation=document.getElementById('auditPreparationRate').value;
      if(preparation!==''&&(!Number.isFinite(Number(preparation))||Number(preparation)<0))return toast('Revisa la tarifa de preparación.');
      core().pushUndoState('configurar tarifas CT');const s=settings();s.vehicles={};s.routeZones={};s.clientStops={};
      document.querySelectorAll('[data-cost-vehicle]').forEach(el=>{s.vehicles[el.dataset.costVehicle]=el.value;});
      const routes=(APP.routeConfigs || []).map(row=>row.nombre||row.zona).filter(Boolean);document.querySelectorAll('[data-cost-route]').forEach(el=>{s.routeZones[routes[Number(el.dataset.costRoute)]]=el.value;});
      const clients=Object.values(APP.clienteConfig || {});document.querySelectorAll('[data-cost-stop]').forEach(el=>{s.clientStops[clients[Number(el.dataset.costStop)].codigoCliente]=el.value;});
      s.preparationRateUsd=preparation===''?null:Number(preparation);save('Configuración tarifaria guardada.');ensureDashboard();
    }
    if(action==='save-fx'){
      if(!can('configuracion'))return;
      const date=document.getElementById('auditFxDate').value,rate=Number(document.getElementById('auditFxRate').value);
      if(!date||!Number.isFinite(rate)||rate<=0)return toast('Indica fecha y tipo de cambio positivo.');
      core().pushUndoState('guardar tipo de cambio');settings().fxByDate=settings().fxByDate || {};settings().fxByDate[date]=rate;save('Tipo de cambio guardado para '+date);ensureDashboard();
    }
    if(action==='lock-trip'){
      if(!can('calendario')&&!can('configuracion'))return;
      const row=D.calculateTrips(APP).find(row=>row.id===button.dataset.key);
      if(!row||row.usd===null)return;
      if(!confirm('¿Confirmar que esta salida se realizó y fijar su tarifa? No modifica las cantidades facturadas.'))return;
      core().pushUndoState('confirmar salida y tarifa');const {lines,...snapshot}=row;settings().tripHistory=settings().tripHistory || {};settings().tripHistory[row.id]={...snapshot,lockedAt:new Date().toISOString()};save('Salida confirmada y tarifa conservada.');ensureDashboard();
    }
    if(action==='export-costs')exportCosts();
  });
  document.addEventListener('input',event=>{
    if(event.target.id==='auditTransitSearch'){
      const cursor=event.target.selectionStart;if(isJm())jmUi.query=event.target.value;else APP.auditTransitSearch=event.target.value;transitView();const input=document.getElementById('auditTransitSearch');input.focus();input.setSelectionRange(cursor,cursor);
    }
  });
  document.addEventListener('change',event=>{
    if(['auditCostFrom','auditCostTo'].includes(event.target.id))renderCostDashboard();
    if(event.target.id==='auditBillingFile')importBilling(event.target.files[0]).catch(error=>toast(error.message));
  });
  window.addEventListener('DOMContentLoaded',()=>{
    const glass=document.querySelector('link[href*="tms-glass.css"]');if(glass)document.head.appendChild(glass);
    retireModules();ensureConfig();ensureDashboard();
    const title=document.querySelector('#materialesTransito > .view-title');if(title)title.textContent='Disponibilidad';
    const queue=document.querySelector('#queueSemanaSection .card-title');if(queue)queue.textContent='Pedidos pendientes de asignar';
    const queueCaption=document.querySelector('#queueSemanaSection .card-title + div');if(queueCaption)queueCaption.textContent='Pedidos del plan y del control diario, agrupados por ruta para asignarlos juntos.';
    document.querySelectorAll('.nav-icon').forEach(el=>el.setAttribute('aria-hidden','true'));
    const header=document.querySelector('#appHeader .logo');if(header&&!document.getElementById('auditWorkspaceLabel'))header.insertAdjacentHTML('afterend','<div id="auditWorkspaceLabel"><strong>Operaciones</strong><span>Álvarez · TMS</span></div>');
    const login=document.querySelector('.login-card');if(login&&!login.querySelector('.audit-login-title'))login.querySelector('.login-logo').insertAdjacentHTML('afterend','<div class="audit-login-title"><span>Tu operación, conectada</span><h1>Bienvenido de nuevo.</h1><p>Accede a tu espacio de logística.</p></div>');
  });
})();
