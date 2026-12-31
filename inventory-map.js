/* Mapa de inventario CT · complemento de TMS Álvarez.
 * Solo AÑADE una pestaña a Inventarios. No modifica ni sustituye archivos, vistas o datos existentes:
 * - Lee CT/AD, permisos y tasa con TMSInventory.
 * - Comentarios y "Añadir al guiado" son los botones originales del TMS.
 * - El Excel original se lee en el navegador, sin enviarlo. Solo se guardan sus filas normalizadas y el historial de cargas en Supabase.
 * Cargar después de inventory-comments.js. Para retirarlo basta con quitar su <script> y su <link>. */
(function () {
  'use strict';
  if (window.InventoryMap) return;
  const A = () => window.TMSInventory, N = () => window.InventoryArticleComments;
  const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const num = v => new Intl.NumberFormat('es-DO', { maximumFractionDigits: 0 }).format(v);
  const short = v => v >= 1e6 ? (v / 1e6).toFixed(2) + 'M' : v >= 1e3 ? Math.round(v / 1e3) + 'k' : num(v);
  const plain = v => String(v ?? '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
  const ui = { open: false, view: 'mapa', metric: 'valor', zone: '', query: '', priority: '', commented: false, limit: 40, error: '', busy: false, guiding: false };
  let file = null, model = null, account = null, returning = '';
  const expanded = new Set(), limits = new Map();
  let activeFinding = "";
  let storageEpoch=0, restoring=false, storageNotice="", revision=null, sharedHistory=[], audit=[], legacy=null;
  const client=()=>typeof SB!=='undefined'?SB:window.SB;
  const canUpload=()=>A()?.can('ver')&&(A()?.can('editar')||A()?.can('importar'));
  const STORAGE_DB="tms-inventory-map-locations-v1", STORAGE_STORE="lastByAccount";
  const categories = [
    {key:'double',title:'Un código con dos números en CT',label:'Dos números CT',help:'Caribetrans los trata como artículos separados.',extra:'Números de material CT'},
    {key:'mismatch',title:'Posible nombre distinto entre CT y AD',label:'Nombre CT / AD',help:'Las descripciones no comparten palabras: verificar antes de corregir.',extra:'Nombre en AD'},
    {key:'unnamed',title:'Sin nombre en CT',label:'Sin nombre',help:'CT muestra el código en lugar de la descripción; se usa el nombre de AD si existe.'},
    {key:'texts',title:'Un código con dos descripciones en CT',label:'Dos descripciones',help:'Revisar cuál descripción corresponde.',extra:'Descripciones en CT'},
    {key:'same',title:'Mismo nombre con códigos distintos',label:'Mismo nombre',help:'No unificar sin revisar medidas, colores y referencias.',extra:'Grupo'}
  ];
  let historyMetric = 'double', historyDay = '', historyRange = 14, historyNotice = '';
  const historyKey = () => account ? 'tms-invmap-counts-v1:' + account : null;
  const todayRD = () => new Intl.DateTimeFormat('en-CA',{timeZone:'America/Santo_Domingo',year:'numeric',month:'2-digit',day:'2-digit'}).formatToParts(new Date()).filter(p=>p.type!=='literal').reduce((a,p)=>(a[p.type]=p.value,a),{}); 
  function dayKey() { const d=todayRD(); return d.year+'-'+d.month+'-'+d.day; }
  const dayLabel = d => d ? d.split('-').reverse().join('/') : '—';
  const dateShort = d => d.slice(8)+'/'+d.slice(5,7);
  function localHistoryRead() {
    try {
      const key=historyKey(); if (!key) return [];
      const value=JSON.parse(localStorage.getItem(key)||'[]');
      if (!Array.isArray(value)) return [];
      return value.filter(x=>/^\d{4}-\d{2}-\d{2}$/.test(x?.day) && categories.every(c=>Number.isSafeInteger(x.counts?.[c.key])&&x.counts[c.key]>=0)).sort((a,b)=>a.day.localeCompare(b.day)).slice(-400);
    } catch (_) { return []; }
  }
  function historyRead() {
    // Preserve historical device-only totals but never overwrite a shared day's result.
    const days=new Map(localHistoryRead().map(x=>[x.day,{...x,local:true}]));
    for(const entry of sharedHistory) days.set(entry.day,entry);
    return [...days.values()].sort((a,b)=>a.day.localeCompare(b.day)).slice(-400);
  }
  function historyView() {
    const all=historyRead(), history=all.slice(-historyRange);
    const selected=history.find(x=>x.day===historyDay)||history.at(-1);
    const prev=selected ? all[all.findIndex(x=>x.day===selected.day)-1] : null;
    const max=Math.max(1,...history.map(x=>x.counts[historyMetric]));
    const delta=prev ? selected.counts[historyMetric]-prev.counts[historyMetric] : null;
    return `<section class="card invmap-history"><div class="invmap-history-head"><div><div class="card-title">Evolución de hallazgos</div><small>Última carga válida de cada día · hora RD · Supabase</small></div><select id="invmapHistoryRange" aria-label="Cortes visibles"><option value="14" ${historyRange===14?'selected':''}>14 cortes</option><option value="30" ${historyRange===30?'selected':''}>30 cortes</option><option value="90" ${historyRange===90?'selected':''}>90 cortes</option></select></div>
    ${historyNotice?`<p class="inv-muted" role="status">${esc(historyNotice)}</p>`:''}
    ${!selected?'<p class="inv-muted">Los resultados empezarán a registrarse al cargar un reporte válido con el corte AD disponible.</p>':`
    <div class="invmap-history-metrics" role="group" aria-label="Categoría de evolución">${categories.map(c=>`<button type="button" class="btn btn-sm ${historyMetric===c.key?'btn-primary':'btn-outline'}" data-invmap="historymetric" data-category="${c.key}" aria-pressed="${historyMetric===c.key}"><span>${c.label}</span><strong>${num(selected.counts[c.key])}</strong></button>`).join('')}</div>
    <div class="invmap-history-summary"><strong>${num(selected.counts[historyMetric])}</strong><span>${dayLabel(selected.day)}${selected.local?' · Historial local anterior':''} · ${delta===null?'Primer corte':delta===0?'Sin cambios':(delta>0?'+':'−')+num(Math.abs(delta))+' respecto al '+dayLabel(prev.day)}</span></div>
    <div class="invmap-chart" aria-label="Evolución por corte"><div class="invmap-chart-bars">${history.map(x=>`<button type="button" data-invmap="historyday" data-day="${x.day}" aria-pressed="${x.day===selected.day}" title="${dayLabel(x.day)}: ${num(x.counts[historyMetric])}" aria-label="${dayLabel(x.day)}: ${num(x.counts[historyMetric])}"><span>${num(x.counts[historyMetric])}</span><i style="--bar:${Math.max(2,x.counts[historyMetric]/max*100)}%"></i><small>${dateShort(x.day)}</small></button>`).join('')}</div></div>
    <small class="inv-muted">La evolución compartida conserva los totales por día. Los cortes locales anteriores se identifican como tales; los días sin carga no se rellenan.</small>`}</section>`;
  }
  // Guardado local por cuenta: no almacena el archivo binario, credenciales ni datos de SAP/AD.
  // Solo una transacción exitosa sustituye el último reporte; nunca se vacía antes de escribir.
  function validStored(record, owner) {
    return record && record.owner===owner && record.version===1 &&
      typeof record.name==='string' && record.name.length>0 &&
      typeof record.loadedAt==='string' && Number.isFinite(Date.parse(record.loadedAt)) &&
      Array.isArray(record.rows) && record.rows.length>0 &&
      record.rows.every(r=>r && typeof r.code==='string' && r.code.length>0 &&
        ['location','material','description'].every(k=>typeof r[k]==='string') &&
        Number.isFinite(r.quantity) && Number.isFinite(r.blocked) && r.blocked>=0);
  }
  function localReport(owner, record, epoch) {
    return new Promise((resolve,reject)=>{
      if (!owner || !window.indexedDB) { reject(Error('Almacenamiento local no disponible')); return; }
      let opening, stopped=false;
      try { opening=indexedDB.open(STORAGE_DB,1); } catch(error) {reject(error);return;}
      opening.onupgradeneeded=()=>{const db=opening.result;if(!db.objectStoreNames.contains(STORAGE_STORE))db.createObjectStore(STORAGE_STORE,{keyPath:'owner'});};
      opening.onerror=()=>{stopped=true;reject(opening.error||Error('No se pudo abrir el almacenamiento'));};
      opening.onblocked=()=>{stopped=true;reject(Error('Almacenamiento ocupado'));};
      opening.onsuccess=()=>{
        const db=opening.result;
        if(stopped){db.close();return;}
        if (epoch!==storageEpoch || owner!==account || A()?.currentUser?.()?.id!==owner || !A()?.can('ver')) {db.close();reject(Error('La cuenta o el permiso cambió'));return;}
        try {
          const tx=db.transaction(STORAGE_STORE,record?'readwrite':'readonly'), store=tx.objectStore(STORAGE_STORE);
          let output;
          const request=record?store.put(record):store.get(owner);
          request.onsuccess=()=>{output=record||request.result;};
          tx.oncomplete=()=>{db.close();resolve(output);};
          tx.onabort=tx.onerror=()=>{db.close();reject(tx.error||request.error||Error('No se pudo conservar el reporte'));};
        } catch(error) {db.close();reject(error);}
      };
    });
  }
  function current(owner,epoch) { return permitted() && owner===account && epoch===storageEpoch; }
  function acceptShared(result) {
    if (!result || !Number.isSafeInteger(result.revision) || result.revision<0) throw Error('Respuesta del TMS no válida.');
    const saved=result.report;
    if (saved && (!validStored({...saved,owner:account,version:1},account) || saved.revision!==result.revision)) throw Error('Reporte compartido no válido.');
    if (!saved && result.revision!==0) throw Error('Reporte compartido no disponible.');
    if (revision!==result.revision) {
      file=saved?{...saved,bad:[],saved:true}:null;
      model=null;ui.zone='';ui.limit=40;limits.clear();activeFinding='';
    }
    revision=result.revision;
    sharedHistory=Array.isArray(result.history)?result.history.filter(x=>/^\d{4}-\d{2}-\d{2}$/.test(x?.day)&&categories.every(c=>Number.isSafeInteger(x.counts?.[c.key])&&x.counts[c.key]>=0)):[];
    audit=Array.isArray(result.events)?result.events:[];
    legacy=null;
  }
  async function rpc(name,params={}) {
    const sb=client();
    if(!sb?.rpc) throw Error('Conexión con el TMS no disponible.');
    const {data,error}=await sb.rpc(name,params);
    if(error) throw Error(error.message||'No se pudo conectar con el TMS.');
    return data;
  }
  async function restoreSaved() {
    if (!permitted() || !account || restoring || ui.busy) return;
    const owner=account, epoch=storageEpoch;
    restoring=true;storageNotice='';render();
    try {
      const result=await rpc('tms_inventory_map_read');
      if(!current(owner,epoch))return;
      acceptShared(result);
      if(!file&&canUpload()){
        try{
          const saved=await localReport(owner,null,epoch);
          if(current(owner,epoch)&&validStored(saved,owner))legacy=saved;
        }catch(_){}
      }
    }catch(error){
      if(!current(owner,epoch))return;
      revision=null;
      storageNotice='No se pudo consultar Supabase. No se reemplazará el reporte. Reintenta la conexión.';
    }
    if(!current(owner,epoch))return;
    restoring=false;render();
  }
  async function saveShared(candidate,owner,epoch) {
    if(!canUpload()||revision===null)throw Error('Necesitas conexión con el TMS y permiso de carga.');
    const calculation=build(candidate.rows);
    const cut=A().getState().sources.ad?.asOf||null;
    const counts=calculation.adReady&&cut?Object.fromEntries(categories.map(c=>[c.key,calculation.issues[c.key].length])):null;
    const params={p_expected_revision:revision,p_request_id:crypto.randomUUID(),p_name:candidate.name,p_rows:candidate.rows,p_counts:counts,p_ad_cut:cut};
    try{
      const result=await rpc('tms_inventory_map_save',params);
      if(!current(owner,epoch))return;
      acceptShared(result);historyDay='';historyNotice=counts?'':'Corte AD no disponible: se conservan las ubicaciones, pero no se registra evolución.';
      storageNotice='Reporte guardado en Supabase. Disponible para todos los usuarios autorizados.';
    }catch(error){
      if(!current(owner,epoch))return;
      // Read back on an ambiguous network failure, without silently replacing a newer report.
      try{const result=await rpc('tms_inventory_map_read');if(current(owner,epoch))acceptShared(result);}
      catch(_){if(current(owner,epoch))revision=null;}
      throw Error(error.message+' Revisa el último reporte del TMS antes de volver a cargar.');
    }
  }
  async function recoverLegacy(){
    if(!legacy||ui.busy||restoring||!canUpload()||revision!==0)return;
    const owner=account,epoch=storageEpoch,candidate=legacy;
    ui.busy=true;ui.error='';render();
    try{await saveShared(candidate,owner,epoch);}
    catch(error){if(current(owner,epoch))ui.error=error.message;}
    if(current(owner,epoch)){ui.busy=false;render();}
  }
  const loadLabel=stamp=>new Intl.DateTimeFormat('es-DO',{timeZone:'America/Santo_Domingo',dateStyle:'short',timeStyle:'short'}).format(new Date(stamp));

  // Retirar los datos de la memoria/DOM si el permiso o la cuenta cambian.
  // El archivo local se recuperará solamente para su misma cuenta autorizada.
  function clearMap() {
    storageEpoch++;restoring=false;storageNotice='';revision=null;sharedHistory=[];audit=[];legacy=null;file = null; model = null; returning = ''; expanded.clear(); limits.clear(); activeFinding=""; historyMetric='double'; historyDay=''; historyRange=14; historyNotice='';
    Object.assign(ui, { open: false, view: 'mapa', zone: '', query: '', priority: '', commented: false, limit: 40, error: '', busy: false, guiding: false });
    host()?.classList.remove('invmap-open');
    document.getElementById('inventoryMapMount')?.replaceChildren();
    document.querySelector('#inventoryNavMount [data-invmap="open"]')?.remove();
  }
  function permitted() {
    const next = A()?.currentUser?.()?.id || null;
    if (!A()?.can('ver') || (account && account !== next)) {
      clearMap(); account = next; return false;
    }
    if (next) account = next;
    return true;
  }

  const host = () => document.getElementById('inventoryNavMount')?.parentElement;
  const HEAD = { location: 'ubicacion', code: 'n material antiguo', material: 'material', description: 'texto breve material', quantity: 'cantidad en uom base', available: 'disponibilidad' };

  function position(value) {
    let m = /^(\d\d) (\d\d) (\d+)$/.exec(value);
    if (m) return { aisle: m[1], bay: m[2] };
    m = /^A(\d\d)\.(\d\d)\.\d\.A\d$/.exec(value);
    return m ? { aisle: m[1], bay: m[2] } : null;
  }

  function parse(matrix) {
    const at = matrix.findIndex(r => (r || []).some(c => plain(c) === HEAD.location));
    if (at < 0) throw Error('No encuentro la columna «Ubicación» en la primera hoja. Usa el reporte de existencias de Caribetrans.');
    const cols = {};
    for (const [key, title] of Object.entries(HEAD)) {
      cols[key] = matrix[at].findIndex(c => plain(c).replace(/^no? ?material/, 'n material') === title);
      if (cols[key] < 0) throw Error('Falta una columna del reporte de Caribetrans: «' + title + '».');
    }
    const rows = [], bad = [];
    matrix.slice(at + 1).forEach((r, i) => {
      if (!r || r.every(c => c === null || c === '')) return;
      const code = String(r[cols.code] ?? '').trim(), quantity = r[cols.quantity], available = r[cols.available];
      if (!code && !String(r[cols.location] ?? '').trim()) return;
      if (!code || typeof quantity !== 'number' || !Number.isFinite(quantity) || (typeof available==='number'&&!Number.isFinite(available))) { bad.push(at + i + 2); return; }
      rows.push({ location: String(r[cols.location] ?? '').trim(), code, material: String(r[cols.material] ?? '').trim(), description: String(r[cols.description] ?? '').trim(), quantity, blocked: Math.max(0, quantity - (typeof available === 'number' ? available : quantity)) });
    });
    if (!rows.length) throw Error('El reporte no tiene filas con código y cantidad.');
    return { rows, bad };
  }

  async function load(input) {
    if (!permitted() || ui.busy || restoring) return;
    const owner = account, epoch=storageEpoch;
    ui.error = ''; storageNotice=''; ui.busy = true; render();
    try {
      if (!canUpload()||revision===null) throw Error('Tu perfil no puede cargar el reporte o falta conexión con Supabase.');
      if (!/\.xlsx?$/i.test(input.name)) throw Error('Selecciona un Excel (.xlsx o .xls).');
      if (input.size > 30 * 1024 * 1024) throw Error('El archivo supera 30 MB.');
      const book = XLSX.read(await input.arrayBuffer(), { type: 'array' });
      const next = parse(XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { header: 1, defval: null, raw: true }));
      if (!permitted() || epoch!==storageEpoch || owner!==account) return;
      if (next.bad.length) throw Error('El reporte tiene '+num(next.bad.length)+' filas sin código o cantidad válida (filas '+next.bad.slice(0,10).join(', ')+'). Se conserva el último reporte válido.');
      const candidate={owner,version:1,name:input.name,loadedAt:new Date().toISOString(),rows:next.rows};
      if (!validStored(candidate,owner)) throw Error('El reporte no es válido. Se conserva el último reporte.');
      await saveShared(candidate,owner,epoch);
    } catch (error) { if (!permitted() || epoch!==storageEpoch || owner!==account) return; ui.error = error.message; }
    if (!permitted() || epoch!==storageEpoch || owner!==account) return;
    ui.busy = false; render();
  }

  const words = text => plain(text).split(' ').filter(w => /^[a-z]{4,}$/.test(w)).map(w => w.slice(0, 4));

  function build(sourceRows=file.rows) {
    const ad = new Map((A().getState().sources.ad?.materials || []).map(m => [m.code, m]));
    const cost = code => { const m = ad.get(code); return m && m.quantity > 0 && m.totalValueDop > 0 ? m.totalValueDop / m.quantity : null; };
    const items = new Map(), zones = new Map(), positions = new Map();
    const out = { items, zones, positions, units: 0, value: 0, noCost: 0, noCostUnits: 0, offUnits: 0, blocked: 0, adReady: ad.size > 0 };
    for (const r of sourceRows) {
      let it = items.get(r.code);
      if (!it) items.set(r.code, it = { code: r.code, cost: cost(r.code), adName: ad.get(r.code)?.description || '', texts: new Set(), materials: new Map(), spots: new Map(), units: 0, racked: 0, blocked: 0 });
      it.units += r.quantity; it.texts.add(r.description);
      it.materials.set(r.material, (it.materials.get(r.material) || 0) + r.quantity);
      const value = r.quantity * (it.cost || 0), p = position(r.location);
      out.units += r.quantity; out.value += value; out.blocked += r.blocked;
      if (it.cost === null) out.noCostUnits += r.quantity;
      if (!p) { out.offUnits += r.quantity; continue; }
      it.racked += r.quantity; it.blocked += r.blocked;
      it.spots.set(r.location, (it.spots.get(r.location) || 0) + r.quantity);
      if (!positions.has(r.location)) positions.set(r.location, new Set());
      positions.get(r.location).add(r.code);
      const key = p.aisle + '-' + p.bay; let z = zones.get(key);
      if (!z) zones.set(key, z = { key, ...p, units: 0, value: 0, codes: new Map() });
      z.units += r.quantity; z.value += value;
      let c = z.codes.get(r.code); if (!c) z.codes.set(r.code, c = { units: 0, value: 0, spots: new Set() });
      c.units += r.quantity; c.value += value; c.spots.add(r.location);
    }
    for (const it of items.values()) {
      const named = [...it.texts].find(t => t && t !== it.code);
      it.unnamed = !named; it.name = named || it.adName || it.code; it.value = it.units * (it.cost || 0);
      if (it.cost === null) out.noCost++;
    }
    const multi = [...items.values()].filter(i => i.spots.size > 1).map(i => {
      const spots = [...i.spots].sort((a, b) => b[1] - a[1] || (a[0] < b[0] ? -1 : 1));
      return { item: i, units: i.racked, value: i.racked * (i.cost || 0), spots, left: spots.slice(1).filter(s => s[1] <= spots[0][1] * .25).map(s => s[0]) };
    });
    const cut = key => multi.map(m => m[key]).sort((a, b) => a - b)[Math.floor(multi.length * .75)] || 0;
    const tv = cut('value'), tu = cut('units'), rank = { Alta: 0, Media: 1, Baja: 2 };
    multi.forEach(m => m.priority = ['Baja', 'Media', 'Alta'][(m.value >= tv && m.value > 0) + (m.units >= tu)]);
    multi.sort((a, b) => rank[a.priority] - rank[b.priority] || b.value - a.value || b.units - a.units);
    const moves = new Set(multi.flatMap(m => m.left.map(p => m.item.code + '|' + p)));
    out.multi = multi; out.moves = moves.size; out.tv = tv; out.tu = tu;
    out.free = [...positions].filter(([p, codes]) => [...codes].every(c => moves.has(c + '|' + p))).length;
    const all = [...items.values()], byUnits = (a, b) => b.value - a.value || b.units - a.units;
    const groups = new Map();
    all.filter(i => !i.unnamed).forEach(i => { const k = plain(i.name); groups.set(k, [...(groups.get(k) || []), i]); });
    out.issues = {
      double: all.filter(i => i.materials.size > 1).sort(byUnits),
      unnamed: all.filter(i => i.unnamed).sort(byUnits),
      texts: all.filter(i => i.texts.size > 1).sort(byUnits),
      mismatch: all.filter(i => { if (i.unnamed || !i.adName) return false; const a = words([...i.texts].join(' ')), b = words(i.adName); return a.length && b.length && !a.some(w => b.includes(w)); }).sort(byUnits),
      same: [...groups.values()].filter(g => g.length > 1)
    };
    return out;
  }

  /* Comentarios: exactamente los botones y el historial que ya usa el TMS. */
  function notes(code) { const data = A().getState(); return N()?.historicalSummary(data, code) || N()?.badge(code) || ''; }
  const hasNotes = (code, index) => (index[code] || []).length > 0;
  const guide = code => A().can('editar') ? `<button class="btn btn-outline btn-sm" data-count="require" data-code="${esc(code)}">Añadir al guiado</button>` : '';
  const article = i => `<strong>${esc(i.code)}</strong><small>${esc(i.name)}</small>${notes(i.code)}`;
  const dop = i => i.cost === null ? 'Sin valoración' : 'RD$' + num(i.value);
  const table = (heads, rows, empty) => `<div class="table-wrap"><table class="inv-table"><thead><tr>${heads.map(h => `<th${/^(Unidades|Valor|Posiciones)/.test(h) ? ' class="inv-number"' : ''}>${h}</th>`).join('')}</tr></thead><tbody>${rows.join('') || `<tr><td colspan="${heads.length}">${empty}</td></tr>`}</tbody></table></div>`;
  const more = total => total > ui.limit ? `<div class="inv-pagination"><span>${ui.limit} de ${num(total)}</span><button class="btn btn-outline btn-sm" data-invmap="more">Mostrar más</button></div>` : `<div class="inv-pagination"><span>${num(total)} ${total === 1 ? 'artículo' : 'artículos'}</span></div>`;
  const match = (i, index) => (!ui.query || plain(i.code + ' ' + i.name).includes(plain(ui.query))) && (!ui.commented || hasNotes(i.code, index));

  function mapView() {
    const key = ui.metric === 'valor' ? 'value' : 'units', zones = [...model.zones.values()], max = Math.max(1, ...zones.map(z => z[key]));
    const aisles = [...new Set(zones.map(z => z.aisle))].sort(), bays = [...new Set(zones.map(z => z.bay))].sort();
    const cell = (a, b) => {
      const z = model.zones.get(a + '-' + b); if (!z) return '<td class="invmap-empty"></td>';
      const heat = Math.round(6 + z[key] / max * 94);
      return `<td><button type="button" class="invmap-cell${heat > 66 ? ' invmap-hot' : ''}" style="--heat:${heat}%" data-invmap="zone" data-zone="${z.key}" aria-pressed="${ui.zone === z.key}" title="Pasillo ${a}, módulo ${b}: RD$${num(z.value)} · ${num(z.units)} uds · ${z.codes.size} artículos">${short(z[key])}</button></td>`;
    };
    const top = [...zones].sort((x, y) => y[key] - x[key]).slice(0, 10);
    return `<section class="card"><div class="inv-actions inv-source-top"><div class="card-title">Dónde se concentra el inventario</div><div class="inv-actions" role="group" aria-label="Medida">${[['valor', 'Mayor valor'], ['unidades', 'Más unidades']].map(([k, l]) => `<button class="btn btn-sm ${ui.metric === k ? 'btn-primary' : 'btn-outline'}" aria-pressed="${ui.metric === k}" data-invmap="metric" data-metric="${k}">${l}</button>`).join('')}</div></div>
      <p class="inv-muted">Filas: pasillo. Columnas: módulo. Toca una zona para ver sus artículos y comentarios.</p>
      <div class="invmap-scroll"><table class="invmap-grid"><thead><tr><th></th>${bays.map(b => `<th scope="col">${b}</th>`).join('')}</tr></thead><tbody>${aisles.map(a => `<tr><th scope="row">${a}</th>${bays.map(b => cell(a, b)).join('')}</tr>`).join('')}</tbody></table></div>
      <div class="invmap-legend"><span>Menos</span><i></i><span>Más · hasta ${ui.metric === 'valor' ? 'RD$' : ''}${short(max)}${ui.metric === 'valor' ? '' : ' uds'}</span></div></section>
      ${ui.zone ? zoneView() : `<section class="card"><div class="card-title">10 zonas con ${ui.metric === 'valor' ? 'más valor' : 'más unidades'}</div>${table(['Zona', 'Valor', 'Unidades', 'Artículos', ''], top.map(z => `<tr><td><strong>Pasillo ${z.aisle} · módulo ${z.bay}</strong></td><td class="inv-number">RD$${num(z.value)}</td><td class="inv-number">${num(z.units)}</td><td>${z.codes.size}</td><td><button class="btn btn-outline btn-sm" data-invmap="zone" data-zone="${z.key}">Ver artículos</button></td></tr>`), '')}</section>`}`;
  }

  function zoneView() {
    const z = model.zones.get(ui.zone); if (!z) return '';
    const key = ui.metric === 'valor' ? 'value' : 'units', rows = [...z.codes].sort((a, b) => b[1][key] - a[1][key]);
    return `<section class="card" id="invmapZone"><div class="inv-actions inv-source-top"><div class="card-title">Pasillo ${z.aisle} · módulo ${z.bay}</div><button class="btn btn-outline btn-sm" data-invmap="zone" data-zone="${z.key}">Cerrar zona</button></div><p class="inv-muted">RD$${num(z.value)} · ${num(z.units)} unidades · ${z.codes.size} artículos</p>${table(['Artículo y comentarios', 'Valor aquí', 'Unidades aquí', 'Ubicación', 'Conteo'], rows.slice(0, ui.limit).map(([c, v]) => { const i = model.items.get(c); return `<tr><td>${article(i)}</td><td class="inv-number">${i.cost === null ? 'Sin valoración' : 'RD$' + num(v.value)}</td><td class="inv-number">${num(v.units)}</td><td>${[...v.spots].map(esc).join('<br>')}</td><td>${guide(c)}</td></tr>`; }), '')}${more(rows.length)}</section>`;
  }

  function consolidateRows() {
    const index = N()?.index(A().getState()) || {}, rows = model.multi.filter(m => (!ui.priority || m.priority === ui.priority) && match(m.item, index));
    return `<div class="invmap-consolidate-list">${rows.slice(0,ui.limit).map(m=>`<article class="invmap-consolidate-row"><div class="invmap-row-identity">${article(m.item)}<span class="inv-pill">${m.priority}</span></div><div class="invmap-row-figures"><span><small>Valor</small><strong>${m.item.cost===null?'Sin valoración':'RD$'+num(m.value)}</strong></span><span><small>Unidades</small><strong>${num(m.units)}</strong>${m.item.blocked?`<small>${num(m.item.blocked)} no disponibles</small>`:''}</span></div><div class="invmap-row-destination"><small>Destino propuesto</small><strong>${esc(m.spots[0][0])}</strong><small>Confirmar espacio y disponibilidad</small></div><details class="invmap-locations"><summary>${m.spots.length} ubicaciones <small>· ${m.left.length} remanentes</small></summary><div>${m.spots.map(([p,q])=>`<span>${esc(p)} · ${num(q)}${m.left.includes(p)?' <b>Remanente</b>':''}</span>`).join('')}</div></details><div class="invmap-row-action">${guide(m.item.code)}</div></article>`).join('')||'<p class="inv-muted">No hay artículos con estos filtros.</p>'}</div>`+more(rows.length);
  }

  function consolidateView() {
    const c = p => model.multi.filter(m => m.priority === p).length;
    return `<div class="inv-grid"><div class="inv-kpi"><span>Artículos en varias posiciones</span><strong>${num(model.multi.length)}</strong></div><div class="inv-kpi"><span>Prioridad alta</span><strong>${num(c('Alta'))}</strong><small>Mucho valor y muchas unidades</small></div><div class="inv-kpi"><span>Remanentes por mover</span><strong>${num(model.moves)}</strong></div><div class="inv-kpi"><span>Posiciones que podrían liberarse</span><strong>${num(model.free)}</strong><small>Confirmar espacio y disponibilidad</small></div></div>
      <section class="card"><div class="card-title">Artículos para consolidar</div><div class="inv-toolbar">${searchBox()}<select id="invmapPriority" aria-label="Prioridad"><option value="">Todas las prioridades</option>${['Alta', 'Media', 'Baja'].map(p => `<option ${ui.priority === p ? 'selected' : ''}>${p}</option>`).join('')}</select>${commentBox()}</div><div id="invmapRows">${consolidateRows()}</div></section>
      <details class="card inv-method"><summary>Cómo se calcula</summary><p>Alta: el artículo está en el 25% superior por valor (desde RD$${num(model.tv)}) y por unidades (desde ${num(model.tu)}). Media: solo en uno de los dos. Remanente: posición con 25% o menos de la posición principal. Destino: la posición con más unidades; el reporte no indica el espacio libre. La cifra de posiciones es una oportunidad geométrica, no una autorización de movimiento.</p></details>`;
  }
  const searchBox = () => `<input id="invmapSearch" type="search" placeholder="Buscar código o descripción" aria-label="Buscar código o descripción" value="${esc(ui.query)}">`;
  const commentBox = () => `<label class="invmap-check"><input id="invmapCommented" type="checkbox" ${ui.commented ? 'checked' : ''}> Solo con comentarios</label>`;

  function categoryData(key,index=N()?.index(A().getState())||{}) {
    const category=categories.find(c=>c.key===key);
    if (!category || !model) return null;
    const list=model.issues[key], filtered=key==='same'?list.filter(g=>g.some(i=>match(i,index))):list.filter(i=>match(i,index));
    // For a matching same-name group include every member, not just the matched item.
    const extra=i=>key==='double'?[...i.materials].map(([m,u])=>m+' · '+num(u)+' uds').join(' | '):key==='mismatch'?i.adName:key==='texts'?[...i.texts].join(' | '):'';
    const heads=['Código Álvarez','Descripción',...(category.extra?[category.extra]:[]),'Unidades CT','Valor DOP'];
    const line=(i,group)=>[i.code,i.name,...(category.extra?[group??extra(i)]:[]),i.units,i.cost===null?'Sin valoración':Math.round(i.value*100)/100];
    const data=key==='same'?filtered.flatMap((g,j)=>g.map(i=>line(i,(j+1)+' · '+g[0].name))):filtered.map(i=>line(i));
    return {category,list,filtered,extra,heads,data};
  }
  // The category opens into a dense ledger; each reference can reveal its complete
  // description and original note preview without expanding every row by default.
  function findingRow(key,d,i,index,hasExtra) {
    const id=JSON.stringify([key,i.code]),open=activeFinding===id,extra=hasExtra?d.extra(i):'',entries=index[i.code]||[];
    const colCount=hasExtra?5:4;
    const description=i.name||i.code;
    return `<tr class="invmap-finding-row"><td class="invmap-reference"><button type="button" class="invmap-finding-toggle" data-invmap="finding" data-finding="${esc(id)}" aria-expanded="${open}" title="${esc(description)}"><span class="invmap-chevron" aria-hidden="true">${open?'−':'+'}</span><strong>${esc(i.code)}</strong><span class="invmap-finding-description">${esc(description)}</span></button></td>${hasExtra?`<td class="invmap-extra" data-label="${esc(d.category.extra)}"><span title="${esc(extra)}">${esc(extra)}</span></td>`:''}<td class="inv-number invmap-amount" data-label="DOP">${dop(i)}</td><td class="inv-number invmap-qty" data-label="Uds">${num(i.units)}</td><td class="invmap-row-notes">${N()?.badge(i.code,entries)||''}</td></tr>${open?`<tr class="invmap-finding-detail"><td colspan="${colCount}"><div class="invmap-finding-detail-grid"><div><small>Descripción</small><strong>${esc(description)}</strong></div>${hasExtra?`<div><small>${esc(d.category.extra)}</small><strong>${esc(extra)}</strong></div>`:''}${entries.length?`<div class="invmap-finding-note"><small>Nota / historial</small>${notes(i.code)}</div>`:''}</div></td></tr>`:''}`;
  }
  function categoryDetails(key,d,index) {
    const count=d.filtered.length,limit=limits.get(key)||40,hasExtra=key!=='same'&&!!d.category.extra;
    const rows=key==='same'?d.filtered.slice(0,limit).flatMap(g=>[`<tr class="invmap-group-row"><td colspan="4"><strong>${esc(g[0].name)}</strong><small>${num(g.length)} referencias</small></td></tr>`,...g.map(i=>findingRow(key,d,i,index,false))]):d.filtered.slice(0,limit).map(i=>findingRow(key,d,i,index,hasExtra));
    const heads=['Artículo',...(hasExtra?[d.category.extra]:[]),'Valor DOP','Unidades','Notas'];
    return `<div class="invmap-category-body invmap-ledger ${hasExtra?'invmap-ledger-extra':'invmap-ledger-basic'}"><p class="inv-muted">${d.category.help}</p>${table(heads,rows,'Ninguno con estos filtros.')}<div class="inv-pagination"><span>${num(Math.min(count,limit))} de ${num(count)} ${key==='same'?'grupos':'referencias'}</span>${count>limit?`<button class="btn btn-outline btn-sm" data-invmap="categorymore" data-category="${key}">Mostrar más</button>`:''}</div></div>`;
  }

  function codeRows() {
    const index=N()?.index(A().getState())||{};
    return categories.map(c=>{
      const d=categoryData(c.key,index), open=expanded.has(c.key), count=d.filtered.length;
      const filter=ui.query||ui.commented;
      return `<section class="invmap-category"><div class="invmap-category-head"><button type="button" class="invmap-category-toggle" data-invmap="category" data-category="${c.key}" aria-expanded="${open}"><span class="invmap-chevron" aria-hidden="true">${open?'−':'+'}</span><span class="invmap-category-title">${c.title}</span><span class="invmap-category-count"><strong>${num(count)}</strong>${filter?`<small>de ${num(d.list.length)}</small>`:c.key==='same'?'<small>'+(count===1?'grupo':'grupos')+'</small>':''}</span></button><div class="invmap-export" role="group" aria-label="Exportar ${esc(c.title)}"><button class="btn btn-outline btn-sm" data-invmap="excel" data-category="${c.key}" title="Exportar Excel con los filtros actuales" ${count?'':'disabled'}>Excel</button><button class="btn btn-outline btn-sm" data-invmap="pdf" data-category="${c.key}" title="Exportar PDF ejecutivo con los filtros actuales" ${count?'':'disabled'}>PDF</button></div></div>${open?categoryDetails(c.key,d,index):''}</section>`;
    }).join('');
  }
  const codesView = () => `<div class="invmap-codes-overview"><section class="card invmap-codes-panel" aria-label="Hallazgos de códigos y nombres"><div class="invmap-codes-heading"><div class="card-title">Hallazgos de códigos y nombres</div><button class="btn btn-outline btn-sm" data-invmap="expandall">${categories.every(c=>expanded.has(c.key))?'Contraer todo':'Expandir todo'}</button></div><div class="inv-toolbar invmap-codes-filters">${searchBox()}${commentBox()}</div><div id="invmapRows">${codeRows()}</div></section>${historyView()}</div>`;

  function exportData(key) {
    if (!permitted() || !file || !model) return null;
    const d=categoryData(key); if (!d?.data.length) return null;
    const sources=A().getState().sources;
    const info=[['Logística Álvarez','Inventario CT / AD'],['Hallazgo',d.category.title],['Fecha de consulta (RD)',dayLabel(dayKey())],['Excel de ubicaciones',file.name],['Corte CT TMS',sources.ct?.asOf||'Sin corte'],['Corte AD',sources.ad?.asOf||'Sin corte'],['Filtro',ui.query||'Todos'],['Solo con comentarios',ui.commented?'Sí':'No'],[key==='same'?'Grupos':'Referencias',d.filtered.length],['Filas de detalle',d.data.length],['Nota','Resultados para revisión; no implican ajustes de stock. Valores a costo AD.']];
    return {...d,info,filename:'Logistica Alvarez - '+d.category.label.normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/[^a-zA-Z0-9 ]/g,'-')+' - '+dayKey()};
  }
  function exportExcel(key) {
    const d=exportData(key); if (!d) return;
    const wb=XLSX.utils.book_new(), summary=XLSX.utils.aoa_to_sheet(d.info), ws=XLSX.utils.aoa_to_sheet([d.heads,...d.data]);
    summary['!cols']=[{wch:26},{wch:85}]; ws['!cols']=d.heads.map((h,i)=>({wch:i===0?18:i===1?48:h==='Unidades CT'||h==='Valor DOP'?18:54}));
    ws['!autofilter']={ref:ws['!ref']}; XLSX.utils.book_append_sheet(wb,summary,'Resumen'); XLSX.utils.book_append_sheet(wb,ws,'Hallazgos'); XLSX.writeFile(wb,d.filename+'.xlsx');
  }
  async function exportPdf(key) {
    const d=exportData(key); if (!d) return;
    const owner=account;
    try {
      if (typeof html2pdf!=='function') throw Error('El generador de PDF aún no está disponible. Inténtalo nuevamente.');
      // Reutilizar jsPDF incluido en html2pdf; dibujar texto vectorial, no una captura gigante.
      const blank=document.createElement('canvas');blank.width=100;blank.height=1;blank.getContext('2d').fillStyle='#ffffff';blank.getContext('2d').fillRect(0,0,100,1);
      const pdf=await html2pdf().set({margin:0,jsPDF:{unit:'mm',format:'a4',orientation:'landscape'}}).from(blank,'canvas').toPdf().get('pdf');
      if (!permitted()||account!==owner) return;
      const W=297,x=12,bottom=194,cols=d.category.extra?[31,75,91,26,50]:[38,145,35,55],total=cols.reduce((a,b)=>a+b,0);
      let y=0;
      const clean=v=>String(v??'').replace(/[\u0000-\u001f]/g,' ');
      function header() {
        pdf.setFillColor(30,53,65);pdf.rect(0,0,W,32,'F');
        pdf.setTextColor(255,255,255);pdf.setFont('helvetica','bold');pdf.setFontSize(17);pdf.text('LOGÍSTICA ÁLVAREZ',x,12);
        pdf.setFontSize(10);pdf.setFont('helvetica','normal');pdf.text('Inventario CT / AD  |  Reporte ejecutivo de hallazgos',x,20);
        pdf.text('Consulta '+dayLabel(dayKey())+'  ·  AD '+(d.info[5][1]||'—'),W-x,20,{align:'right'});
        pdf.setTextColor(29,47,59);pdf.setFont('helvetica','bold');pdf.setFontSize(15);pdf.text(d.category.title,x,42);
        pdf.setFontSize(10);pdf.text(num(d.filtered.length)+(key==='same'?' grupos':' referencias')+'  ·  '+num(d.data.length)+' filas',x,49);
        pdf.setFont('helvetica','normal');pdf.setFontSize(8);pdf.text(pdf.splitTextToSize('Ubicaciones: '+d.info[3][1]+'  |  CT TMS: '+d.info[4][1]+'  |  Filtro: '+d.info[6][1]+'  |  Solo con comentarios: '+d.info[7][1],total),x,55);
        y=65;pdf.setFillColor(225,234,238);pdf.rect(x,y,total,9,'F');pdf.setTextColor(29,47,59);pdf.setFont('helvetica','bold');pdf.setFontSize(8);
        let cx=x;d.heads.forEach((h,i)=>{pdf.text(h,cx+2,y+6);cx+=cols[i]});y+=9;
      }
      header();
      for (let i=0;i<d.data.length;i++) {
        pdf.setFont('helvetica','normal');pdf.setFontSize(8);
        const lines=d.data[i].map((v,j)=>pdf.splitTextToSize(clean(j===d.heads.length-1&&typeof v==='number'?'RD$ '+new Intl.NumberFormat('es-DO',{maximumFractionDigits:2}).format(v):v),cols[j]-4));
        const max=Math.max(...lines.map(l=>l.length));let offset=0;
        // Split oversized descriptions over pages instead of truncating or overlapping rows.
        do {
          let capacity=Math.floor((bottom-y-4)/4);if(capacity<1){pdf.addPage();header();capacity=Math.floor((bottom-y-4)/4);}
          const n=Math.min(max-offset,capacity),h=Math.max(8,n*4+4);if(i%2===0){pdf.setFillColor(245,248,249);pdf.rect(x,y,total,h,'F');}
          let cx=x;pdf.setTextColor(29,47,59);pdf.setFont('helvetica','normal');pdf.setFontSize(8);
          lines.forEach((l,j)=>{const part=l.slice(offset,offset+n);if(part.length)pdf.text(part,cx+2,y+4);cx+=cols[j]});y+=h;offset+=n;
        } while(offset<max);
      }
      for(let i=1;i<=pdf.getNumberOfPages();i++){pdf.setPage(i);pdf.setDrawColor(210,220,225);pdf.line(x,198,W-x,198);pdf.setFont('helvetica','normal');pdf.setFontSize(8);pdf.setTextColor(95,111,122);pdf.text('Revisión operativa · No implica ajuste de inventario · Valor a costo AD',x,203);pdf.text(i+' / '+pdf.getNumberOfPages(),W-x,203,{align:'right'});}
      if (permitted()&&account===owner) pdf.save(d.filename+'.pdf');
    } catch(error) { if(permitted()&&account===owner){ui.error='No se pudo generar el PDF: '+error.message;render();} }
  }

  function auditView(){
    if(!audit.length)return '';
    return `<details class="card invmap-audit"><summary class="card-title">Historial de cargas · ${audit.length===50?'Últimas 50':audit.length}</summary><div class="invmap-scroll"><table class="invmap-grid"><thead><tr><th>Fecha RD</th><th>Usuario</th><th>Reporte</th><th>Filas</th></tr></thead><tbody>${audit.map(x=>`<tr><td>${esc(loadLabel(x.saved_at))}</td><td>${esc(x.actor_email)}</td><td>${esc(x.name)}</td><td>${num(x.row_count)}</td></tr>`).join('')}</tbody></table></div></details>`;
  }
  function render() {
    const parent = host(); if (!parent || !permitted()) return;
    let mount = document.getElementById('inventoryMapMount');
    if (!mount) { mount = document.createElement('div'); mount.id = 'inventoryMapMount'; document.getElementById('inventoryMount').after(mount); }
    parent.classList.toggle('invmap-open', ui.open); mount.dataset.mapView=ui.view; parent.dataset.invmapView=ui.open?ui.view:''; tab();
    if (!ui.open) { mount.replaceChildren(); return; }
    if (file && !model) model = build();
    const ct = A().getState().sources.ct, rate = A().getUsdRate?.();
    const picker = !canUpload()||revision===null||restoring||ui.busy ? '' : `<label class="btn ${file ? 'btn-outline' : 'btn-primary'}" for="invmapFile">${ui.busy ? 'Guardando…' : file ? 'Cambiar reporte' : 'Elegir reporte de Caribetrans'}</label><input id="invmapFile" type="file" accept=".xlsx,.xls" class="invmap-file" ${ui.busy||restoring?'disabled':''}>`;
    mount.innerHTML = `<header class="inv-head"><div><h2>Mapa de inventario CT</h2>${file ? `<p class="inv-muted">${esc(file.name)} · Guardado ${loadLabel(file.loadedAt)} RD${file.by?' · '+esc(file.by):''}</p>` : ''}</div><div class="inv-actions">${N()?.summary(A().getState()) || ''}${file ? picker : ''}<button class="btn btn-outline btn-sm" data-invmap="refresh" ${restoring||ui.busy?'disabled':''}>Actualizar</button></div></header>${ui.error ? `<div class="inv-notice inv-error" role="alert">${esc(ui.error)}</div>` : ''}${storageNotice?`<div class="inv-notice" role="status">${esc(storageNotice)}</div>`:''}`
      + (!file ? `<div class="inv-empty"><h3>${restoring?'Recuperando último reporte…':'Falta el reporte con ubicaciones'}</h3><p class="inv-muted">El último reporte válido se conserva en Supabase para todos los usuarios autorizados. Solo se guardan las ubicaciones normalizadas, no el Excel ni cambios de existencias.</p><p>${restoring?'':picker}</p>${legacy&&canUpload()?`<p><button class="btn btn-outline" data-invmap="recover">Guardar último reporte de este dispositivo en TMS</button></p>`:''}</div>${historyRead().length?historyView():''}`
        : `${file.bad.length ? `<div class="inv-notice inv-error">${file.bad.length} filas sin código o cantidad quedaron fuera: ${file.bad.slice(0, 10).join(', ')}.</div>` : ''}${!model.adReady ? '<div class="inv-notice">Falta el reporte AD: no se puede calcular el valor.</div>' : ''}${ct && Math.abs(ct.totals.quantity - model.units) > .001 ? `<div class="inv-notice">Este Excel tiene ${num(model.units)} unidades y el corte CT cargado en el TMS (${esc(ct.asOf.split('-').reverse().join('/'))}) tiene ${num(ct.totals.quantity)}. Son extracciones distintas.</div>` : ''}
        <div class="inv-grid"><div class="inv-kpi"><span>Valor a costo AD</span><strong>RD$${num(model.value)}</strong>${rate ? `<small>USD ${num(model.value / rate)}</small>` : ''}</div><div class="inv-kpi"><span>Unidades</span><strong>${num(model.units)}</strong>${model.offUnits ? `<small>${num(model.offUnits)} fuera del mapa, sin posición de rack</small>` : ''}</div><div class="inv-kpi"><span>Artículos</span><strong>${num(model.items.size)}</strong></div><div class="inv-kpi"><span>Artículos sin valoración</span><strong>${num(model.noCost)}</strong><small>${num(model.noCostUnits)} unidades</small></div></div>
        <div class="count-tabs" role="group" aria-label="Vistas del mapa">${[['mapa', 'Mapa de calor'], ['consolidar', 'Consolidar'], ['codigos', 'Códigos y nombres']].map(([k, l]) => `<button data-invmap="view" data-view="${k}" class="${ui.view === k ? 'active' : ''}" aria-pressed="${ui.view === k}">${l}</button>`).join('')}</div>${{ mapa: ()=>mapView()+historyView(), consolidar: consolidateView, codigos: codesView }[ui.view]()}`)+auditView();
  }

  function tab() {
    const nav = document.querySelector('#inventoryNavMount .count-tabs'); if (!nav || !A()?.can('ver')) return;
    let button = nav.querySelector('[data-invmap="open"]');
    if (!button) { button = document.createElement('button'); button.dataset.invmap = 'open'; button.textContent = 'Mapa y consolidación'; nav.append(button); }
    button.className = ui.open ? 'active' : '';
  }
  function rows() { const box = document.getElementById('invmapRows'); if (box) box.innerHTML = ui.view === 'consolidar' ? consolidateRows() : codeRows(); }

  document.addEventListener('click', event => {
    const nativeTab = event.target.closest('#inventoryNavMount [data-count="tab"]');
    if (nativeTab) {
      if (ui.open && permitted()) {
        if (nativeTab.classList.contains('active')) {
          // Volver al formulario que quedó oculto: no ejecutar changeTab de nuevo.
          event.preventDefault(); event.stopImmediatePropagation();
          ui.open = false; returning = ''; render();
        } else {
          // Dejar que la navegación original confirme o cancele un borrador.
          // Solo cerrar el mapa al confirmar que la pestaña original cambió.
          returning = nativeTab.dataset.tab;
        }
      }
      return;
    }
    if (event.target.closest('#inventoryMapMount [data-count="require"]')) {
      if (!permitted() || !A().can('editar') || window.InventoryCounts?.hasDraft()) {
        event.preventDefault(); event.stopImmediatePropagation();
        if (ui.open && A()?.can('ver')) { ui.error = 'Guarda o descarta el formulario pendiente en su pestaña antes de añadir al guiado.'; render(); }
        return;
      }
      ui.guiding = true; return;
    }
    const b = event.target.closest('[data-invmap]'); if (!b) return;
    if (!permitted()) return;
    const act = b.dataset.invmap, y = scrollY;
    if (act==='excel') { try { exportExcel(b.dataset.category); } catch(error) { ui.error='No se pudo generar el Excel: '+error.message;render(); } return; }
    if (act==='pdf') { exportPdf(b.dataset.category); return; }
    if (act==='category') { const k=b.dataset.category; expanded.has(k)?expanded.delete(k):expanded.add(k); }
    if (act==='finding') { const k=b.dataset.finding; activeFinding=activeFinding===k?'':k; rows(); const restored=[...document.querySelectorAll('#inventoryMapMount [data-invmap="finding"]')].find(el=>el.dataset.finding===k); restored?.focus({preventScroll:true}); scrollTo(0,y); return; }
    if (act==='categorymore') { const k=b.dataset.category; limits.set(k,(limits.get(k)||40)+40); }
    if (act==='expandall') { if(categories.every(c=>expanded.has(c.key))) expanded.clear(); else categories.forEach(c=>expanded.add(c.key)); }
    if (act==='historymetric') historyMetric=b.dataset.category;
    if (act==='historyday') historyDay=b.dataset.day;
    if (act === 'open') { ui.open = true; returning = ''; restoreSaved(); }
    if (act === 'refresh') { restoreSaved(); return; }
    if (act === 'recover') { recoverLegacy(); return; }
    if (act === 'view') { ui.view = b.dataset.view; ui.limit = 40; }
    if (act === 'metric') ui.metric = b.dataset.metric;
    if (act === 'more') ui.limit += 40;
    if (act === 'zone') { ui.zone = ui.zone === b.dataset.zone ? '' : b.dataset.zone; ui.limit = 40; }
    const left = document.querySelector('.invmap-scroll')?.scrollLeft || 0;
    render();
    const grid = document.querySelector('.invmap-scroll'); if (grid) grid.scrollLeft = left;
    if (act === 'zone' && ui.zone) document.getElementById('invmapZone')?.scrollIntoView({ block: 'start', behavior: 'smooth' }); else if (act === 'view') { if (ui.view==='codigos') { const panel=document.getElementById('inventoryMapMount'); if(panel && panel.getBoundingClientRect().top<80) panel.scrollIntoView({block:'start'}); } else scrollTo(0,y); } else if (act !== 'open') scrollTo(0, y);
  }, true);
  document.addEventListener('change', event => {
    const t = event.target;
    if (t.id === 'invmapFile' && t.files[0]) load(t.files[0]);
    if (t.id === 'invmapHistoryRange') { historyRange=Number(t.value);render(); }
    if (t.id === 'invmapPriority') { ui.priority = t.value; ui.limit = 40; rows(); }
    if (t.id === 'invmapCommented') { ui.commented = t.checked; ui.limit = 40; limits.clear(); rows(); }
  });
  document.addEventListener('input', event => { if (event.target.id === 'invmapSearch') { ui.query = event.target.value; ui.limit = 40; limits.clear(); rows(); } });

  /* El TMS redibuja su barra al guardar o sincronizar: se repone la pestaña y se refrescan los comentarios. */
  function watch() {
    const nav = document.getElementById('inventoryNavMount'); if (!nav) return;
    new MutationObserver(() => {
      if (!permitted()) return;
      if (nav.querySelector('[data-invmap="open"]') || !nav.querySelector('.count-tabs')) return;
      model = null;
      /* 'Añadir al guiado' termina en la pestaña Conteo guiado: se deja ver. */
      if (ui.guiding && nav.querySelector('[data-tab="guided"].active')) { ui.guiding = false; ui.open = false; }
      if (returning && nav.querySelector('[data-tab="' + returning + '"].active')) { returning = ''; ui.open = false; }
      const focused = document.activeElement?.id, start = document.activeElement?.selectionStart; render();
      if (focused === 'invmapSearch') { const f = document.getElementById(focused); f?.focus(); f?.setSelectionRange(start, start); }
    }).observe(nav, { childList: true, subtree: true });
    render();
  }
  window.InventoryMap = { render, getModel: () => model };
  document.readyState === 'loading' ? document.addEventListener('DOMContentLoaded', watch) : watch();
})();
