/* Mapa de inventario CT · complemento de TMS Álvarez.
 * Solo AÑADE una pestaña a Inventarios. No modifica ni sustituye archivos, vistas o datos existentes:
 * - Lee CT/AD, permisos y tasa con TMSInventory.
 * - Comentarios y "Añadir al guiado" son los botones originales del TMS.
 * - El Excel de ubicaciones se lee en el navegador; no se guarda ni se envía.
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
  // El mapa solo conserva datos del Excel mientras el permiso y la cuenta siguen vigentes.
  function clearMap() {
    file = null; model = null; returning = '';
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
      if (!code || typeof quantity !== 'number') { bad.push(at + i + 2); return; }
      rows.push({ location: String(r[cols.location] ?? '').trim(), code, material: String(r[cols.material] ?? '').trim(), description: String(r[cols.description] ?? '').trim(), quantity, blocked: Math.max(0, quantity - (typeof available === 'number' ? available : quantity)) });
    });
    if (!rows.length) throw Error('El reporte no tiene filas con código y cantidad.');
    return { rows, bad };
  }

  async function load(input) {
    if (!permitted()) return;
    const owner = account;
    ui.error = ''; ui.busy = true; render();
    try {
      if (!A().can('ver')) throw Error('Tu perfil no puede consultar este inventario.');
      if (!/\.xlsx?$/i.test(input.name)) throw Error('Selecciona un Excel (.xlsx o .xls).');
      if (input.size > 30 * 1024 * 1024) throw Error('El archivo supera 30 MB.');
      const book = XLSX.read(await input.arrayBuffer(), { type: 'array' });
      const next = parse(XLSX.utils.sheet_to_json(book.Sheets[book.SheetNames[0]], { header: 1, defval: null, raw: true }));
      if (!permitted() || owner !== account) return;
      file = { name: input.name, ...next }; model = null; ui.zone = ''; ui.limit = 40;
    } catch (error) { if (!permitted() || owner !== account) return; ui.error = error.message; }
    ui.busy = false; render();
  }

  const words = text => plain(text).split(' ').filter(w => /^[a-z]{4,}$/.test(w)).map(w => w.slice(0, 4));

  function build() {
    const ad = new Map((A().getState().sources.ad?.materials || []).map(m => [m.code, m]));
    const cost = code => { const m = ad.get(code); return m && m.quantity > 0 && m.totalValueDop > 0 ? m.totalValueDop / m.quantity : null; };
    const items = new Map(), zones = new Map(), positions = new Map();
    const out = { items, zones, positions, units: 0, value: 0, noCost: 0, noCostUnits: 0, offUnits: 0, blocked: 0, adReady: ad.size > 0 };
    for (const r of file.rows) {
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
    return table(['Artículo y comentarios', 'Prioridad', 'Valor', 'Unidades', 'Destino propuesto', 'Dónde está', 'Conteo'], rows.slice(0, ui.limit).map(m => `<tr><td>${article(m.item)}</td><td><span class="inv-pill">${m.priority}</span></td><td class="inv-number">${m.item.cost === null ? 'Sin valoración' : 'RD$' + num(m.value)}</td><td class="inv-number">${num(m.units)}${m.item.blocked ? `<small>${num(m.item.blocked)} no disponibles</small>` : ''}</td><td><strong>${esc(m.spots[0][0])}</strong><small>Confirmar espacio</small></td><td>${m.spots.map(([p, q]) => `${esc(p)} · ${num(q)}${m.left.includes(p) ? ' <span class="inv-pill">Remanente</span>' : ''}`).join('<br>')}</td><td>${guide(m.item.code)}</td></tr>`), 'No hay artículos con estos filtros.') + more(rows.length);
  }

  function consolidateView() {
    const c = p => model.multi.filter(m => m.priority === p).length;
    return `<div class="inv-grid"><div class="inv-kpi"><span>Artículos en varias posiciones</span><strong>${num(model.multi.length)}</strong></div><div class="inv-kpi"><span>Prioridad alta</span><strong>${num(c('Alta'))}</strong><small>Mucho valor y muchas unidades</small></div><div class="inv-kpi"><span>Remanentes por mover</span><strong>${num(model.moves)}</strong></div><div class="inv-kpi"><span>Posiciones que podrían liberarse</span><strong>${num(model.free)}</strong><small>Si hay espacio en el destino</small></div></div>
      <section class="card"><div class="card-title">Artículos para consolidar</div><div class="inv-toolbar">${searchBox()}<select id="invmapPriority" aria-label="Prioridad"><option value="">Todas las prioridades</option>${['Alta', 'Media', 'Baja'].map(p => `<option ${ui.priority === p ? 'selected' : ''}>${p}</option>`).join('')}</select>${commentBox()}</div><div id="invmapRows">${consolidateRows()}</div></section>
      <details class="card inv-method"><summary>Cómo se calcula</summary><p>Alta: el artículo está en el 25% superior por valor (desde RD$${num(model.tv)}) y por unidades (desde ${num(model.tu)}). Media: solo en uno de los dos. Remanente: posición con 25% o menos de la posición principal. Destino: la posición con más unidades; el reporte no indica el espacio libre.</p></details>`;
  }
  const searchBox = () => `<input id="invmapSearch" type="search" placeholder="Buscar código o descripción" aria-label="Buscar código o descripción" value="${esc(ui.query)}">`;
  const commentBox = () => `<label class="invmap-check"><input id="invmapCommented" type="checkbox" ${ui.commented ? 'checked' : ''}> Solo con comentarios</label>`;

  function codeRows() {
    const index = N()?.index(A().getState()) || {}, q = model.issues, f = list => list.filter(i => match(i, index));
    const block = (title, help, list, heads, row) => { const rows = f(list); return `<details class="card inv-method" open><summary>${title} · ${rows.length}</summary><p>${help}</p>${table(heads, rows.slice(0, ui.limit).map(row), 'Ninguno con estos filtros.')}${more(rows.length)}</details>`; };
    const cells = i => `<td class="inv-number">${dop(i)}</td><td class="inv-number">${num(i.units)}</td>`;
    const same = q.same.filter(g => g.some(i => match(i, index)));
    return block('Un código con dos números en CT', 'Caribetrans los trata como artículos separados.', q.double, ['Artículo y comentarios', 'Números de material CT', 'Valor', 'Unidades'], i => `<tr><td>${article(i)}</td><td>${[...i.materials].map(([m, u]) => `${esc(m)} · ${num(u)} uds`).join('<br>')}</td>${cells(i)}</tr>`)
      + block('Posible nombre distinto entre CT y AD', 'Las descripciones no comparten palabras. Puede ser solo otra forma de escribirlo: verificar el artículo antes de corregir.', q.mismatch, ['Artículo y comentarios', 'Nombre en AD', 'Valor', 'Unidades'], i => `<tr><td>${article(i)}</td><td>${esc(i.adName)}</td>${cells(i)}</tr>`)
      + block('Sin nombre en CT', 'CT muestra el código en lugar de la descripción. Aquí se ve el nombre de AD, si existe.', q.unnamed, ['Artículo y comentarios', 'Valor', 'Unidades'], i => `<tr><td>${article(i)}</td>${cells(i)}</tr>`)
      + block('Un código con dos descripciones en CT', 'Dejar una sola.', q.texts, ['Artículo y comentarios', 'Descripciones en CT', 'Valor', 'Unidades'], i => `<tr><td>${article(i)}</td><td>${[...i.texts].map(esc).join('<br>')}</td>${cells(i)}</tr>`)
      + `<details class="card inv-method" open><summary>Mismo nombre con códigos distintos · ${same.length}</summary><p>No unificar sin revisar: CT corta los nombres a 40 caracteres y la mayoría puede ser otra medida o color.</p>${table(['Nombre', 'Códigos y comentarios'], same.map(g => `<tr><td>${esc(g[0].name)}</td><td>${g.map(i => `<div class="invmap-pair">${article(i)}<small>${num(i.units)} uds · ${dop(i)}</small></div>`).join('')}</td></tr>`), 'Ninguno con estos filtros.')}</details>`;
  }
  const codesView = () => `<section class="card"><div class="inv-toolbar">${searchBox()}${commentBox()}</div></section><div id="invmapRows">${codeRows()}</div>`;

  function render() {
    const parent = host(); if (!parent || !permitted()) return;
    let mount = document.getElementById('inventoryMapMount');
    if (!mount) { mount = document.createElement('div'); mount.id = 'inventoryMapMount'; document.getElementById('inventoryMount').after(mount); }
    parent.classList.toggle('invmap-open', ui.open); tab();
    if (!ui.open) { mount.replaceChildren(); return; }
    if (file && !model) model = build();
    const ct = A().getState().sources.ct, rate = A().getUsdRate?.();
    const picker = `<label class="btn ${file ? 'btn-outline' : 'btn-primary'}" for="invmapFile">${ui.busy ? 'Leyendo…' : file ? 'Cambiar reporte' : 'Elegir reporte de Caribetrans'}</label><input id="invmapFile" type="file" accept=".xlsx,.xls" class="invmap-file">`;
    mount.innerHTML = `<header class="inv-head"><div><h2>Mapa de inventario CT</h2>${file ? `<p class="inv-muted">${esc(file.name)}</p>` : ''}</div><div class="inv-actions">${N()?.summary(A().getState()) || ''}${file ? picker : ''}</div></header>${ui.error ? `<div class="inv-notice inv-error" role="alert">${esc(ui.error)}</div>` : ''}`
      + (!file ? `<div class="inv-empty"><h3>Falta el reporte con ubicaciones</h3><p class="inv-muted">El corte guardado en el TMS no incluye la posición de cada artículo. Elige el Excel de existencias de Caribetrans; se lee en tu navegador y no reemplaza ningún dato.</p><p>${picker}</p></div>`
        : `${file.bad.length ? `<div class="inv-notice inv-error">${file.bad.length} filas sin código o cantidad quedaron fuera: ${file.bad.slice(0, 10).join(', ')}.</div>` : ''}${!model.adReady ? '<div class="inv-notice">Falta el reporte AD: no se puede calcular el valor.</div>' : ''}${ct && Math.abs(ct.totals.quantity - model.units) > .001 ? `<div class="inv-notice">Este Excel tiene ${num(model.units)} unidades y el corte CT cargado en el TMS (${esc(ct.asOf.split('-').reverse().join('/'))}) tiene ${num(ct.totals.quantity)}. Son extracciones distintas.</div>` : ''}
        <div class="inv-grid"><div class="inv-kpi"><span>Valor a costo AD</span><strong>RD$${num(model.value)}</strong>${rate ? `<small>USD ${num(model.value / rate)}</small>` : ''}</div><div class="inv-kpi"><span>Unidades</span><strong>${num(model.units)}</strong>${model.offUnits ? `<small>${num(model.offUnits)} fuera del mapa, sin posición de rack</small>` : ''}</div><div class="inv-kpi"><span>Artículos</span><strong>${num(model.items.size)}</strong></div><div class="inv-kpi"><span>Artículos sin valoración</span><strong>${num(model.noCost)}</strong><small>${num(model.noCostUnits)} unidades</small></div></div>
        <div class="count-tabs" role="group" aria-label="Vistas del mapa">${[['mapa', 'Mapa de calor'], ['consolidar', 'Consolidar'], ['codigos', 'Códigos y nombres']].map(([k, l]) => `<button data-invmap="view" data-view="${k}" class="${ui.view === k ? 'active' : ''}" aria-pressed="${ui.view === k}">${l}</button>`).join('')}</div>${{ mapa: mapView, consolidar: consolidateView, codigos: codesView }[ui.view]()}`);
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
    if (act === 'open') { ui.open = true; returning = ''; }
    if (act === 'view') { ui.view = b.dataset.view; ui.limit = 40; }
    if (act === 'metric') ui.metric = b.dataset.metric;
    if (act === 'more') ui.limit += 40;
    if (act === 'zone') { ui.zone = ui.zone === b.dataset.zone ? '' : b.dataset.zone; ui.limit = 40; }
    const left = document.querySelector('.invmap-scroll')?.scrollLeft || 0;
    render();
    const grid = document.querySelector('.invmap-scroll'); if (grid) grid.scrollLeft = left;
    if (act === 'zone' && ui.zone) document.getElementById('invmapZone')?.scrollIntoView({ block: 'start', behavior: 'smooth' }); else if (act !== 'open') scrollTo(0, y);
  }, true);
  document.addEventListener('change', event => {
    const t = event.target;
    if (t.id === 'invmapFile' && t.files[0]) load(t.files[0]);
    if (t.id === 'invmapPriority') { ui.priority = t.value; ui.limit = 40; rows(); }
    if (t.id === 'invmapCommented') { ui.commented = t.checked; ui.limit = 40; rows(); }
  });
  document.addEventListener('input', event => { if (event.target.id === 'invmapSearch') { ui.query = event.target.value; ui.limit = 40; rows(); } });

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
