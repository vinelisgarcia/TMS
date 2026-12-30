/* Shared business rules. Rates are loaded from the private authenticated configuration. */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.TMSDomain = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';
  const key = value => String(value || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]/g, '');
  // Runtime-only business configuration, provided by the authenticated server.
  const rates = Object.create(null);
  const extras = Object.create(null);
  let helperRate = null;
  let reminders = [];
  let businessDefaultsReady = false;
  function setBusinessDefaults(config) {
    for (const key of Object.keys(rates)) delete rates[key];
    for (const key of Object.keys(extras)) delete extras[key];
    helperRate = null; reminders = []; businessDefaultsReady = false;
    if (!config) return false;
    const rateRows = config.rates;
    const extraRows = config.extras;
    if (!rateRows || !extraRows || !Number.isFinite(config.helper) || config.helper < 0) return false;
    const valid = (row, fields) => row && fields.every(field => Number.isFinite(row[field]) && row[field] >= 0);
    if (!Object.keys(rateRows).length || !Object.values(rateRows).every(row=>typeof row.label==='string' && valid(row,['large','small','container']))) return false;
    if (!Object.keys(extraRows).length || !Object.values(extraRows).every(row=>valid(row,['large','small']))) return false;
    for (const [key,value] of Object.entries(rateRows)) rates[key] = Object.freeze({...value});
    for (const [key,value] of Object.entries(extraRows)) extras[key] = Object.freeze({...value});
    helperRate = config.helper;
    reminders = Array.isArray(config.reminders) ? config.reminders.map(row=>({...row})) : [];
    businessDefaultsReady = true;
    return true;
  }
  function hasBusinessDefaults() { return businessDefaultsReady; }
  const isoDate = value => {
    if (/^\d{4}-\d{2}-\d{2}$/.test(value || '')) return value;
    const m = String(value || '').match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
    return m ? `${m[3]}-${m[2]}-${m[1]}` : '';
  };
  function invoiceKey(row) { return String(row.factura || '').trim().toUpperCase(); }
  function updateInvoiceEta(materials, invoice, eta, actor, timestamp) {
    const id=invoiceKey({factura:invoice});
    if(!id || !materials.some(row=>invoiceKey(row)===id))throw new Error('La factura debe estar identificada y tener materiales registrados.');
    const date=typeof eta==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(eta)&&!eta.startsWith('0000-')?new Date(eta+'T00:00:00Z'):null;
    if(!date || !Number.isFinite(date.getTime()) || date.toISOString().slice(0,10)!==eta)throw new Error('Selecciona una fecha ETA válida.');
    return materials.map(row=>invoiceKey(row)!==id || row.eta===eta?row:{...row,eta,updatedAt:timestamp,etaHistory:[...(Array.isArray(row.etaHistory)?row.etaHistory:[]),{from:row.eta||'',to:eta,at:timestamp,by:actor}]});
  }
  function transitState(row) {
    if (row.accountedAt || ['contabilizada','contabilizado'].includes(row.estado)) return 'accounted';
    if (row.receivedAt || ['recibida','recibido'].includes(row.estado)) return 'received';
    return 'active';
  }
  function activeTransit(row) { return transitState(row) === 'active'; }
  function transitChange(row, estado, fields, actor, timestamp) {
    return {...row,...fields,estado,updatedAt:timestamp,statusHistory:[...(row.statusHistory || []),{estado,at:timestamp,by:actor}]};
  }
  function transitNeed(line) {
    if (!line || line.archivedAt) return 0;
    const number = value => Number.isFinite(Number(value)) ? Math.max(0, Number(value)) : 0;
    let pending = number(line.cantidadPendienteSinStock);
    // Zero confirmed/dispatchable units can mean the whole material is missing.
    // Only an explicit unserved balance, not cantidadPendiente, may cap that need.
    if (line.cantidadPendienteServir !== undefined && line.cantidadPendienteServir !== null && line.cantidadPendienteServir !== '') pending = Math.min(pending, number(line.cantidadPendienteServir));
    const original = number(line.cantidadSolicitadaOriginal);
    if (original > 0) pending = Math.min(pending, Math.max(0, original - number(line.cantidadFacturada)));
    return pending;
  }
  function indexTransit(materials) {
    const index = new Map();
    for (const row of materials || []) {
      if (!activeTransit(row) || !(Number(row.cantidad) > 0)) continue;
      const code = key(row.codigoMaterial);
      if (!index.has(code)) index.set(code, []);
      index.get(code).push(row);
    }
    return index;
  }
  function transitForLine(line, materials, index, includePendingMatch = false) {
    const shortage = transitNeed(line);
    const pending = shortage || (includePendingMatch && line && !line.archivedAt && (!(Number(line.cantidadSolicitadaOriginal) > 0) || Number(line.cantidadFacturada || 0) < Number(line.cantidadSolicitadaOriginal)) ? Math.max(0, Number(line.cantidadPendienteServir ?? line.cantidadPendiente) || 0) : 0);
    const result = { pending, quantity: 0, covered: 0, invoices: [], eta: '', rows: [], note: '' };
    if (!pending || !line.articulo) return result;
    const rows = (index ? (index.get(key(line.articulo)) || []) : (materials || [])).filter(row => {
      if (!activeTransit(row) || key(row.codigoMaterial) !== key(line.articulo)) return false;
      if (row.cliente && ![line.clienteId, line.clienteNombre].some(value => key(value) === key(row.cliente))) return false;
      if (row.pedidoCliente && key(row.pedidoCliente) !== key(line.pedidoCliente)) return false;
      return Number(row.cantidad) > 0;
    }).sort((a, b) => (a.eta || '9999').localeCompare(b.eta || '9999'));
    result.rows = rows;
    result.quantity = rows.reduce((sum, row) => sum + Number(row.cantidad), 0);
    result.covered = Math.min(result.quantity, pending);
    let quantity = 0;
    for (const row of rows) {
      if (quantity >= pending) break;
      quantity += Number(row.cantidad);
      if (row.factura && !result.invoices.includes(row.factura)) result.invoices.push(row.factura);
      result.eta = row.eta || result.eta;
    }
    if (rows.length) result.note = `${pending} uds sin confirmar · ${result.covered} uds con coincidencia en tránsito · Factura ${result.invoices.join(', ') || 'sin identificar'} · ETA ${result.eta || 'por confirmar'} · Posible cobertura ${result.covered >= pending ? 'completa' : 'parcial'}, sin reserva confirmada`;
    return result;
  }
  function calendarDispatchSummary(lines, materials, index) {
    index = index || indexTransit(materials);
    const number = value => Number.isFinite(Number(value)) ? Number(value) : 0;
    const orders = new Set(), invoices = new Map();
    let confirmed = 0, pendingBilling = 0, unidentifiedOrders = 0;
    (lines || []).forEach(line => {
      const order = String(line.pedidoCliente || '').trim();
      if (order && order !== 'Sin pedido') orders.add(order);
      else unidentifiedOrders++;
      confirmed += number(line.montoPlanificado);
      pendingBilling += number(line.montoEntregadoNoFacturado || line.importeEntregadoNoFacturado || line.montoPendienteFacturar || 0);
      const transit = transitForLine(line, materials, index, true);
      const matches = new Map();
      transit.rows.forEach(row => {
        const invoice = invoiceKey(row);
        if (!invoices.has(invoice)) invoices.set(invoice, { key: invoice, invoice: String(row.factura || '').trim(), dates: new Set(), affected: [] });
        const entry = invoices.get(invoice);
        if (row.eta) entry.dates.add(row.eta);
        matches.set(invoice, (matches.get(invoice) || 0) + number(row.cantidad));
      });
      matches.forEach((quantity, invoice) => invoices.get(invoice).affected.push({ line, pending: transit.pending, shortage: transitNeed(line), transitQuantity: quantity }));
    });
    return {
      orders: orders.size, unidentifiedOrders, confirmed, pendingBilling, total: confirmed + pendingBilling,
      invoices: [...invoices.values()].map(entry => ({ ...entry, dates: [...entry.dates].sort() }))
        .sort((a, b) => (a.dates[0] || '9999').localeCompare(b.dates[0] || '9999') || a.key.localeCompare(b.key))
    };
  }
  function receiveInvoice(materials, invoice, received, actor, timestamp) {
    const id = invoiceKey({ factura: invoice });
    if (!id) throw new Error('La factura debe estar identificada.');
    if (!received && materials.some(row => invoiceKey(row) === id && transitState(row) === 'accounted')) throw new Error('Primero quita la marca de contabilización antes de volver la factura a tránsito.');
    return materials.map(row => {
      if (invoiceKey(row) !== id || (received ? !activeTransit(row) : activeTransit(row))) return row;
      return transitChange(row,received ? 'recibida' : 'en_transito',{receivedAt:received ? timestamp : '',receivedBy:received ? actor : ''},actor,timestamp);
    });
  }
  function accountInvoice(materials, invoice, accounted, actor, timestamp) {
    const id=invoiceKey({factura:invoice}),rows=materials.filter(row=>invoiceKey(row)===id);
    if(!id || !rows.length)throw new Error('La factura debe estar identificada y tener materiales registrados.');
    if(accounted && rows.some(activeTransit))throw new Error('Confirma la recepción de todas las líneas de la factura antes de marcarla contabilizada en SAP.');
    return materials.map(row=>{
      if(invoiceKey(row)!==id || (accounted ? transitState(row)==='accounted' : transitState(row)!=='accounted'))return row;
      return transitChange(row,accounted?'contabilizada':'recibida',{accountedAt:accounted?timestamp:'',accountedBy:accounted?actor:''},actor,timestamp);
    });
  }
  // Compare daily SAP snapshots by identifiers, not by descriptions or today’s calendar position.
  const sapId = value => String(value ?? '').trim().toUpperCase();
  const observedQty = value => value == null || value === '' || !Number.isFinite(Number(value)) || Number(value) < 0 ? null : Number(value);
  const qtyDiff = (a, b) => Math.round((a - b) * 1e9) / 1e9;
  function deliveryKey(line) {
    const parts = [line.clienteId, line.pedidoCliente, line.lineaPedidoCliente, line.articulo].map(sapId);
    return parts.every(Boolean) ? JSON.stringify(parts) : '';
  }
  function deliveryScope(line) {
    return JSON.stringify([isoDate(line.fechaPlanificada), sapId(line.camionAsignado), sapId(line.rutaNombre || line.zona), sapId(line.tripId || '1')]);
  }
  function compareDailyDeliveries(planned, previous, current, fecha) {
    const date = isoDate(fecha);
    const index = rows => {
      const result = new Map();
      for (const row of rows) {
        const id = deliveryKey(row);
        if (id) result.set(id, result.has(id) || row.entregaSap?.duplicada ? null : row);
      }
      return result;
    };
    const active = planned.filter(line => !line.archivedAt && isoDate(line.fechaPlanificada));
    const schedule = index(active), prior = index(previous), incoming = index(current);
    active.forEach(line => {
      const plannedDate = isoDate(line.fechaPlanificada);
      if (!date || plannedDate > date) return;
      const id = deliveryKey(line), scope = deliveryScope(line);
      const saved = line.controlEntrega?.scope === scope ? line.controlEntrega : null;
      if (saved && saved.date > date) return;
      const now = incoming.get(id), before = prior.get(id);
      const priorDate = isoDate(before?.fechaControl);
      const comparablePrior = priorDate && priorDate < date;
      const pending = observedQty(now?.entregaSap?.pendiente);
      const previousPending = saved?.date === date ? saved.previousPending :
        (saved?.lastPending ?? (comparablePrior ? observedQty(before.entregaSap?.pendiente) : null) ?? observedQty(line.entregaSap?.pendiente) ?? observedQty(line.cantidadPendienteServir));
      const priorDelivered = saved?.date === date ? saved.priorDelivered : saved?.delivered ?? null;
      const priorEvidence = saved?.date === date ? saved.priorEvidence : !!saved?.deliveryEvidence;
      if (!id || !schedule.get(id) || !now || pending === null) {
        line.controlEntrega = { ...saved, scope, date, previousPending, priorDelivered, priorEvidence, pending:null,
          review: !id || !schedule.get(id) || incoming.has(id) && !now ? 'Identificación duplicada o incompleta' : !now ? 'No figura en el control; no confirma entrega' : 'SAP no informa el saldo pendiente' };
        return;
      }
      const deliveredSap = observedQty(now.entregaSap.entregada);
      const baseDelivered = saved && 'baseDelivered' in saved ? saved.baseDelivered :
        (comparablePrior ? observedQty(before.entregaSap?.entregada) : null) ?? observedQty(line.entregaSap?.entregada);
      const basePending = saved && 'basePending' in saved ? saved.basePending : previousPending;
      const initialAmount = saved?.initialAmount ??
        (comparablePrior ? Number(before.montoEntregadoNoFacturado) || 0 : Number(line.montoEntregadoNoFacturado) || 0);
      // If SAP states the delivery quantity and no prior cumulative counter is known,
      // require that the entire original order was open and the quantity ties to the decrease.
      const direct = deliveredSap !== null && baseDelivered !== null ? Math.max(0, qtyDiff(deliveredSap, baseDelivered)) :
        deliveredSap !== null && basePending > 0 && basePending === observedQty(line.cantidadSolicitadaOriginal) &&
        qtyDiff(basePending, pending) === deliveredSap ? deliveredSap : null;
      const amount = Number(now.montoEntregadoNoFacturado) || 0;
      const reduced = basePending !== null && pending < basePending;
      const deliveryEvidence = direct > 0 || (direct === null && reduced && (amount > initialAmount || priorEvidence));
      line.controlEntrega = { scope, date, baseDelivered, basePending, initialAmount, previousPending, priorDelivered, priorEvidence, pending, lastPending:pending,
        delivered:direct ?? (deliveryEvidence ? priorDelivered : null), deliveryEvidence, review: !deliveryEvidence && reduced ? 'Bajó el saldo; entrega por verificar' : '' };
    });
  }
  function deliveryProgress(line) {
    const entry = line.controlEntrega;
    const valid = entry && entry.scope === deliveryScope(line);
    const pending = valid ? observedQty(entry.pending) : observedQty(line.cantidadPendienteServir ?? line.cantidadPendiente);
    const delivered = valid ? observedQty(entry.delivered) : null;
    const evidence = valid && !!entry.deliveryEvidence && pending !== null;
    return { pending, delivered: valid && pending !== null ? delivered : null, evidence, date:valid ? entry.date : '',
      review:valid ? entry.review || '' : '', previousPending:valid ? observedQty(entry.previousPending) : null,
      label:evidence ? pending > 0 ? 'Entregado parcial' : 'Entregado' : valid && entry.review ? 'Por verificar' : pending > 0 ? 'Pendiente' : 'Sin confirmar' };
  }
  function deliverySummary(items) {
    const lines = items.map(deliveryProgress);
    const anyDelivered = lines.some(row => row.evidence);
    const anyPending = lines.some(row => row.pending > 0);
    return anyDelivered && anyPending ? 'Entregado parcial' :
      anyDelivered && lines.every(row => row.evidence && row.pending === 0) ? 'Entregado' :
      lines.some(row => row.review) ? 'Por verificar' : '';
  }
  // A route's monetary amount and its customer's open SAP orders are different measures.
  // Index only the latest control; do not substitute scheduled splits for source rows.
  function indexCalendarControls(state) {
    const date = isoDate(state.controlFecha), clients = new Map(), plans = new Map(), assignments = new Map();
    const planDate = isoDate(state.planFecha);
    for (const row of state.planLineItems || []) {
      const id=deliveryKey(row);
      if (!id || row.archivedAt) continue;
      plans.set(id, plans.has(id) ? null : row);
    }
    for (const row of state.lineItems || []) {
      const id=deliveryKey(row);
      if (!id || row.archivedAt || !isoDate(row.fechaPlanificada)) continue;
      assignments.set(id,(assignments.get(id)||0)+1);
    }
    if (!state.controlLoaded || !date) return {date:'', clients};
    for (const row of state.controlLineItems || []) {
      const client = sapId(row.clienteId);
      if (!client || row.archivedAt || isoDate(row.fechaControl) !== date) continue;
      if (!clients.has(client)) clients.set(client, {lines:new Map(), unidentified:[]});
      const entry = clients.get(client), id = deliveryKey(row);
      if (!id) { entry.unidentified.push(row); continue; }
      if (entry.lines.has(id)) { entry.lines.set(id, {row, ambiguous:true}); continue; }
      entry.lines.set(id, {row, ambiguous:!!row.entregaSap?.duplicada});
    }
    return {date, clients, plans, assignments, planDate};
  }
  function controlOpenBalance(row) {
    // Vinelis's control rule: the SAP cumulative invoiced quantity is valid
    // for delivery follow-up. This is the order-level balance, not proof of
    // which truck delivered it, nor the amount in currency shown on the card.
    const explicit = observedQty(row.entregaSap?.pendiente);
    const requested = observedQty(row.cantidadSolicitadaOriginal), invoiced = observedQty(row.cantidadFacturada);
    if (requested !== null && requested > 0 && invoiced !== null && invoiced <= requested) {
      const quantity=qtyDiff(requested,invoiced);
      return {quantity,invoiced,review:explicit !== null && Math.abs(explicit-quantity)>1e-7};
    }
    // Explicit positive pending is still actionable, even if a column is
    // missing. It cannot establish that any units have been invoiced.
    if (explicit !== null && explicit > 0) return {quantity:explicit,invoiced:null,review:true};
    return {quantity:null,invoiced:null,review:true};
  }
  function calendarControlLine(line, index) {
    if (!index?.date) return null;
    const id=deliveryKey(line), record=index.clients.get(sapId(line.clienteId))?.lines.get(id);
    const plan=index.plans.get(id), planQty=observedQty(plan?.cantidadSolicitada), assignedQty=observedQty(line.cantidadSolicitada);
    const date=isoDate(line.fechaPlanificada), future=date && date>index.date;
    const result={date:index.date,planned:assignedQty,invoiced:null,delivered:null,pending:null,previousPending:assignedQty,label:'Por verificar',review:''};
    const unresolved=reason=>({...result,review:reason});
    if (future) return {...result,label:'Programado',review:'Control anterior a la fecha del despacho'};
    if (!date||!index.planDate||index.planDate>index.date) return unresolved('Sin programación anterior comparable');
    if (!id || !plan || (index.assignments.get(id)||0)!==1 || planQty===null || assignedQty===null || assignedQty!==planQty)
      return unresolved('Programación original no comparable o línea dividida');
    if (!record || record.ambiguous) return unresolved(record?.ambiguous?'Identificación duplicada':'No figura en el control');
    const before=controlOpenBalance(plan), after=controlOpenBalance(record.row);
    if (before.review || after.review || before.invoiced===null || after.invoiced===null ||
        observedQty(plan.cantidadSolicitadaOriginal)!==observedQty(record.row.cantidadSolicitadaOriginal) ||
        before.quantity===null || planQty>before.quantity) return unresolved('Cantidades de programación y control requieren revisión');
    const delta=qtyDiff(after.invoiced,before.invoiced);
    if (delta<0 || delta>planQty) return unresolved('Facturación fuera de la cantidad programada');
    const pending=qtyDiff(planQty,delta);
    return {...result,invoiced:delta,delivered:delta,pending,
      label:pending>0?(delta>0?'Entregado parcial':'Pendiente'):(planQty>0?'Entregado':'Sin unidades programadas')};
  }
  function calendarClientControl(group,index) {
    if (!index?.date || !sapId(group.codigo)) return null;
    const future=isoDate(group.fecha)>index.date, entry=index.clients.get(sapId(group.codigo));
    const orders=new Map(), scopeIds=new Set();
    let missingLines=0,unverifiedLines=0,progress=false,anyPending=false,allCompleted=true,applicable=0;
    for (const line of group.items||[]) {
      if(line.archivedAt)continue;
      const id=deliveryKey(line), orderId=sapId(line.pedidoCliente);
      if(id)scopeIds.add(id);
      if(!orders.has(orderId))orders.set(orderId,{id:orderId,pending:false,review:false,inScope:true,lines:0});
      const item=orders.get(orderId), control=calendarControlLine(line,index);
      if(future) continue;
      applicable++;
      if(control.pending>0){item.pending=true;item.lines++;anyPending=true;}
      if(control.delivered>0)progress=true;
      if(control.review){item.review=true;unverifiedLines++;if(control.review==='No figura en el control')missingLines++;}
      if(control.pending!==0||control.review||!(control.planned>0))allCompleted=false;
    }
    const otherOrders=new Set();
    for(const [id,record] of entry?.lines||[]) {
      if(!scopeIds.has(id)&&!record.ambiguous&&controlOpenBalance(record.row).quantity>0){
        const o=sapId(record.row.pedidoCliente);if(o)otherOrders.add(o);
      }
    }
    const all=[...orders.values()].sort((a,b)=>a.id.localeCompare(b.id,'es',{numeric:true}));
    const pending=all.filter(o=>o.pending&&o.id),review=all.filter(o=>o.review&&o.id),other=[...otherOrders].sort((a,b)=>a.localeCompare(b,'es',{numeric:true})).map(id=>({id}));
    const status=future?'Programado':progress&&anyPending?'Entregado parcial':allCompleted&&applicable?'Entregado':anyPending?'Pendiente de servir':unverifiedLines?'Por verificar':'Sin unidades programadas';
    return {date:index.date, planDate:index.planDate,future,hasControl:!!entry,pending,other,review,missingLines,unverifiedLines,
      partial:progress&&anyPending,status};
  }
  function orderKey(line) { return [line.clienteId || line.codigo, line.pedidoCliente, line.lineaPedidoCliente, line.articulo].map(key).join('|'); }
  function archiveSplitResidues(items, timestamp) {
    for (const row of items) {
      if (row.archivedAt || Number(row.cantidadPendiente) > 0 || !(Number(row.cantidadFacturada) > 0)) continue;
      if ((Number(row.montoPlanificado) || 0) !== 0 || (Number(row.montoEntregadoNoFacturado) || 0) !== 0) continue;
      if (items.some(other => other !== row && orderKey(other) === orderKey(row) && Number(other.cantidadPendiente) > 0 &&
        (other.fechaPlanificada !== row.fechaPlanificada || other.camionAsignado !== row.camionAsignado))) row.archivedAt = timestamp;
    }
  }
  function latestOrders(state) {
    const map = new Map();
    for (const line of [...(state.planLineItems || []), ...(state.lineItems || []), ...(state.controlLineItems || [])]) {
      const id = orderKey(line);
      // Split deliveries must not replace the complete source order.
      if (!map.has(id) || !line.manualProgramado) map.set(id, line);
    }
    const closed=new Set(state.sapPendingSync?.scope==='RD200'?(state.sapPendingSync.closedKeys||[]).map(parts=>JSON.stringify(parts)):[]);
    return [...map.values()].filter(row=>!closed.has(JSON.stringify([String(row.pedidoCliente||''),String(row.lineaPedidoCliente||'')])));
  }
  function buildQueue(state) {
    const sapKey=row=>JSON.stringify([String(row.pedidoCliente||''),String(row.lineaPedidoCliente||'')]);
    const sync=state.sapPendingSync?.scope==='RD200'?state.sapPendingSync:null;
    const closed=new Set((sync?.closedKeys||[]).map(parts=>JSON.stringify(parts)));
    const pending=new Set(sync?(state.controlLineItems||[]).filter(row=>Number(row.cantidadPendiente)>0).map(sapKey):[]);
    // A completed historical route isn't an assignment of a reopened SAP balance.
    // Keep historical row untouched; let its remaining order return to Por programar.
    const planned = new Set((state.lineItems || []).filter(row => row.fechaPlanificada && !row.archivedAt && !(sync&&row.estadoEntrega==='entregado'&&pending.has(sapKey(row)))).map(orderKey));
    return latestOrders(state).filter(row => !closed.has(sapKey(row)) && !planned.has(orderKey(row)) && Number(row.cantidadPendiente) > 0);
  }
  function calculateTrips(state) {
    const settings = state.costSettings || {};
    const groups = new Map();
    for (const line of state.lineItems || []) {
      if (!line.fechaPlanificada || line.archivedAt || line.camionAsignado === 'ALMACEN') continue;
      const date = isoDate(line.fechaPlanificada);
      const trip = String(line.tripId || '1');
      const id = [date, line.camionAsignado, trip].join('|');
      if (!groups.has(id)) groups.set(id, { id, date, truck: line.camionAsignado, trip, clients: new Map(), lines: [] });
      const group = groups.get(id);
      group.lines.push(line);
      const client = line.clienteId || line.clienteNombre;
      if (!group.clients.has(client)) group.clients.set(client, line);
    }
    const result = [...groups.values()].map(group => {
      const override = (settings.trips || {})[group.id] || {};
      const vehicle = override.vehicle || (settings.vehicles || {})[group.truck] || '';
      const issues = [];
      if (!vehicle) issues.push('Configurar tipo de vehículo');
      const clients = [...group.clients.values()].map(line => {
        const route = (state.routeConfigs || []).find(row => key(row.nombre || row.zona) === key(line.rutaNombre || line.zona));
        const zone = ((settings.routeZones || {})[line.rutaNombre || line.zona]) || (route && route.tariffZone) || '';
        const rate = rates[zone] && rates[zone][vehicle];
        if (rate === undefined) issues.push(`Tarifa pendiente: ${line.rutaNombre || line.zona || 'sin ruta'}`);
        const stop = (settings.clientStops || {})[line.clienteId] || 'standard';
        return { code: line.clienteId, name: line.clienteNombre, zone, rate, stop };
      }).sort((a, b) => (b.rate || 0) - (a.rate || 0) || String(a.code).localeCompare(String(b.code)));
      let usd = clients[0] && clients[0].rate;
      clients.forEach((client, index) => {
        if (!index) { client.charge = client.rate; return; }
        client.charge = (extras[client.stop] || {})[vehicle];
        if (client.charge === undefined) issues.push('Adicional no aplicable: revisar tarifa CT');
        else usd += client.charge;
      });
      const helper = override.helper ? helperRate : 0;
      if(override.helper && helperRate===null)issues.push('Tarifa de ayudante pendiente');
      if (usd !== undefined && helper!==null) usd += helper;
      if (issues.length) usd = null;
      const fx = Number((settings.fxByDate || {})[group.date]) || null;
      const dop = usd !== null && fx ? usd * fx : null;
      const requests = new Set(group.lines.flatMap(line => String(line.solicitudAlmacen || '').split(',').map(s => s.trim()).filter(Boolean)));
      const history = (settings.tripHistory || {})[group.id];
      const locked = history && history.lockedAt;
      return { ...group, clients: locked ? history.clients : clients, vehicle: locked ? history.vehicle : vehicle, issues: locked ? [] : issues, helper,
        usd: locked ? history.usd : usd, fx: locked ? (history.fx || fx) : fx,
        dop: locked ? (history.dop ?? (fx ? history.usd * fx : null)) : dop, lockedAt: locked ? history.lockedAt : '', requests: requests.size,
        routes: locked ? history.routes : [...new Set(group.lines.map(line => line.rutaNombre || line.zona).filter(Boolean))],
        orderRefs: locked ? history.orderRefs : [...new Set(group.lines.map(line => key(line.clienteId)+'|'+key(line.pedidoCliente)))],
        executed: !!(locked || group.lines.some(line => line.fechaCierreRuta)) };
    });
    for (const [id, snapshot] of Object.entries(settings.tripHistory || {})) {
      if (snapshot.lockedAt && !result.some(row => row.id === id)) {
        const fx = snapshot.fx || Number((settings.fxByDate || {})[snapshot.date]) || null;
        result.push({ ...snapshot, id, fx, dop: snapshot.dop ?? (fx ? snapshot.usd * fx : null), lines: [], executed: true, issues: [] });
      }
    }
    return result.sort((a, b) => a.date.localeCompare(b.date) || a.id.localeCompare(b.id));
  }
  function warehouseCosts(state) {
    const settings = state.costSettings || {};
    const rate = settings.preparationRateUsd === null || settings.preparationRateUsd === undefined || settings.preparationRateUsd === '' ? null : Number(settings.preparationRateUsd);
    const requests = new Map();
    for (const row of [...(state.solicitudesPlanAlmacen || []), ...(state.solicitudesControlAlmacen || [])]) {
      if (!row.solicitud) continue;
      if (!requests.has(row.solicitud)) requests.set(row.solicitud, []);
      requests.get(row.solicitud).push(row);
    }
    return [...requests.entries()].map(([id, rows]) => {
      const latest = new Map();
      rows.forEach(row => latest.set([row.codigo, row.pedidoCliente, row.lineaPedidoCliente, row.articulo].map(key).join('|'), row));
      const lines = [...latest.values()];
      const prepared = lines.length > 0 && lines.every(row => Number(row.cantidadPendiente) <= 0 && Number(row.cantidadCompletada) > 0);
      const partial = !prepared && lines.some(row => Number(row.cantidadCompletada) > 0);
      const dates=lines.map(row=>isoDate(row.fechaFinalizada || row.fechaEnvio || row.fechaLiberacion || '')).filter(Boolean).sort();
      return { id, date: dates.at(-1) || '', prepared, partial, lines: lines.length, usd: prepared && rate !== null ? rate : null };
    });
  }
  function reminderSeeds() { return reminders.map(row=>({...row})); }
  return { key, rates, extras, setBusinessDefaults, hasBusinessDefaults, isoDate, invoiceKey, updateInvoiceEta, transitState, activeTransit, transitNeed, transitForLine, indexTransit, calendarDispatchSummary, deliveryScope, deliveryKey, compareDailyDeliveries, deliveryProgress, deliverySummary, indexCalendarControls, calendarClientControl, calendarControlLine, controlOpenBalance, receiveInvoice, accountInvoice, orderKey, archiveSplitResidues, latestOrders, buildQueue, calculateTrips, warehouseCosts, reminderSeeds };
});
