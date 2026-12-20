(function () {
  'use strict';
  const instances = new WeakMap();
  const events = ['tms-dispatch-amounts-updated', 'tms-permissions-changed', 'tms-country-context-changed', 'tms-mx-hoy-updated'];
  const messages = {
    unsupported: 'No hay un ranking de montos de despacho para Jamaica.',
    restricted: 'Tu perfil no tiene acceso a estos montos.',
    notSynced: 'El ranking se mostrará cuando se sincronicen los datos.',
    noSource: 'No hay datos SAP cargados para el ranking.'
  };

  function add(parent, tag, label, className) {
    const el = document.createElement(tag);
    if (className) el.className = className;
    if (label) el.textContent = label;
    parent.appendChild(el);
    return el;
  }

  function mount(container, {market = 'DO'} = {}) {
    if (!container) return;
    unmount(container);
    container.classList.add('hoy-amounts');
    const state = { signature: null, queued: false };
    instances.set(container, state);
    function render() {
      if (!container.isConnected) { unmount(container); return; }
      const mx = market === 'MX' ? window.TMSMexicoPilot?.hoySnapshot() : null;
      const result = market === 'MX'
        ? {status: mx?.routes === 'ready' ? 'ready' : mx?.routes === 'error' ? 'error' : mx ? 'notSynced' : 'restricted', rows:mx?.ranking}
        : window.TMSAuditCore?.readHoyDispatchAmounts?.(market);
      const rows = result?.status === 'ready' && Array.isArray(result.rows) ? result.rows : [];
      const label = result?.status === 'ready' ? 'Sin montos pendientes para mostrar.' :
        messages[result?.status] || 'Montos no disponibles.';
      const signature = JSON.stringify([result?.status, rows]);
      if (state.signature === signature) return;
      state.signature = signature;
      container.replaceChildren();
      if (rows.length === 0) { add(container, 'p', label); return; }
      const list = add(container, 'ol', '', 'hoy-amounts-ranking' + (rows.length > 5 ? ' hoy-amounts-split' : ''));
      list.setAttribute('role', 'list');
      list.setAttribute('aria-label', 'Ranking de clientes por monto pendiente de despacho');
      rows.forEach((row, i) => {
        const li = add(list, 'li', '', 'hoy-amounts-row');
        add(li, 'span', String(i + 1).padStart(2, '0'), 'hoy-amounts-place');
        add(li, 'span', row.name, 'hoy-amounts-name hoy-amounts-desktop-name');
        const mobileName = add(li, 'button', row.name, 'hoy-amounts-name hoy-amounts-mobile-name');
        mobileName.type = 'button';
        mobileName.setAttribute('aria-label', 'Ver cliente: ' + row.name);
        mobileName.setAttribute('aria-haspopup', 'dialog');
        mobileName.addEventListener('click', () => window.TMSCompactMobile?.client(row.name, row.amount));
        add(li, 'strong', row.amount, 'hoy-amounts-value');
      });
      add(container, 'p', market === 'MX' ? 'SAP · Importe confirmado no entregado (MXN).' : 'Según el Dashboard de Rutas.', 'hoy-amounts-source');
    }
    state.refresh = () => {
      if (state.queued) return;
      state.queued = true;
      queueMicrotask(() => {
        state.queued = false;
        if (instances.get(container) === state) render();
      });
    };
    for (const event of events) window.addEventListener(event, state.refresh);
    const header = document.getElementById('appHeader');
    if (header && typeof MutationObserver === 'function') {
      state.observer = new MutationObserver(state.refresh);
      state.observer.observe(header, { childList: true, subtree: true, characterData: true, attributes: true, attributeFilter: ['title'] });
    }
    render();
  }

  function unmount(container) {
    const state = instances.get(container);
    if (!state) return;
    for (const event of events) window.removeEventListener(event, state.refresh);
    state.observer?.disconnect();
    instances.delete(container);
    container.replaceChildren();
  }

  window.TMSHoyAmounts = Object.freeze({ mount, unmount });
})();
