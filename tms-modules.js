(function () {
  'use strict';
  const modules = {
    rutas: { title: 'Gestión de rutas', label: 'Rutas', icon: '<path d="M3 18h4l3-12h4l3 12h4M10 6l-2 8m8-8 2 8M12 12v2m0 3v2"/>', views: ['dashboard','calendario','prioridades','incidenciasDespacho','solicitudesAlmacen','configClientes','importar'] },
    inventarios: { title: 'Gestión de inventarios', label: 'Inventarios', icon: '<path d="m3 7 9-4 9 4v10l-9 4-9-4zM3 7l9 4 9-4m-9 4v10M7 5l10 5"/>', views: ['inventario','showroom'] },
    importaciones: { title: 'Gestión de importaciones', label: 'Importaciones', icon: '<path d="M3 18h18M5 15h14l2-6-9-3-9 3 2 6Zm7-9V3m-4 7h.01M12 11h.01M16 10h.01"/>', views: ['materialesTransito','packingMiami','auditoriaJamaica','eur1','importaciones'] },
    comercial: { title: 'Comercial', label: 'Comercial', icon: '<path d="M4 8h16v11H4zM9 8V5h6v3M4 12h16m-9 0v2h2v-2"/>', views: ['comercial','calendario'] },
    facturacion: { title: 'Facturación', label: 'Facturación', icon: '<path d="M6 3h9l4 4v14H6zM15 3v5h4M9 12h7M9 16h7"/>', views: ['fiscalXml'] },
    configuracion: { title: 'Configuración', label: 'Configuración', icon: '<path d="M12 8a4 4 0 1 0 0 8 4 4 0 0 0 0-8ZM12 2v3m0 14v3M2 12h3m14 0h3M5 5l2 2m10 10 2 2M5 19l2-2M17 7l2-2"/>', views: ['configClientes','auditoriaSistema'] }
  };
  const permission = {configClientes:'configuracion'};
  const canSee = id => !!window.TMSAuditCore?.hasPermission(permission[id] || id, 'ver');
  const jamaicaViews = { comercial: ['calendario'], rutas: ['calendario'], importaciones: ['materialesTransito','importaciones','auditoriaJamaica'] };
  const countryCore = () => window.TMSCountryContext;
  const market = () => countryCore()?.allowed() && countryCore().get() === 'JM' ? 'JM' : 'DO';
  const isCountryModule = id => Object.hasOwn(jamaicaViews, id);
  const viewsFor = id => market() === 'JM' && isCountryModule(id) ? jamaicaViews[id] : (modules[id]?.views || []);
  const moduleAvailable = id => viewsFor(id).some(canSee);
  const countryInUrl = () => new URL(location.href).searchParams.get('pais') === 'JM' ? 'JM' : 'DO';
  const moduleFromUrl = () => {
    const key = new URL(location.href).searchParams.get('modulo');
    return Object.hasOwn(modules, key) ? key : null;
  };
  const moduleUrl = (id, selectedMarket = market()) => {
    const url = new URL(location.href);
    if (id) url.searchParams.set('modulo', id);
    else url.searchParams.delete('modulo');
    if (selectedMarket === 'JM' && (!id || isCountryModule(id))) url.searchParams.set('pais', 'JM');
    else url.searchParams.delete('pais');
    return url.pathname + url.search + url.hash;
  };
  const navKey = 'tmsModulePosition';
  let current = moduleFromUrl(), position = 0, returning = false;
  let syncingCountry = false, bottomSignature = '';
  let initialized = false, previousView = '', sapNavigate, homeSignature = '';
  const subviews = new Map();
  const activeView = () => document.querySelector('.view.active')?.id;
  function blocked() {
    const sap = document.getElementById('sapModuleDialog');
    return (window.TMSAuditCore?.hasUnsubmittedDraft?.() === true) || !!window.TMSJamaicaDispatch?.hasDraft?.() || countryCore()?.canChange?.() === false ||
      !!(sap?.open && Array.from(sap.querySelectorAll('input[type="file"]')).some(input => input.files?.length));
  }
  function warnDraft() {
    window.alert('Tienes cambios sin guardar. Termina o cancela la edición antes de cambiar de módulo.');
  }
  function switchModule(next, previousMarket = market()) {
    const active = activeView();
    if (current && active !== 'importar' && window.TMSModuleContains(active) && canSee(active)) subviews.set(previousMarket + ':' + current, active);
    const sap = document.getElementById('sapModuleDialog');
    if (sap?.open) sap.close();
    previousView = '';
    document.querySelector('#content > .module-empty')?.remove();
    current = next;
    initialized = false;
    update();
    window.TMSJamaicaDispatch?.refresh?.();
    const focus = [...document.querySelectorAll('#tmsWorkspaceNav [aria-current="page"],#tmsWorkspaceNav summary.current-more')]
      .find(link => link.getClientRects().length);
    if (!document.getElementById('sapModuleDialog')?.open) focus?.focus();
  }
  function onPop(event) {
    const next = moduleFromUrl(), to = event.state?.[navKey];
    if (returning) { returning = false; return; }
    const nextMarket = countryCore()?.allowed() ? (next && !isCountryModule(next) ? market() : countryInUrl()) : 'DO';
    if ((next !== current || nextMarket !== market()) && blocked() && Number.isInteger(to) && to !== position) {
      returning = true;
      history.go(position - to);
      warnDraft();
      return;
    }
    if (Number.isInteger(to)) position = to;
    const oldMarket = market(), changedMarket = nextMarket !== oldMarket;
    if (changedMarket) {
      syncingCountry = true;
      try { countryCore()?.set(nextMarket); }
      finally { syncingCountry = false; }
    }
    if (current !== next || changedMarket) switchModule(next, oldMarket);
  }
  window.TMSModuleContains = id => !!(current && viewsFor(current).includes(id));
  function render() {
    const home = document.getElementById('moduleHome');
    if (!home) return;
    const entries = Object.entries(modules).filter(([id]) => moduleAvailable(id));
    const signature = [String(countryCore()?.allowed() === true), market(), ...entries.map(([id]) => moduleUrl(id))].join('|');
    if (signature === homeSignature) return;
    homeSignature = signature;
    const focused = document.activeElement?.id === 'tmsOperationCountry';
    const selector = !countryCore()?.allowed() ? '' :
      '<div class="module-country"><label for="tmsOperationCountry">País de operación</label><select id="tmsOperationCountry"><option value="DO">República Dominicana</option><option value="JM">Jamaica</option></select></div>';
    const cards = collection => collection.map(([id,module]) => `<div class="module-card-group"><a class="module-card" href="?modulo=${id}" data-tms-module="${id}" aria-label="${module.title}"><span class="module-icon" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round">${module.icon}</svg></span><span class="module-card-body"><strong>${module.label}</strong></span></a></div>`).join('');
    const primary = selector ? entries.filter(([id]) => isCountryModule(id)) : entries;
    const other = selector ? entries.filter(([id]) => !isCountryModule(id)) : [];
    const dayLinks = (market() === 'JM'
      ? [['rutas','calendario','Calendario de Jamaica'],['comercial','calendario','Pedidos de Jamaica'],['importaciones','materialesTransito','Materiales en tránsito · Jamaica']]
      : [['rutas','calendario','Calendario de despacho'],['rutas','prioridades','Prioridades'],['rutas','solicitudesAlmacen','Solicitudes a almacén']])
      .filter(([id,view]) => viewsFor(id).includes(view) && canSee(view));
    const today = dayLinks.length ? '<section class="module-today" aria-labelledby="moduleTodayTitle"><h2 id="moduleTodayTitle">Accesos rápidos</h2><div class="module-today-links">' +
      dayLinks.map(([id,view,label]) => `<a href="?modulo=${id}" data-tms-module="${id}" data-tms-view="${view}">${label}</a>`).join('') + '</div></section>' : '';
    home.innerHTML = '<div class="module-home-heading"><h1>Hoy</h1>' + selector + '</div>' + today + '<h2 class="workspace-modules-heading">Módulos</h2><div class="module-cards">' + cards(primary) + '</div>' +
      (other.length ? '<section class="module-independent" aria-labelledby="moduleIndependentTitle"><h2 id="moduleIndependentTitle">Módulos generales</h2><div class="module-cards">' + cards(other) + '</div></section>' : '');
    const select = home.querySelector('#tmsOperationCountry');
    if (select) { select.value = market(); if (focused) select.focus(); }
    home.querySelectorAll('[data-tms-module]').forEach(link => {
      link.href = moduleUrl(link.dataset.tmsModule);
    });
    if (!home.querySelector('.module-card')) home.querySelector('.module-cards').innerHTML = '<p>No tienes módulos asignados. Solicita acceso a un administrador.</p>';
  }
  function renderBottom() {
    const nav = document.getElementById('tmsWorkspaceNav');
    if (!nav) return;
    const primary = [null,'rutas','inventarios','comercial'].filter(id => !id || moduleAvailable(id));
    const extra = ['importaciones','facturacion','configuracion'].filter(moduleAvailable);
    const signature = JSON.stringify([current,market(),primary,extra,...primary.concat(extra).map(id=>moduleUrl(id))]);
    if (signature === bottomSignature) return;
    bottomSignature = signature;
    const icon = path => '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + path + '</svg>';
    const link = (id, css='') => `<a class="tms-workspace-link ${css}" href="?modulo=${id || ''}" data-tms-module="${id || ''}"${current===id?' aria-current="page"':''}>${icon(id ? modules[id].icon : '<path d="m3 11 9-8 9 8M5 10v10h5v-6h4v6h5V10"/>')}<span>${id ? modules[id].label : 'Hoy'}</span></a>`;
    nav.innerHTML = primary.map(id=>link(id)).join('') +
      (extra.length ? '<details class="tms-workspace-more"><summary class="tms-workspace-link' + (extra.includes(current) ? ' current-more' : '') + '">' +
        icon('<path d="M5 12h.1m6.9 0h.1m6.9 0h.1" stroke-width="3"/>') + '<span>Más</span></summary><div class="tms-workspace-extra">' +
        extra.map(id=>link(id)).join('') + '</div></details>' + extra.map(id=>link(id,'desktop-nav')).join('') : '');
    nav.querySelectorAll('a[data-tms-module]').forEach(a => { a.href=moduleUrl(a.dataset.tmsModule || null); });
  }
  function update() {
    if (syncingCountry || !window.TMSAuditCore || typeof APP === 'undefined' || !APP.currentUserProfile || document.getElementById('mainLayout').style.display === 'none') return;
    render();
    renderBottom();
    document.body.classList.toggle('module-home', !current);
    const back = document.getElementById('moduleBack');
    back.hidden = !current;
    back.href = moduleUrl(null);
    document.getElementById('mobileHomeLink').href = moduleUrl(null);
    if (current) back.querySelector('span').textContent = modules[current].title;
    document.querySelectorAll('#sidebar .nav-btn').forEach(button => {
      const id = button.id.replace(/^nav-/, '');
      button.classList.toggle('module-outside', !window.TMSModuleContains(id));
    });
    document.querySelectorAll('#mobileModuleSelect option[value]').forEach(opt => {
      opt.hidden = !canSee(opt.value) || !window.TMSModuleContains(opt.value);
    });
    const configLabel = document.querySelector('#nav-configClientes .nav-label');
    if (configLabel) configLabel.textContent = current === 'rutas' ? 'Clientes y rutas' : 'Configuración';
    const configTitle = document.querySelector('#configClientes .view-title');
    if (configTitle) configTitle.textContent = current === 'rutas' ? 'Clientes y rutas' : 'Configuración';
    const importButton = document.getElementById('nav-importar');
    if (importButton) importButton.querySelector('.nav-label').textContent = 'Actualizar datos SAP';
    if (current && !moduleAvailable(current)) {
      // Keep the requested module while access is still unverified, so a
      // delayed connection can open it after permissions arrive.
      if (APP.currentUserProfile?.rol === 'Sin perfil') { document.body.classList.add('module-home'); back.hidden=true; return; }
      current = null;
      initialized = false;
      history.replaceState(history.state, '', moduleUrl(null));
      update(); return;
    }
    const view = activeView();
    if (current && (!initialized || (view && (!viewsFor(current).includes(view) || !canSee(view))))) {
      initialized = true;
      const remembered = subviews.get(market() + ':' + current);
      const first = remembered && viewsFor(current).includes(remembered) && canSee(remembered) ? remembered :
        viewsFor(current).find(id => id !== 'importar' && id !== 'auditoriaJamaica' && canSee(id));
      if (first && first !== activeView()) window.cambiarVista(first, document.getElementById('nav-' + first));
      else if (!first && viewsFor(current).includes('auditoriaJamaica') && canSee('auditoriaJamaica')) {
        document.querySelectorAll('.view').forEach(view => view.classList.remove('active'));
        const note = document.createElement('div'); note.className = 'module-empty'; note.textContent = 'Selecciona Auditoría Jamaica en el menú para abrirla.'; document.getElementById('content').prepend(note);
      }
      else if (!first && viewsFor(current).includes('importar') && canSee('importar')) openSap();
    }
  }
  function openSap() {
    if (market() === 'JM' || !canSee('importar')) return;
    const dialog = document.getElementById('sapModuleDialog');
    previousView = document.querySelector('.view.active')?.id || '';
    sapNavigate('importar', document.getElementById('nav-importar'));
    if (!dialog.open) dialog.showModal();
  }
  function closeSap() {
    const dialog = document.getElementById('sapModuleDialog');
    if (dialog.open) dialog.close();
    if (previousView && previousView !== 'importar' && canSee(previousView)) window.cambiarVista(previousView, document.getElementById('nav-' + previousView));
  }
  window.addEventListener('DOMContentLoaded', () => {
    const main = document.getElementById('mainLayout');
    const home = document.createElement('main'); home.id = 'moduleHome'; main.prepend(home);
    const workspaceNav = document.createElement('nav');
    workspaceNav.id = 'tmsWorkspaceNav';
    workspaceNav.setAttribute('aria-label','Navegación principal');
    main.appendChild(workspaceNav);
    document.addEventListener('click', event => {
      const more = workspaceNav.querySelector('details[open]');
      if (more && !event.target.closest?.('.tms-workspace-more summary')) more.open=false;
    });
    document.addEventListener('keydown', event => {
      const more = workspaceNav.querySelector('details[open]');
      if (more && event.key === 'Escape') { more.open=false; more.querySelector('summary').focus(); }
    });
    const mobileBack = document.createElement('a'); mobileBack.id = 'mobileHomeLink'; mobileBack.href = moduleUrl(null); mobileBack.textContent = '← Inicio'; main.insertBefore(mobileBack, document.getElementById('mobileModuleNav'));
    const back = document.createElement('a'); back.id = 'moduleBack'; back.href = moduleUrl(null); back.innerHTML = '← Inicio <span></span>'; document.getElementById('sidebar').prepend(back);
    const dialog = document.createElement('dialog'); dialog.id = 'sapModuleDialog'; dialog.setAttribute('aria-labelledby','sapDialogTitle');
    dialog.innerHTML = '<header class="sap-dialog-header"><div class="sap-dialog-heading"><span class="sap-dialog-mark" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none"><path d="M12 16V4m-4 4 4-4 4 4M5 15v4a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1v-4" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/></svg></span><div><span class="sap-dialog-eyebrow">GESTIÓN DE RUTAS</span><h2 id="sapDialogTitle">Actualizar datos SAP</h2><p>Mantén la operación al día con tus últimos archivos.</p></div></div><button class="sap-dialog-close" type="button" aria-label="Cerrar">×</button></header><div class="sap-dialog-content"></div>';
    dialog.querySelector('.sap-dialog-content').appendChild(document.getElementById('importar')); document.body.appendChild(dialog);
    dialog.querySelector('header button').addEventListener('click', closeSap);
    dialog.addEventListener('cancel', event => { event.preventDefault(); closeSap(); });
    dialog.addEventListener('click', event => { if (event.target === dialog) closeSap(); });
    document.getElementById('nav-importar').onclick = openSap;
    const original = window.cambiarVista; sapNavigate = original;
    window.cambiarVista = function (id, button) {
      if (market() === 'JM' && current && isCountryModule(current) && !viewsFor(current).includes(id)) return;
      if (id === 'importar' && !dialog.open && current === 'rutas') { openSap(); return; }
      if (dialog.open && id !== 'importar') dialog.close();
      return original(id, button);
    };
    position = Number.isInteger(history.state?.[navKey]) ? history.state[navKey] : 0;
    history.replaceState({ ...history.state, [navKey]: position }, '');
    window.addEventListener('popstate', onPop);
    document.addEventListener('click', event => {
      const link = event.target.closest?.('[data-tms-module],#moduleBack,#mobileHomeLink');
      if (!link || event.defaultPrevented || event.button !== 0 || event.ctrlKey || event.metaKey || event.shiftKey || event.altKey) return;
      event.preventDefault();
      const next = link.dataset.tmsModule || null;
      if (next === current || returning || (next && !moduleAvailable(next))) return;
      if (blocked()) { warnDraft(); return; }
      history.pushState({ ...history.state, [navKey]: ++position }, '', moduleUrl(next));
      const view = link.dataset.tmsView;
      if (view && viewsFor(next).includes(view) && canSee(view)) subviews.set(market() + ':' + next, view);
      switchModule(next);
    });
    document.addEventListener('change', event => {
      const select = event.target;
      if (select.id !== 'tmsOperationCountry' || current || !countryCore()?.allowed()) return;
      const next = select.value === 'JM' ? 'JM' : 'DO';
      if (next === market()) return;
      if (blocked()) { select.value = market(); warnDraft(); return; }
      history.pushState({ ...history.state, [navKey]: ++position }, '', moduleUrl(null, next));
      countryCore().set(next);
    });
    window.addEventListener('tms-country-context-changed', update);
    window.addEventListener('tms-permissions-changed', update);
    update();
  });
})();
