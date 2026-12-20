(function () {
  'use strict';
  const modules = {
    rutas: { title: 'Gestión de rutas', label: 'Rutas', icon: '<path d="M3 18h4l3-12h4l3 12h4M10 6l-2 8m8-8 2 8M12 12v2m0 3v2"/>', views: ['calendario','dashboard','prioridades','incidenciasDespacho','configClientes','importar'] },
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
  const market = () => countryCore()?.get() || 'DO';
  const isMexico = () => market()==='MX';
  const isCountryModule = id => Object.hasOwn(jamaicaViews, id);
  const mexicoViews = {rutas:['calendario'],importaciones:['importaciones','materialesTransito']};
  const mexicoImports = id => mexicoViews.importaciones.includes(id);
  const viewsFor = id => isMexico() ? mexicoViews[id] || [] : market() === 'JM' && isCountryModule(id) ? jamaicaViews[id] : (modules[id]?.views || []);
  const moduleAvailable = id => id === 'hoy' || (isMexico() ? Object.hasOwn(mexicoViews,id) : viewsFor(id).some(canSee));
  const isLanding = id => id === 'hoy';
  const countryInUrl = () => {
    const candidate=new URL(location.href).searchParams.get('pais');
    return candidate==='MX'?'MX':candidate==='JM'?'JM':'DO';
  };
  const mxImportViewInUrl = () => {
    const value=new URL(location.href).searchParams.get('vista');
    return mexicoImports(value)?value:null;
  };
  const routeDeepViews = new Set(['calendario','dashboard','prioridades','incidenciasDespacho','configClientes']);
  const routeViewInUrl = () => {
    const url = new URL(location.href);
    const view = url.searchParams.get('vista') || url.hash.slice(1);
    if (routeDeepViews.has(view)) return view;
    return url.searchParams.get('modulo') === 'dashboard' ? 'dashboard' : null;
  };
  const moduleFromUrl = () => {
    const key = new URL(location.href).searchParams.get('modulo');
    if (key === 'dashboard') return 'rutas';
    return key === 'hoy' || Object.hasOwn(modules, key) ? key : 'hoy';
  };
  const moduleUrl = (id, selectedMarket = market(), routeView = null) => {
    const url = new URL(location.href);
    if (id) url.searchParams.set('modulo', id);
    else url.searchParams.delete('modulo');
    if (selectedMarket==='MX'||(selectedMarket==='JM'&&(isLanding(id)||isCountryModule(id)))) url.searchParams.set('pais',selectedMarket);
    else url.searchParams.delete('pais');
    // Don't leak a route deep link into links for other modules, or back into
    // the main Rutas entry point that should open Calendario.
    if (routeDeepViews.has(url.searchParams.get('vista'))||mexicoImports(url.searchParams.get('vista'))) url.searchParams.delete('vista');
    if (routeDeepViews.has(url.hash.slice(1))) url.hash = '';
    if (id === 'rutas' && routeDeepViews.has(routeView) && routeView !== 'calendario' && selectedMarket!=='MX') url.searchParams.set('vista', routeView);
    if (id==='importaciones'&&mexicoImports(routeView))url.searchParams.set('vista',routeView);
    return url.pathname + url.search + url.hash;
  };
  const navKey = 'tmsModulePosition';
  let current = moduleFromUrl(), position = 0, returning = false;
  let syncingCountry = false, bottomSignature = '';
  let initialized = false, previousView = '', sapNavigate, homeSignature = '', todayCleanup;
  const subviews = new Map();
  function prepareWorkspaceHeader() {
    const header = document.getElementById('appHeader');
    const badge = document.getElementById('userBadge');
    const email = document.getElementById('userEmail');
    const logout = document.getElementById('logoutBtn');
    if (!header || !badge || !email || !logout || header.classList.contains('tms-topbar')) return;
    const save = document.getElementById('saveStateBtn');
    const undo = document.getElementById('undoStateBtn');
    if (save && !save.title) save.title = 'Guardar cambios';
    if (undo && !undo.title) undo.title = 'Revertir último cambio';
    if (undo && !undo.hasAttribute('aria-label')) undo.setAttribute('aria-label','Revertir último cambio');
    const desktop = window.matchMedia('(min-width:901px)');
    const details = document.createElement('details');
    details.className = 'tms-topbar-profile';
    const summary = document.createElement('summary');
    summary.setAttribute('aria-label','Tu perfil');
    summary.title = 'Tu perfil';
    summary.innerHTML = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" aria-hidden="true"><circle cx="12" cy="8" r="3"/><path d="M6 20v-2a6 6 0 0 1 12 0v2"/></svg><span>Tu perfil</span>';
    const panel = document.createElement('div');
    panel.className = 'tms-topbar-profile-panel';
    const syncText = document.createElement('small');
    syncText.className = 'tms-topbar-profile-sync';
    details.append(summary, panel);
    badge.append(details);
    const actions = document.createElement('div');
    actions.className = 'tms-topbar-profile-actions';
    const themeButton = document.createElement('button');
    themeButton.type = 'button';
    themeButton.className = 'tms-topbar-dark-mode';
    themeButton.setAttribute('aria-label','Modo oscuro');
    themeButton.innerHTML = '<svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M20.9 13.34A9 9 0 1 1 10.66 3.1a7 7 0 0 0 10.24 10.24Z"/></svg>';
    themeButton.addEventListener('click', () => window.toggleProfileDarkMode?.());
    actions.append(logout, themeButton);
    panel.append(email, syncText, actions);
    function syncThemeControl() {
      const dark = document.body.dataset.theme === 'dark';
      themeButton.setAttribute('aria-pressed',String(dark));
      themeButton.title = dark ? 'Desactivar modo oscuro' : 'Activar modo oscuro';
    }
    syncThemeControl();
    if (typeof MutationObserver === 'function') new MutationObserver(syncThemeControl)
      .observe(document.body, {attributes:true,attributeFilter:['data-theme']});
    panel.classList.toggle('tms-topbar-profile-compact', !desktop.matches);
    function syncHeaderControls() {
      const syncBadge = document.getElementById('tmsSyncBadge');
      const reading = document.getElementById('readingSizeButton');
      if (reading && reading.parentNode !== actions) actions.append(reading);
      const controls = [badge, save, undo, syncBadge].filter(node=>node?.parentNode===header);
      let next = null;
      // Match visual and keyboard order without replacing the existing controls or handlers.
      for (let i = controls.length - 1; i >= 0; --i) {
        const node = controls[i];
        if (node.nextElementSibling !== next) header.insertBefore(node, next);
        next = node;
      }
      const text = syncBadge?.textContent?.trim() || '';
      if (syncText.textContent !== text) syncText.textContent = text;
    }
    function resize() {
      panel.classList.toggle('tms-topbar-profile-compact', !desktop.matches);
      syncHeaderControls();
    }
    if (typeof desktop.addEventListener === 'function') desktop.addEventListener('change', resize);
    else desktop.addListener?.(resize);
    document.addEventListener('click', event => {
      if (details.open && !details.contains(event.target)) details.open=false;
    });
    details.addEventListener('keydown', event => {
      if (details.open && event.key === 'Escape') { event.preventDefault(); details.open=false; summary.focus(); }
    });
    header.classList.add('tms-topbar');
    document.body.classList.add('tms-topbar-ready');
    resize();
    if (typeof MutationObserver === 'function') new MutationObserver(syncHeaderControls)
      .observe(header, {childList:true,subtree:true,characterData:true});
  }
  const activeView = () => {
    const view=document.querySelector('.view.active');
    return view?.dataset?.mxView || view?.id;
  };
  const availableRouteView = view => routeDeepViews.has(view) && viewsFor('rutas').includes(view) && canSee(view);
  const routeTarget = view => availableRouteView(view) ? view : viewsFor('rutas').find(availableRouteView);
  let sapReturnFocus;
  function blocked(nextMarket) {
    const sap = document.getElementById('sapModuleDialog');
    return (window.TMSAuditCore?.hasUnsubmittedDraft?.() === true) || !!window.TMSJamaicaDispatch?.hasDraft?.() || countryCore()?.canChange?.(nextMarket) === false ||
      !!(sap?.open && Array.from(sap.querySelectorAll('input[type="file"]')).some(input => input.files?.length));
  }
  function warnDraft() {
    window.alert('Tienes cambios sin guardar. Termina o cancela la edición antes de cambiar de módulo.');
  }
  function switchModule(next, previousMarket = market()) {
    const active = activeView();
    if (current && current !== 'rutas' && active !== 'importar' && window.TMSModuleContains(active) && canSee(active)) subviews.set(previousMarket + ':' + current, active);
    const sap = document.getElementById('sapModuleDialog');
    if (sap?.open) sap.close();
    previousView = '';
    document.querySelector('#content > .module-empty')?.remove();
    current = next;
    initialized = false;
    update();
    window.TMSJamaicaDispatch?.refresh?.();
    const focus = [...document.querySelectorAll('#tmsWorkspaceNav [aria-current="page"],#tmsWorkspaceNav summary.current-more,#tmsWorkspaceRail [aria-current="page"]')]
      .find(link => link.getClientRects().length);
    if (!document.getElementById('sapModuleDialog')?.open) focus?.focus();
  }
  function onPop(event) {
    const next = moduleFromUrl(), to = event.state?.[navKey];
    if (returning) { returning = false; return; }
    const requestedCountry=countryInUrl();
    const nextMarket=requestedCountry==='MX'?'MX':!countryCore()?.allowed()?'DO':
      (!isLanding(next)&&!isCountryModule(next)&&market()!=='MX'?market():requestedCountry);
    const routeChanging = next === 'rutas' && current === 'rutas' && (routeTarget(routeViewInUrl()) || 'importar') !== activeView();
    const mexicoImportChanging=next==='importaciones'&&current===next&&!!mxImportViewInUrl()&&mxImportViewInUrl()!==activeView();
    if ((next !== current || nextMarket !== market() || routeChanging || mexicoImportChanging) && blocked(nextMarket) && Number.isInteger(to) && to !== position) {
      returning = true;
      history.go(position - to);
      warnDraft();
      return;
    }
    if (Number.isInteger(to)) position = to;
    const oldMarket = market(), changedMarket = nextMarket !== oldMarket;
    if (changedMarket) {
      syncingCountry = true;
      try {
        if(nextMarket==='MX')countryCore()?.restoreFromUrl?.();
        else countryCore()?.set(nextMarket);
      }
      finally { syncingCountry = false; }
    }
    if (current !== next || changedMarket) switchModule(next, oldMarket);
    else if (routeChanging||mexicoImportChanging) {
      if (document.getElementById('sapModuleDialog')?.open) closeSap();
      initialized = false;
      update();
    }
  }
  window.TMSModuleContains = id => !!(current && viewsFor(current).includes(id));
  function render() {
    const home = document.getElementById('moduleHome');
    if (!home) return;
    const profile = APP.currentUserProfile;
    const landing = profile.rol === 'Sin perfil' || profile.activo === false ? null : current;
    const signature = [landing,profile.authUserId||profile.auth_user_id||profile.email||'', String(countryCore()?.allowed() === true),String(countryCore()?.allowedFor?.('MX')===true), market(), ...(landing === 'hoy' ? ['calendario','prioridades','materialesTransito','importaciones','dashboard','inventario','showroom'].map(canSee) : [])].join('|');
    if (signature === homeSignature) return;
    homeSignature = signature;
    const focused = document.activeElement?.dataset?.tmsMarket;
    if (typeof todayCleanup === 'function') todayCleanup();
    todayCleanup = undefined;
    if (!landing) {
      home.innerHTML = '<div class="module-home-heading"><h1>Sin perfil</h1><p>No tienes módulos asignados. Solicita acceso a un administrador.</p></div>';
      return;
    }
    if (!isLanding(landing)) { home.replaceChildren(); return; }
    const selector = !countryCore()?.allowed()&&!isMexico() ? '' :
      '<div class="module-country"><span id="tmsOperationCountryLabel">País de operación</span><div class="module-country-options" role="group" aria-labelledby="tmsOperationCountryLabel">' +
      (countryCore()?.choices?.() || [['DO','República Dominicana'],['JM','Jamaica']]).map(([code,label]) => '<button type="button" data-tms-market="'+code+'" aria-pressed="'+(market()===code)+'" aria-label="'+label+'"><span class="tms-market-full">'+label+'</span><span class="tms-market-short" aria-hidden="true">'+(code==='DO'?'RD':label)+'</span></button>').join('') + '</div></div>';
    if (landing === 'hoy') {
      const country=market(), mexico=country==='MX', mxAllowed=countryCore()?.allowedFor('MX')===true;
      home.innerHTML = '<header class="module-home-heading hoy-heading"><h1>Hoy</h1><div class="hoy-context">' + selector
        + '<time id="tmsTodayDate"></time></div></header>'
        + '<div class="hoy-cards">'
        + '<section class="hoy-card" aria-labelledby="hoyTasksHeading"><h2 id="hoyTasksHeading">Tareas para hoy</h2><div id="hoyTaskList" aria-live="polite"><p>Consultando prioridades…</p></div><div id="hoyTaskLinks"></div></section>'
        + '<section class="hoy-card" aria-labelledby="hoyBalancesHeading"><h2 id="hoyBalancesHeading">Top 10 · Pendiente de despacho</h2><div id="tmsHoyAmounts" aria-live="polite"><p>Consultando montos…</p></div></section>'
        + '<section class="hoy-card" aria-labelledby="hoyInventoryHeading"><h2 id="hoyInventoryHeading">Diferencias de inventario</h2><div id="hoyInventorySummary" aria-live="polite"><p>Consultando diferencias…</p></div><div id="hoyInventoryLinks"></div></section>'
        + '</div>'
        + '<section class="hoy-card hoy-dispatch" aria-labelledby="hoyDispatchHeading"><div class="hoy-dispatch-heading"><h2 id="hoyDispatchHeading">Despachos de hoy</h2><div id="hoyDispatchLinks"></div></div><div id="tmsToday" aria-live="polite">Consultando los despachos…</div></section>';
      if(mexico&&!mxAllowed){
        home.querySelector('.hoy-cards').remove();home.querySelector('.hoy-dispatch').remove();
        home.append(Object.assign(document.createElement('p'),{textContent:'México · MX300 no está habilitado para este perfil.'}));
        if (focused) home.querySelector('[data-tms-market="' + focused + '"]')?.focus();
        return;
      }
      const container = home.querySelector('#tmsToday');
      if (mexico) {
        const date=home.querySelector('#tmsTodayDate');date.textContent='México · MX300';
        container.textContent='Consulta una fecha en Calendario. La hora local de MX300 aún no está configurada.';
      } else if (window.TMSToday?.mount) {
        window.TMSToday.mount(container,{
          market:market(),
          dateNode:home.querySelector('#tmsTodayDate')
        });
        todayCleanup = () => window.TMSToday?.unmount?.(container);
      } else container.textContent = 'No se pudo cargar la operación de hoy.';
      const quick = (mexico
        ? [['rutas','calendario','Ver calendario','hoyDispatchLinks'],['rutas','calendario','Ver pendientes en Calendario','hoyTaskLinks']]
        : country === 'JM'
        ? [['rutas','calendario','Ver calendario','hoyDispatchLinks'],['importaciones','materialesTransito','Materiales en tránsito','hoyTaskLinks']]
        : [['rutas','calendario','Ver calendario','hoyDispatchLinks'],['rutas','prioridades','Ver prioridades','hoyTaskLinks'],
          ...(canSee('inventario')||canSee('showroom')?[['inventarios',canSee('inventario')?'inventario':'showroom','Ver inventarios','hoyInventoryLinks']]:[])])
        .filter(([id,view]) => viewsFor(id).includes(view) && (mexico || canSee(view)));
      for (const [id,view,label,target] of quick) {
        const link = document.createElement('a'); link.href = moduleUrl(id,market(),view); link.dataset.tmsModule=id; link.dataset.tmsView=view; link.textContent = label;
        home.querySelector('#' + target).appendChild(link);
      }
      const widgets = [
        ['#hoyTaskList',mexico ? window.TMSHoyImports?.mxPending : window.TMSHoyPriorities],
        ['#tmsHoyAmounts',window.TMSHoyAmounts],
        ['#hoyInventorySummary',mexico ? null : window.TMSHoyInventory]
      ].map(([selector,widget])=>[home.querySelector(selector),widget]);
      for(const [node,widget] of widgets){
        if(!widget?.mount){node.textContent='No se pudo cargar este resumen.';continue;}
        try{widget.mount(node,{market:market()});}catch(_){node.textContent='No se pudo cargar este resumen.';}
      }
      if(mexico){
        home.querySelector('#hoyTasksHeading').textContent='Pendientes por programar';
        home.querySelector('#hoyInventorySummary').textContent='Sin resumen de inventario para México.';
      }
      const imports = document.createElement('section');
      const canImports=mexico || canSee('importaciones'), canTransit=mexico || canSee('materialesTransito');
      if(canImports||canTransit){
        imports.className='hoy-card hoy-imports';imports.setAttribute('aria-labelledby','hoyImportsHeading');
        imports.innerHTML='<h2 id="hoyImportsHeading">Importaciones</h2><div id="hoyImportsSummary" aria-live="polite"></div><div class="hoy-imports-links"></div>';
        home.appendChild(imports);
        window.TMSHoyImports?.mount(imports.querySelector('#hoyImportsSummary'),{country});
        for(const [view,label,ok] of [['importaciones','Ver embarques',canImports],['materialesTransito','Ver facturas en tránsito',canTransit]]){
          if(!ok)continue;
          const link=document.createElement('a');link.href=moduleUrl('importaciones',country,view);
          link.dataset.tmsModule='importaciones';link.dataset.tmsView=view;link.textContent=label;link.setAttribute('aria-label',label);
          imports.querySelector('.hoy-imports-links').append(link);
        }
      }
      const log = document.createElement('div'); log.id='tmsIncidentLogMount'; home.appendChild(log);
      if(mexico){log.className='hoy-card';log.innerHTML='<h2>Bitácora de incidencias</h2><p>Sin bitácora configurada para México.</p>';}
      else window.TMSIncidentLog?.mount(log,{market:country});
      const cleanToday = todayCleanup;
      todayCleanup = () => {
        for(const [node,widget] of widgets)widget?.unmount?.(node);
        window.TMSIncidentLog?.unmount(log);window.TMSHoyImports?.unmount(imports.querySelector('#hoyImportsSummary'));cleanToday?.();
      };
      window.TMSCompactMobile?.today(home);
      if(mexico)window.TMSMexicoPilot?.loadHoy();
      if (focused) home.querySelector('[data-tms-market="' + focused + '"]')?.focus();
      return;
    }
  }
  function renderBottom() {
    const nav = document.getElementById('tmsWorkspaceNav');
    if (!nav) return;
    const primary = ['hoy','rutas','inventarios'].filter(moduleAvailable);
    const extra = ['importaciones','comercial','facturacion','configuracion'].filter(moduleAvailable);
    const signature = JSON.stringify([current,market(),primary,extra,...primary.concat(extra).map(id=>moduleUrl(id))]);
    if (signature === bottomSignature) return;
    bottomSignature = signature;
    const icon = path => '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' + path + '</svg>';
    const link = id => `<a class="tms-workspace-link" href="?modulo=${id || ''}" data-tms-module="${id || ''}"${current===id?' aria-current="page"':''}>${icon(modules[id]?.icon || '<path d="m3 11 9-8 9 8M5 10v10h5v-6h4v6h5V10"/>')}<span>${id === 'hoy' ? 'Hoy' : modules[id].label}</span></a>`;
    nav.innerHTML = primary.map(id=>link(id)).join('') +
      (extra.length ? '<details class="tms-workspace-more"><summary class="tms-workspace-link' + (extra.includes(current) ? ' current-more' : '') + '">' +
        icon('<path d="M5 12h.1m6.9 0h.1m6.9 0h.1" stroke-width="3"/>') + '<span>Más</span></summary><div class="tms-workspace-extra">' +
        extra.map(id=>link(id)).join('') + '</div></details>' : '');
    const rail = document.getElementById('tmsWorkspaceRail');
    if (rail) rail.innerHTML = ['hoy',...Object.keys(modules)].filter(moduleAvailable).map(id=>link(id)).join('') +
      (!isLanding(current) ? '<p class="tms-rail-label">Funciones de '+modules[current].label+'</p>' : '');
    for (const root of [nav,rail]) root?.querySelectorAll('a[data-tms-module]').forEach(a => { a.href=moduleUrl(a.dataset.tmsModule || null); });
  }
  function update() {
    if (syncingCountry || !window.TMSAuditCore || typeof APP === 'undefined' || !APP.currentUserProfile || document.getElementById('mainLayout').style.display === 'none') return;
    render();
    renderBottom();
    document.body.classList.toggle('module-mx',isMexico());
    const noProfile = APP.currentUserProfile.rol === 'Sin perfil' || APP.currentUserProfile.activo === false;
    document.body.classList.toggle('module-home', isLanding(current) || noProfile);
    document.body.classList.toggle('module-hoy', isLanding(current) && !noProfile);
    const back = document.getElementById('moduleBack');
    back.hidden = isLanding(current) || noProfile;
    back.href = moduleUrl('hoy');
    document.getElementById('mobileHomeLink').href = moduleUrl('hoy');
    if (noProfile) {
      window.TMSMexicoShell?.clear();
      initialized = false;
      return;
    }
    if (!isLanding(current)) back.querySelector('span').textContent = modules[current].title;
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
    const importButton = document.getElementById('calendarSapUpdate');
    if (importButton) importButton.hidden = current !== 'rutas' || market() !== 'DO' || !canSee('importar');
    if (isMexico()) {
      if (isLanding(current)) window.TMSMexicoShell?.clear();
      else {
        const fromLegacyTransit=current==='importaciones'&&activeView()==='materialesTransito'&&!document.getElementById('tmsMxPage')&&!mxImportViewInUrl();
        if(fromLegacyTransit)history.replaceState(history.state,'',moduleUrl('importaciones','MX','materialesTransito'));
        const requestedRoute=routeViewInUrl();
        const mxView=current==='rutas'?(!requestedRoute||requestedRoute==='calendario'?'calendario':null):
          current==='importaciones'?(mxImportViewInUrl()||'importaciones'):null;
        window.TMSMexicoShell?.show(mxView);
        document.getElementById('sapModuleDialog')?.close();
      }
      initialized=false;
      return;
    }
    if (document.getElementById('tmsMxPage')) {
      window.TMSMexicoShell?.clear();
      initialized=false;
    }
    if (current && !moduleAvailable(current)) {
      current = 'hoy';
      initialized = false;
      history.replaceState(history.state, '', moduleUrl('hoy'));
      update(); return;
    }
    const view = activeView();
    if (!isLanding(current) && (!initialized || (view && (!viewsFor(current).includes(view) || !canSee(view))))) {
      initialized = true;
      const remembered = subviews.get(market() + ':' + current);
      const first = current === 'rutas' ? routeTarget(routeViewInUrl()) :
        current==='importaciones'&&mxImportViewInUrl()&&canSee(mxImportViewInUrl())?mxImportViewInUrl():
        remembered && viewsFor(current).includes(remembered) && canSee(remembered) ? remembered :
        viewsFor(current).find(id => id !== 'importar' && id !== 'auditoriaJamaica' && canSee(id));
      if (first && first !== activeView()) window.cambiarVista(first, document.getElementById('nav-' + first));
      else if (!first && viewsFor(current).includes('auditoriaJamaica') && canSee('auditoriaJamaica')) {
        document.querySelectorAll('.view').forEach(view => view.classList.remove('active'));
        const note = document.createElement('div'); note.className = 'module-empty'; note.textContent = 'Selecciona Auditoría Jamaica en el menú para abrirla.'; document.getElementById('content').prepend(note);
      }
      else if (!first && viewsFor(current).includes('importar') && canSee('importar')) openSap();
    }
  }
  function openSap(event) {
    if (market() !== 'DO' || !canSee('importar')) return;
    const dialog = document.getElementById('sapModuleDialog');
    if (!dialog || dialog.open) return;
    const menu = event?.currentTarget?.closest?.('details');
    sapReturnFocus = menu?.querySelector('summary') || null;
    if (menu) menu.open = false;
    previousView = activeView() || '';
    sapNavigate('importar', document.getElementById('nav-importar'));
    dialog.showModal();
  }
  function closeSap() {
    const dialog = document.getElementById('sapModuleDialog');
    if (dialog.open) dialog.close();
    if (previousView && previousView !== 'importar' && canSee(previousView)) window.cambiarVista(previousView, document.getElementById('nav-' + previousView));
    if (sapReturnFocus?.getClientRects().length) sapReturnFocus.focus();
    sapReturnFocus = null;
  }
  function goToModule(next, view) {
    if (returning || (next && !moduleAvailable(next))) return;
    if (isMexico()) {
      if (view&&!viewsFor(next).includes(view))return;
      const url=moduleUrl(next,'MX',view||null);
      const sameUrl=url===location.pathname+location.search+location.hash;
      if(next===current&&sameUrl&&(!view||view===activeView()))return;
      if(blocked()){warnDraft();return;}
      if(!sameUrl)history.pushState({...history.state,[navKey]:++position},'',url);
      if(next!==current)switchModule(next);
      else update();
      return;
    }
    if (view && (!viewsFor(next).includes(view) || !canSee(view))) return;
    if (next === 'rutas') {
      const target = routeTarget(view) || 'importar';
      const url = moduleUrl(next,market(),view || null);
      const sameUrl = url === location.pathname + location.search + location.hash;
      if (next === current && target === activeView() && sameUrl) return;
      if (blocked()) { warnDraft(); return; }
      if (!sameUrl) history.pushState({ ...history.state, [navKey]: ++position }, '', url);
      if (next !== current) { switchModule(next); return; }
      if (target === 'importar') openSap();
      else window.cambiarVista(target, document.getElementById('nav-' + target));
      return;
    }
    if (next === current && (!view || view === activeView())) return;
    if (blocked()) { warnDraft(); return; }
    if (view) subviews.set(market() + ':' + next, view);
    if (next === current) { window.cambiarVista(view, document.getElementById('nav-' + view)); return; }
    history.pushState({ ...history.state, [navKey]: ++position }, '', moduleUrl(next,market(),view||null));
    switchModule(next);
  }
  window.TMSRouteSubnav = id => {
    if (current !== 'rutas' || !routeDeepViews.has(id)) return false;
    goToModule('rutas',id);
    return true;
  };
  window.addEventListener('DOMContentLoaded', () => {
    prepareWorkspaceHeader();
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
    const mobileBack = document.createElement('a'); mobileBack.id = 'mobileHomeLink'; mobileBack.href = moduleUrl('hoy'); mobileBack.dataset.tmsModule = 'hoy'; mobileBack.textContent = '← Hoy'; main.insertBefore(mobileBack, document.getElementById('mobileModuleNav'));
    const back = document.createElement('a'); back.id = 'moduleBack'; back.href = moduleUrl('hoy'); back.dataset.tmsModule = 'hoy'; back.innerHTML = '← Hoy <span></span>'; document.getElementById('sidebar').prepend(back);
    const rail = document.createElement('div'); rail.id = 'tmsWorkspaceRail'; rail.setAttribute('role','group'); rail.setAttribute('aria-label','Navegación principal');
    document.getElementById('sidebar').prepend(rail);
    const dialog = document.createElement('dialog'); dialog.id = 'sapModuleDialog'; dialog.setAttribute('aria-labelledby','sapDialogTitle');
    dialog.innerHTML = '<header class="sap-dialog-header"><div class="sap-dialog-heading"><span class="sap-dialog-mark" aria-hidden="true"><svg viewBox="0 0 24 24" fill="none"><path d="M12 16V4m-4 4 4-4 4 4M5 15v4a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1v-4" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/></svg></span><div><span class="sap-dialog-eyebrow">GESTIÓN DE RUTAS</span><h2 id="sapDialogTitle">Actualizar datos SAP</h2><p>Mantén la operación al día con tus últimos archivos.</p></div></div><button class="sap-dialog-close" type="button" aria-label="Cerrar">×</button></header><div class="sap-dialog-content"></div>';
    dialog.querySelector('.sap-dialog-content').appendChild(document.getElementById('importar')); document.body.appendChild(dialog);
    dialog.querySelector('header button').addEventListener('click', closeSap);
    dialog.addEventListener('cancel', event => { event.preventDefault(); closeSap(); });
    dialog.addEventListener('click', event => { if (event.target === dialog) closeSap(); });
    document.getElementById('nav-importar').onclick = openSap;
    document.getElementById('calendarSapUpdate')?.addEventListener('click',openSap);
    for (const id of routeDeepViews) {
      const button = document.getElementById('nav-' + id);
      if (!button) continue;
      const prior = button.onclick;
      button.onclick = function (event) {
        if (current==='rutas') { goToModule('rutas',id); return; }
        return prior?.call(this,event);
      };
    }
    const mobilePicker = document.getElementById('mobileModuleSelect');
    const priorMobileChange = mobilePicker?.onchange;
    if (mobilePicker) mobilePicker.onchange = function (event) {
      if (window.TMSRouteSubnav(this.value)) return;
      return priorMobileChange?.call(this,event);
    };
    const original = window.cambiarVista; sapNavigate = original;
    window.cambiarVista = function (id, button) {
      if (isMexico()) {
        if (viewsFor(current).includes(id))goToModule(current,id);
        return;
      }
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
      goToModule(link.dataset.tmsModule,link.dataset.tmsView);
    });
    document.addEventListener('click', event => {
      const control = event.target.closest?.('#moduleHome [data-tms-market]');
      if (!control || !isLanding(current)) return;
      const next=control.dataset.tmsMarket;
      if(!countryCore()?.allowedFor?.(next))return;
      if (next === market()) return;
      if (blocked(next)) { warnDraft(); return; }
      history.pushState({ ...history.state, [navKey]: ++position }, '', moduleUrl(current, next));
      countryCore().set(next);
    });
    window.addEventListener('tms-country-context-changed', update);
    window.addEventListener('tms-permissions-changed', update);
    update();
  });
})();
