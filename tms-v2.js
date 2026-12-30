(function () {
  'use strict';

  if (typeof APP === 'undefined') return;

  const viewingMexico = () => window.TMSCountryContext?.get() === 'MX';

  const LOCAL_KEY = 'tms_alvarez_v2_state';
  let cloudUser = null;
  let cloudSync = null;
  const unsubmittedDrafts = new Set();
  const localSnapshotKey = () => cloudUser ? LOCAL_KEY + ':' + cloudUser.id : null;
  const THEME_KEY = 'tms_alvarez_visual_theme';
  const CURRENT_YEAR = new Date().getFullYear();
  const RD_HOLIDAYS = {
    2026: [
      '01/01/2026','05/01/2026','21/01/2026','26/01/2026','27/02/2026',
      '03/04/2026','04/05/2026','04/06/2026','16/08/2026',
      '24/09/2026','09/11/2026','25/12/2026'
    ]
  };

  Object.assign(APP, {
    lineItems: [],
    planLineItems: [],
    controlLineItems: [],
    deliveryGroups: [],
    routeConfigs: APP.routeConfigs || [],
    routeCostHistory: APP.routeCostHistory || [],
    controlHistory: APP.controlHistory || [],
    solicitudesHistory: APP.solicitudesHistory || [],
    solicitudesPlanAlmacen: APP.solicitudesPlanAlmacen || [],
    solicitudesControlAlmacen: APP.solicitudesControlAlmacen || [],
    solicitudesCompare: APP.solicitudesCompare || [],
    warehouseSettings: APP.warehouseSettings || { costoSolicitud: 0 },
    userProfiles: APP.userProfiles || [],
    rolePermissions: APP.rolePermissions || buildDefaultRolePermissions(),
    currentUserProfile: APP.currentUserProfile || null,
    camionExtraEnabled: !!APP.camionExtraEnabled,
    feriadosRD: APP.feriadosRD || (RD_HOLIDAYS[CURRENT_YEAR] || []),
    importFiles: APP.importFiles || { plan: '', control: '', solicitudesPlan: '', solicitudesControl: '' },
    importShipments: APP.importShipments || [],
    transitMaterials: APP.transitMaterials || [],
    dailyPriorities: APP.dailyPriorities || [],
    prioritySpainTopics: APP.prioritySpainTopics || [],
    calendarNotes: APP.calendarNotes || [],
    dispatchIncidents: APP.dispatchIncidents || [],
    selectedCalendarGroups: APP.selectedCalendarGroups || [],
    visualTheme: APP.visualTheme || localStorage.getItem(THEME_KEY) || 'light',
    undoStack: APP.undoStack || [],
    pendingTruckPhoto: APP.pendingTruckPhoto || null,
    costSettings: APP.costSettings || {},
    appVersion: 'v3-audit'
  });

  function nowIso() {
    return new Date().toISOString();
  }

  function stripAccents(value) {
    return String(value || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '');
  }

  function normKey(value) {
    return stripAccents(value).toLowerCase().replace(/[^a-z0-9]+/g, '');
  }

  function text(value) {
    return String(value == null ? '' : value).trim();
  }

  function escapeHtml(value) {
    return String(value == null ? '' : value)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function isValidLoginEmail(value) {
    return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(text(value));
  }

  function getProfileAccountMeta(profile) {
    const perms = profile && profile.permisosPorModulo;
    const meta = perms && perms.__account ? perms.__account : {};
    return {
      passwordChangeRequired: profile && profile.passwordChangeRequired !== undefined ? !!profile.passwordChangeRequired : !!meta.passwordChangeRequired,
      authNeedsConfirmation: profile && profile.authNeedsConfirmation !== undefined ? !!profile.authNeedsConfirmation : !!meta.authNeedsConfirmation,
      passwordConfigured: profile && profile.passwordConfigured !== undefined ? !!profile.passwordConfigured : meta.passwordConfigured !== false,
      accountStatus: text((profile && profile.accountStatus) || meta.accountStatus || '')
    };
  }

  function getBrandLogoSrc() {
    return './assets/hospitality-by-alvarez-transparent.svg?v=phase1-preview';
  }

  function permissionsPayloadForProfile(profile) {
    const payload = getPermissionsForRole((profile && profile.rol) || 'Solo lectura');
    const meta = getProfileAccountMeta(profile || {});
    payload.__account = {
      passwordChangeRequired: !!meta.passwordChangeRequired,
      authNeedsConfirmation: !!meta.authNeedsConfirmation,
      passwordConfigured: !!meta.passwordConfigured,
      accountStatus: meta.accountStatus || (meta.authNeedsConfirmation ? 'Pendiente de confirmar correo' : 'Activo')
    };
    return payload;
  }

  function jsString(value) {
    return String(value == null ? '' : value)
      .replace(/\\/g, '\\\\')
      .replace(/'/g, "\\'")
      .replace(/\n/g, ' ');
  }

  function normalizeVisualTheme(theme) {
    return ['light', 'dark', 'brand'].includes(theme) ? theme : 'light';
  }

  function getThemeLabel(theme) {
    return ({ light: 'Claro', dark: 'Oscuro', brand: 'Alvarez' }[normalizeVisualTheme(theme)] || 'Claro');
  }

  const MODULE_LABELS = {
    importar: 'Importar',
    dashboard: 'Dashboard',
    calendario: 'Calendario',
    reportes: 'Reportes',
    comercial: 'Comercial',
    rutas: 'Rutas',
    importaciones: 'Importaciones',
    materialesTransito: 'Materiales en tránsito',
    prioridades: 'Prioridades',
    incidenciasDespacho: 'Incidencias despacho',
    configuracion: 'Configuración',
    solicitudesAlmacen: 'Solicitudes almacén',
    almacen: 'Almacén',
    inventario: 'Inventario CT / AD',
    auditoriaJamaica: 'Auditoría Jamaica',
    packingMiami: 'Packing list Miami',
    eur1: 'Verificador EUR.1',
    fiscalXml: 'Herramientas fiscales',
    showroom: 'Inventario showroom'
  };

  const profileThemeMemory = new Map();
  function profileThemeKey() {
    const p = APP.currentUserProfile;
    const id = p?.authUserId || p?.userId || p?.email;
    return !p || p.activo === false || !id || p.rol === 'Sin perfil' ? '' :
      'tms_visual_theme_profile_v1:' + String(id).toLowerCase();
  }
  function localProfileTheme() {
    const key = profileThemeKey();
    if (!key) return null;
    let value = profileThemeMemory.get(key);
    try { if (value === undefined) value = JSON.parse(localStorage.getItem(key) || 'null'); } catch (_) {}
    return value && ['light','dark','brand'].includes(value.theme) ? value : null;
  }
  function syncThemeButtons(theme = document.body?.dataset.theme || APP.visualTheme) {
    document.querySelectorAll('[data-theme-option]').forEach(btn => {
      btn.classList.toggle('active', btn.dataset.themeOption === theme);
    });
    const label = document.getElementById('themeCurrentLabel');
    if (label) label.textContent = getThemeLabel(theme);
    const select = document.getElementById('themeSelect');
    if (select) select.value = normalizeVisualTheme(theme);
  }

  function ensureAppFooters() {
    const text = 'TMS para uso exclusivo de Hospitality by Alvarez. Desarrollado por MVOG.';
    document.querySelectorAll('.view').forEach(view => {
      let footer = view.querySelector(':scope > .app-view-footer');
      if (!footer) {
        footer = document.createElement('div');
        footer.className = 'app-view-footer';
        view.appendChild(footer);
      }
      footer.textContent = text;
    });
  }

  function applyBrandLogo() {
    const loginLogo = document.querySelector('.login-logo .login-icon');
    if (loginLogo && !loginLogo.querySelector('img')) {
      loginLogo.classList.add('brand-login-logo');
      loginLogo.innerHTML = `<img src="${getBrandLogoSrc()}" alt="Hospitality by Alvarez">`;
    }
    const headerLogo = document.querySelector('#appHeader .logo');
    if (headerLogo && !headerLogo.querySelector('img')) {
      headerLogo.classList.add('brand-header-logo');
      headerLogo.innerHTML = `<img src="${getBrandLogoSrc()}" alt="Hospitality by Alvarez">`;
    }
  }

  function applyVisualTheme(theme, persist) {
    const nextTheme = normalizeVisualTheme(theme);
    APP.visualTheme = nextTheme;
    if (persist) {
      try { localStorage.setItem(THEME_KEY, nextTheme); } catch (error) { console.warn('No se pudo guardar el tema local:',error); }
    }
    renderVisualTheme();
  }

  function renderVisualTheme() {
    if (!document.body) return;
    const chosen = localProfileTheme()?.theme || normalizeVisualTheme(APP.visualTheme);
    for (const theme of ['light','dark','brand']) document.body.classList.toggle('theme-' + theme, chosen === theme);
    if (document.body.dataset.theme !== chosen) document.body.dataset.theme = chosen;
    syncThemeButtons(chosen);
  }

  window.toggleProfileDarkMode = function toggleProfileDarkMode() {
    const key = profileThemeKey();
    if (!key) return;
    const stored = localProfileTheme();
    const visible = stored?.theme || normalizeVisualTheme(APP.visualTheme);
    const value = visible === 'dark'
      ? {theme:stored?.previous === 'brand' ? 'brand' : 'light'}
      : {theme:'dark',previous:visible};
    profileThemeMemory.set(key,value);
    try { localStorage.setItem(key,JSON.stringify(value)); } catch (_) {}
    // Appearance only: does not mark changes or write a shared snapshot.
    renderVisualTheme();
  };
  window.addEventListener('tms-permissions-changed',renderVisualTheme);

  window.setVisualTheme = function setVisualTheme(theme) {
    const key = profileThemeKey();
    if (key) {
      profileThemeMemory.set(key,null);
      try { localStorage.removeItem(key); } catch (_) {}
    }
    applyVisualTheme(theme, true);
    if (typeof window.scheduleAutoSave === 'function') window.scheduleAutoSave();
  };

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

  function normalizeRow(row) {
    const out = {};
    Object.keys(row || {}).forEach(key => {
      out[normKey(key)] = row[key];
    });
    return out;
  }

  function pickField(row, aliases) {
    const normalized = normalizeRow(row);
    for (const alias of aliases) {
      const key = normKey(alias);
      if (Object.prototype.hasOwnProperty.call(normalized, key)) {
        return normalized[key];
      }
    }
    return '';
  }

  function toDateLabel(value) {
    return value ? normalizarFecha(value) : '';
  }

  function dedupeBy(items, keyFn) {
    const seen = new Set();
    const out = [];
    items.forEach(item => {
      const key = keyFn(item);
      if (!key || seen.has(key)) return;
      seen.add(key);
      out.push(item);
    });
    return out;
  }

  function getTruckOptions() {
    return APP.camionExtraEnabled
      ? ['CAMION 1', 'CAMION 2', 'CAMION 3', 'ALMACEN']
      : ['CAMION 1', 'CAMION 2', 'ALMACEN'];
  }

  function getTruckLabel(camion) {
    if (camion === 'CAMION 1') return 'Camión 1';
    if (camion === 'CAMION 2') return 'Camión 2';
    if (camion === 'CAMION 3') return 'Camión 3';
    if (camion === 'ALMACEN') return 'Almacén';
    return camion || 'Sin camión';
  }

  function formatLoadQty(value) {
    const qty = num(value);
    return new Intl.NumberFormat('es-DO', {
      maximumFractionDigits: qty % 1 === 0 ? 0 : 2
    }).format(qty);
  }

  function getTruckLoadSummary(groups) {
    const source = groups || [];
    const pedidos = source.reduce((sum, group) => sum + num(group.cantidadSolicitada), 0);
    const solicitudes = source.reduce((sum, group) => sum + num(group.cargaSolicitudes), 0);
    const montoSolicitudes = source.reduce((sum, group) => sum + num(group.montoSolicitudes), 0);
    const valorTransportado = source.reduce((sum, group) => sum + num(group.totalPendiente), 0);
    const rutas = uniqueTexts(source.map(group => group.rutaNombre || group.zona));
    return {
      pedidos,
      solicitudes,
      montoSolicitudes,
      valorTransportado,
      rutas,
      total: pedidos + solicitudes
    };
  }

  function getTruckBadgeClass(camion) {
    if (camion === 'CAMION 1') return 'badge-c1';
    if (camion === 'CAMION 2') return 'badge-c2';
    if (camion === 'CAMION 3') return 'badge-warn';
    return 'badge-almacen';
  }

  function buildBaseItemKey(item) {
    return [
      text(item.clienteId || item.codigo),
      text(item.pedidoCliente),
      text(item.lineaPedidoCliente),
      text(item.articulo),
      text(item.descripcionArticulo)
    ].join('|');
  }

  function buildDeliveryGroupKey(item) {
    return [
      item.fechaPlanificada || '',
      item.camionAsignado || '',
      item.rutaNombre || item.zona || '',
      text(item.clienteId || item.codigo),
      text(item.clienteNombre || item.nombre)
    ].join('|');
  }

  function buildSapMatchKey(item) {
    return [
      text(item.pedidoCliente),
      text(item.lineaPedidoCliente),
      text(item.articulo),
      text(item.clienteId || item.codigo)
    ].map(normKey).join('|');
  }

  function uniqueTexts(values) {
    return [...new Set((values || []).map(text).filter(Boolean))];
  }

  function getGroupSelectionKey(group) {
    if (!group || !Array.isArray(group.items)) return '';
    if (group.id) return group.id;
    return [
      group.fecha || '',
      group.camion || '',
      group.rutaNombre || group.zona || '',
      group.codigo || '',
      ...group.items.map(item => item.baseKey).filter(Boolean).sort()
    ].join('||');
  }

  function isGroupSelected(group) {
    const key = getGroupSelectionKey(group);
    return !!key && APP.selectedCalendarGroups.includes(key);
  }

  function clearCalendarSelection() {
    APP.selectedCalendarGroups = [];
    const summary = document.getElementById('calSelectionSummary');
    if (summary) summary.textContent = '0 seleccionados';
  }

  function toggleCalendarSelection(group, forceSelected) {
    const key = getGroupSelectionKey(group);
    if (!key) return;
    const current = new Set(APP.selectedCalendarGroups || []);
    const shouldSelect = typeof forceSelected === 'boolean' ? forceSelected : !current.has(key);
    if (shouldSelect) current.add(key);
    else current.delete(key);
    APP.selectedCalendarGroups = [...current];
  }

  function getSelectedGroups(keys = APP.selectedCalendarGroups || []) {
    const keySet = new Set(keys);
    if (!keySet.size) return [];
    const matches = [];
    const search = calendarSearch();
    const month = APP.calMeses?.[APP.calMesIdx];
    const dates = new Set((month?.semanas || []).filter(week => calendarOpenWeeks.has(week.key)).flatMap(week => week.dias));
    for (const fecha of dates) {
      for (const camion of Object.keys(APP.rutas[fecha] || {})) {
        (APP.rutas[fecha][camion] || []).forEach(group => {
          if (keySet.has(getGroupSelectionKey(group)) && calendarMatchesSearch(group, search)) matches.push({fecha, camion, group});
        });
      }
    }
    return matches;
  }

  function getCalendarLaneSelectionState(groups) {
    const source = groups || [];
    const selectable = source.filter(group => getGroupSelectionKey(group));
    const selected = selectable.filter(group => isGroupSelected(group)).length;
    return {
      total: selectable.length,
      selected,
      allSelected: selectable.length > 0 && selected === selectable.length
    };
  }

  function getPlanningWindowDates(referenceDate) {
    const plannedDates = APP.lineItems
      .map(item => item.fechaPlanificada)
      .filter(Boolean)
      .sort((a, b) => fechaToDate(a) - fechaToDate(b));
    const fallback = referenceDate || APP.planFecha || fechaToStr(new Date());
    const minDate = plannedDates[0] || fallback;
    const maxDate = plannedDates[plannedDates.length - 1] || fallback;
    const start = fechaToDate(minDate);
    const end = fechaToDate(maxDate);
    start.setDate(start.getDate() - 21);
    end.setDate(end.getDate() + 42);
    const out = [];
    const cursor = new Date(start.getTime());
    while (cursor <= end) {
      const current = fechaToStr(cursor);
      if (isManualRouteDate(current)) out.push(current);
      cursor.setDate(cursor.getDate() + 1);
    }
    if (!out.includes(fallback) && isManualRouteDate(fallback)) out.push(fallback);
    return [...new Set(out)].sort((a, b) => fechaToDate(a) - fechaToDate(b));
  }

  function buildMoveDateOptions(referenceItem, currentDate) {
    const routeName = referenceItem && (referenceItem.rutaNombre || referenceItem.zona);
    const dates = getPlanningWindowDates(currentDate);
    const allowedDates = dates.filter(date => {
      if (!referenceItem) return true;
      const routeOk = !routeName || routeAllowsDate(routeName, date) || fechaToDate(date).getDay() === 6;
      return routeOk && (clienteAllowsDate(referenceItem, date) || fechaToDate(date).getDay() === 6);
    });
    return allowedDates.length ? allowedDates : dates;
  }

  function setMoveDateInput(dates, selectedDate) {
    const input = document.getElementById('moveFecha');
    if (!input) return;
    const sortedDates = [...new Set(dates || [])].sort((a, b) => fechaToDate(a) - fechaToDate(b));
    const fallback = selectedDate || sortedDates[0] || fechaToStr(new Date());
    input.type = 'date';
    input.className = 'form-control';
    input.min = sortedDates[0] ? fechaStrToISO(sortedDates[0]) : '';
    input.max = sortedDates[sortedDates.length - 1] ? fechaStrToISO(sortedDates[sortedDates.length - 1]) : '';
    input.value = fechaStrToISO(fallback) || '';
  }

  function getMoveDateValue() {
    const rawValue = text((document.getElementById('moveFecha') || {}).value);
    return rawValue ? isoToFechaStr(rawValue) : '';
  }

  function buildClientConfigDefault(codigo, nombre) {
    return {
      codigoCliente: codigo,
      nombreCliente: nombre || '',
      rutaAsignada: '',
      diasRecepcion: [],
      horarioAlmacen: '',
      contacto: '',
      observaciones: '',
      condicionesEspeciales: '',
      camionPermitido: 'CUALQUIERA',
      noMiercoles: false,
      noUltimaSemana: false,
      configuracionCompleta: false
    };
  }

  function getClienteConfigV2(codigo, nombre) {
    const cfg = APP.clienteConfig[codigo];
    return cfg ? { ...buildClientConfigDefault(codigo, nombre), ...cfg } : buildClientConfigDefault(codigo, nombre);
  }

  function getRouteConfigByName(routeName) {
    const name = text(routeName);
    if (!name) return null;
    const normalized = normKey(name);
    return APP.routeConfigs.find(r => {
      const names = [r.nombre, r.zona, r.id].map(text).filter(Boolean);
      return names.some(value => value === name || normKey(value) === normalized);
    }) || null;
  }

  function routeExistsByName(routeName) {
    return !!getRouteConfigByName(routeName);
  }

  function ensureRouteConfig(routeName) {
    const name = text(routeName);
    if (!name) return null;
    let route = getRouteConfigByName(name);
    if (!route) {
      route = {
        id: 'route-' + normKey(name),
        nombre: name,
        zona: name,
        diasOperacion: [],
        costeRuta: 0,
        activa: true,
        observaciones: ''
      };
      APP.routeConfigs.push(route);
    }
    return route;
  }

  function inferRouteName(clienteNombre, clienteCodigo) {
    const cfg = getClienteConfigV2(clienteCodigo, clienteNombre);
    return cfg.rutaAsignada || inferirZona(clienteNombre, clienteCodigo);
  }

  function buildAdminPermissions() {
    return {
      importar: { ver: true, editar: true, importar: true },
      dashboard: { ver: true, editar: true },
      calendario: { ver: true, editar: true },
      reportes: { ver: true, editar: true },
      comercial: { ver: true, editar: true },
      rutas: { ver: true, editar: true },
      importaciones: { ver: true, editar: true, importar: true },
      materialesTransito: { ver: true, editar: true, importar: true },
      prioridades: { ver: true, editar: true, importar: true },
      incidenciasDespacho: { ver: true, editar: true, importar: false },
      configuracion: { ver: true, editar: true, importar: true },
      solicitudesAlmacen: { ver: true, editar: true },
      almacen: { ver: true, editar: true },
      inventario: { ver: true, editar: true, importar: true },
      showroom: { ver: true, editar: true, importar: true }
    };
  }

  function buildDefaultRolePermissions() {
    return {
      Admin: buildPermissions('full', 'Admin'),
      Comercial: buildPermissions('commercial', 'Comercial'),
      Almacén: buildPermissions('warehouse', 'Almacén'),
      'Solo lectura': buildPermissions('read_only', 'Solo lectura')
    };
  }

  function ensureRolePermissions() {
    const defaults = buildDefaultRolePermissions();
    APP.rolePermissions = APP.rolePermissions || {};
    delete APP.rolePermissions.Operaciones;
    Object.keys(defaults).forEach(role => {
      APP.rolePermissions[role] = APP.rolePermissions[role] || defaults[role];
    });
    Object.keys(APP.rolePermissions).forEach(role => {
      const normalized = normalizePermissions(APP.rolePermissions[role]);
      const defaultPerms = defaults[role] || {};
      Object.keys(MODULE_LABELS).forEach(module => {
        const current = APP.rolePermissions[role] && APP.rolePermissions[role][module];
        if (!current && defaultPerms[module]) normalized[module] = safeClone(defaultPerms[module]);
        if (role !== 'Admin' && defaultPerms[module]) {
          normalized[module] = {
            ver: !!(normalized[module] && normalized[module].ver && defaultPerms[module].ver),
            editar: !!(normalized[module] && normalized[module].editar && defaultPerms[module].editar),
            importar: !!(normalized[module] && normalized[module].importar && defaultPerms[module].importar)
          };
        }
      });
      APP.rolePermissions[role] = normalized;
    });
    APP.userProfiles.forEach(profile => {
      const account = getProfileAccountMeta(profile);
      profile.permisosPorModulo = safeClone(APP.rolePermissions[profile.rol] || APP.rolePermissions['Solo lectura'] || defaults['Solo lectura']);
      profile.passwordChangeRequired = !!account.passwordChangeRequired;
      profile.authNeedsConfirmation = !!account.authNeedsConfirmation;
      profile.passwordConfigured = !!account.passwordConfigured;
      profile.accountStatus = account.accountStatus || '';
    });
  }

  function normalizePermissions(perms) {
    const base = {};
    Object.keys(MODULE_LABELS).forEach(module => {
      const current = (perms && perms[module]) || {};
      base[module] = {
        ver: !!current.ver,
        editar: !!current.editar,
        importar: !!current.importar
      };
      if (base[module].editar || base[module].importar) base[module].ver = true;
    });
    return base;
  }

  function getPermissionsForRole(role) {
    APP.rolePermissions = APP.rolePermissions || buildDefaultRolePermissions();
    if (role === 'Sin perfil') {
      return Object.fromEntries(Object.keys(MODULE_LABELS).map(module => [module, { ver: false, editar: false, importar: false }]));
    }
    return safeClone(APP.rolePermissions[role] || APP.rolePermissions['Solo lectura'] || buildPermissions('read_only', role));
  }

  function ensureAdminProfile() {
    const pendingProfile = APP.currentUserProfile?.rol === 'Sin perfil' && (!cloudSync || cloudSync.getState().revision === null) ? APP.currentUserProfile : null;
    const { userEmail } = getSessionInfo();
    ensureRolePermissions();
    const profile = cloudUser ? getProfileForAuthUser(cloudUser) :
      (userEmail ? APP.userProfiles.find(row => row.activo !== false && text(row.email).toLowerCase() === text(userEmail).toLowerCase()) : null);
    // Only the signed-out, hidden startup shell needs a neutral placeholder.
    // Authenticated profiles always come from the shared profile list.
    const startup = !cloudUser && !userEmail ? { userId:'',email:'',nombre:'Administrador',rol:'Admin',activo:true } : null;
    APP.currentUserProfile = pendingProfile || profile || startup || {userId:'',email:'',nombre:'Usuario',rol:'Sin perfil',activo:true};
  }

  function getSessionInfo() {
    const email = (document.getElementById('userEmail') || {}).textContent || '';
    return { userEmail: email.split(' · ')[0].trim() };
  }

  function getProfileForAuthUser(user) {
    if (!user) return null;
    const email = text(user.email).toLowerCase();
    const id = text(user.id);
    return (APP.userProfiles || []).find(profile => {
      if (profile.activo === false) return false;
      const profileEmail = text(profile.email).toLowerCase();
      const authUserId = text(profile.authUserId || profile.auth_user_id);
      return (id && authUserId && authUserId === id) || (email && profileEmail === email);
    }) || null;
  }

  function setCurrentUserProfileFromAuth(user, fallbackRole) {
    const profile = getProfileForAuthUser(user);
    APP.currentUserProfile = profile || {
      userId: (user && user.id) || 'unprofiled-user',
      authUserId: (user && user.id) || '',
      nombre: (user && user.email) || 'Usuario sin perfil',
      email: (user && user.email) || '',
      rol: fallbackRole || 'Sin perfil',
      permisosPorModulo: getPermissionsForRole(fallbackRole || 'Sin perfil'),
      activo: true
    };
    return APP.currentUserProfile;
  }

  function getSupabaseClient() {
    if (typeof SB !== 'undefined') return SB;
    return window.SB || null;
  }

  function isUuid(value) {
    return /^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(text(value));
  }

  function safeClone(value) {
    return JSON.parse(JSON.stringify(value == null ? null : value));
  }

  const UNDO_STATE_KEYS = [
    'lineItems',
    'planLineItems',
    'controlLineItems',
    'solicitudesAlmacen',
    'solicitudesPlanAlmacen',
    'solicitudesControlAlmacen',
    'solicitudesCompare',
    'routeConfigs',
    'routeCostHistory',
    'controlHistory',
    'solicitudesHistory',
    'warehouseSettings',
    'userProfiles',
    'rolePermissions',
    'clienteConfig',
    'planLoaded',
    'planFecha',
    'controlLoaded',
    'controlFecha',
    'solicitudesLoaded',
    'solicitudesFileName',
    'camionExtraEnabled',
    'feriadosRD',
    'importFiles',
    'importShipments',
    'transitMaterials',
    'dailyPriorities',
    'prioritySpainTopics',
    'calendarNotes',
    'dispatchIncidents',
    'visualTheme',
    'costSettings'
  ];

  function updateUndoButton() {
    const btn = document.getElementById('undoStateBtn');
    if (!btn) return;
    const latest = APP.undoStack && APP.undoStack[APP.undoStack.length - 1];
    btn.disabled = !(APP.undoStack || []).length;
    btn.title = latest ? 'Revertir: ' + latest.label : 'No hay cambios para revertir';
  }

  function createUndoSnapshot(label) {
    const state = {};
    UNDO_STATE_KEYS.forEach(key => {
      state[key] = safeClone(APP[key]);
    });
    return {
      label: label || 'último cambio',
      createdAt: nowIso(),
      state
    };
  }

  function pushUndoState(label) {
    if (APP.isRestoringUndo) return;
    APP.undoStack = APP.undoStack || [];
    APP.undoStack.push(createUndoSnapshot(label));
    if (APP.undoStack.length > 15) APP.undoStack.shift();
    updateUndoButton();
  }

  function restoreUndoSnapshot(snapshot) {
    if (!snapshot || !snapshot.state) return false;
    APP.isRestoringUndo = true;
    try {
      Object.assign(APP, safeClone(snapshot.state));
      ensureAdminProfile();
      applyVisualTheme(APP.visualTheme || 'light', true);
      matchWarehouseToOrders();
      rebuildDerivedState();
      updateSolicitudesImportStatus();
      if (typeof window.actualizarEstadoBanner === 'function') window.actualizarEstadoBanner();
      if (typeof window.actualizarDashboard === 'function') window.actualizarDashboard();
      renderCalendario();
      renderRutas();
      renderRouteCatalog();
      renderComercial();
      renderConfigClientes();
      renderConfigAuxSections();
      renderSolicitudesAlmacen();
      renderAlmacen();
      renderPrioridades();
      initRouteFilterOptions();
      saveLocalSnapshot();
      return true;
    } finally {
      APP.isRestoringUndo = false;
      updateUndoButton();
    }
  }

  window.revertirUltimoCambio = function revertirUltimoCambio() {
    if (viewingMexico()) return;
    const snapshot = (APP.undoStack || []).pop();
    if (!snapshot) {
      updateUndoButton();
      alert('No hay cambios recientes para revertir.');
      return;
    }
    if (!restoreUndoSnapshot(snapshot)) return;
    window.guardarEnSupabase().catch(e => console.warn('Error guardando reversión:', e));
    alert('Se revirtió: ' + snapshot.label);
  };

  function chunkRows(rows, size) {
    const out = [];
    for (let i = 0; i < rows.length; i += size) out.push(rows.slice(i, i + size));
    return out;
  }

  async function getAuthenticatedUser() {
    const client = getSupabaseClient();
    if (!client || !client.auth) return null;
    const { data, error } = await withStartupTimeout(client.auth.getUser(), 'No se pudo verificar la sesión a tiempo. Reintenta la conexión.');
    if (error) throw error;
    return data && data.user ? data.user : null;
  }

  async function runSupabaseQuery(queryPromise, label) {
    const { data, error } = await queryPromise;
    if (error) throw new Error(label + ': ' + error.message);
    return data || [];
  }

  function describeSupabaseSaveError(error) {
    const message = text(error && error.message ? error.message : error);
    if (!message) return 'No se pudo guardar en la nube. Los cambios quedaron solo en este dispositivo.';
    if (/permission|policy|rls|denied|permis/i.test(message)) {
      return 'No se pudo guardar en la nube por permisos del rol. Los cambios quedaron solo en este dispositivo. Detalle: ' + message;
    }
    if (/network|fetch|failed|timeout|resolve|connection|conex/i.test(message)) {
      return 'No se pudo conectar con Supabase. Los cambios quedaron solo en este dispositivo. Detalle: ' + message;
    }
    return 'No se pudo guardar en la nube. Los cambios quedaron solo en este dispositivo. Detalle: ' + message;
  }

  function notifyCloudSaveError(error) {
    const detail = describeSupabaseSaveError(error);
    if (typeof actualizarEstadoBanner === 'function') {
      const banner = document.getElementById('sapEstadoBanner');
      if (banner) {
        banner.style.display = 'block';
        banner.innerHTML = '<strong>Guardado local pendiente de nube.</strong><br>' + detail;
      }
    }
    alert(detail);
  }

  function mapDbOrderLine(row) {
    const metadata = row.metadata || {};
    const item = {
      idInterno: row.id,
      clienteId: row.cliente_id,
      clienteNombre: row.cliente_nombre || '',
      clienteRazonSocial: metadata.clienteRazonSocial || '',
      fechaPedidoSAP: metadata.fechaPedidoSAP || '',
      referenciaExterna: metadata.referenciaExterna || '',
      estadoCabecera: metadata.estadoCabecera || '',
      estadoArticulo: metadata.estadoArticulo || '',
      valorNeto: num(metadata.valorNeto),
      importeFacturado: num(metadata.importeFacturado),
      montoPendienteSinStock: num(metadata.montoPendienteSinStock),
      sapPendingClosed: !!metadata.sapPendingClosed,
      sapPendingClosureGeneration: metadata.sapPendingClosureGeneration || '',
      sapPendingGeneration: metadata.sapPendingGeneration || '',

      rutaId: row.ruta_id || '',
      rutaNombre: row.ruta_nombre || '',
      fechaPlanificada: isoToFechaStr(row.fecha_planificada),
      fechaControl: isoToFechaStr(row.fecha_control),
      pedidoCliente: row.pedido_cliente || '',
      lineaPedidoCliente: row.linea_pedido_cliente || '',
      articulo: row.articulo || '',
      descripcionArticulo: row.descripcion_articulo || '',
      cantidadSolicitada: num(row.cantidad_solicitada),
      cantidadFacturada: num(row.cantidad_facturada),
      cantidadPendiente: num(row.cantidad_pendiente),
      cantidadSolicitadaOriginal: num(metadata.cantidadSolicitadaOriginal ?? row.cantidad_solicitada),
      cantidadPendienteServir: num(metadata.cantidadPendienteServir ?? (num(row.cantidad_solicitada) + num(metadata.cantidadPendienteSinStock))),
      cantidadPendienteSinStock: num(metadata.cantidadPendienteSinStock),
      montoPlanificado: num(metadata.montoPlanificado),
      montoEntregadoNoFacturado: num(metadata.montoEntregadoNoFacturado),
      ...(metadata.entregaSap ? { entregaSap: metadata.entregaSap } : {}),
      ...(metadata.controlEntrega ? { controlEntrega: metadata.controlEntrega } : {}),
      estadoPlanificacion: row.estado_planificacion || 'planificado',
      estadoEntrega: row.estado_entrega || '',
      origen: row.origen || 'planificacion semanal',
      camionAsignado: row.camion_asignado || '',
      fechaCreacion: row.created_at || nowIso(),
      fechaActualizacion: row.updated_at || nowIso(),
      zona: metadata.zona || row.ruta_nombre || '',
      observaciones: metadata.observaciones || '',
      incidencia: metadata.incidencia || '',
      precintoDespacho: metadata.precintoDespacho || '',
      comentarioRuta: metadata.comentarioRuta || '',
      choferRuta: metadata.choferRuta || '',
      fotoCamion: metadata.fotoCamion || '',
      fotoCamionNombre: metadata.fotoCamionNombre || '',
      fechaCierreRuta: metadata.fechaCierreRuta || '',
      queueId: metadata.queueId || '',
      manualProgramado: !!row.manual_programado,
      asignado: !!metadata.asignado,
      archivedAt: metadata.archivedAt || '',
      queueReason: metadata.queueReason || '',
      tripId: metadata.tripId || '1'
    };
    item.baseKey = buildBaseItemKey(item);
    return item;
  }

  function buildOrderLineDbRows(items, dataset) {
    const occurrences = new Map();
    return items.map(item => {
      const routeCfg = getRouteConfigByName(item.rutaNombre || item.zona || '');
      const routeId = routeCfg && isUuid(routeCfg.id) ? routeCfg.id : null;
      const baseKey = item.baseKey || buildBaseItemKey(item);
      // Preserve every line, including split deliveries sharing SAP identifiers.
      const identity = JSON.stringify([dataset, baseKey, item.fechaPlanificada || '', item.fechaControl || '', item.camionAsignado || '']);
      const occurrence = occurrences.get(identity) || 0;
      occurrences.set(identity, occurrence + 1);
      return {
        clave_unica: JSON.stringify([identity, occurrence]),
        cliente_id: text(item.clienteId),
        cliente_nombre: text(item.clienteNombre),
        ruta_id: routeId,
        ruta_nombre: text(item.rutaNombre || item.zona),
        fecha_planificada: fechaStrToISO(item.fechaPlanificada),
        fecha_control: fechaStrToISO(item.fechaControl),
        pedido_cliente: text(item.pedidoCliente),
        linea_pedido_cliente: text(item.lineaPedidoCliente),
        articulo: text(item.articulo),
        descripcion_articulo: text(item.descripcionArticulo),
        cantidad_solicitada: num(item.cantidadSolicitada),
        cantidad_facturada: num(item.cantidadFacturada),
        cantidad_pendiente: num(item.cantidadPendiente),
        estado_planificacion: text(item.estadoPlanificacion || (dataset === 'control' ? '' : 'planificado')) || 'planificado',
        estado_entrega: text(item.estadoEntrega || deriveItemStatus(item)) || 'pendiente',
        origen: text(item.origen || (dataset === 'control' ? 'control diario' : 'planificacion semanal')),
        camion_asignado: text(item.camionAsignado || chooseTruckForItem(item)) || 'CAMION 1',
        manual_programado: !!item.manualProgramado,
        metadata: safeClone({
          dataset,
          ...(item.clienteRazonSocial ? { clienteRazonSocial: text(item.clienteRazonSocial) } : {}),
          ...(item.fechaPedidoSAP ? { fechaPedidoSAP: text(item.fechaPedidoSAP) } : {}),
          ...(item.referenciaExterna ? { referenciaExterna: text(item.referenciaExterna) } : {}),
          ...(item.estadoCabecera ? { estadoCabecera: text(item.estadoCabecera) } : {}),
          ...(item.estadoArticulo ? { estadoArticulo: text(item.estadoArticulo) } : {}),
          ...(item.sapPendingGeneration ? { sapPendingGeneration: item.sapPendingGeneration, valorNeto: num(item.valorNeto), importeFacturado: num(item.importeFacturado), montoPendienteSinStock: num(item.montoPendienteSinStock) } : {}),
          ...(item.sapPendingClosed ? { sapPendingClosed: true, sapPendingClosureGeneration: item.sapPendingClosureGeneration || '' } : {}),

          montoPlanificado: num(item.montoPlanificado),
          montoEntregadoNoFacturado: num(item.montoEntregadoNoFacturado),
          ...(item.entregaSap ? { entregaSap: item.entregaSap } : {}),
          ...(item.controlEntrega ? { controlEntrega: item.controlEntrega } : {}),
          cantidadSolicitadaOriginal: num(item.cantidadSolicitadaOriginal || item.cantidadSolicitada),
          cantidadPendienteServir: num(item.cantidadPendienteServir ?? (num(item.cantidadSolicitada) + num(item.cantidadPendienteSinStock))),
          cantidadPendienteSinStock: num(item.cantidadPendienteSinStock),
          observaciones: item.observaciones || '',
          incidencia: item.incidencia || '',
          precintoDespacho: item.precintoDespacho || '',
          comentarioRuta: item.comentarioRuta || '',
          choferRuta: item.choferRuta || '',
          fotoCamion: item.fotoCamion || '',
          fotoCamionNombre: item.fotoCamionNombre || '',
          fechaCierreRuta: item.fechaCierreRuta || '',
          queueId: item.queueId || '',
          zona: item.zona || item.rutaNombre || '',
          asignado: !!item.asignado,
          archivedAt: item.archivedAt || '',
          queueReason: item.queueReason || '',
          tripId: item.tripId || '1'
        })
      };
    });
  }

  function mapDbWarehousePlan(row) {
    const metadata = row.metadata || {};
    return {
      codigo: row.cliente_id,
      cliente: row.cliente_nombre || '',
      solicitud: row.solicitud_id || '',
      pedidoCliente: row.pedido_cliente || '',
      lineaPedidoCliente: metadata.lineaPedidoCliente || '',
      articulo: row.articulo || '',
      descripcionArticulo: row.descripcion_articulo || '',
      cantidadSolicitada: num(row.cantidad_solicitada),
      cantidadCompletada: num(metadata.cantidadCompletada),
      cantidadPendiente: num(metadata.cantidadPendiente),
      estadoComunicacion: metadata.estadoComunicacion || '',
      estadoProceso: metadata.estadoProceso || '',
      fechaLiberacion: isoToFechaStr(metadata.fechaLiberacion),
      fechaFinalizada: isoToFechaStr(metadata.fechaFinalizada),
      fechaEnvio: isoToFechaStr(row.fecha),
      ubicacion: metadata.ubicacion || '',
      observaciones: row.observaciones || '',
      motivoNoPreparada: metadata.motivoNoPreparada || '',
      estado: row.estado || 'Prevista',
      costeSolicitud: num(row.coste_solicitud),
      tipoSolicitudArchivo: metadata.tipoSolicitudArchivo || 'plan semanal'
    };
  }

  function mapDbWarehouseControl(row) {
    const metadata = row.metadata || {};
    return {
      codigo: row.cliente_id,
      cliente: row.cliente_nombre || '',
      solicitud: row.solicitud_id || '',
      pedidoCliente: row.pedido_cliente || '',
      lineaPedidoCliente: metadata.lineaPedidoCliente || '',
      articulo: row.articulo || '',
      descripcionArticulo: row.descripcion_articulo || '',
      cantidadSolicitada: num(row.cantidad_solicitada),
      cantidadCompletada: num(row.cantidad_completada),
      cantidadPendiente: num(row.cantidad_pendiente),
      estadoComunicacion: metadata.estadoComunicacion || '',
      estadoProceso: metadata.estadoProceso || '',
      fechaLiberacion: isoToFechaStr(metadata.fechaLiberacion),
      fechaFinalizada: isoToFechaStr(metadata.fechaFinalizada),
      fechaEnvio: isoToFechaStr(row.fecha),
      ubicacion: metadata.ubicacion || '',
      observaciones: row.observaciones || '',
      motivoNoPreparada: metadata.motivoNoPreparada || '',
      estado: row.estado || 'Pendiente',
      costeSolicitud: num(row.coste_solicitud),
      tipoSolicitudArchivo: metadata.tipoSolicitudArchivo || 'control diario'
    };
  }

  function buildWarehousePlanDbRows(items) {
    return items.map(item => ({
      clave_unica: ['plan', item.codigo, item.solicitud, item.pedidoCliente || '', item.articulo || '', item.fechaEnvio || ''].join('|'),
      fecha: fechaStrToISO(item.fechaEnvio || item.fechaLiberacion),
      cliente_id: text(item.codigo),
      cliente_nombre: text(item.cliente),
      pedido_cliente: text(item.pedidoCliente),
      solicitud_id: text(item.solicitud),
      articulo: text(item.articulo),
      descripcion_articulo: text(item.descripcionArticulo),
      cantidad_solicitada: num(item.cantidadSolicitada),
      estado: text(item.estado || 'Prevista'),
      coste_solicitud: num(item.costeSolicitud),
      observaciones: text(item.observaciones),
      metadata: safeClone({
        cantidadCompletada: num(item.cantidadCompletada),
        cantidadPendiente: num(item.cantidadPendiente),
        estadoComunicacion: item.estadoComunicacion || '',
        estadoProceso: item.estadoProceso || '',
        fechaLiberacion: fechaStrToISO(item.fechaLiberacion),
        fechaFinalizada: fechaStrToISO(item.fechaFinalizada),
        ubicacion: item.ubicacion || '',
        tipoSolicitudArchivo: item.tipoSolicitudArchivo || 'plan semanal',
        lineaPedidoCliente: item.lineaPedidoCliente || '',
        motivoNoPreparada: item.motivoNoPreparada || ''
      })
    }));
  }

  function buildWarehouseControlDbRows(items) {
    return items.map(item => ({
      clave_unica: ['control', item.codigo, item.solicitud, item.pedidoCliente || '', item.articulo || '', item.fechaEnvio || ''].join('|'),
      fecha: fechaStrToISO(item.fechaEnvio || item.fechaLiberacion),
      cliente_id: text(item.codigo),
      cliente_nombre: text(item.cliente),
      pedido_cliente: text(item.pedidoCliente),
      solicitud_id: text(item.solicitud),
      articulo: text(item.articulo),
      descripcion_articulo: text(item.descripcionArticulo),
      cantidad_solicitada: num(item.cantidadSolicitada),
      cantidad_completada: num(item.cantidadCompletada),
      cantidad_pendiente: num(item.cantidadPendiente),
      estado: text(item.estado || 'Pendiente'),
      coste_solicitud: num(item.costeSolicitud),
      observaciones: text(item.observaciones),
      metadata: safeClone({
        estadoComunicacion: item.estadoComunicacion || '',
        estadoProceso: item.estadoProceso || '',
        fechaLiberacion: fechaStrToISO(item.fechaLiberacion),
        fechaFinalizada: fechaStrToISO(item.fechaFinalizada),
        ubicacion: item.ubicacion || '',
        tipoSolicitudArchivo: item.tipoSolicitudArchivo || 'control diario',
        lineaPedidoCliente: item.lineaPedidoCliente || '',
        motivoNoPreparada: item.motivoNoPreparada || ''
      })
    }));
  }

  function moduleFromViewId(viewId) {
    return {
      importar: 'importar',
      dashboard: 'dashboard',
      calendario: 'calendario',
      comercial: 'comercial',
      rutas: 'rutas',
      importaciones: 'importaciones',
      materialesTransito: 'materialesTransito',
      prioridades: 'prioridades',
      incidenciasDespacho: 'incidenciasDespacho',
      configClientes: 'configuracion',
      solicitudesAlmacen: 'solicitudesAlmacen',
      almacen: 'almacen',
      inventario: 'inventario',
      packingMiami: 'packingMiami',
      eur1: 'eur1',
      fiscalXml: 'fiscalXml',
      auditoriaJamaica: 'auditoriaJamaica',
      showroom: 'showroom',
      reportes: 'reportes'
    }[viewId] || viewId;
  }

  function hasPermission(moduleName, action) {
    const profile = APP.currentUserProfile;
    if (profile && profile.rol === 'Admin') return true;
    const role = profile && profile.rol ? profile.rol : 'Solo lectura';
    const perms = getPermissionsForRole(role);
    return !!(perms && perms[moduleName] && perms[moduleName][action]);
  }

  window.abrirAuditoriaJamaica = function () {
    if (!hasPermission('auditoriaJamaica','ver')) return alert('Tu rol no tiene acceso a Auditoría Jamaica.');
    window.open('./auditoria-jamaica.html','_blank','noopener,noreferrer');
  };

  function isAdminUser() {
    return !!(APP.currentUserProfile && APP.currentUserProfile.rol === 'Admin');
  }

  function requireAdminUser(actionLabel) {
    if (isAdminUser()) return true;
    alert((actionLabel || 'Esta acción') + ' solo puede realizarla un administrador.');
    return false;
  }

  function userProfileDbPayload(profile, authUserId) {
    return {
      auth_user_id: authUserId || (isUuid(profile.authUserId) ? profile.authUserId : null),
      nombre: profile.nombre || '',
      email: profile.email || '',
      rol: profile.rol || 'Solo lectura',
      permisos_por_modulo: permissionsPayloadForProfile(profile),
      activo: profile.activo !== false
    };
  }

  function getFirstAllowedView() {
    const order = ['importar', 'dashboard', 'calendario', 'comercial', 'inventario', 'showroom', 'materialesTransito', 'prioridades', 'incidenciasDespacho', 'solicitudesAlmacen', 'configClientes'];
    return order.find(viewId => hasPermission(moduleFromViewId(viewId), 'ver')) || '';
  }

  function enforceCurrentViewPermission() {
    // Mexico has separate profiles/data mounts and must not fall back to an
    // arbitrary legacy view when permissions are refreshed.
    if (viewingMexico()) return;
    if (APP.currentUserProfile?.rol === 'Sin perfil' && (!cloudSync || cloudSync.getState().revision === null)) return;
    const active = document.querySelector('.view.active');
    const activeId = active && active.id;
    if (!activeId || hasPermission(moduleFromViewId(activeId), 'ver')) return;
    const nextView = getFirstAllowedView();
    if (!nextView) {
      document.querySelectorAll('.view').forEach(view => view.classList.remove('active'));
      const dashboard = document.getElementById('dashboard');
      if (dashboard) {
        dashboard.classList.add('active');
        dashboard.innerHTML = '<div class="empty-state"><div class="empty-icon">🔒</div><p>Tu usuario no tiene un rol activo asignado. Solicita al administrador que revise tu perfil.</p></div>';
      }
      return;
    }
    const nextBtn = document.getElementById('nav-' + nextView);
    if (typeof window.cambiarVista === 'function') window.cambiarVista(nextView, nextBtn);
  }

  function updateSapProtectedControlLink() {
    const link=document.getElementById('sapProtectedControlLink');
    if(link) link.hidden=!cloudUser||!isAdminUser()||['JM','MX'].includes(window.TMSCountryContext?.get());
  }
  window.addEventListener('tms-country-context-changed',updateSapProtectedControlLink);

  function applyPermissionUi() {
    const navMap = {
      importar: 'importar',
      dashboard: 'dashboard',
      calendario: 'calendario',
      comercial: 'comercial',
      rutas: 'rutas',
      importaciones: 'importaciones',
      materialesTransito: 'materialesTransito',
      prioridades: 'prioridades',
      incidenciasDespacho: 'incidenciasDespacho',
      configClientes: 'configuracion',
      solicitudesAlmacen: 'solicitudesAlmacen',
      almacen: 'almacen',
      inventario: 'inventario',
      packingMiami: 'packingMiami',
      eur1: 'eur1',
      fiscalXml: 'fiscalXml',
      auditoriaJamaica: 'auditoriaJamaica',
      showroom: 'showroom'
    };
    Object.entries(navMap).forEach(([viewId, moduleName]) => {
      const allowed = hasPermission(moduleName, 'ver');
      const btn = document.getElementById('nav-' + viewId);
      if (btn) btn.style.display = allowed ? '' : 'none';
      const mobileOption = document.querySelector(`#mobileModuleSelect option[value=\"${viewId}\"]`);
      if (mobileOption) mobileOption.hidden = !allowed;
    });
    window.TMSJamaicaDispatch?.refresh();
    window.TMSJamaicaTransit?.refreshAccess();
    window.TMSActivity?.refreshUI();
    window.TMSEUR1?.refreshAccess();
    syncMobileModuleSelect();
    updateImportExcelTableStatus();
    const activeModule = moduleFromViewId((document.querySelector('.view.active') || {}).id);
    document.body.classList.toggle('role-readonly', !hasPermission(activeModule, 'editar'));
    const undoBtn = document.getElementById('undoStateBtn');
    if (['inventario', 'showroom'].includes(activeModule)) { if (undoBtn) undoBtn.disabled = true; }
    else updateUndoButton();
    const saveBtn = document.getElementById('saveStateBtn');
    if (saveBtn) saveBtn.title = isAdminUser() ? 'Guardar cambios globales' : 'Guardar cambios operativos; usuarios y roles solo Admin';
    const badge = document.getElementById('userEmail');
    if (badge && APP.currentUserProfile && APP.currentUserProfile.rol) {
      const email = text(APP.currentUserProfile.email || badge.textContent).split(' · ')[0];
      badge.textContent = `${email} · ${APP.currentUserProfile.rol}`;
    }
    enforceCurrentViewPermission();
    if (window.TMSPacking) window.TMSPacking.refreshPermissions();
    updateSapProtectedControlLink();
    window.dispatchEvent(new Event('tms-permissions-changed'));
  }

  function syncMobileModuleSelect() {
    const select = document.getElementById('mobileModuleSelect');
    const active = document.querySelector('.view.active');
    if (select && active && select.value !== active.id) select.value = active.id;
  }

  const originalCambiarVista = window.cambiarVista;
  if (typeof originalCambiarVista === 'function' && !window.__tmsPermissionNavPatched) {
    window.__tmsPermissionNavPatched = true;
    window.cambiarVista = function cambiarVistaConPermisos(id, btn) {
      const moduleName = moduleFromViewId(id);
      if (!hasPermission(moduleName, 'ver')) {
        alert('Tu rol no tiene acceso a esta vista.');
        applyPermissionUi();
        return;
      }
      originalCambiarVista(id, btn);
      syncMobileModuleSelect();
      if (id === 'inventario' && window.TMSInventory) window.TMSInventory.open();
      if (id === 'showroom' && window.TMSShowroom) window.TMSShowroom.open();
      if (id === 'fiscalXml' && window.TMSFiscalUI) window.TMSFiscalUI.open();
      if (id === 'rutas') renderRouteCatalog();
      if (id === 'importaciones') renderImportaciones();
      if (id === 'materialesTransito') renderMaterialesTransito();
      if (id === 'prioridades') renderPrioridades();
      if (id === 'incidenciasDespacho') renderIncidenciasDespacho();
      applyPermissionUi();
    };
  }

  function isHoliday(fechaStr) {
    return APP.feriadosRD.includes(fechaStr);
  }

  function isNonWorkingDay(fechaStr) {
    const d = fechaToDate(fechaStr);
    return d.getDay() === 0 || d.getDay() === 6 || isHoliday(fechaStr);
  }

  function isManualRouteDate(fechaStr) {
    const d = fechaToDate(fechaStr);
    return d.getDay() !== 0 && !isHoliday(fechaStr);
  }

  function nextWorkingDay(fechaStr) {
    const d = fechaToDate(fechaStr);
    do {
      d.setDate(d.getDate() + 1);
    } while (isNonWorkingDay(fechaToStr(d)));
    return fechaToStr(d);
  }

  function appendWorkingDates(startDate, count) {
    const out = [];
    let current = startDate;
    while (out.length < count) {
      if (!isNonWorkingDay(current)) out.push(current);
      current = nextWorkingDay(current);
    }
    return out;
  }

  function routeAllowsDate(routeName, fechaStr) {
    const routeCfg = getRouteConfigByName(routeName);
    if (!routeCfg || !routeCfg.diasOperacion || !routeCfg.diasOperacion.length) return true;
    const dow = fechaToDate(fechaStr).getDay();
    return routeCfg.diasOperacion.includes(dow);
  }

  function clienteAllowsDate(item, fechaStr) {
    const cfg = getClienteConfigV2(item.clienteId, item.clienteNombre);
    const d = fechaToDate(fechaStr);
    const dow = d.getDay();
    if (cfg.noMiercoles && dow === 3) return false;
    if (cfg.noUltimaSemana && esUltimaSemanaDelMes(fechaStr)) return false;
    if (cfg.diasRecepcion && cfg.diasRecepcion.length > 0 && !cfg.diasRecepcion.includes(dow)) return false;
    if (!routeAllowsDate(item.rutaNombre || item.zona, fechaStr)) return false;
    if (isNonWorkingDay(fechaStr)) return false;
    return true;
  }

  function chooseTruckForItem(item) {
    const cfg = getClienteConfigV2(item.clienteId, item.clienteNombre);
    if (cfg.camionPermitido && cfg.camionPermitido !== 'CUALQUIERA') return cfg.camionPermitido;
    return asignarCamionPorZona(item.zona || item.rutaNombre || '');
  }

  function calcProgressSummary(items) {
    const requested = items.reduce((sum, item) => sum + (item.cantidadSolicitada || 0), 0);
    const invoiced = items.reduce((sum, item) => sum + (item.cantidadFacturada || 0), 0);
    const pending = items.reduce((sum, item) => sum + (item.cantidadPendiente || 0), 0);
    const pct = requested > 0 ? Math.round((invoiced / requested) * 100) : 0;
    return { requested, invoiced, pending, pct };
  }

  function getUsableRequestedQty(pendingToServe, pendingNoStock) {
    return Math.max(num(pendingToServe) - num(pendingNoStock), 0);
  }

  function getConfirmedUndeliveredAmount(item) {
    return num(item.montoPlanificado || 0);
  }

  function getDeliveredNotInvoicedAmount(item) {
    return num(item.montoEntregadoNoFacturado || item.importeEntregadoNoFacturado || item.montoPendienteFacturar || 0);
  }

  function getOperationalAmount(item) {
    return getConfirmedUndeliveredAmount(item) + getDeliveredNotInvoicedAmount(item);
  }

  function getClientConfirmedUndelivered(client) {
    if (client && Array.isArray(client.items)) {
      return client.items.reduce((sum, item) => sum + getConfirmedUndeliveredAmount(item), 0);
    }
    return num(client && client.monto);
  }

  function getClientDeliveredNotInvoiced(client) {
    if (client && Array.isArray(client.items)) {
      return client.items.reduce((sum, item) => sum + getDeliveredNotInvoicedAmount(item), 0);
    }
    return num(client && (client.pendienteFacturar || client.pf));
  }

  function getClientOperationalAmount(client) {
    return getClientConfirmedUndelivered(client) + getClientDeliveredNotInvoiced(client);
  }

  function deriveItemStatus(item) {
    if (item.sapPendingClosed) return 'entregado';
    if ((item.cantidadPendiente || 0) <= 0 && (item.cantidadFacturada || 0) > 0) return 'entregado';
    if ((item.cantidadFacturada || 0) > 0 && (item.cantidadPendiente || 0) > 0) return 'parcial';
    if ((item.cantidadPendiente || 0) > 0) return 'pendiente';
    return 'planificado';
  }

  function aggregateClientRows(lineItems) {
    const groups = new Map();
    lineItems.forEach(item => {
      const key = [item.clienteId, item.fechaPlanificada || '', item.camionAsignado || ''].join('|');
      if (!groups.has(key)) {
        groups.set(key, {
          id: key,
          codigo: item.clienteId,
          nombre: item.clienteNombre,
          razonSocial: item.clienteNombre,
          pedido: item.pedidoCliente || '',
          monto: 0,
          pendienteFacturar: 0,
          totalPendiente: 0,
          cantidadPedidos: 0,
          entregado: 0,
          cumplimiento: 0,
          fecha: item.fechaPlanificada || '',
          camion: item.camionAsignado || 'CAMION 1',
          zona: item.rutaNombre || item.zona || '',
          sector: item.rutaNombre || item.zona || '',
          ubicacion: '',
          lat: null,
          lon: null,
          mapeado: false,
          cumplida: false,
          nota: '',
          incidencia: '',
          configNota: getClienteConfigV2(item.clienteId, item.clienteNombre).observaciones || '',
          manualProgramado: item.origen === 'manual',
          origenQueue: item.origen === 'manual',
          queueId: item.queueId || ''
        });
      }
      const group = groups.get(key);
      group.monto += getConfirmedUndeliveredAmount(item);
      group.pendienteFacturar += getDeliveredNotInvoicedAmount(item);
      group.totalPendiente += getOperationalAmount(item);
      group.items = group.items || [];
      group.items.push(item);
      group.cantidadPedidos += 1;
      group.entregado += item.cantidadFacturada || 0;
      group.cumplida = group.cumplida || deriveItemStatus(item) === 'entregado';
    });
    return [...groups.values()].map(group => {
      group.cumplimiento = group.totalPendiente > 0 ? Math.round((group.entregado / group.totalPendiente) * 100) : 0;
      return group;
    });
  }

  function rebuildDerivedState() {
    TMSDomain.archiveSplitResidues(APP.lineItems, nowIso());
    APP.lineItems.forEach(item => {
      item.estadoEntrega = deriveItemStatus(item);
      item.estadoPlanificacion = item.manualProgramado ? 'manual' : 'planificado';
      item.rutaNombre = item.rutaNombre || inferRouteName(item.clienteNombre, item.clienteId);
      item.zona = item.zona || item.rutaNombre;
      item.camionAsignado = item.camionAsignado || chooseTruckForItem(item);
      item.baseKey = buildBaseItemKey(item);
      item.deliveryGroupKey = buildDeliveryGroupKey(item);
    });

    APP.planLineItems.forEach(item => {
      item.baseKey = buildBaseItemKey(item);
      item.estadoEntrega = deriveItemStatus(item);
    });

    APP.controlLineItems.forEach(item => {
      item.baseKey = buildBaseItemKey(item);
      item.estadoEntrega = deriveItemStatus(item);
      item.rutaNombre = item.rutaNombre || inferRouteName(item.clienteNombre, item.clienteId);
      item.zona = item.zona || item.rutaNombre;
    });

    APP.clientes = aggregateClientRows(APP.lineItems);
    APP.planificacion = aggregateClientRows(APP.planLineItems.length ? APP.planLineItems : APP.lineItems);
    APP.controlDiario = aggregateClientRows(APP.controlLineItems);
    buildCalStructure();
    construirRutas();
    construirQueueSemana();
    initRouteFilterOptions();
  }

  function makeUniqueHeader(label, previous, counts) {
    let base = text(label);
    const prev = text(previous);
    if (!base && prev) base = prev + ' descripción';
    if (!base) base = 'Columna';
    const seen = counts[base] || 0;
    counts[base] = seen + 1;
    return seen ? base + ' ' + (seen + 1) : base;
  }

  function rowsFromWorksheet(ws) {
    const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false });
    const headerIndex = matrix.findIndex(row => {
      const normalized = row.map(normKey);
      return normalized.includes('pedidodecliente') ||
        normalized.includes('iddesolicituddealmacen') ||
        normalized.includes('iddesolicituddelogisticapormediodeterceros');
    });
    if (headerIndex < 0) return XLSX.utils.sheet_to_json(ws, { defval: '', raw: false });
    const headerRow = matrix[headerIndex];
    const counts = {};
    const headers = headerRow.map((cell, index) => makeUniqueHeader(cell, headerRow[index - 1], counts));
    return matrix.slice(headerIndex + 1)
      .filter(row => row.some(cell => text(cell)))
      .map(row => Object.fromEntries(headers.map((header, index) => [header, row[index] == null ? '' : row[index]])));
  }

  function sapDeliveryNumber(value) {
    return /^\d[\d,.\s]*$/.test(text(value)) ? num(value) : null;
  }

  // Isolated RD intake guard: country evidence is not warehouse assignment.
  // MX300 is the exact SAP sales organization validated from the Mexico report.
  // Unknown codes are not labeled Mexican here.
  function assertNotMexicoSAP(matrix, orderHeader) {
    const orderRows = Array.isArray(matrix) ? matrix : [];
    const mxOrg = value => /(^|[^A-Z0-9_-])MX300(?![A-Z0-9_-])/i.test(text(value));
    const explicitMex = value => ['mx','mexico','estadosunidosmexicanos'].includes(normKey(value));
    const countryKeys = new Set(['paisdedespacho','paisdedestino','dispatchcountry','destinationcountry','mercadodedespacho']);
    const head = orderHeader >= 0 ? orderRows[orderHeader] : [];
    const countryIndices = head.flatMap((key,index) => countryKeys.has(normKey(key)) ? [index] : []);
    const hasMxOrg = (orderHeader >= 0 ? orderRows.slice(0,orderHeader) : orderRows.slice(0,80)).some(row =>
      normKey(row[0]) === 'empresaorganizaciondeventas' && row.slice(1).some(mxOrg));
    const hasMxDestination = orderHeader >= 0 && countryIndices.length > 0 && orderRows.slice(orderHeader+1).some(row => countryIndices.some(i => explicitMex(row[i])));
    if (hasMxOrg || hasMxDestination) throw new Error('Este archivo SAP tiene destino México. No se cargó en República Dominicana.');
  }

  function parseSAPRows(arrayBuffer, fileName, mode) {
    const wb = XLSX.read(new Uint8Array(arrayBuffer), { type: 'array', cellDates: true });
    const sheetName = wb.SheetNames[0];
    const ws = wb.Sheets[sheetName];
    const fechaArchivo = extraerFechaDeNombreArchivo(sheetName) || extraerFechaDeNombreArchivo(fileName) || fechaToStr(new Date());
    // SAP XML can identify Jamaica in the report selection rather than the order rows.
    const matrix = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: false, blankrows: true });
    const orderHeader = matrix.findIndex(row => row.some(cell => normKey(cell) === 'pedidodecliente'));
    assertNotMexicoSAP(matrix, orderHeader);
    if (orderHeader > 0 && matrix.slice(0, orderHeader).some(row =>
        normKey(row[0]) === 'empresaorganizaciondeventas' &&
        row.slice(1).some(value => /(^|[^A-Z0-9_])JM500(?![A-Z0-9_])/i.test(text(value))))) {
      throw new Error('Esta exportación SAP incluye la empresa JM500. Cárgala en Calendario → Jamaica. No se modificó el calendario RD.');
    }
    const rows = rowsFromWorksheet(ws);

    // RD's legacy upload replaces its whole plan. Do not let JM500 orders enter it.
    const dispatchWarehouseHeaders = new Set([
      'id de almacen de expedicion','almacen de expedicion','codigo de almacen','id de almacen',
      'almacen','ship from warehouse','warehouse code','warehouse'
    ].map(normKey));
    if (rows.some(row => Object.entries(row).some(([header,value]) =>
        dispatchWarehouseHeaders.has(normKey(header)) && text(value).toUpperCase() === 'JM500'))) {
      throw new Error('Este archivo contiene pedidos JM500. Abre Calendario → Despachos Jamaica para cargarlos; no se modificó el calendario RD.');
    }

    const items = [];
    rows.forEach((row, index) => {
      const clienteId = text(pickField(row, ['Cliente', 'Codigo', 'Código', 'ID cliente', 'Cliente código', 'Destinatario de las mercancías descripción']));
      const clienteNombre = text(pickField(row, ['Nombre Comercial', 'Nombre', 'Cliente descripción', 'Cliente Nombre', 'Destinatario', 'Nombre cliente', 'Destinatario de las mercancías']));
      const clienteRazonSocial = text(pickField(row, ['Razón social', 'Razon social', 'Razón social cliente', 'Razon social cliente', 'Nombre fiscal', 'Nombre legal']));
      const pedidoCliente = text(pickField(row, ['Pedido de cliente', 'Pedido del cliente', 'Pedido cliente', 'Pedido']));
      if (!clienteId || !clienteNombre || !pedidoCliente) return;

      const lineaPedidoCliente = text(pickField(row, ['Posición de pedido de cliente', 'Posicion de pedido de cliente', 'Línea de pedido del cliente', 'Linea de pedido del cliente', 'ID de partida individual', 'Posición', 'Linea']));
      const articulo = text(pickField(row, ['Producto', 'Artículo', 'Articulo', 'Material', 'SKU']));
      const descripcionArticulo = text(pickField(row, ['Producto descripción', 'Producto descripcion', 'Artículo descripción', 'Articulo descripcion', 'Descripción del artículo', 'Descripcion del articulo', 'Descripción', 'Descripcion', 'Texto breve']));
      const cantidadSolicitadaOriginal = num(pickField(row, ['Cantidad solicitada', 'Cantidad solicitada cliente', 'Cantidad', 'Cant solicitada']));
      const cantidadFacturada = num(pickField(row, ['Cantidad facturada', 'Facturado', 'Cantidad entregada']));
      const cantidadPendienteRaw = pickField(row, ['Cantidad pendiente de servir', 'Cantidad pendiente', 'Pendiente', 'Cantidad abierta']);
      const cantidadPendienteServir = cantidadPendienteRaw !== '' ? num(cantidadPendienteRaw) : Math.max(cantidadSolicitadaOriginal - cantidadFacturada, 0);
      const cantidadPendienteSinStock = num(pickField(row, ['Cantidad pendiente sin stock', 'Cantidad sin stock', 'Pendiente sin stock', 'Cant pendiente sin stock']));
      const cantidadSolicitada = getUsableRequestedQty(cantidadPendienteServir, cantidadPendienteSinStock);
      const cantidadPendiente = Math.max(cantidadSolicitada - cantidadFacturada, 0);
      const montoPlanificado = num(pickField(row, [
        'Importe confirmado no entregado',
        'Importe Confirmado No Entregado',
        'Importe confirmado, no entregado',
        'Confirmado no entregado',
        'Confirmado No Entregado',
        'Facturado no entregado',
        'Facturado No Entregado',
        'Importe confirmado no entregado (moneda de transacción)',
        'Importe confirmado no entregado moneda de transacción',
        'Imp. confirmado no entregado'
      ]));
      const montoEntregadoNoFacturado = num(pickField(row, [
        'Importe entregado no facturado',
        'Importe Entregado No Facturado',
        'Importe entregado, no facturado',
        'Entregado no facturado',
        'Entregado No Facturado',
        'Pte de facturar',
        'Pte. de facturar',
        'Pte Facturar',
        'Importe entregado no facturado (moneda de transacción)',
        'Importe entregado no facturado moneda de transacción',
        'Imp. entregado no facturado',
        'Pendiente de facturar',
        'Importe pendiente de facturar'
      ]));
      const montoPendienteSinStock = num(pickField(row, ['Importe pendiente sin stock']));
      const fechaPrevista = toDateLabel(pickField(row, ['Fecha', 'Fecha Entrega', 'Fecha de entrega', 'Fecha de envío planificada', 'Fecha de envio planificada'])) || fechaArchivo;
      const rutaNombre = inferRouteName(clienteNombre, clienteId);
      const item = {
        idInterno: [mode, index + 1, nowIso()].join('-'),
        clienteId,
        clienteNombre,
        clienteRazonSocial,
        rutaId: text(pickField(row, ['Ruta ID', 'Id ruta'])),
        rutaNombre,
        fechaPlanificada: fechaPrevista,
        fechaControl: mode === 'control' ? fechaArchivo : '',
        pedidoCliente,
        lineaPedidoCliente,
        referenciaExterna: text(pickField(row, ['Referencia externa'])),
        articulo,
        descripcionArticulo,
        cantidadSolicitadaOriginal,
        cantidadPendienteServir,
        entregaSap: {
          pendiente: sapDeliveryNumber(cantidadPendienteRaw),
          entregada: sapDeliveryNumber(pickField(row, ['Cantidad entregada', 'Cant. entregada', 'Cantidad entregada acumulada']))
        },
        cantidadPendienteSinStock,
        cantidadSolicitada,
        cantidadFacturada,
        cantidadPendiente,
        montoPlanificado,
        montoEntregadoNoFacturado,
        montoPendienteSinStock,
        estadoCabecera: text(pickField(row, ['Estado (cabecera) (Pedido de cliente)', 'Estado cabecera'])),
        estadoArticulo: text(pickField(row, ['Estado de artículo', 'Estado de articulo'])),
        estadoPlanificacion: mode === 'control' ? '' : 'planificado',
        estadoEntrega: '',
        origen: mode === 'control' ? 'control diario' : 'programación mensual',
        camionAsignado: '',
        fechaCreacion: nowIso(),
        fechaActualizacion: nowIso(),
        zona: rutaNombre,
        observaciones: '',
        manualProgramado: false,
        asignado: false
      };
      item.baseKey = buildBaseItemKey(item);
      item.sapMatchKey = buildSapMatchKey(item);
      items.push(item);
    });

    if (mode === 'control') {
      const byIdentity = new Map();
      for (const item of items) {
        const id = TMSDomain.deliveryKey(item);
        if (!id) continue;
        const prior = byIdentity.get(id);
        if (prior && (prior.entregaSap.pendiente !== item.entregaSap.pendiente ||
            prior.entregaSap.entregada !== item.entregaSap.entregada ||
            prior.montoEntregadoNoFacturado !== item.montoEntregadoNoFacturado)) {
          prior.entregaSap.duplicada = true;
          item.entregaSap.duplicada = true;
        } else if (!prior) byIdentity.set(id, item);
      }
    }
    return {
      fecha: fechaArchivo,
      items: dedupeBy(items, item => item.baseKey + '|' + (mode === 'control' ? item.fechaControl : item.fechaPlanificada))
    };
  }

  function schedulePlanItems(items, fechaPlanBase) {
    const dates = appendWorkingDates(fechaInicioPlanificacion(fechaPlanBase || fechaToStr(new Date())), 30);
    const routes = new Map();
    items.forEach(item => {
      const cfg = getClienteConfigV2(item.clienteId, item.clienteNombre);
      const route = cfg.rutaAsignada || '';
      item.fechaPlanificada = '';
      item.camionAsignado = '';
      item.queueReason = route ? '' : 'Cliente pendiente de configurar ruta';
      item.rutaNombre = route || item.rutaNombre || item.zona || '';
      item.zona = item.rutaNombre;
      const groupKey = route || ('sin-ruta-' + item.clienteId);
      if (!routes.has(groupKey)) routes.set(groupKey, []);
      routes.get(groupKey).push(item);
    });
    const dayLoad = {};
    routes.forEach(group => {
      const route = getClienteConfigV2(group[0].clienteId).rutaAsignada;
      const routeCfg = getRouteConfigByName(route);
      const trucks = [...new Set(group.map(chooseTruckForItem))];
      const compatible = route && routeCfg && routeCfg.activa !== false && trucks.length === 1
        ? dates.filter(date => group.every(item => clienteAllowsDate(item, date)) && routeAllowsDate(route, date)) : [];
      if (!compatible.length) {
        group.forEach(item => { item.queueReason = item.queueReason || 'Ruta sin fecha o camión común; asignar desde la cola'; });
        return;
      }
      const truck = trucks[0];
      const date = [...compatible].sort((a,b) => (dayLoad[a+'|'+truck] || 0) - (dayLoad[b+'|'+truck] || 0))[0];
      group.forEach(item => { item.fechaPlanificada = date; item.camionAsignado = truck; item.queueReason = ''; });
      dayLoad[date+'|'+truck] = (dayLoad[date+'|'+truck] || 0) + group.reduce((sum,item)=>sum+num(item.cantidadSolicitada),0);
    });
  }

  function syncMoveOptions() {
    const moveSelect = document.getElementById('moveCamion');
    if (!moveSelect) return;
    moveSelect.innerHTML = getTruckOptions().map(camion => `<option value="${camion}">${getTruckLabel(camion)}</option>`).join('');
  }

  function syncCalendarToolbarState() {
    const summary = document.getElementById('calSelectionSummary');
    const moveBtn = document.getElementById('moveSelectedBtn');
    const clearBtn = document.getElementById('clearSelectedBtn');
    const count = (APP.selectedCalendarGroups || []).length;
    if (summary) summary.textContent = `${count} seleccionados`;
    if (moveBtn) moveBtn.disabled = count === 0;
    if (clearBtn) clearBtn.disabled = count === 0;
  }

  function saveLocalSnapshot() {
    const payload = {
      savedAt: nowIso(),
      app: {
        lineItems: APP.lineItems,
        planLineItems: APP.planLineItems,
      controlLineItems: APP.controlLineItems,
      controlHistory: APP.controlHistory,
      solicitudesAlmacen: APP.solicitudesAlmacen,
      solicitudesPlanAlmacen: APP.solicitudesPlanAlmacen,
      solicitudesControlAlmacen: APP.solicitudesControlAlmacen,
      solicitudesCompare: APP.solicitudesCompare,
      routeConfigs: APP.routeConfigs,
        routeCostHistory: APP.routeCostHistory,
        controlHistory: APP.controlHistory,
        solicitudesHistory: APP.solicitudesHistory,
        warehouseSettings: APP.warehouseSettings,
        userProfiles: APP.userProfiles,
        rolePermissions: APP.rolePermissions,
        clienteConfig: APP.clienteConfig,
        planLoaded: APP.planLoaded,
        planFecha: APP.planFecha,
        controlLoaded: APP.controlLoaded,
        controlFecha: APP.controlFecha,
        sapPendingSync: APP.sapPendingSync || null,
        solicitudesLoaded: APP.solicitudesLoaded,
        solicitudesFileName: APP.solicitudesFileName,
        camionExtraEnabled: APP.camionExtraEnabled,
        feriadosRD: APP.feriadosRD,
        importFiles: APP.importFiles,
        importShipments: APP.importShipments,
        transitMaterials: APP.transitMaterials,
        dailyPriorities: APP.dailyPriorities,
        prioritySpainTopics: APP.prioritySpainTopics,
        calendarNotes: APP.calendarNotes,
        dispatchIncidents: APP.dispatchIncidents,
        visualTheme: APP.visualTheme,
        costSettings: APP.costSettings || {}
      }
    };
    const storageKey = localSnapshotKey();
    if (storageKey) {
      try { localStorage.setItem(storageKey, JSON.stringify(payload)); }
      catch (error) { console.warn('No se pudo guardar el respaldo local; el guardado en nube sigue disponible:',error); }
    }
  }

  function loadEmbeddedDemoState() {
    const payload = window.ROUTECONTROL_DATA && window.ROUTECONTROL_DATA.data;
    if (!payload || !Array.isArray(payload.lineItems) || !payload.lineItems.length) return false;
    Object.assign(APP, safeClone(payload));
    APP.planLineItems = APP.planLineItems || APP.lineItems.map(item => ({ ...item }));
    APP.controlLineItems = APP.controlLineItems || [];
    APP.controlHistory = APP.controlHistory || [];
    APP.solicitudesPlanAlmacen = APP.solicitudesPlanAlmacen || [];
    APP.solicitudesControlAlmacen = APP.solicitudesControlAlmacen || [];
    APP.solicitudesAlmacen = APP.solicitudesAlmacen || APP.solicitudesPlanAlmacen;
    APP.solicitudesCompare = buildSolicitudesComparison();
    APP.visualTheme = normalizeVisualTheme(APP.visualTheme || localStorage.getItem(THEME_KEY));
    applyVisualTheme(APP.visualTheme, true);
    ensureAdminProfile();
    matchWarehouseToOrders();
    rebuildDerivedState();
    return true;
  }

  function loadLocalSnapshot() {
    try {
      const storageKey = localSnapshotKey();
      const raw = storageKey && localStorage.getItem(storageKey);
      if (!raw) return false;
      const payload = JSON.parse(raw);
      Object.assign(APP, payload.app || {});
      APP.visualTheme = normalizeVisualTheme(APP.visualTheme || localStorage.getItem(THEME_KEY));
      applyVisualTheme(APP.visualTheme, true);
      ensureAdminProfile();
      rebuildDerivedState();
      return true;
    } catch (error) {
      console.warn('No se pudo leer snapshot local:', error);
      return false;
    }
  }

  window.scheduleAutoSave = function scheduleAutoSaveV2() {
    if (cloudSync) cloudSync.markDirty();
    if (window._autoSaveTimer) clearTimeout(window._autoSaveTimer);
    window._autoSaveTimer = setTimeout(() => {
      window.guardarEnSupabase({ silent: true }).catch(e => console.warn('AutoSave error:', e));
    }, 1200);
  };

  function buildRouteGroups() {
    const routes = {};
    const grouped = new Map();
    APP.lineItems.filter(item => item.fechaPlanificada && !item.archivedAt).forEach(item => {
      const key = buildDeliveryGroupKey(item);
      if (!grouped.has(key)) {
        grouped.set(key, {
          id: key,
          fecha: item.fechaPlanificada,
          camion: item.camionAsignado,
          codigo: item.clienteId,
          nombre: item.clienteNombre,
          pedidoCliente: item.pedidoCliente || 'Sin pedido',
          pedidos: [],
          solicitudes: [],
          referencias: [],
          zona: item.rutaNombre || item.zona || '',
          rutaNombre: item.rutaNombre || item.zona || '',
          cantidadSolicitada: 0,
          cantidadFacturada: 0,
          cantidadPendiente: 0,
          cargaSolicitudes: 0,
          cargaTotal: 0,
          montoSolicitudes: 0,
          totalPendiente: 0,
          items: [],
          cumplida: false,
          nota: '',
          incidencia: '',
          precintoDespacho: '',
          comentarioRuta: '',
          choferRuta: '',
          fotoCamion: '',
          fotoCamionNombre: '',
          fechaCierreRuta: '',
          manualProgramado: !!item.manualProgramado,
          alertas: []
        });
      }
      const group = grouped.get(key);
      group.items.push(item);
      group.pedidos = uniqueTexts([...group.pedidos, item.pedidoCliente]);
      group.solicitudes = uniqueTexts([...group.solicitudes, ...text(item.solicitudAlmacen).split(', ')]);
      group.referencias = uniqueTexts([...group.referencias, item.articulo]);
      group.pedidoCliente = group.pedidos.join(', ') || 'Sin pedido';
      group.cantidadPedidos = group.pedidos.length || group.items.length;
      group.cantidadSolicitudes = group.solicitudes.length;
      group.cantidadSolicitada += item.cantidadSolicitada || 0;
      group.cantidadFacturada += item.cantidadFacturada || 0;
      group.cantidadPendiente += item.cantidadPendiente || 0;
      group.cargaSolicitudes += item.cantidadAlmacenSolicitada || 0;
      group.cargaTotal = group.cantidadSolicitada + group.cargaSolicitudes;
      if (item.solicitudAlmacen || item.cantidadAlmacenSolicitada) {
        group.montoSolicitudes += num(item.montoAlmacenLiberado);
      }
      group.totalPendiente += getOperationalAmount(item);
      group.cumplida = group.items.every(current => deriveItemStatus(current) === 'entregado');
      group.nota = group.nota || item.observaciones || '';
      group.incidencia = group.incidencia || item.incidencia || '';
      group.precintoDespacho = group.precintoDespacho || item.precintoDespacho || '';
      group.comentarioRuta = group.comentarioRuta || item.comentarioRuta || '';
      group.choferRuta = group.choferRuta || item.choferRuta || '';
      group.fotoCamion = group.fotoCamion || item.fotoCamion || '';
      group.fotoCamionNombre = group.fotoCamionNombre || item.fotoCamionNombre || '';
      group.fechaCierreRuta = group.fechaCierreRuta || item.fechaCierreRuta || '';
    });

    const deliveriesByScope = new Map();
    grouped.forEach(group => {
      for (const item of group.items) {
        const scope = TMSDomain.deliveryScope(item);
        if (!deliveriesByScope.has(scope)) deliveriesByScope.set(scope, []);
        deliveriesByScope.get(scope).push(item);
      }
    });
    const statusByScope = new Map([...deliveriesByScope].map(([scope, lines]) => [scope, TMSDomain.deliverySummary(lines)]));
    grouped.forEach(group => {
      group.deliveryStatus = TMSDomain.deliverySummary(group.items);
      group.partialRouteScopes = [...new Set(group.items.map(TMSDomain.deliveryScope).filter(scope => statusByScope.get(scope) === 'Entregado parcial'))];
      group.routePartial = group.partialRouteScopes.length > 0;
      const cfg = getClienteConfigV2(group.codigo, group.nombre);
      if (!cfg.configuracionCompleta) group.alertas.push('Cliente sin configuración');
      if (!cfg.rutaAsignada && !group.rutaNombre) group.alertas.push('Cliente sin ruta asignada');
      if (isHoliday(group.fecha)) group.alertas.push('Pedido en feriado');
      if (!routeAllowsDate(group.rutaNombre || group.zona, group.fecha)) group.alertas.push('Ruta fuera de día operativo');
      if (!routes[group.fecha]) {
        routes[group.fecha] = {};
        getTruckOptions().forEach(camion => { routes[group.fecha][camion] = []; });
      }
      if (!routes[group.fecha][group.camion]) routes[group.fecha][group.camion] = [];
      routes[group.fecha][group.camion].push(group);
    });
    return routes;
  }

  function getCalendarMonthKey(fechaStr) {
    const d = fechaToDate(fechaStr);
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
  }

  function getCalendarMonthLabel(fechaStr) {
    const d = fechaToDate(fechaStr);
    return new Intl.DateTimeFormat('es-DO', { month: 'long', year: 'numeric' })
      .format(d)
      .replace(/^\w/, char => char.toUpperCase());
  }

  // Calendar scope is UI only. A Monday is the same week even when reached from two months.
  const calendarWeekPreference = new Map();
  let calendarOpenWeeks = new Set();
  let calendarSelectionNotice = '';

  function calendarSearch() {
    return text(document.getElementById('calSearch')?.value).toLowerCase();
  }

  function calendarMatchesSearch(group, search) {
    return !search || [group.nombre, group.codigo, group.pedidoCliente, group.zona]
      .some(value => text(value).toLowerCase().includes(search));
  }

  function getCalendarWeekLabel(fechaStr) {
    const [day, month, year] = fechaStr.split('/').map(Number);
    const thursday = new Date(Date.UTC(year, month - 1, day + 3));
    const isoYear = thursday.getUTCFullYear();
    const isoWeek = Math.ceil((1 + (thursday - Date.UTC(isoYear, 0, 1)) / 86400000) / 7);
    return `Semana ${isoWeek} · ${isoYear}`;
  }

  function getCalendarWeekRange(week) {
    const dates = week.dias;
    const start = fechaToDate(dates[0] || week.key);
    const end = fechaToDate(dates[dates.length - 1] || week.key);
    const fmt = (date, options) => new Intl.DateTimeFormat('es-DO', options).format(date);
    const sameMonth = start.getFullYear() === end.getFullYear() && start.getMonth() === end.getMonth();
    const left = sameMonth ? start.getDate() : fmt(start, start.getFullYear() === end.getFullYear()
      ? { day:'numeric', month:'short' } : { day:'numeric', month:'short', year:'numeric' });
    return `${left}–${fmt(end, { day:'numeric', month:'short', year:'numeric' })}`;
  }

  function buildCalendarMonths(semanas) {
    const map = new Map();
    semanas.forEach((semana, index) => {
      const monday = fechaToDate(semana.key);
      // Make even an unbooked spillover day discoverable from its own month.
      for (let offset = 0; offset < 7; offset++) {
        const date = new Date(monday.getTime());
        date.setDate(date.getDate() + offset);
        const dateStr = fechaToStr(date);
        const key = getCalendarMonthKey(dateStr);
        if (!map.has(key)) {
          map.set(key, { key, label:getCalendarMonthLabel(dateStr), semanas:[], firstSemanaIdx:index });
        }
        const month = map.get(key);
        if (!month.semanas.some(week => week.key === semana.key)) month.semanas.push(semana);
      }
    });
    const now = new Date();
    const current = new Date(now.getFullYear(), now.getMonth(), 1);
    const neighbors = [new Date(current.getFullYear(), current.getMonth() - 12, 1), new Date(current.getFullYear(), current.getMonth() + 12, 1)];
    const sorted = [...map.keys()].sort();
    if (sorted.length) {
      const inMonth = key => new Date(Number(key.slice(0, 4)), Number(key.slice(5)) - 1, 1);
      if (inMonth(sorted[0]) < neighbors[0]) neighbors[0] = inMonth(sorted[0]);
      if (inMonth(sorted.at(-1)) > neighbors[1]) neighbors[1] = inMonth(sorted.at(-1));
    }
    for (const cursor = neighbors[0]; cursor <= neighbors[1]; cursor.setMonth(cursor.getMonth() + 1)) {
      const date = fechaToStr(cursor), key = getCalendarMonthKey(date);
      if (!map.has(key)) map.set(key, { key, label:getCalendarMonthLabel(date), semanas:[], firstSemanaIdx:0 });
    }
    return [...map.values()].sort((a, b) => a.key.localeCompare(b.key));
  }

  function visibleCalendarLane(fecha, camion, search = calendarSearch()) {
    if (!(APP.calMeses?.[APP.calMesIdx]?.semanas || []).some(week =>
      calendarOpenWeeks.has(week.key) && week.dias.includes(fecha))) return [];
    return (APP.rutas[fecha]?.[camion] || []).filter(group => calendarMatchesSearch(group, search));
  }

  function moveScopeLabel(groups) {
    return groups.map(group => [group.nombre || group.codigo, group.fecha, getTruckLabel(group.camion)].filter(Boolean).join(' · ')).join('; ');
  }

  window.buildCalStructure = function buildCalStructureV2() {
    const prevMonthKey = APP.calMeses && APP.calMeses[APP.calMesIdx] ? APP.calMeses[APP.calMesIdx].key : null;
    const fechas = [...new Set(APP.lineItems.filter(item => !item.archivedAt).map(item => item.fechaPlanificada).filter(Boolean))].sort((a, b) => fechaToDate(a) - fechaToDate(b));
    APP.calSemanas = construirSemanasCalendario().filter(semana => semana.dias.some(fecha => fechas.includes(fecha)));
    fechas.forEach(fecha => {
      const weekKey = fechaToStr(lunesDeSemana(fecha));
      let week = APP.calSemanas.find(semana => semana.key === weekKey);
      if (!week) {
        const lunes = fechaToDate(weekKey);
        const dias = semanaLaborableDesde(lunes);
        week = { key: weekKey, mesNombre: getCalendarMonthLabel(fecha), dias };
        APP.calSemanas.push(week);
      }
      if (!week.dias.includes(fecha)) week.dias.push(fecha);
      week.dias = [...new Set(week.dias)].sort((a, b) => fechaToDate(a) - fechaToDate(b));
      week.nombre = fechaLabel(week.dias[0]) + ' ' + week.dias[0] + ' - ' + fechaLabel(week.dias[week.dias.length - 1]) + ' ' + week.dias[week.dias.length - 1];
    });
    APP.calSemanas = APP.calSemanas.sort((a, b) => fechaToDate(a.key) - fechaToDate(b.key));
    if (!APP.calSemanas.length && fechas.length) {
      const inicio = lunesDeSemana(fechas[0]);
      APP.calSemanas = [{
        key: fechaToStr(inicio),
        nombre: fechas[0] + ' - ' + (fechas[fechas.length - 1] || fechas[0]),
        mesNombre: getCalendarMonthLabel(fechas[0]),
        dias: fechas
      }];
    }
    APP.calMeses = buildCalendarMonths(APP.calSemanas || []);
    if (APP.calMeses.length) {
      const preservedIdx = prevMonthKey ? APP.calMeses.findIndex(month => month.key === prevMonthKey) : -1;
      const currentIdx = APP.calMeses.findIndex(month => month.key === getCalendarMonthKey(fechaToStr(new Date())));
      APP.calMesIdx = preservedIdx >= 0 ? preservedIdx : Math.max(0, currentIdx);
      APP.calSemanaIdx = APP.calMeses[APP.calMesIdx].firstSemanaIdx || 0;
    } else {
      APP.calMesIdx = 0;
      APP.calSemanaIdx = 0;
    }
  };

  window.construirRutas = function construirRutasV2() {
    APP.rutas = buildRouteGroups();
  };

  window.construirQueueSemana = function construirQueueSemanaV2() {
    const queue = TMSDomain.buildQueue(APP)
      .map(item => {
        const cfg = getClienteConfigV2(item.clienteId, item.clienteNombre);
        const routeName = item.rutaNombre || item.zona || inferRouteName(item.clienteNombre, item.clienteId);
        return {
          queueId: item.baseKey,
          codigo: item.clienteId,
          nombre: item.clienteNombre,
          pedidoCliente: item.pedidoCliente || 'Sin pedido',
          lineaPedidoCliente: item.lineaPedidoCliente || '',
          articulo: item.articulo || '',
          descripcionArticulo: item.descripcionArticulo || '',
          cantidadSolicitada: item.cantidadSolicitada || 0,
          cantidadFacturada: item.cantidadFacturada || 0,
          cantidadPendiente: item.cantidadPendiente || 0,
          monto: getOperationalAmount(item),
          pf: getDeliveredNotInvoicedAmount(item),
          totalPendiente: getOperationalAmount(item),
          planificado: false,
          fechaControl: item.fechaControl || APP.controlFecha || '',
          zona: routeName,
          rutaNombre: routeName,
          camion: chooseTruckForItem(item),
          asignado: false,
          fechaAsignada: '',
          camionAsignado: '',
          queueReason: item.queueReason || '',
          item
        };
      });
    APP.queueSemana = dedupeBy(queue, item => item.queueId + '|' + item.fechaControl);
  };

  function queueByRouteName(item) {
    return item.rutaNombre || item.zona || 'Sin ruta / Configuración pendiente';
  }

  window.renderQueueSemana = function renderQueueSemanaV2() {
    const section = document.getElementById('queueSemanaSection');
    const cont = document.getElementById('queueSemanaContainer');
    const resumen = document.getElementById('queueSemanaResumen');
    if (!section || !cont || !resumen) return;

    if (!APP.planLoaded && !APP.controlLoaded) {
      section.style.display = 'none';
      cont.innerHTML = '';
      return;
    }

    const search = text((document.getElementById('calSearch') || {}).value).toLowerCase();
    const visibles = APP.queueSemana.filter(item => {
      if (!search) return true;
      return [item.nombre, item.codigo, item.pedidoCliente, item.articulo, item.descripcionArticulo, item.rutaNombre]
        .some(value => text(value).toLowerCase().includes(search));
    });

    section.style.display = 'block';
    resumen.textContent = `${visibles.length} líneas pendientes`;

    if (!visibles.length) {
      cont.innerHTML = '<div class="empty-state"><div class="empty-icon">📥</div><p>No hay pedidos pendientes en QUEUE para este filtro.</p></div>';
      return;
    }

    const grouped = {};
    visibles.forEach(item => {
      const index = APP.queueSemana.indexOf(item);
      const routeName = queueByRouteName(item);
      const clientKey = [routeName, item.codigo, item.nombre].join('|');
      if (!grouped[routeName]) grouped[routeName] = {};
      if (!grouped[routeName][clientKey]) grouped[routeName][clientKey] = { codigo: item.codigo, nombre: item.nombre, routeName, items: [], indexes: [] };
      grouped[routeName][clientKey].items.push(item);
      grouped[routeName][clientKey].indexes.push(index);
    });

    cont.innerHTML = `<div class="rutas-grid">${Object.keys(grouped).sort().map(routeName => {
      const clients = Object.values(grouped[routeName]);
      const warn = routeName.toLowerCase().includes('sin ruta');
      const lineCount = clients.reduce((sum, client) => sum + client.items.length, 0);
      return `<div class="ruta-col">
        <div class="ruta-col-header ${warn ? 'ch-alm' : 'ch-c1'} queue-route-header">
          <span>${routeName} (${clients.length} clientes · ${lineCount} líneas)</span>
          <button class="btn btn-outline btn-sm" onclick="abrirMoveRouteQueueModal('${jsString(routeName)}')">Asignar ruta completa</button>
        </div>
        <div class="ruta-col-body">
          ${clients.map(client => {
            const cfg = getClienteConfigV2(client.codigo, client.nombre);
            const alerts = [];
            if (!cfg.configuracionCompleta) alerts.push('Cliente sin configuración');
            client.items.forEach(row => { if (row.queueReason && !alerts.includes(row.queueReason)) alerts.push(row.queueReason); });
            if (!cfg.rutaAsignada && !client.routeName) alerts.push('Cliente sin ruta asignada');
            const pedidos = uniqueTexts(client.items.map(item => item.pedidoCliente));
            const referencias = uniqueTexts(client.items.map(item => item.articulo));
            const solicitado = client.items.reduce((sum, item) => sum + (item.cantidadSolicitada || 0), 0);
            const facturado = client.items.reduce((sum, item) => sum + (item.cantidadFacturada || 0), 0);
            const pendiente = client.items.reduce((sum, item) => sum + (item.cantidadPendiente || 0), 0);
            const monto = client.items.reduce((sum, item) => sum + (item.monto || getOperationalAmount(item.item || item) || 0), 0);
            const transitRecommendation = transitRecommendationForLines(client.items);
            return `<div class="queue-card ${warn ? 'queue-card-new' : 'queue-card-plan'}" draggable="true"
              ondragstart="onDragStartQueue(event,${client.indexes[0]})"
              ondragend="APP.dragQueue=null;this.classList.remove('dragging')">
              <div class="queue-card-title">${client.nombre}</div>
              <div class="queue-card-meta">${client.codigo} · ${pedidos.length} pedidos: ${pedidos.join(', ')}</div>
              <div class="queue-card-meta" style="margin-top:6px;">Referencias: <strong>${referencias.slice(0, 6).join(', ') || 'Sin referencia'}</strong>${referencias.length > 6 ? ' +' + (referencias.length - 6) : ''}</div>
              <div class="queue-card-meta" style="margin-top:6px;">Solicitado: <strong>${solicitado}</strong> · Facturado: <strong>${facturado}</strong> · Pendiente: <strong>${pendiente}</strong> · Monto: <strong>${formatMonto(monto)}</strong></div>
              ${alerts.length ? `<div style="font-size:11px;color:var(--danger);margin-top:6px;">${alerts.join(' · ')}</div>` : ''}
              ${transitRecommendation ? `<div class="transit-alert">${escapeHtml(transitRecommendation)}</div>` : ''}
              <button class="btn btn-outline btn-sm" style="margin-top:8px;" onclick="abrirMoveQueueModal(${client.indexes[0]})">Asignar fecha/camión</button>
            </div>`;
          }).join('')}
        </div>
      </div>`;
    }).join('')}</div>`;
  };

  function getCalendarNoteAuthor() {
    const profile = APP.currentUserProfile || {};
    return text(profile.nombre || profile.email || 'Usuario');
  }

  function ensureCalendarNotes() {
    APP.calendarNotes = Array.isArray(APP.calendarNotes) ? APP.calendarNotes : [];
    APP.calendarNotes.forEach(note => {
      note.id = note.id || ('calnote-' + Date.now() + '-' + Math.random().toString(16).slice(2));
      note.fecha = text(note.fecha);
      note.texto = text(note.texto || note.nota || '');
      note.author = text(note.author || note.autor || getCalendarNoteAuthor());
      note.createdAt = note.createdAt || nowIso();
      note.updatedAt = note.updatedAt || note.createdAt;
    });
    APP.calendarNotes = APP.calendarNotes.filter(note => note.fecha && note.texto);
  }

  function getCalendarNotesForDate(fecha) {
    ensureCalendarNotes();
    return APP.calendarNotes
      .filter(note => note.fecha === fecha)
      .sort((a, b) => (a.createdAt || '').localeCompare(b.createdAt || ''));
  }

  function renderCalendarNotesHtml(fecha) {
    const notes = getCalendarNotesForDate(fecha);
    return `<div class="calendar-notes-wrap">
      <div class="calendar-notes-head">
        <span>${notes.length ? notes.length + ' nota' + (notes.length === 1 ? '' : 's') : 'Notas'}</span>
        <button class="calendar-note-add" onclick="agregarNotaCalendario('${jsString(fecha)}')">+ Nota</button>
      </div>
      ${notes.length ? `<div class="calendar-note-list">${notes.map(note => `<button class="calendar-note-postit" onclick="editarNotaCalendario('${jsString(note.id)}')" title="Editar nota">
        <span>${escapeHtml(note.texto)}</span>
        <small>${escapeHtml(note.author)} · ${new Date(note.updatedAt || note.createdAt || nowIso()).toLocaleTimeString('es-DO', { hour: '2-digit', minute: '2-digit' })}</small>
      </button>`).join('')}</div>` : ''}
    </div>`;
  }

  window.agregarNotaCalendario = function agregarNotaCalendario(fecha) {
    if (!fecha) return;
    openCalendarNoteEditor(fecha, '', function (texto) {
      if (!texto) return;
      pushUndoState('agregar nota de calendario');
      ensureCalendarNotes();
      APP.calendarNotes.push({
        id: 'calnote-' + Date.now() + '-' + Math.random().toString(16).slice(2),
        fecha,
        texto,
        author: getCalendarNoteAuthor(),
        createdAt: nowIso(),
        updatedAt: nowIso()
      });
      renderCalendario();
      scheduleAutoSave();
    });
  };

  window.editarNotaCalendario = function editarNotaCalendario(id) {
    ensureCalendarNotes();
    const note = APP.calendarNotes.find(item => item.id === id);
    if (!note) return;
    openCalendarNoteEditor(note.fecha, note.texto, function (texto) {
      pushUndoState('editar nota de calendario');
      if (!texto) APP.calendarNotes = APP.calendarNotes.filter(item => item.id !== id);
      else {
        note.texto = texto;
        note.author = getCalendarNoteAuthor();
        note.updatedAt = nowIso();
      }
      renderCalendario();
      scheduleAutoSave();
    });
  };

  function openCalendarNoteEditor(fecha, value, save) {
    let modal = document.getElementById('calendarDayNoteDialog');
    if (!modal) {
      modal = document.createElement('dialog'); modal.id = 'calendarDayNoteDialog'; modal.className = 'calendar-dispatch-dialog';
      modal.setAttribute('aria-labelledby','calendarDayNoteTitle'); document.body.appendChild(modal);
    }
    modal.innerHTML = `<h2 id="calendarDayNoteTitle">Nota del calendario · ${escapeHtml(fecha)}</h2><label for="calendarDayNoteText">Nota pública</label><textarea id="calendarDayNoteText" class="form-control" rows="5"></textarea><p>Deja el texto vacío para eliminar una nota existente.</p><div class="modal-actions"><button class="btn btn-outline" data-day-report>Informe</button><button class="btn btn-outline" data-day-cancel>Cancelar</button><button class="btn btn-primary" data-day-save>Guardar</button></div>`;
    const input = document.getElementById('calendarDayNoteText'); input.value = value;
    modal.onclose = () => { if (!modal.open) { unsubmittedDrafts.delete(input); modal.replaceChildren(); } };
    modal.querySelector('[data-day-cancel]').onclick = () => modal.close();
    modal.querySelector('[data-day-save]').onclick = () => { save(text(input.value)); modal.close(); };
    modal.querySelector('[data-day-report]').onclick = () => {
      if (!hasPermission('calendario','ver')) return;
      const groups = Object.values(APP.rutas[fecha] || {}).flat();
      const row = {customer:fecha,label:'Nota pública',value:text(input.value) || '(Vacía)'};
      const context = {source:'day',groups,transitMaterials:APP.transitMaterials || [],author:getCalendarNoteAuthor(),day:fecha,...(value && text(input.value) === value ? {notes:[{...row,status:'Guardado'}]} : {drafts:[row]})};
      try { window.TMSCalendarReports.preview(window.TMSCalendarReports.build(context,TMSDomain)); } catch (error) { alert(error.message); }
    };
    modal.showModal(); input.focus();
  }

  let calendarDispatchDetail = null;

  // Resolve current data at report generation time, never export the whole calendar.
  window.getCalendarExecutiveContext = function (source) {
    if (!hasPermission('calendario', 'ver')) throw new Error('Tu perfil no puede consultar el calendario.');
    let groups = [], invoiceKey = null;
    if (source === 'dispatch') {
      const ref = calendarDispatchDetail;
      if (!ref) throw new Error('Abre nuevamente el despacho.');
      const group = ((APP.rutas[ref.fecha] || {})[ref.camion] || []).find(row => row.id === ref.groupId);
      if (group) groups = [group];
      if (ref.transitOnly) invoiceKey = ref.invoiceKey;
    } else {
      const ref = APP.moveCliente || {};
      if (source === 'move' && (ref.queueRouteName || ref.queueIdx !== undefined)) {
        const queue = ref.queueRouteName ? APP.queueSemana.filter(row => queueByRouteName(row) === ref.queueRouteName) : [APP.queueSemana[ref.queueIdx]].filter(Boolean);
        groups = queue.map(row => ({nombre:row.nombre,codigo:row.codigo,fecha:'Sin programar',camion:row.camion || '',rutaNombre:queueByRouteName(row),items:[row.item]}));
      } else if (source === 'move' && ref.selectedKeys) {
        const keys = new Set(ref.selectedKeys);
        Object.values(APP.rutas || {}).forEach(lanes => Object.values(lanes).forEach(rows => rows.forEach(group => { if (keys.has(getGroupSelectionKey(group))) groups.push(group); })));
      } else {
        const group = ((APP.rutas[ref.fecha] || {})[ref.cam] || []).find(row => row.id === ref.reportGroupId);
        if (group) groups = [group];
      }
    }
    if (!groups.length) throw new Error('El despacho cambió o ya no está disponible. Cierra esta ventana y vuelve a abrirlo.');
    const controlIndex=TMSDomain.indexCalendarControls(APP);
    const includeControl=invoiceKey == null && source !== 'move' && !!controlIndex.date;
    const reportGroups= includeControl ? groups.map(group=>({...group,deliveryStatus:TMSDomain.calendarClientControl(group,controlIndex)?.status || '',routePartial:false,items:(group.items || []).map(line=>({...line,calendarControl:TMSDomain.calendarControlLine(line,controlIndex)}))})) : groups;
    return safeClone({source,groups:reportGroups,invoiceKey,transitMaterials:APP.transitMaterials || [],author:getCalendarNoteAuthor(),controlBasis:includeControl?'facturacion':'',
      notes: includeControl ? calendarClientControlReportNotes(groups) : []});
  };

  function partialRouteCount() {
    return new Set(Object.values(APP.rutas).flatMap(Object.values).flat()
      .flatMap(group => group.partialRouteScopes || [])).size;
  }

  function deliveryBadgesHtml(group) {
    return (group.deliveryStatus ? `<span class="badge ${group.deliveryStatus === 'Entregado' ? 'badge-ok' : 'badge-warn'}">${escapeHtml(group.deliveryStatus === 'Por verificar' ? 'Ruta: Por verificar' : group.deliveryStatus)}</span>` : '') +
      (group.routePartial && group.deliveryStatus !== 'Entregado parcial' ? '<span class="badge badge-warn">Ruta: Entregado parcial</span>' : '');
  }

  function calendarClientControlHtml(group, index, compact = true) {
    const info = TMSDomain.calendarClientControl(group, index);
    if (!info || (!info.hasControl && !info.unverifiedLines && !info.future)) return '';
    const list = rows => {
      const ids=rows.map(row=>row.id), visible=compact?ids.slice(0,6):ids;
      return escapeHtml(visible.join(', '))+(ids.length>visible.length?` +${ids.length-visible.length} (ver ficha)`:'');
    };
    if (compact) {
      const ids=info.pending.map(row=>row.id), visible=ids.slice(0,4);
      return `<div class="calendar-client-control" role="note" style="margin:5px 0;padding:4px 7px;border-left:2px solid var(--border);font-size:11px;line-height:1.3;overflow-wrap:anywhere;min-width:0;">
        <strong>${escapeHtml(info.status)}</strong>${info.pending.length?` <span style="color:var(--muted);">· ${info.pending.length} pedidos</span>`:''}
        ${ids.length?`<div>${escapeHtml(visible.join(', '))}${ids.length>visible.length?` +${ids.length-visible.length}`:''}</div>`:''}
        ${info.unverifiedLines?`<small style="color:var(--muted);">${info.unverifiedLines} líneas por verificar · SAP ${escapeHtml(isoToFechaStr(info.date).slice(0,5))}</small>`:''}
      </div>`;
    }
    const title=info.status==='Programado'?'Programado · control anterior al despacho':info.status;
    return `<div class="calendar-client-control" role="note" style="margin:5px 0;padding:6px 8px;border:1px solid var(--border);border-radius:7px;font-size:11px;line-height:1.35;overflow-wrap:anywhere;min-width:0;">
      <strong>${escapeHtml(title)}</strong><div style="color:var(--muted);">Programación ${escapeHtml(info.planDate?isoToFechaStr(info.planDate):'sin fecha')} · Control ${escapeHtml(isoToFechaStr(info.date))}</div>
      ${info.pending.length?`<div><strong>Quedan ${info.pending.length} ${info.pending.length===1?'pedido':'pedidos'} de esta programación:</strong> ${list(info.pending)}</div>`:''}
      ${info.unverifiedLines?`<div style="color:var(--muted);">${info.unverifiedLines} líneas por verificar${info.review.length?': '+list(info.review):''}. No se consideran cerradas.</div>`:''}
      ${!compact&&info.other.length?`<div><strong>Otros pedidos/líneas fuera de esta ficha:</strong> ${list(info.other)}</div>`:''}
      ${!compact?'<div style="color:var(--muted);">Se compara la cantidad programada con el incremento de facturación SAP desde la programación. No acredita la entrega física por este camión.</div>':''}
    </div>`;
  }

  function calendarClientControlReportNotes(groups) {
    const index=TMSDomain.indexCalendarControls(APP), notes=[];
    for (const group of groups) {
      const info=TMSDomain.calendarClientControl(group,index);
      if (!info || (!info.hasControl&&!info.unverifiedLines&&!info.future)) continue;
      notes.push({customer:group.nombre,label:'Control SAP '+isoToFechaStr(info.date)+' · '+group.fecha+' · '+group.camion,status:'Contra programación',
        value:info.status+(info.pending.length?`. Quedan ${info.pending.length} pedidos programados: ${info.pending.map(row=>row.id).join(', ')}.`:'.')+
          (info.unverifiedLines?` Por verificar: ${info.review.map(row=>row.id).join(', ')||'líneas sin identificación'}.`:'')+
          ' Solo incremento facturado desde la programación.'});
    }
    return notes;
  }

  function calendarDispatchMetricsHtml(summary) {
    return `<dl class="calendar-dispatch-metrics"><div><dt>Pedidos</dt><dd>${summary.orders}${summary.unidentifiedOrders ? ' + sin identificar' : ''}</dd></div><div><dt>Confirmado</dt><dd>${formatMonto(summary.confirmed)}</dd></div><div><dt>Pend. facturar</dt><dd>${formatMonto(summary.pendingBilling)}</dd></div><div><dt>Valor en ruta</dt><dd>${formatMonto(summary.total)}</dd></div></dl>`;
  }

  function calendarTransitButtonsHtml(summary, fecha, camion, index) {
    if (!summary.invoices.length) return '';
    const buttons = summary.invoices.map((invoice, invoiceIndex) => {
      const number = escapeHtml(invoice.invoice || 'sin identificar');
      const eta = escapeHtml(invoice.dates.join(' / ') || 'por confirmar');
      return `<button type="button" class="calendar-transit-chip" aria-label="Factura en tránsito: ${number} · ETA: ${eta}" onclick="event.stopPropagation();abrirDespachoCalendario('${escapeHtml(jsString(fecha))}','${escapeHtml(jsString(camion))}',${index},${invoiceIndex})"><span class="calendar-transit-prefix">Factura en tránsito: </span><strong>${number}</strong><span> · ETA: ${eta}</span></button>`;
    }).join('');
    return `<div class="calendar-transit-stack"><span class="calendar-transit-heading" aria-hidden="true">En tránsito</span>${buttons}</div>`;
  }

  function renderCalendarDispatchDetail() {
    const modal = document.getElementById('calendarDispatchDialog');
    if (!modal || !calendarDispatchDetail) return;
    const detail = calendarDispatchDetail;
    const groups = (APP.rutas[detail.fecha] || {})[detail.camion] || [];
    const group = groups.find(row => row.id === detail.groupId);
    if (!group || !hasPermission('calendario', 'ver')) {
      modal.innerHTML = `<header><h2 id="calendarDispatchTitle">Despacho actualizado</h2><button type="button" data-calendar-detail-close class="btn btn-outline">Cerrar</button></header><p>Este despacho cambió de ubicación o ya no está disponible. Cierra esta ventana y consulta el calendario actualizado.</p>`;
      return;
    }
    const summary = TMSDomain.calendarDispatchSummary(group.items || [], APP.transitMaterials);
    const controlIndex = TMSDomain.indexCalendarControls(APP);
    const clientControlNote = detail.transitOnly ? '' : calendarClientControlHtml(group, controlIndex, false);
    const selectedInvoice = detail.transitOnly ? summary.invoices.find(invoice => invoice.key === detail.invoiceKey) : null;
    const transitInvoices = detail.transitOnly ? (selectedInvoice ? [selectedInvoice] : []) : summary.invoices;
    const transitTable = invoice => `<section class="calendar-detail-transit"><h3>Factura en tránsito: ${escapeHtml(invoice.invoice || 'sin identificar')}</h3><p>ETA: ${escapeHtml(invoice.dates.join(' / ') || 'por confirmar')}</p><div class="table-wrap"><table class="data-table"><thead><tr><th>Pedido / línea</th><th>Material afectado</th><th>Pendiente programado</th><th>En esta factura</th></tr></thead><tbody>${invoice.affected.map(row => `<tr><td>${escapeHtml(row.line.pedidoCliente || 'Sin pedido')}<small>${escapeHtml(row.line.lineaPedidoCliente || '')}</small></td><td><strong>${escapeHtml(row.line.articulo)}</strong><small>${escapeHtml(row.line.descripcionArticulo || '')}</small></td><td>${formatLoadQty(row.pending)}</td><td>${formatLoadQty(row.transitQuantity)}</td></tr>`).join('')}</tbody></table></div></section>`;
    modal.innerHTML = `<header><div><p class="calendar-detail-eyebrow">${detail.transitOnly ? 'Materiales afectados por tránsito' : 'Despacho del cliente'}</p><h2 id="calendarDispatchTitle">${escapeHtml(group.nombre)}</h2><p>${escapeHtml(group.codigo)} · ${escapeHtml(group.fecha)} · ${escapeHtml(getTruckLabel(group.camion))} · ${escapeHtml(group.rutaNombre || group.zona || 'Sin ruta')}</p></div><button type="button" data-calendar-detail-close class="btn btn-outline">Cerrar</button></header>
      ${detail.transitOnly ? '' : `${controlIndex.date ? '' : deliveryBadgesHtml(group)}${calendarDispatchMetricsHtml(summary)}${clientControlNote}<p class="calendar-detail-explanation">Confirmado no entregado + entregado pendiente de facturar = valor de este cliente en la ruta.</p><section><h3>Pedidos de este despacho</h3><div class="table-wrap"><table class="data-table calendar-dispatch-orders"><thead><tr><th>Pedido / línea</th><th>Material</th><th>${controlIndex.date ? "Facturado desde programación" : "Entregado según SAP"}</th><th>Pendiente de servir</th><th>Estado del control</th><th>Confirmado</th><th>Pend. facturar</th><th>Valor en ruta</th></tr></thead><tbody>${(group.items || []).map(line => { const sourceControl = TMSDomain.calendarControlLine(line,controlIndex); const originalDelivery = TMSDomain.deliveryProgress(line); const delivery = sourceControl ? {...sourceControl, delivered:sourceControl.invoiced, previousPending:sourceControl.planned} : originalDelivery; return `<tr><td>${escapeHtml(line.pedidoCliente || 'Sin pedido')}<small>${escapeHtml(line.lineaPedidoCliente || '')}</small></td><td><strong>${escapeHtml(line.articulo || 'Sin referencia')}</strong><small>${escapeHtml(line.descripcionArticulo || '')}</small></td><td>${delivery.delivered === null ? '—' : formatLoadQty(delivery.delivered)}</td><td>${delivery.pending === null ? '—' : formatLoadQty(delivery.pending)}${delivery.previousPending === null ? '' : `<small>Antes: ${formatLoadQty(delivery.previousPending)}</small>`}</td><td>${escapeHtml(delivery.label)}${delivery.review ? `<small>${escapeHtml(delivery.review)}</small>` : ''}</td><td>${formatMonto(getConfirmedUndeliveredAmount(line))}</td><td>${formatMonto(getDeliveredNotInvoicedAmount(line))}</td><td>${formatMonto(getOperationalAmount(line))}</td></tr>`; }).join('')}</tbody></table></div></section>`}
      ${transitInvoices.map(transitTable).join('') || (detail.transitOnly ? '<p>Esta factura ya no afecta a los pedidos de este despacho o fue recibida.</p>' : '')}
      ${transitInvoices.length ? '<p class="calendar-detail-explanation">Las coincidencias indican que el material está en tránsito; no confirman una falta de stock ni una reserva para el cliente.</p>' : ''}
      ${detail.transitOnly ? '' : `<section class="calendar-dispatch-extra">${(group.alertas || []).length ? `<p>${escapeHtml(group.alertas.join(' · '))}</p>` : ''}${group.nota ? `<p><strong>Nota:</strong> ${escapeHtml(group.nota)}</p>` : ''}${group.precintoDespacho ? `<p><strong>Precinto:</strong> ${escapeHtml(group.precintoDespacho)}</p>` : ''}${group.choferRuta ? `<p><strong>Chofer / recibido:</strong> ${escapeHtml(group.choferRuta)}</p>` : ''}${group.fotoCamion ? '<p>Foto de evidencia adjunta al despacho.</p>' : ''}${group.cantidadSolicitudes ? `<p>${group.cantidadSolicitudes} solicitudes · Liberado a almacén: ${formatMonto(group.montoSolicitudes)}</p>` : ''}</section>`}`;
  }

  window.abrirDespachoCalendario = function abrirDespachoCalendario(fecha, camion, index, invoiceIndex) {
    if (!hasPermission('calendario', 'ver')) return;
    const group = ((APP.rutas[fecha] || {})[camion] || [])[index];
    if (!group) return;
    const summary = TMSDomain.calendarDispatchSummary(group.items || [], APP.transitMaterials);
    const invoice = invoiceIndex === undefined ? null : summary.invoices[invoiceIndex];
    if (invoiceIndex !== undefined && !invoice) return;
    calendarDispatchDetail = { fecha, camion, groupId: group.id, transitOnly: invoiceIndex !== undefined, invoiceKey: invoice && invoice.key };
    let modal = document.getElementById('calendarDispatchDialog');
    if (!modal) {
      modal = document.createElement('dialog'); modal.id = 'calendarDispatchDialog'; modal.className = 'calendar-dispatch-dialog';
      modal.setAttribute('aria-labelledby', 'calendarDispatchTitle');
      modal.addEventListener('click', event => {
        const bounds = modal.getBoundingClientRect();
        const outside = event.target === modal && (event.clientX < bounds.left || event.clientX > bounds.right || event.clientY < bounds.top || event.clientY > bounds.bottom);
        if (outside || event.target.closest('[data-calendar-detail-close]')) modal.close();
      });
      modal.addEventListener('close', () => { if (!modal.open) calendarDispatchDetail = null; });
      document.body.appendChild(modal);
    }
    renderCalendarDispatchDetail();
    if (!modal.open) modal.showModal();
  };

  window.renderCalendario = function renderCalendarioV2() {
    if (viewingMexico()) return;
    const calContainer = document.getElementById('calContainer');
    const picker = document.getElementById('calMesPicker');
    if (!calContainer || !picker) return;
    if (!APP.calMeses || !APP.calMeses.length) {
      APP.calMeses = buildCalendarMonths(APP.calSemanas || []);
      APP.calMesIdx = Math.max(0, APP.calMeses.findIndex(month => month.key === getCalendarMonthKey(fechaToStr(new Date()))));
    }
    if (APP.calMesIdx >= APP.calMeses.length) APP.calMesIdx = Math.max(APP.calMeses.length - 1, 0);
    const currentMonth = APP.calMeses[APP.calMesIdx];
    const prevBtn = document.getElementById('calMesAnterior');
    const nextBtn = document.getElementById('calMesSiguiente');
    const monthOptions = APP.calMeses.map(month =>
      `<option value="${month.key}">${escapeHtml(month.label)}</option>`
    ).join('') || '<option value="">Sin meses</option>';
    if (picker.dataset.options !== monthOptions) {
      picker.innerHTML = monthOptions;
      picker.dataset.options = monthOptions;
    }
    picker.value = currentMonth?.key || '';
    picker.disabled = !currentMonth;
    prevBtn.disabled = !currentMonth || APP.calMesIdx <= 0;
    nextBtn.disabled = !currentMonth || APP.calMesIdx >= APP.calMeses.length - 1;
    if (!currentMonth) {
      calendarOpenWeeks.clear();
      clearCalendarSelection();
      document.getElementById('calendarDispatchDialog')?.close();
      calContainer.innerHTML = '<div class="empty-state"><div class="empty-icon">📅</div><p>Importa una planificación para comenzar.</p></div>';
      window.renderQueueSemana();
      return;
    }

    APP.calSemanaIdx = currentMonth.firstSemanaIdx || 0;
    calendarOpenWeeks = new Set(currentMonth.semanas.filter((week, index) => calendarWeekPreference.get(week.key) ?? (index === 0)).map(week => week.key));
    const search = calendarSearch();
    const previousSelectionCount = (APP.selectedCalendarGroups || []).length;
    APP.selectedCalendarGroups = [...new Set(getSelectedGroups().map(match => getGroupSelectionKey(match.group)))];
    const selectedCount = APP.selectedCalendarGroups.length;
    if (selectedCount < previousSelectionCount) calendarSelectionNotice = 'Se quitaron las selecciones que ya no están visibles.';
    const html = [`
      <div class="calendar-topbar">
        <small class="calendar-selection-notice" role="status">${escapeHtml(calendarSelectionNotice)}</small>
        <div class="calendar-selection-bar">
          <span id="calSelectionSummary" class="badge badge-warn">${selectedCount} seleccionados</span>
          <button id="moveSelectedBtn" class="btn btn-outline btn-sm" onclick="abrirMoveSelectedModal()" ${selectedCount ? '' : 'disabled'}>Mover seleccionados</button>
          <button id="clearSelectedBtn" class="btn btn-outline btn-sm" onclick="limpiarSeleccionCalendario()" ${selectedCount ? '' : 'disabled'}>Limpiar</button>
        </div>
      </div>
    `];

    if (!currentMonth.semanas.length) html.push('<div class="empty-state"><p>No hay despachos programados para este mes.</p></div>');
    const calendarTransitIndex = TMSDomain.indexTransit(APP.transitMaterials);
    const calendarControlIndex = TMSDomain.indexCalendarControls(APP);
    currentMonth.semanas.forEach((semana, weekIndex) => {
      const expanded = calendarOpenWeeks.has(semana.key);
      const weekLabel = getCalendarWeekLabel(semana.key);
      html.push(`<section class="cal-month-section ${expanded ? 'calendar-week-open' : 'calendar-week-closed'}">
        <div class="cal-week-title">
          <button type="button" class="calendar-week-toggle" id="calWeekToggle${weekIndex}" aria-expanded="${expanded}" aria-controls="calWeekBody${weekIndex}" onclick="toggleCalendarWeek(${weekIndex})">
            <span class="calendar-fold-sign" aria-hidden="true">${expanded ? '−' : '+'}</span><strong>${weekLabel}</strong><span>${escapeHtml(getCalendarWeekRange(semana))}</span>
          </button>
          <button type="button" class="calendar-week-png" onclick="exportarSemanaCalendarioPNG(${weekIndex},this)" aria-label="Exportar ruta de la semana: ${weekLabel}">Exportar ruta de la semana</button>
        </div>
        <div class="cal-semana" id="calWeekBody${weekIndex}" ${expanded ? '' : 'hidden'}>`);
      if (!expanded) { html.push('</div></section>'); return; }
      semana.dias.forEach(fecha => {
        const isHol = isHoliday(fecha);
        const dayRoutes = APP.rutas[fecha] || {};
        html.push(`<div class="cal-dia-col">
          <div class="cal-dia-header" style="${isHol ? 'background:#fde8e8;color:var(--danger);' : ''}">
            <strong>${fechaLabel(fecha)}</strong><small>${fecha}${isHol ? ' · Feriado RD' : ''}</small>
          </div>
          ${renderCalendarNotesHtml(fecha)}`);

        const activeTrucks = getTruckOptions().filter(camion => (dayRoutes[camion] || []).length || search);
        if (!activeTrucks.length) activeTrucks.push('CAMION 1');
        activeTrucks.forEach(camion => {
          const truckClass = camion === 'CAMION 1' ? 'ch-c1' : camion === 'CAMION 2' ? 'ch-c2' : camion === 'CAMION 3' ? 'ch-alm' : 'ch-alm';
          const cardClass = camion === 'CAMION 1' ? 'cal-card-c1' : camion === 'CAMION 2' ? 'cal-card-c2' : 'cal-card-alm';
          const groups = (dayRoutes[camion] || []).filter(group => calendarMatchesSearch(group, search));
          const load = getTruckLoadSummary(groups);
          const loadText = `Carga: ${formatLoadQty(load.total)} uds · Valor transportado: ${formatMonto(load.valorTransportado)}${load.solicitudes ? ` · Sol: ${formatLoadQty(load.solicitudes)} uds · Valor sol: ${formatMonto(load.montoSolicitudes)}` : ''}`;
          const laneSelection = getCalendarLaneSelectionState(groups);
          html.push(`<div class="cal-carril"
            ondragover="event.preventDefault();this.classList.add('drag-over')"
            ondragleave="this.classList.remove('drag-over')"
            ondrop="onDropCal(event,'${fecha}','${camion}',this)">
            <span class="cal-carril-header ${truckClass}">
              <span class="cal-carril-title">
                <span>${getTruckLabel(camion)} ${groups.length ? '(' + groups.length + ')' : ''}${load.rutas.length ? ` · ${load.rutas.join(', ')}` : ''}</span>
                ${laneSelection.total ? `<label class="calendar-lane-select calendar-lane-check" title="Seleccionar pedidos visibles de ${escapeHtml(getTruckLabel(camion))}"><input type="checkbox" data-calendar-scope-control data-lane-mixed="${laneSelection.selected > 0 && !laneSelection.allSelected}" aria-label="Seleccionar todo lo visible en ${escapeHtml(getTruckLabel(camion))} el ${fecha}" ${laneSelection.allSelected ? 'checked' : ''} onchange="toggleSeleccionCarrilCalendario('${jsString(fecha)}','${jsString(camion)}',event)"><span>Seleccionar todo</span></label>` : ''}
              </span>
              <small class="calendar-load-full">${loadText}</small><small class="calendar-load-compact">${formatLoadQty(load.total)} uds · ${formatMonto(load.valorTransportado)}</small>
            </span>`);

          groups.forEach(group => {
            const realIdx = (dayRoutes[camion] || []).indexOf(group);
            const selected = isGroupSelected(group);
            const dispatchSummary = TMSDomain.calendarDispatchSummary(group.items || [], APP.transitMaterials, calendarTransitIndex);
            const openDispatch = `abrirDespachoCalendario('${escapeHtml(jsString(fecha))}','${escapeHtml(jsString(camion))}',${realIdx})`;
            html.push(`<div class="cal-card ${cardClass} ${selected ? 'cal-card-selected' : ''}" draggable="true" tabindex="0" role="group" aria-label="Despacho de ${escapeHtml(group.nombre)}"
              onclick="if(!event.target.closest('button,input,label,select,a,textarea')){${openDispatch}}"
              onkeydown="if(event.target===this &amp;&amp; (event.key==='Enter'||event.key===' ')){event.preventDefault();${openDispatch}}"
              ondragstart="onDragStartCal(event,'${fecha}','${camion}',${realIdx})"
              ondragend="APP.dragCliente=null;this.classList.remove('dragging')"
              style="${group.alertas.length ? 'border:1px solid #ef4444;' : ''}">
              <div class="cal-card-topline">
                <label class="cal-card-check">
                  <input type="checkbox" data-calendar-scope-control aria-label="Seleccionar ${escapeHtml(group.nombre)}" ${selected ? 'checked' : ''} onclick="toggleSeleccionCalendario('${fecha}','${camion}',${realIdx}, event)">
                  <span>Selec.</span>
                </label>
                <span class="badge ${selected ? 'badge-primary' : 'badge-outline'}">${selected ? 'Lote' : 'Individual'}</span>
              </div>
              <button type="button" class="calendar-dispatch-name" onclick="event.stopPropagation();${openDispatch}">${escapeHtml(group.nombre)}</button>
              <div class="calendar-dispatch-code">${escapeHtml(group.codigo)}</div>
              ${calendarControlIndex.date ? '' : deliveryBadgesHtml(group)}
              ${calendarDispatchMetricsHtml(dispatchSummary)}
              ${calendarClientControlHtml(group, calendarControlIndex)}
              ${calendarTransitButtonsHtml(dispatchSummary, fecha, camion, realIdx)}
              <div class="cal-card-actions">
                <button class="btn btn-outline btn-sm" style="padding:2px 6px;font-size:10px;" onclick="abrirMoveModal('${fecha}','${camion}',${realIdx})">Mover</button>
                <button class="btn btn-outline btn-sm" style="padding:2px 6px;font-size:10px;" onclick="toggleCumplida('${fecha}','${camion}',${realIdx})">${group.cumplida ? 'Reabrir' : 'Completar'}</button>
                <button class="btn btn-outline btn-sm" style="padding:2px 6px;font-size:10px;" onclick="abrirNotaModal('${fecha}','${camion}',${realIdx})">Nota</button>
              </div>
            </div>`);
          });

          if (!groups.length) html.push('<div style="font-size:11px;color:var(--muted);padding:8px 0;">Sin pedidos asignados.</div>');
          html.push('</div>');
        });
        html.push('</div>');
      });
      html.push('</div></section>');
    });

    const focused = document.activeElement;
    const focusId = focused?.id;
    const focusLabel = focused?.matches?.('[data-calendar-scope-control]') ? focused.getAttribute('aria-label') : null;
    const restoreScopeFocus = calContainer.contains(focused);
    calContainer.innerHTML = html.join('');
    calContainer.querySelectorAll('[data-lane-mixed="true"]').forEach(input => { input.indeterminate = true; });
    if (restoreScopeFocus && focusId) document.getElementById(focusId)?.focus();
    if (restoreScopeFocus && focusLabel) Array.from(calContainer.querySelectorAll('[data-calendar-scope-control]'))
      .find(input => input.getAttribute('aria-label') === focusLabel)?.focus();
    renderCalendarDispatchDetail();
    syncCalendarToolbarState();
    window.renderQueueSemana();
  };

  window.toggleCalendarWeek = function toggleCalendarWeek(index) {
    const week = APP.calMeses?.[APP.calMesIdx]?.semanas?.[index];
    if (!week) return;
    calendarSelectionNotice = '';
    calendarWeekPreference.set(week.key, !calendarOpenWeeks.has(week.key));
    renderCalendario();
  };

  window.selectCalendarMonth = function selectCalendarMonth(key) {
    const next = APP.calMeses?.findIndex(month => month.key === key);
    if (next == null || next < 0 || next === APP.calMesIdx) return;
    calendarSelectionNotice = APP.selectedCalendarGroups?.length ? 'Se limpió la selección al cambiar de mes.' : '';
    clearCalendarSelection();
    APP.calMesIdx = next;
    renderCalendario();
  };

  window.navCalMes = function navCalMesV2(delta) {
    if (!APP.calMeses?.length) return;
    const next = Math.max(0, Math.min(APP.calMeses.length - 1, (APP.calMesIdx || 0) + delta));
    selectCalendarMonth(APP.calMeses[next].key);
  };

  function applyClientRouteToLineItems(codigo, routeName) {
    const code = text(codigo);
    const route = text(routeName);
    if (!code) return;
    [APP.lineItems, APP.planLineItems, APP.controlLineItems].forEach(list => {
      (list || []).forEach(item => {
        if (item.clienteId !== code || item.archivedAt || item.fechaCierreRuta) return;
        item.rutaNombre = route;
        item.zona = route;
        item.fechaActualizacion = nowIso();
      });
    });
  }

  function setClienteRutaAsignada(codigo, nombre, routeName) {
    const code = text(codigo);
    const route = text(routeName);
    if (!code) return null;
    const cfg = getClienteConfigV2(code, nombre);
    cfg.codigoCliente = code;
    cfg.nombreCliente = text(nombre) || cfg.nombreCliente || code;
    cfg.rutaAsignada = route;
    cfg.configuracionCompleta = !!(cfg.rutaAsignada && (cfg.diasRecepcion || []).length && text(cfg.horarioAlmacen));
    APP.clienteConfig[code] = cfg;
    if (route) ensureRouteConfig(route);
    applyClientRouteToLineItems(code, route);
    return cfg;
  }

  function getRouteCatalogClients() {
    const map = new Map();
    const add = (codigo, nombre, razonSocial) => {
      const code = text(codigo);
      if (!code) return;
      const current = map.get(code) || { codigo: code, nombre: text(nombre) || code, razonSocial: '' };
      if (!current.nombre || current.nombre === code) current.nombre = text(nombre) || current.nombre;
      if (!current.razonSocial && text(razonSocial)) current.razonSocial = text(razonSocial);
      map.set(code, current);
    };
    Object.values(APP.clienteConfig || {}).forEach(cfg => add(cfg.codigoCliente || cfg.codigo, cfg.nombreCliente, cfg.razonSocial));
    [...(APP.planificacion || []), ...(APP.clientes || [])].forEach(client => add(client.codigo, client.nombre, client.razonSocial && client.razonSocial !== client.nombre ? client.razonSocial : ''));
    [...(APP.lineItems || []), ...(APP.planLineItems || []), ...(APP.controlLineItems || [])].forEach(item => add(item.clienteId, item.clienteNombre, item.clienteRazonSocial));
    [...(APP.solicitudesAlmacen || []), ...(APP.solicitudesPlanAlmacen || []), ...(APP.solicitudesControlAlmacen || [])].forEach(item => add(item.codigo, item.cliente));
    return [...map.values()].map(client => {
      const cfg = getClienteConfigV2(client.codigo, client.nombre);
      const route = text(cfg.rutaAsignada);
      const complete = !!(cfg.configuracionCompleta && cfg.rutaAsignada && (cfg.diasRecepcion || []).length && text(cfg.horarioAlmacen));
      const orders = (APP.lineItems || []).filter(item => item.clienteId === client.codigo);
      return {
        ...client,
        ruta: route || 'Pendiente de configurar',
        cfg,
        complete,
        orders,
        monto: orders.reduce((sum, item) => sum + getOperationalAmount(item), 0),
        lineas: orders.length
      };
    }).sort((a, b) => text(a.ruta).localeCompare(text(b.ruta), 'es') || text(a.nombre).localeCompare(text(b.nombre), 'es'));
  }

  window.obtenerInformeClientes = function obtenerInformeClientes() {
    if (!hasPermission('configuracion', 'ver')) throw new Error('Tu perfil no tiene acceso a la configuración de clientes.');
    const search = text(document.getElementById('configSearch')?.value).toLowerCase();
    const route = text(document.getElementById('configRouteFilter')?.value);
    const rows = getRouteCatalogClients().filter(item =>
      (!search || [item.codigo, item.nombre, item.razonSocial].some(value => text(value).toLowerCase().includes(search))) &&
      (!route || (route === '__unassigned__' ? !item.cfg.rutaAsignada : item.cfg.rutaAsignada === route))
    ).map(item => ({
      ruta: text(item.cfg.rutaAsignada) || 'Sin ruta asignada', codigo: item.codigo,
      comercial: item.nombre, razonSocial: item.razonSocial || '', completa: item.complete,
      dias: (item.cfg.diasRecepcion || []).map(day => ({1:'Lun',2:'Mar',3:'Mié',4:'Jue',5:'Vie',6:'Sáb',7:'Dom'})[day] || String(day)).join(', '),
      horario: text(item.cfg.horarioAlmacen), contacto: text(item.cfg.contacto),
      condiciones: text(item.cfg.condicionesEspeciales), observaciones: text(item.cfg.observaciones),
      camion: text(item.cfg.camionPermitido),
      restricciones: [item.cfg.noMiercoles ? 'No miércoles' : '', item.cfg.noUltimaSemana ? 'No última semana del mes' : ''].filter(Boolean).join('; ')
    }));
    return { rows, search, route: route === '__unassigned__' ? 'Sin ruta asignada' : route || 'Todas las rutas', at: new Date().toISOString(), author: text(APP.currentUserProfile?.nombre || APP.currentUserProfile?.email) || 'Usuario' };
  };

  function getRouteAssignmentOptions() {
    const names = uniqueTexts([
      ...(APP.routeConfigs || []).map(route => route.nombre || route.zona),
      ...Object.values(APP.clienteConfig || {}).map(cfg => cfg.rutaAsignada),
      ...(APP.lineItems || []).map(item => item.rutaNombre || item.zona),
      ...(APP.planLineItems || []).map(item => item.rutaNombre || item.zona),
      ...(APP.controlLineItems || []).map(item => item.rutaNombre || item.zona)
    ]).filter(route => route && route !== 'Pendiente de configurar');
    return names.sort((a, b) => text(a).localeCompare(text(b), 'es'));
  }

  function routeAssignmentSelectHtml(client) {
    const options = getRouteAssignmentOptions();
    const current = text(client && client.cfg && client.cfg.rutaAsignada);
    const optionHtml = options.map(route => `<option value="${jsString(route)}" ${route === current ? 'selected' : ''}>${route}</option>`).join('');
    return `<select class="route-assign-select" onclick="event.stopPropagation()" onchange="asignarClienteRutaRapida('${jsString(client.codigo)}', this.value)">
      <option value="">Sin ruta</option>
      ${optionHtml}
    </select>`;
  }

  function routeCatalogGroups() {
    const groups = {};
    const routes = uniqueTexts([...(APP.routeConfigs || []).map(route => route.nombre || route.zona), 'Pendiente de configurar']);
    routes.forEach(route => { groups[route || 'Pendiente de configurar'] = []; });
    getRouteCatalogClients().forEach(client => {
      const key = client.cfg.rutaAsignada ? client.cfg.rutaAsignada : 'Pendiente de configurar';
      if (!groups[key]) groups[key] = [];
      groups[key].push(client);
    });
    return groups;
  }

  window.renderRouteCatalog = function renderRouteCatalog() {
    const cont = document.getElementById('routeCatalogContainer');
    if (!cont) return;
    const summary = document.getElementById('routeCatalogSummary');
    const q = text((document.getElementById('routeCatalogSearch') || {}).value).toLowerCase();
    const groups = routeCatalogGroups();
    const routeNames = Object.keys(groups).sort((a, b) => (a === 'Pendiente de configurar' ? -1 : b === 'Pendiente de configurar' ? 1 : a.localeCompare(b, 'es')));
    const total = routeNames.reduce((sum, route) => sum + groups[route].length, 0);
    const pending = (groups['Pendiente de configurar'] || []).length;
    if (summary) summary.textContent = `${total} clientes · ${pending} pendientes`;
    if (!total) {
      cont.innerHTML = '<div class="empty-state"><div class="empty-icon">🧭</div><p>Carga una planificación o configuración para ver clientes por ruta.</p></div>';
      return;
    }
    cont.innerHTML = `<div class="route-catalog-board">${routeNames.map(routeName => {
      const allClients = groups[routeName] || [];
      const clients = allClients.filter(client => {
        if (!q) return true;
        return [client.codigo, client.nombre, client.ruta, client.cfg.observaciones, client.cfg.condicionesEspeciales].some(value => text(value).toLowerCase().includes(q));
      });
      const isPending = routeName === 'Pendiente de configurar';
      const countLabel = q && clients.length !== allClients.length ? `${clients.length}/${allClients.length} clientes` : `${allClients.length} clientes`;
      return `<section class="route-catalog-col ${isPending ? 'pending' : ''}" ondragover="event.preventDefault();this.classList.add('drag-over')" ondragleave="this.classList.remove('drag-over')" ondrop="moverClienteCatalogoRuta(event,'${jsString(routeName)}')">
        <div class="route-catalog-head"><strong>${routeName}</strong><span>${countLabel}</span></div>
        <div class="route-catalog-body">
          ${clients.length ? clients.map(client => `<article class="route-client-card ${client.complete ? '' : 'pending'}" draggable="true" ondragstart="onDragStartRouteCatalog(event,'${jsString(client.codigo)}')" onclick="abrirDetalleRutaCliente('${jsString(client.codigo)}')">
            <span><strong>${client.nombre}</strong><small>${client.codigo} · ${client.lineas} líneas · ${formatMonto(client.monto)}</small></span>
            <div class="route-card-actions" onclick="event.stopPropagation()">
              <em>${client.complete ? 'Config.' : 'Pendiente'}</em>
              ${routeAssignmentSelectHtml(client)}
            </div>
          </article>`).join('') : '<div class="route-catalog-empty">Sin clientes.</div>'}
        </div>
      </section>`;
    }).join('')}</div>`;
  };

  function commitClienteRutaAssignment(codigo, routeName, label) {
    if (!hasPermission('configuracion', 'editar')) return;
    const route = text(routeName);
    const client = getRouteCatalogClients().find(item => item.codigo === text(codigo));
    if (!client) return;
    pushUndoState(label || 'asignar cliente a ruta');
    setClienteRutaAsignada(client.codigo, client.nombre, route);
    rebuildDerivedState();
    renderRouteCatalog();
    renderConfigClientes();
    renderCalendario();
    renderRutas();
    renderComercial();
    scheduleAutoSave();
  }

  window.onDragStartRouteCatalog = function onDragStartRouteCatalog(event, codigo) {
    APP.routeCatalogDragCode = text(codigo);
    if (event && event.dataTransfer) {
      event.dataTransfer.setData('text/plain', APP.routeCatalogDragCode);
      event.dataTransfer.effectAllowed = 'move';
    }
  };

  window.moverClienteCatalogoRuta = function moverClienteCatalogoRuta(event, routeName) {
    if (event && event.preventDefault) event.preventDefault();
    const codigo = (event && event.dataTransfer && event.dataTransfer.getData('text/plain')) || APP.routeCatalogDragCode;
    APP.routeCatalogDragCode = '';
    if (!codigo || routeName === 'Pendiente de configurar') return;
    commitClienteRutaAssignment(codigo, routeName, 'mover cliente de ruta');
  };

  window.asignarClienteRutaRapida = function asignarClienteRutaRapida(codigo, routeName) {
    commitClienteRutaAssignment(codigo, routeName, 'asignar ruta desde tablero');
  };

  window.abrirDetalleRutaCliente = function abrirDetalleRutaCliente(codigo) {
    const client = getRouteCatalogClients().find(item => item.codigo === codigo);
    if (!client) return;
    const cfg = client.cfg || {};
    const lines = [
      `Cliente: ${client.nombre}`,
      `Código: ${client.codigo}`,
      `Ruta asignada: ${cfg.rutaAsignada || 'Pendiente de configurar'}`,
      `Días recepción: ${(cfg.diasRecepcion || []).join(', ') || 'No definidos'}`,
      `Horario almacén: ${cfg.horarioAlmacen || 'No definido'}`,
      `Contacto: ${cfg.contacto || 'No definido'}`,
      `Observaciones: ${cfg.observaciones || 'Sin observaciones'}`,
      `Condiciones especiales: ${cfg.condicionesEspeciales || 'Sin condiciones especiales'}`
    ];
    alert(lines.join('\n'));
  };

  window.exportarRouteCatalogExcel = function exportarRouteCatalogExcel() {
    const rows = getRouteCatalogClients().map(client => ({
      'Ruta': client.cfg.rutaAsignada || 'Pendiente de configurar',
      'Código': client.codigo,
      'Cliente': client.nombre,
      'Configuración completa': client.complete ? 'Sí' : 'No',
      'Días recepción': (client.cfg.diasRecepcion || []).join(', '),
      'Horario almacén': client.cfg.horarioAlmacen || '',
      'Contacto': client.cfg.contacto || '',
      'Observaciones': client.cfg.observaciones || '',
      'Condiciones especiales': client.cfg.condicionesEspeciales || ''
    }));
    if (!rows.length) return alert('No hay clientes para exportar.');
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), 'Rutas clientes');
    XLSX.writeFile(wb, 'TMS Rutas Clientes.xlsx');
  };

  window.renderRutas = function renderRutasV2() {
    const sel = document.getElementById('rutasDiaSelect');
    const cont = document.getElementById('rutasContainer');
    if (!sel || !cont) return;
    const fechas = Object.keys(APP.rutas).sort((a, b) => fechaToDate(a) - fechaToDate(b));
    const prevVal = sel.value || APP.rutaFecha || '';
    sel.innerHTML = '<option value="">Seleccionar fecha...</option>' + fechas.map(fecha => `<option value="${fecha}" ${fecha === prevVal ? 'selected' : ''}>${fecha} — ${fechaLabel(fecha)}</option>`).join('');
    APP.rutaFecha = sel.value || APP.rutaFecha || fechas[0] || '';
    if (!APP.rutaFecha || !APP.rutas[APP.rutaFecha]) {
      cont.innerHTML = '<div class="empty-state"><div class="empty-icon">🚚</div><p>Selecciona una fecha para ver las rutas.</p></div>';
      return;
    }

    const search = text((document.getElementById('rutasSearch') || {}).value).toLowerCase();
    const rutasDia = APP.rutas[APP.rutaFecha];
    cont.innerHTML = `<div class="rutas-grid">${getTruckOptions().map(camion => {
      const groups = (rutasDia[camion] || []).filter(group => {
        if (!search) return true;
        return [group.nombre, group.codigo, group.pedidoCliente, group.zona].some(value => text(value).toLowerCase().includes(search));
      });
      return `<div class="ruta-col">
        <div class="ruta-col-header ${camion === 'CAMION 1' ? 'ch-c1' : camion === 'CAMION 2' ? 'ch-c2' : 'ch-alm'}">${getTruckLabel(camion)} (${groups.length})</div>
        <div class="ruta-col-body">
          ${groups.length ? groups.map((group, idx) => `<div class="ruta-item" style="${group.alertas.length ? 'border-left:3px solid #ef4444;' : ''}">
            <div style="display:flex;justify-content:space-between;gap:10px;align-items:flex-start;">
              <div>
                <div class="ruta-item-name">${idx + 1}. ${group.nombre}</div>
                <div class="ruta-item-detail">${group.codigo} · ${group.cantidadPedidos || 1} pedidos · ${group.zona}</div>
                <div class="ruta-item-detail">Pedidos: ${group.pedidoCliente}</div>
                <div class="ruta-item-detail">${group.items.length} líneas · ${group.cantidadSolicitudes || 0} solicitudes · ${group.cantidadPendiente} pendientes</div>
                ${group.alertas.length ? `<div style="font-size:11px;color:var(--danger);margin-top:4px;">${group.alertas.join(' · ')}</div>` : ''}
              </div>
              <div style="text-align:right;">
                <div class="ruta-item-monto">${group.cantidadSolicitada} uds.</div>
                <div class="badge ${getTruckBadgeClass(group.camion)}">${group.cumplida ? 'Cumplida' : 'Activa'}</div>
                ${deliveryBadgesHtml(group)}
              </div>
            </div>
          </div>`).join('') : '<div class="empty-state" style="padding:20px 10px;"><p>Sin pedidos en esta ruta.</p></div>'}
        </div>
      </div>`;
    }).join('')}</div>`;
  };

  function getGroupByRouteRef(fecha, camion, idx) {
    return APP.rutas[fecha] && APP.rutas[fecha][camion] ? APP.rutas[fecha][camion][idx] : null;
  }

  window.asignarQueueACalendario = function asignarQueueACalendarioV3(idx, fecha, camion) {
    const row = APP.queueSemana[idx];
    if (!row) return;
    const selected = APP.queueSemana.filter(item => item.codigo === row.codigo && queueByRouteName(item) === queueByRouteName(row));
    if (selected.some(item => !clienteAllowsDate(item.item, fecha))) return alert('La fecha no cumple los días de recepción o de ruta. Revisa la configuración.');
    pushUndoState('asignar cliente al calendario');
    selected.forEach(entry => APP.lineItems.push({ ...entry.item, fechaPlanificada: fecha, camionAsignado: camion, origen: 'manual', manualProgramado: true, queueReason: '', fechaActualizacion: nowIso() }));
    rebuildDerivedState(); actualizarDashboard(); renderCalendario(); renderRutas(); renderComercial(); renderAlmacen(); scheduleAutoSave();
  };

  window.asignarRutaQueueACalendario = function asignarRutaQueueACalendarioV2(routeName, fecha, camion) {
    const selected = APP.queueSemana.filter(item => queueByRouteName(item) === routeName);
    if (!selected.length) return;
    if (selected.some(row => !clienteAllowsDate(row.item, fecha))) return alert('Hay clientes con restricciones para esa fecha. Revisa la configuración antes de asignar toda la ruta.');
    pushUndoState('asignar ruta al calendario');
    const selectedIds = new Set(selected.map(item => item.queueId + '|' + item.fechaControl));
    selected.forEach(queueItem => {
      const item = { ...queueItem.item };
      item.fechaPlanificada = fecha;
      item.camionAsignado = camion;
      item.rutaNombre = routeName;
      item.zona = routeName;
      item.origen = 'manual';
      item.manualProgramado = true;
      item.fechaActualizacion = nowIso();
      APP.lineItems.push(item);
    });
    APP.queueSemana = APP.queueSemana.filter(item => !selectedIds.has(item.queueId + '|' + item.fechaControl));
    rebuildDerivedState();
    actualizarDashboard();
    renderCalendario();
    renderRutas();
    renderComercial();
    renderAlmacen();
    scheduleAutoSave();
  };

  function getCalendarGroupsToMove(group) {
    const selectedGroups = getSelectedGroups().map(match => match.group);
    const groupKey = getGroupSelectionKey(group);
    return selectedGroups.some(candidate => getGroupSelectionKey(candidate) === groupKey) ? selectedGroups : [group];
  }

  function resolveCalendarMove(fecha, camion, idx, capturedKeys) {
    if (!hasPermission('calendario','editar')) return [];
    const group = getGroupByRouteRef(fecha, camion, idx);
    if (!group || !visibleCalendarLane(fecha, camion).includes(group)) return [];
    if (!capturedKeys) return getCalendarGroupsToMove(group);
    const anchor = getGroupSelectionKey(group);
    if (!capturedKeys.includes(anchor)) return [];
    if (capturedKeys.length === 1) return [group];
    const matches = getSelectedGroups(capturedKeys).map(match => match.group);
    return matches.length === capturedKeys.length ? matches : [];
  }

  window.confirmarArrastreCalendario = function confirmarArrastreCalendario(fecha, camion, idx, nuevaFecha, nuevoCamion) {
    const groups = resolveCalendarMove(fecha, camion, idx);
    if (!groups.length) return;
    if (!window.confirm(`Mover ${groups.length} ${groups.length === 1 ? 'pedido' : 'pedidos'} a ${nuevaFecha} · ${getTruckLabel(nuevoCamion)}?\n\n${moveScopeLabel(groups)}`)) return;
    moverCliente(fecha, camion, idx, nuevaFecha, nuevoCamion, groups.map(getGroupSelectionKey));
  };

  function splitAndMovePendingLine(item, nuevaFecha, nuevoCamion) {
    const requested = num(item.cantidadSolicitada);
    const invoiced = num(item.cantidadFacturada);
    const pending = num(item.cantidadPendiente);
    if (invoiced > 0 && pending > 0) {
      const moved = { ...item };
      moved.idInterno = (item.idInterno || item.baseKey || 'linea') + '-pend-' + Date.now() + '-' + Math.random().toString(16).slice(2);
      moved.cantidadSolicitada = pending;
      moved.cantidadFacturada = 0;
      moved.cantidadPendiente = pending;
      moved.cantidadPendienteServir = pending;
      moved.cantidadPendienteSinStock = 0;
      moved.fechaPlanificada = nuevaFecha;
      moved.camionAsignado = nuevoCamion;
      moved.manualProgramado = true;
      moved.origen = moved.origen === 'planificacion semanal' ? 'manual' : moved.origen;
      moved.observaciones = text(moved.observaciones || '') || `Pendiente reprogramado desde ${item.fechaPlanificada || 'calendario'}`;
      moved.fechaActualizacion = nowIso();

      item.cantidadSolicitada = invoiced;
      item.cantidadFacturada = invoiced;
      item.cantidadPendiente = 0;
      item.cantidadPendienteServir = 0;
      item.cantidadPendienteSinStock = 0;
      item.montoPlanificado = 0;
      item.montoEntregadoNoFacturado = 0;
      item.archivedAt = nowIso();
      item.fechaActualizacion = nowIso();

      moved.archivedAt = '';
      APP.lineItems.push(moved);
      return;
    }

    item.fechaPlanificada = nuevaFecha;
    item.camionAsignado = nuevoCamion;
    item.manualProgramado = true;
    item.origen = item.origen === 'planificacion semanal' ? 'manual' : item.origen;
    item.fechaActualizacion = nowIso();
  }

  window.moverCliente = function moverClienteV2(fecha, camion, idx, nuevaFecha, nuevoCamion, capturedKeys) {
    const groups = resolveCalendarMove(fecha, camion, idx, capturedKeys);
    if (!groups.length) { alert('Cambió la selección visible. Vuelve a abrir el movimiento.'); return; }
    pushUndoState('mover pedido de ruta');
    const itemsToMove = [];
    groups.forEach(currentGroup => {
      (currentGroup.items || []).forEach(item => {
        if (APP.lineItems.includes(item) && !itemsToMove.includes(item)) itemsToMove.push(item);
      });
    });
    itemsToMove.forEach(item => splitAndMovePendingLine(item, nuevaFecha, nuevoCamion));
    rebuildDerivedState();
    clearCalendarSelection();
    renderCalendario();
    renderRutas();
    renderComercial();
    renderAlmacen();
    scheduleAutoSave();
  };

  window.toggleCumplida = function toggleCumplidaV2(fecha, camion, idx) {
    const group = getGroupByRouteRef(fecha, camion, idx);
    if (!group) return;
    if (!group.cumplida) {
      window.abrirNotaModal(fecha, camion, idx, { completeOnSave: true });
      return;
    }
    pushUndoState('deshacer ruta cumplida');
    const newQty = group.cumplida ? 0 : null;
    const selectedItems = new Set(group.items);
    APP.lineItems.forEach(item => {
      if (!selectedItems.has(item)) return;
      item.cantidadFacturada = newQty === null ? (item.cantidadSolicitada || item.cantidadFacturada || 0) : 0;
      item.cantidadPendiente = Math.max((item.cantidadSolicitada || 0) - (item.cantidadFacturada || 0), 0);
      item.fechaActualizacion = nowIso();
    });
    rebuildDerivedState();
    actualizarDashboard();
    renderCalendario();
    renderRutas();
    renderComercial();
    scheduleAutoSave();
  };

  window.abrirMoveModal = function abrirMoveModalV2(fecha, camion, idx) {
    const group = getGroupByRouteRef(fecha, camion, idx);
    if (!group) return;
    const groups = resolveCalendarMove(fecha, camion, idx);
    if (!groups.length) return;
    APP.moveCliente = { fecha, cam: camion, idx, reportGroupId: group.id, selectedKeys: groups.map(getGroupSelectionKey) };
    document.getElementById('moveModalClienteNombre').textContent = groups.length > 1 ? `${groups.length} pedidos: ${moveScopeLabel(groups)}` : `${group.nombre} · Pedido ${group.pedidoCliente}`;
    const dates = buildMoveDateOptions(group.items[0], fecha);
    setMoveDateInput(dates, fecha);
    syncMoveOptions();
    document.getElementById('moveCamion').value = camion;
    document.getElementById('moveModal').classList.add('show');
  };

  window.abrirMoveSelectedModal = function abrirMoveSelectedModalV2() {
    const selectedGroups = getSelectedGroups();
    if (!selectedGroups.length) return alert('Selecciona al menos un pedido del calendario.');
    const [{ fecha, camion, group }] = selectedGroups;
    APP.moveCliente = {
      selectedKeys: selectedGroups.map(match => getGroupSelectionKey(match.group)),
      fecha,
      cam: camion,
      idx: (APP.rutas[fecha] && APP.rutas[fecha][camion] ? APP.rutas[fecha][camion].indexOf(group) : 0)
    };
    document.getElementById('moveModalClienteNombre').textContent = `${selectedGroups.length} ${selectedGroups.length === 1 ? 'pedido' : 'pedidos'}: ${moveScopeLabel(selectedGroups.map(match => match.group))}`;
    const dates = buildMoveDateOptions(group.items[0], fecha);
    setMoveDateInput(dates, fecha);
    syncMoveOptions();
    document.getElementById('moveCamion').value = camion;
    document.getElementById('moveModal').classList.add('show');
  };

  window.abrirMoveRouteQueueModal = function abrirMoveRouteQueueModalV2(routeName) {
    APP.moveCliente = { queueRouteName: routeName };
    const routeItems = APP.queueSemana.filter(item => queueByRouteName(item) === routeName);
    const clientCount = new Set(routeItems.map(item => item.codigo)).size;
    document.getElementById('moveModalClienteNombre').textContent = `${routeName} · ${clientCount} clientes · ${routeItems.length} líneas`;
    const sample = routeItems[0] && routeItems[0].item;
    const dates = buildMoveDateOptions(sample || {}, APP.planFecha || fechaToStr(new Date()));
    setMoveDateInput(dates, dates[0]);
    syncMoveOptions();
    document.getElementById('moveCamion').value = getTruckOptions()[0];
    document.getElementById('moveModal').classList.add('show');
  };

  window.abrirMoveQueueModal = function abrirMoveQueueModalV2(idx) {
    const item = APP.queueSemana[idx];
    if (!item) return;
    APP.moveCliente = { queueIdx: idx };
    document.getElementById('moveModalClienteNombre').textContent = `${item.nombre} · Pedido ${item.pedidoCliente}`;
    const dates = buildMoveDateOptions(item.item, APP.planFecha || fechaToStr(new Date()));
    setMoveDateInput(dates, dates[0]);
    syncMoveOptions();
    document.getElementById('moveCamion').value = item.camion || getTruckOptions()[0];
    document.getElementById('moveModal').classList.add('show');
  };

  window.toggleSeleccionCalendario = function toggleSeleccionCalendarioV2(fecha, camion, idx, event) {
    if (event) {
      event.preventDefault();
      event.stopPropagation();
    }
    const group = getGroupByRouteRef(fecha, camion, idx);
    if (!group || !visibleCalendarLane(fecha, camion).includes(group)) return;
    calendarSelectionNotice = '';
    toggleCalendarSelection(group);
    renderCalendario();
  };

  window.toggleSeleccionCarrilCalendario = function toggleSeleccionCarrilCalendarioV2(fecha, camion, event) {
    event?.stopPropagation();
    const groups = visibleCalendarLane(fecha, camion);
    if (!groups.length) return;
    calendarSelectionNotice = '';
    const state = getCalendarLaneSelectionState(groups);
    groups.forEach(group => toggleCalendarSelection(group, !state.allSelected));
    renderCalendario();
  };

  window.limpiarSeleccionCalendario = function limpiarSeleccionCalendarioV2() {
    calendarSelectionNotice = '';
    clearCalendarSelection();
    renderCalendario();
  };

  window.cerrarMoveModal = function cerrarMoveModalV2() {
    const modal = document.getElementById('moveModal');
    if (modal) modal.classList.remove('show');
    APP.moveCliente = null;
  };

  window.confirmarMover = function confirmarMoverV2() {
    if (!APP.moveCliente) return;
    const nuevaFecha = getMoveDateValue();
    if (!nuevaFecha) return alert('Selecciona una fecha para mover el cliente.');
    if (!isManualRouteDate(nuevaFecha)) return alert('Para movimientos manuales puedes usar lunes a sábado. Domingos y feriados no están disponibles.');
    const nuevoCamion = document.getElementById('moveCamion').value;
    const moveState = APP.moveCliente;
    window.cerrarMoveModal();
    if (moveState.queueRouteName) {
      asignarRutaQueueACalendario(moveState.queueRouteName, nuevaFecha, nuevoCamion);
      return;
    }
    if (moveState.queueIdx != null) {
      asignarQueueACalendario(moveState.queueIdx, nuevaFecha, nuevoCamion);
      return;
    }
    moverCliente(moveState.fecha, moveState.cam, moveState.idx, nuevaFecha, nuevoCamion, moveState.selectedKeys);
  };

  function loadScriptOnce(src) {
    return new Promise((resolve, reject) => {
      const existing = document.querySelector(`script[src="${src}"]`);
      if (existing) {
        if (existing.dataset.loaded === 'true') resolve();
        else {
          existing.addEventListener('load', resolve, { once: true });
          existing.addEventListener('error', reject, { once: true });
        }
        return;
      }
      const script = document.createElement('script');
      script.src = src;
      script.async = true;
      script.onload = () => {
        script.dataset.loaded = 'true';
        resolve();
      };
      script.onerror = () => reject(new Error('No se pudo cargar ' + src));
      document.head.appendChild(script);
    });
  }

  async function ensureHtml2Pdf() {
    if (typeof window.html2pdf !== 'undefined') return window.html2pdf;
    const sources = [
      'https://cdnjs.cloudflare.com/ajax/libs/html2pdf.js/0.10.1/html2pdf.bundle.min.js',
      'https://cdn.jsdelivr.net/npm/html2pdf.js@0.10.1/dist/html2pdf.bundle.min.js'
    ];
    for (const src of sources) {
      try {
        await loadScriptOnce(src);
        if (typeof window.html2pdf !== 'undefined') return window.html2pdf;
      } catch (error) {
        console.warn('No se pudo cargar html2pdf desde', src, error);
      }
    }
    throw new Error('La librería de PDF no se pudo cargar. Revisa la conexión e intenta de nuevo.');
  }

  async function ensurePdfTools() {
    if (typeof window.html2canvas === 'undefined') {
      const canvasSources = [
        'https://cdnjs.cloudflare.com/ajax/libs/html2canvas/1.4.1/html2canvas.min.js',
        'https://cdn.jsdelivr.net/npm/html2canvas@1.4.1/dist/html2canvas.min.js'
      ];
      for (const src of canvasSources) {
        try {
          await loadScriptOnce(src);
          if (typeof window.html2canvas !== 'undefined') break;
        } catch (error) {
          console.warn('No se pudo cargar html2canvas desde', src, error);
        }
      }
    }
    let JsPDF = (window.jspdf && window.jspdf.jsPDF) || window.jsPDF;
    if (!JsPDF) {
      const pdfSources = [
        'https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js',
        'https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js'
      ];
      for (const src of pdfSources) {
        try {
          await loadScriptOnce(src);
          JsPDF = (window.jspdf && window.jspdf.jsPDF) || window.jsPDF;
          if (JsPDF) break;
        } catch (error) {
          console.warn('No se pudo cargar jsPDF desde', src, error);
        }
      }
    }
    if (typeof window.html2canvas === 'undefined' || !JsPDF) {
      throw new Error('La librería de PDF no se pudo cargar. Revisa la conexión e intenta de nuevo.');
    }
    return { html2canvas: window.html2canvas, JsPDF };
  }

  function canvasHasVisibleContent(canvas) {
    const ctx = canvas.getContext('2d', { willReadFrequently: true });
    if (!ctx || !canvas.width || !canvas.height) return false;
    const stepX = Math.max(1, Math.floor(canvas.width / 80));
    const stepY = Math.max(1, Math.floor(canvas.height / 80));
    for (let y = 0; y < canvas.height; y += stepY) {
      for (let x = 0; x < canvas.width; x += stepX) {
        const data = ctx.getImageData(x, y, 1, 1).data;
        if (data[3] > 0 && (data[0] < 245 || data[1] < 245 || data[2] < 245)) return true;
      }
    }
    return false;
  }

  function downloadPdf(pdf, filename) {
    try {
      const blob = pdf.output('blob');
      const url = URL.createObjectURL(blob);
      const link = document.createElement('a');
      link.href = url;
      link.download = filename;
      link.style.display = 'none';
      document.body.appendChild(link);
      link.click();
      link.remove();
      setTimeout(() => URL.revokeObjectURL(url), 30000);
    } catch (error) {
      console.warn('Descarga PDF por Blob falló; usando save().', error);
      pdf.save(filename);
    }
  }

  function downloadJsonFile(payload, filename) {
    const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = filename;
    link.style.display = 'none';
    document.body.appendChild(link);
    link.click();
    link.remove();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  }

  function readFileAsText(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = event => resolve(String(event.target.result || ''));
      reader.onerror = () => reject(reader.error || new Error('No se pudo leer el archivo.'));
      reader.readAsText(file);
    });
  }

  function normalizeImportedCalendarLine(item) {
    const line = { ...item };
    line.clienteId = text(line.clienteId || line.codigo);
    line.clienteNombre = text(line.clienteNombre || line.nombre || line.razonSocial);
    line.fechaPlanificada = text(line.fechaPlanificada || line.fecha);
    line.camionAsignado = text(line.camionAsignado || line.camion) || 'CAMION 1';
    line.rutaNombre = text(line.rutaNombre || line.zona || line.sector);
    line.zona = line.rutaNombre || text(line.zona);
    line.pedidoCliente = text(line.pedidoCliente || line.pedido || 'Sin pedido');
    line.lineaPedidoCliente = text(line.lineaPedidoCliente || line.linea || '');
    line.articulo = text(line.articulo || line.referencia || line.material || '');
    line.descripcionArticulo = text(line.descripcionArticulo || line.descripcion || '');
    line.cantidadSolicitada = num(line.cantidadSolicitada || line.cantidad || line.cantidadPendiente || 0);
    line.cantidadFacturada = num(line.cantidadFacturada);
    line.cantidadPendiente = num(line.cantidadPendiente || Math.max(line.cantidadSolicitada - line.cantidadFacturada, 0));
    line.montoPlanificado = num(line.montoPlanificado);
    line.montoEntregadoNoFacturado = num(line.montoEntregadoNoFacturado);
    line.origen = text(line.origen || 'import calendario json');
    line.manualProgramado = !!line.manualProgramado || line.origen === 'manual';
    line.fechaActualizacion = nowIso();
    line.fechaCreacion = line.fechaCreacion || nowIso();
    line.idInterno = line.idInterno || ['calendar-json', line.clienteId, line.pedidoCliente, line.articulo, Date.now(), Math.random().toString(16).slice(2)].join('-');
    line.baseKey = buildBaseItemKey(line);
    line.sapMatchKey = buildSapMatchKey(line);
    return line;
  }

  function getCalendarJsonPayload() {
    return {
      type: 'tms-calendar-backup',
      version: 1,
      exportedAt: nowIso(),
      exportedBy: getCalendarNoteAuthor(),
      month: APP.calMeses && APP.calMeses[APP.calMesIdx] ? APP.calMeses[APP.calMesIdx].key : '',
      appState: {
        lineItems: safeClone(APP.lineItems || []),
        calendarNotes: safeClone(APP.calendarNotes || []),
        routeConfigs: safeClone(APP.routeConfigs || []),
        clienteConfig: safeClone(APP.clienteConfig || {}),
        camionExtraEnabled: !!APP.camionExtraEnabled,
        feriadosRD: safeClone(APP.feriadosRD || [])
      }
    };
  }

  window.exportarCalendarioJSON = function exportarCalendarioJSONV2() {
    if (viewingMexico()) return;
    if (!APP.lineItems || !APP.lineItems.length) return alert('No hay calendario para exportar.');
    const month = APP.calMeses && APP.calMeses[APP.calMesIdx];
    const filename = 'TMS Calendario ' + (month ? month.key : fechaToStr(new Date())) + '.json';
    downloadJsonFile(getCalendarJsonPayload(), filename);
  };

  window.importarCalendarioJSON = async function importarCalendarioJSONV2(file) {
    if (viewingMexico()) return;
    if (!file) return;
    try {
      const raw = await readFileAsText(file);
      const parsed = JSON.parse(raw);
      const state = parsed && parsed.appState ? parsed.appState : parsed;
      const incomingLines = Array.isArray(state.lineItems) ? state.lineItems : [];
      if (!incomingLines.length) throw new Error('El archivo no contiene líneas de calendario.');
      const ok = confirm('Esto reemplazará el calendario actual por el archivo JSON seleccionado. ¿Continuar?');
      if (!ok) return;
      pushUndoState('importar calendario json');
      APP.lineItems = incomingLines.map(normalizeImportedCalendarLine).filter(item => item.clienteId && item.fechaPlanificada);
      APP.calendarNotes = Array.isArray(state.calendarNotes) ? state.calendarNotes : (APP.calendarNotes || []);
      APP.routeConfigs = Array.isArray(state.routeConfigs) && state.routeConfigs.length ? state.routeConfigs : (APP.routeConfigs || []);
      APP.clienteConfig = state.clienteConfig && typeof state.clienteConfig === 'object' ? state.clienteConfig : (APP.clienteConfig || {});
      if (typeof state.camionExtraEnabled === 'boolean') APP.camionExtraEnabled = state.camionExtraEnabled;
      if (Array.isArray(state.feriadosRD)) APP.feriadosRD = state.feriadosRD;
      ensureCalendarNotes();
      rebuildDerivedState();
      actualizarDashboard();
      renderCalendario();
      renderRutas();
      renderComercial();
      renderAlmacen();
      saveLocalSnapshot();
      window.guardarEnSupabase({ silent: true }).catch(e => console.warn('No se pudo guardar calendario importado en nube:', e));
      alert(`Calendario importado: ${APP.lineItems.length} líneas cargadas.`);
    } catch (error) {
      console.error('Error importando calendario JSON:', error);
      alert('No se pudo importar el calendario JSON: ' + error.message);
    }
  };

  function readFileAsDataUrl(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(reader.result);
      reader.onerror = () => reject(reader.error || new Error('No se pudo leer la imagen.'));
      reader.readAsDataURL(file);
    });
  }

  function loadImageFromDataUrl(dataUrl) {
    return new Promise((resolve, reject) => {
      const img = new Image();
      img.onload = () => resolve(img);
      img.onerror = () => reject(new Error('No se pudo procesar la imagen.'));
      img.src = dataUrl;
    });
  }

  async function compressTruckPhoto(file) {
    const raw = await readFileAsDataUrl(file);
    const img = await loadImageFromDataUrl(raw);
    const maxSide = 1200;
    const scale = Math.min(1, maxSide / Math.max(img.width || maxSide, img.height || maxSide));
    const canvas = document.createElement('canvas');
    canvas.width = Math.max(1, Math.round((img.width || maxSide) * scale));
    canvas.height = Math.max(1, Math.round((img.height || maxSide) * scale));
    const ctx = canvas.getContext('2d');
    ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
    return {
      dataUrl: canvas.toDataURL('image/jpeg', 0.76),
      name: file.name || 'foto-camion.jpg'
    };
  }

  function setTruckPhotoPreview(photo) {
    const wrap = document.getElementById('fotoCamionPreviewWrap');
    const img = document.getElementById('fotoCamionPreview');
    const name = document.getElementById('fotoCamionNombre');
    if (!wrap || !img) return;
    if (photo && photo.dataUrl) {
      wrap.style.display = 'block';
      img.src = photo.dataUrl;
      if (name) name.textContent = photo.name || 'Foto adjunta';
    } else {
      wrap.style.display = 'none';
      img.removeAttribute('src');
      if (name) name.textContent = '';
    }
  }

  window.previsualizarFotoCamion = async function previsualizarFotoCamion(file) {
    if (!file) {
      APP.pendingTruckPhoto = null;
      setTruckPhotoPreview(null);
      return;
    }
    if (!/^image\//.test(file.type || '')) {
      alert('Selecciona un archivo de imagen.');
      return;
    }
    try {
      APP.pendingTruckPhoto = await compressTruckPhoto(file);
      setTruckPhotoPreview(APP.pendingTruckPhoto);
    } catch (error) {
      console.error('Error procesando foto:', error);
      alert('No se pudo preparar la foto del camión.');
    }
  };

  window.exportarSemanaCalendarioPNG = async function exportarSemanaCalendarioPNG(weekIndex,button) {
    if (viewingMexico()) return;
    if (!APP.currentUserProfile?.activo || !hasPermission('calendario','ver') || button?.disabled) return;
    const week = APP.calMeses?.[APP.calMesIdx]?.semanas?.[weekIndex];
    if (!week?.dias?.length) return alert('No se encontró la semana seleccionada.');
    const search = text(document.getElementById('calSearch')?.value).toLowerCase();
    const days = week.dias.map(date => ({
      date, holiday:isHoliday(date),
      lanes:getTruckOptions().map(truck=>({
        truck:getTruckLabel(truck),
        groups:(APP.rutas[date]?.[truck]||[]).filter(group=>
          !search||[group.nombre,group.codigo,group.pedidoCliente,group.zona].some(value=>text(value).toLowerCase().includes(search))
        ).map(group=>{
          const ids=uniqueTexts((group.items||[]).map(item=>text(item.tripId)));
          return { name:group.nombre||group.codigo||'Cliente sin identificar',
            route:group.rutaNombre||group.zona||'Sin ruta asignada',
            trips:ids.length?'Salida '+ids.join(', '):'',
            status:group.deliveryStatus||'',partial:!!group.routePartial,done:!!group.cumplida };
        })
      })).filter(lane=>lane.groups.length)
    }));
    if (!days.some(day=>day.lanes.length)) return alert('No hay despachos en esta semana con el filtro actual.');
    const label=button?.textContent;
    if(button){button.disabled=true;button.textContent='Preparando imagen…';}
    try{
      if (!window.CalendarWeekImage) throw new Error('Recarga el calendario para habilitar la exportación.');
      await window.CalendarWeekImage.download({days,filtered:!!search});
    }catch(error){
      alert('No se pudo exportar la semana. '+error.message);
    }finally{
      if(button){button.disabled=false;button.textContent=label;}
    }
  };

  // Export business data instead of capturing operational cards, notes and controls.
  window.exportarCalendarioVisiblePDF = async function exportarCalendarioVisiblePDFV2() {
    if (viewingMexico()) return;
    const month = APP.calMeses && APP.calMeses[APP.calMesIdx];
    const search = text((document.getElementById('calSearch') || {}).value).toLowerCase();
    const departures = [];
    (month ? month.semanas : []).forEach(week => week.dias.forEach(date => {
      if (getCalendarMonthKey(date) !== month.key) return;
      const day = APP.rutas[date] || {};
      getTruckOptions().forEach(truck => {
        const trips = new Map();
        (day[truck] || []).forEach(group => {
          if (search && ![group.nombre, group.codigo, group.pedidoCliente, group.zona].some(value => text(value).toLowerCase().includes(search))) return;
          (group.items || []).forEach(item => {
            const trip = text(item.tripId) || '1';
            if (!trips.has(trip)) trips.set(trip, {date, truck, trip, clients: new Map(), routes: new Set(), total: 0});
            const row = trips.get(trip), id = group.codigo || group.nombre;
            // Same pending amount used by the calendar; never actual invoicing.
            const amount = getOperationalAmount(item);
            const client = row.clients.get(id) || {name: group.nombre, amount: 0};
            client.amount += amount; row.clients.set(id, client); row.total += amount;
            if (item.rutaNombre || item.zona) row.routes.add(item.rutaNombre || item.zona);
          });
        });
        departures.push(...trips.values());
      });
    }));
    if (!departures.length) return alert('No hay rutas en el mes y filtro visibles para exportar.');
    try {
      const { JsPDF } = await ensurePdfTools();
      const pdf = new JsPDF({unit:'mm',format:'a4',orientation:'portrait'});
      let y = 0;
      const header = () => {
        pdf.setFont('helvetica','bold'); pdf.setFontSize(17);
        pdf.text('Resumen de rutas',16,20);
        pdf.setFont('helvetica','normal'); pdf.setFontSize(10);
        pdf.text(month ? month.label : 'Calendario visible',16,27); y=38;
      };
      const room = height => { if (y + height > 277) {pdf.addPage(); header();} };
      header();
      departures.forEach((row,index) => {
        if(index) y+=7;
        room(36);
        pdf.setFont('helvetica','bold');pdf.setFontSize(12);
        pdf.text(fechaLabel(row.date)+' - '+row.date,16,y);y+=7;
        pdf.setFont('helvetica','normal');pdf.setFontSize(10);
        const title=pdf.splitTextToSize(getTruckLabel(row.truck)+' - Salida '+row.trip+' - '+[...row.routes].join(', '),178);
        pdf.text(title,16,y);y+=title.length*5+2;
        pdf.setFont('helvetica','bold');
        pdf.text('Monto total de ruta: '+formatMonto(row.total),16,y);y+=8;
        pdf.setFontSize(9);pdf.text('CLIENTE',16,y);pdf.text('MONTO A RUTA (RD$)',194,y,{align:'right'});y+=7;
        row.clients.forEach(client => {
          const lines=pdf.splitTextToSize(client.name,125),height=Math.max(7,lines.length*5+3);
          const previousPage=pdf.internal.getNumberOfPages();room(height);
          if(pdf.internal.getNumberOfPages()!==previousPage){pdf.setFont('helvetica','bold');pdf.text('Continuación - '+row.date+' - '+getTruckLabel(row.truck)+' - Salida '+row.trip,16,y);y+=8;}
          pdf.setFont('helvetica','normal');pdf.setFontSize(10);
          pdf.text(lines,16,y);pdf.text(formatMonto(client.amount),194,y,{align:'right'});y+=height;
        });
      });
      for(let i=1;i<=pdf.internal.getNumberOfPages();i++){
        pdf.setPage(i);pdf.setFont('helvetica','normal');pdf.setFontSize(8);
        pdf.text('Página '+i+' de '+pdf.internal.getNumberOfPages(),194,289,{align:'right'});
      }
      downloadPdf(pdf,'TMS Resumen Rutas '+month.key+'.pdf');
    } catch(error) {
      console.error('Error exportando resumen de rutas:',error);
      alert('No se pudo exportar el resumen: '+error.message);
    }
  };

  window.abrirNotaModal = function abrirNotaModalV2(fecha, camion, idx, options) {
    const group = getGroupByRouteRef(fecha, camion, idx);
    if (!group) return;
    APP.moveCliente = { fecha, cam: camion, idx, reportGroupId: group.id, completeOnSave: !!(options && options.completeOnSave) };
    APP.pendingTruckPhoto = null;
    document.getElementById('notaModalNombre').textContent = `${group.nombre} · Pedido ${group.pedidoCliente}`;
    document.getElementById('notaInput').value = group.nota || '';
    document.getElementById('incidenciaInput').value = group.incidencia || '';
    const precintoInput = document.getElementById('precintoInput');
    const comentarioInput = document.getElementById('comentarioRutaInput');
    const choferInput = document.getElementById('choferRutaInput');
    const fotoInput = document.getElementById('fotoCamionInput');
    if (precintoInput) precintoInput.value = group.precintoDespacho || '';
    if (choferInput) choferInput.value = group.choferRuta || '';
    if (comentarioInput) comentarioInput.value = group.comentarioRuta || '';
    if (fotoInput) fotoInput.value = '';
    setTruckPhotoPreview(group.fotoCamion ? { dataUrl: group.fotoCamion, name: group.fotoCamionNombre } : null);
    document.getElementById('notaModal').classList.add('show');
  };

  window.guardarNota = function guardarNotaV2() {
    if (!APP.moveCliente) return;
    const group = getGroupByRouteRef(APP.moveCliente.fecha, APP.moveCliente.cam, APP.moveCliente.idx);
    if (!group) return;
    pushUndoState(APP.moveCliente.completeOnSave ? 'completar ruta con evidencia' : 'guardar nota de ruta');
    const nota = text(document.getElementById('notaInput').value);
    const incidencia = text(document.getElementById('incidenciaInput').value);
    const precinto = text((document.getElementById('precintoInput') || {}).value);
    const comentarioRuta = text((document.getElementById('comentarioRutaInput') || {}).value);
    const choferRuta = text((document.getElementById('choferRutaInput') || {}).value);
    const tripId = text((document.getElementById('auditTripInput') || {}).value) || '1';
    const currentPhoto = APP.pendingTruckPhoto || (group.fotoCamion ? { dataUrl: group.fotoCamion, name: group.fotoCamionNombre } : null);
    const selectedItems = new Set(group.items);
    let photoStored = false;
    APP.lineItems.forEach(item => {
      if (!selectedItems.has(item)) return;
      item.observaciones = nota;
      item.incidencia = incidencia;
      item.precintoDespacho = precinto;
      item.comentarioRuta = comentarioRuta;
      item.tripId = tripId;
      item.choferRuta = choferRuta;
      item.fotoCamion = currentPhoto && !photoStored ? currentPhoto.dataUrl : '';
      item.fotoCamionNombre = currentPhoto ? currentPhoto.name : '';
      if (currentPhoto && !photoStored) photoStored = true;
      if (APP.moveCliente.completeOnSave) {
        item.cantidadFacturada = item.cantidadSolicitada || item.cantidadFacturada || 0;
        item.cantidadPendiente = Math.max((item.cantidadSolicitada || 0) - (item.cantidadFacturada || 0), 0);
        item.fechaCierreRuta = nowIso();
      }
      item.fechaActualizacion = nowIso();
    });
    document.getElementById('notaModal').classList.remove('show');
    APP.moveCliente = null;
    APP.pendingTruckPhoto = null;
    rebuildDerivedState();
    actualizarDashboard();
    renderCalendario();
    renderRutas();
    renderComercial();
    renderAlmacen();
    scheduleAutoSave();
  };

  function summarizeImport(mode, items, fileName, fecha) {
    const label = mode === 'plan' ? 'Programación cargada' : 'Control cargado';
    const uniqueOrders = new Set(items.map(item => [item.clienteId, item.pedidoCliente].join('|'))).size;
    return `${label} · ${uniqueOrders} pedido${uniqueOrders===1?'':'s'} · ${fecha}`;
  }

  function registerRouteCostSnapshot(controlDate) {
    const rows = buildRouteCostRowsFromSchedule((APP.lineItems || []).filter(item => item.fechaPlanificada === controlDate));
    const merged = [...APP.routeCostHistory.filter(row => row.fecha !== controlDate), ...rows];
    APP.routeCostHistory = dedupeBy(merged, row => [row.fecha, row.rutaNombre].join('|'));
  }


  function registerControlHistorySnapshot(controlDate, fileName) {
    const fecha = controlDate || APP.controlFecha || fechaToStr(new Date());
    const items = APP.controlLineItems || [];
    if (!fecha || !items.length) return;
    const row = {
      fecha,
      archivo: fileName || APP.importFiles.control || '',
      lineas: items.length,
      clientes: new Set(items.map(item => item.clienteId).filter(Boolean)).size,
      pedidos: new Set(items.map(item => [item.clienteId, item.pedidoCliente].join('|')).filter(Boolean)).size,
      cantidadSolicitada: items.reduce((sum, item) => sum + num(item.cantidadSolicitada), 0),
      cantidadFacturada: items.reduce((sum, item) => sum + num(item.cantidadFacturada), 0),
      cantidadPendiente: items.reduce((sum, item) => sum + num(item.cantidadPendiente), 0),
      confirmadoNoEntregado: items.reduce((sum, item) => sum + getConfirmedUndeliveredAmount(item), 0),
      entregadoNoFacturado: items.reduce((sum, item) => sum + getDeliveredNotInvoicedAmount(item), 0),
      montoOperativo: items.reduce((sum, item) => sum + getOperationalAmount(item), 0),
      creadoEn: nowIso()
    };
    APP.controlHistory = [
      ...(APP.controlHistory || []).filter(item => item.fecha !== fecha),
      row
    ].sort((a, b) => fechaToDate(a.fecha) - fechaToDate(b.fecha));
  }

  function initControlHistoryPanel() {
    const grid = document.querySelector('#dashboard .dash-detail-grid');
    const fallback = document.querySelector('#dashboard .dash-charts-grid');
    if ((!grid && !fallback) || document.getElementById('controlHistoryPanel')) return;
    (grid || fallback).insertAdjacentHTML(grid ? 'afterbegin' : 'afterend', `
      <div class="chart-card control-history-panel" id="controlHistoryPanel">
        <div class="control-history-head">
          <div>
            <div class="chart-card-title">Histórico del control diario</div>
          </div>
          <button class="btn btn-outline btn-sm" onclick="exportarControlHistoryExcel()">Excel</button>
        </div>
        <div class="chart-canvas-wrap" style="height:220px;"><canvas id="chartControlHistory"></canvas></div>
        <div id="controlHistoryTable"></div>
      </div>
    `);
  }

  function renderControlHistoryPanel() {
    initControlHistoryPanel();
    const table = document.getElementById('controlHistoryTable');
    const canvas = document.getElementById('chartControlHistory');
    const rows = [...(APP.controlHistory || [])].sort((a, b) => fechaToDate(a.fecha) - fechaToDate(b.fecha));
    if (table) {
      table.innerHTML = rows.length ? `<div class="table-wrap"><table class="data-table control-history-table">
        <thead><tr><th>Fecha</th><th>Clientes</th><th>Líneas</th><th>Conf. no entr.</th><th>Ent. no fact.</th><th>Total</th></tr></thead>
        <tbody>${rows.slice(-8).reverse().map(row => `<tr>
          <td>${row.fecha}</td><td>${row.clientes}</td><td>${row.lineas}</td><td>${formatMonto(row.confirmadoNoEntregado)}</td><td>${formatMonto(row.entregadoNoFacturado)}</td><td><strong>${formatMonto(row.montoOperativo)}</strong></td>
        </tr>`).join('')}</tbody>
      </table></div>` : '<div class="empty-state" style="padding:18px;"><p>Sube controles diarios para ver la evolución histórica.</p></div>';
    }
    if (!canvas || typeof Chart === 'undefined') return;
    const labels = rows.map(row => row.fecha);
    const datasets = [
      { label: 'Total operativo', data: rows.map(row => num(row.montoOperativo)), borderColor: '#111827', backgroundColor: 'rgba(17,24,39,.08)', tension: .28, fill: true },
      { label: 'Conf. no entregado', data: rows.map(row => num(row.confirmadoNoEntregado)), borderColor: '#00A676', backgroundColor: 'rgba(0,166,118,.08)', tension: .28 },
      { label: 'Ent. no facturado', data: rows.map(row => num(row.entregadoNoFacturado)), borderColor: '#F5C542', backgroundColor: 'rgba(245,197,66,.12)', tension: .28 }
    ];
    if (APP.controlHistoryChart) APP.controlHistoryChart.destroy();
    APP.controlHistoryChart = new Chart(canvas.getContext('2d'), {
      type: 'line',
      data: { labels, datasets },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: { legend: { position: 'bottom' } },
        scales: { y: { ticks: { callback: value => formatMonto(value).replace('RD$ ', '') } } }
      }
    });
  }

  window.exportarControlHistoryExcel = function exportarControlHistoryExcel() {
    const rows = APP.controlHistory || [];
    if (!rows.length) return alert('No hay histórico de control diario para exportar.');
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), 'Histórico control');
    XLSX.writeFile(wb, 'TMS Historico Control Diario.xlsx');
  };

  function matchWarehouseToOrders() {
    const warehouseItems = [...new Map([
      ...(APP.solicitudesPlanAlmacen || []),
      ...(APP.solicitudesControlAlmacen || [])
    ].map(item => [JSON.stringify([item.solicitud, buildSapMatchKey(item)]), item])).values()];
    const byFullKey = new Map();
    warehouseItems.forEach(item => {
      const fullKey = buildSapMatchKey(item);
      if (!byFullKey.has(fullKey)) byFullKey.set(fullKey, []);
      byFullKey.get(fullKey).push(item);
    });
    [APP.lineItems || [], APP.planLineItems || [], APP.controlLineItems || []].forEach(lines => {
    const quantities = new Map();
    lines.forEach(item => {
      const key = buildSapMatchKey(item);
      quantities.set(key, (quantities.get(key) || 0) + num(item.cantidadSolicitada));
    });
    lines.forEach(item => {
      const fullKey = buildSapMatchKey(item);
      const matches = byFullKey.get(fullKey) || [];
      item.sapMatchKey = fullKey;
      item.solicitudAlmacen = uniqueTexts(matches.map(match => match.solicitud)).join(', ');
      const share = quantities.get(fullKey) > 0 ? num(item.cantidadSolicitada) / quantities.get(fullKey) : 0;
      item.cantidadAlmacenSolicitada = share * matches.reduce((sum, match) => sum + num(match.cantidadSolicitada), 0);
      item.cantidadAlmacenProcesada = share * matches.reduce((sum, match) => sum + num(match.cantidadCompletada), 0);
      item.cantidadAlmacenPendiente = share * matches.reduce((sum, match) => sum + num(match.cantidadPendiente), 0);
      item.estadoAlmacen = uniqueTexts(matches.map(match => match.estado)).join(', ');
      const releasedQty = matches.filter(match => normKey(match.estadoProceso) === 'liberado')
        .reduce((sum, match) => sum + num(match.cantidadSolicitada), 0);
      const orderQty = quantities.get(fullKey);
      item.montoAlmacenLiberado = orderQty > 0
        ? getConfirmedUndeliveredAmount(item) * Math.min(releasedQty / orderQty, 1) : 0;
    });
    });
  }

  function registerSolicitudesSnapshot(fileName) {
    const rows = APP.solicitudesAlmacen.map(item => ({
      fecha: item.fechaLiberacion || item.fechaEnvio || fechaToStr(new Date()),
      clienteId: item.codigo,
      clienteNombre: item.cliente,
      pedidoCliente: item.pedidoCliente || '',
      articulo: item.articulo || '',
      descripcionArticulo: item.descripcionArticulo || '',
      cantidadSolicitada: item.cantidadSolicitada || 0,
      cantidadSolicitadaOriginal: item.cantidadSolicitadaOriginal || item.cantidadSolicitada || 0,
      cantidadPendienteServir: item.cantidadPendienteServir || item.cantidadSolicitada || 0,
      cantidadPendienteSinStock: item.cantidadPendienteSinStock || 0,
      cantidadCompletada: item.cantidadCompletada || 0,
      cantidadPendiente: item.cantidadPendiente || 0,
      estado: item.estado || '',
      costeSolicitud: num(APP.warehouseSettings.costoSolicitud || 0),
      observaciones: item.observaciones || '',
      fuente: fileName || '',
      tipo: item.tipoSolicitudArchivo || ''
    }));
    const keys = new Set(rows.map(row => [row.fecha, row.clienteId, row.pedidoCliente, row.articulo].join('|')));
    APP.solicitudesHistory = [
      ...APP.solicitudesHistory.filter(row => !keys.has([row.fecha, row.clienteId, row.pedidoCliente, row.articulo].join('|'))),
      ...rows
    ];
  }

  window.procesarArchivo = function procesarArchivoV2(file, mode) {
    if (viewingMexico()) return;
    if (!file) return;
    mode = mode || 'plan';
    const isPlan = mode === 'plan';
    const uploadZone = document.getElementById(isPlan ? 'uploadZone' : 'ctrlUploadZone');
    const loadingEl = document.getElementById(isPlan ? 'sapLoading' : 'ctrlLoading');
    const progressEl = document.getElementById(isPlan ? 'sapProgressBar' : 'ctrlProgressBar');
    const msgEl = document.getElementById(isPlan ? 'sapLoadingMsg' : 'ctrlLoadingMsg');
    const bannerEl = document.getElementById(isPlan ? 'sapSuccessBanner' : 'ctrlSuccessBanner');
    const successMsgEl = document.getElementById(isPlan ? 'sapSuccessMsg' : 'ctrlSuccessMsg');
    const fileInput = document.getElementById(isPlan ? 'sapFile' : 'ctrlFile');

    if (fileInput) fileInput.value = '';
    if (!isPlan && !APP.planLoaded) {
      document.getElementById('ctrlSinPlan').style.display = 'block';
      return;
    }

    uploadZone.style.display = 'none';
    bannerEl.style.display = 'none';
    loadingEl.style.display = 'block';
    progressEl.style.width = '12%';
    msgEl.textContent = 'Leyendo archivo...';

    const reader = new FileReader();
    reader.onerror = function () {
      loadingEl.style.display = 'none';
      uploadZone.style.display = 'block';
      alert('No se pudo leer el archivo.');
    };

    reader.onload = function (event) {
      try {
        msgEl.textContent = 'Procesando estructura y columnas...';
        const parsed = parseSAPRows(event.target.result, file.name, mode);
        const items = parsed.items;
        if (!items.length) throw new Error('No se encontraron filas válidas para importar.');
        pushUndoState(isPlan ? 'importar planificación semanal' : 'importar control diario');

        if (isPlan) {
          APP.importFiles.plan = file.name;
          APP.planFecha = fechaInicioPlanificacion(parsed.fecha);
          APP.planLoaded = true;
          APP.controlLoaded = false;
          APP.controlFecha = null;
          APP.controlLineItems = [];
          APP.queueSemana = [];
          items.forEach(item => {
            item.fechaPlanificada = APP.planFecha;
            item.camionAsignado = chooseTruckForItem(item);
          });
          schedulePlanItems(items, APP.planFecha);
          APP.planLineItems = items.map(item => ({ ...item }));
          APP.lineItems = items.filter(item => item.fechaPlanificada).map(item => ({ ...item }));
        } else {
          TMSDomain.compareDailyDeliveries(APP.lineItems, APP.controlLineItems, items, parsed.fecha);
          APP.importFiles.control = file.name;
          APP.controlFecha = parsed.fecha;
          APP.controlLoaded = true;
          APP.controlLineItems = items.map(item => ({
            ...item,
            fechaControl: parsed.fecha,
            origen: 'control diario'
          }));
          const controlByBase = new Map();
          for (const item of APP.controlLineItems) if (!controlByBase.has(item.baseKey)) controlByBase.set(item.baseKey, item);
          APP.lineItems.filter(item => !item.archivedAt).forEach(item => {
            const match = controlByBase.get(buildBaseItemKey(item));
            if (!match) return;
            item.cantidadFacturada = num(match.cantidadFacturada);
            item.cantidadPendiente = num(match.cantidadPendiente);
            item.cantidadPendienteSinStock = num(match.cantidadPendienteSinStock);
            item.cantidadPendienteServir = num(match.cantidadPendienteServir);
            item.montoPlanificado = num(match.montoPlanificado);
            item.montoEntregadoNoFacturado = num(match.montoEntregadoNoFacturado);
            item.montoPendienteSinStock = num(match.montoPendienteSinStock);
            item.fechaActualizacion = nowIso();
          });
        }

        matchWarehouseToOrders();
        rebuildDerivedState();
        if (!isPlan) {
          registerRouteCostSnapshot(APP.controlFecha);
          registerControlHistorySnapshot(APP.controlFecha, file.name);
        }
        actualizarDashboard();
        renderCalendario();
        renderRutas();
        renderRouteCatalog();
        renderComercial();
        renderAlmacen();
        renderSolicitudesAlmacen();
        progressEl.style.width = '100%';
        updateSolicitudesImportStatus();

        setTimeout(() => {
          loadingEl.style.display = 'none';
          uploadZone.style.display = 'block';
          const partialRoutes = isPlan ? 0 : partialRouteCount();
          successMsgEl.textContent = summarizeImport(mode, items, file.name, parsed.fecha) +
            (partialRoutes ? ` · Entregado parcial: ${partialRoutes} ruta(s)` : '');
          bannerEl.style.display = 'flex';
          actualizarEstadoBanner();
          saveLocalSnapshot();
          window.guardarEnSupabase().catch(e => console.warn('Error guardando datos:', e));
        }, 220);
      } catch (error) {
        console.error('Error importando archivo:', error);
        loadingEl.style.display = 'none';
        uploadZone.style.display = 'block';
        alert('No se pudo procesar el archivo: ' + error.message);
      }
    };

    reader.readAsArrayBuffer(file);
  };

  window.actualizarEstadoBanner = function actualizarEstadoBannerV2() {
    const banner = document.getElementById('sapEstadoBanner');
    const planTxt = document.getElementById('planEstadoTxt');
    const ctrlTxt = document.getElementById('ctrlEstadoTxt');
    if (!banner || !planTxt || !ctrlTxt) return;
    banner.style.display = (APP.planLoaded || APP.controlLoaded || APP.solicitudesLoaded) ? 'block' : 'none';
    planTxt.textContent = APP.planLoaded ? `${new Set(APP.planLineItems.map(item => item.clienteId)).size} clientes · ${APP.planLineItems.length} líneas · ${APP.planFecha}` : 'No cargada';
    ctrlTxt.textContent = APP.controlLoaded ? `${new Set(APP.controlLineItems.map(item => item.clienteId)).size} clientes · ${APP.controlLineItems.length} líneas · ${APP.controlFecha}` : 'Sin control diario';

    let solCard = document.getElementById('solEstadoCard');
    if (!solCard) {
      solCard = document.createElement('div');
      solCard.id = 'solEstadoCard';
      solCard.style.cssText = 'background:#FFF7ED;border:1px solid #FDBA74;border-radius:10px;padding:14px 16px;display:flex;align-items:center;gap:10px;margin-top:12px;';
      solCard.innerHTML = '<span style="font-size:22px;">📦</span><div><div style="font-size:11px;font-weight:700;color:#C2410C;text-transform:uppercase;">Solicitudes a Almacén</div><div id="solEstadoTxt" style="font-size:13px;color:var(--text);margin-top:2px;">Sin archivo</div></div>';
      banner.appendChild(solCard);
    }
    const solTxt = document.getElementById('solEstadoTxt');
    if (solTxt) solTxt.textContent = APP.solicitudesLoaded ? `${APP.solicitudesAlmacen.length} solicitudes · ${APP.solicitudesFileName || 'archivo actual'}` : 'Sin archivo';
    updateImportExcelTableStatus();
  };

  function parseWarehouseRows(rows) {
    return dedupeBy(rows.map(row => {
      const codigo = text(pickField(row, ['Destinatario de las mercancías descripción', 'ID de destinatario de mercancías', 'ID destinatario', 'Código', 'Codigo']));
      const cliente = text(pickField(row, ['Destinatario de las mercancías', 'Nombre de destinatario de mercancías', 'Cliente', 'Nombre destinatario']));
      const solicitud = text(pickField(row, ['ID de solicitud de almacén', 'ID de solicitud de logística por medio de terceros', 'ID de solicitud', 'Solicitud']));
      const pedidoCliente = text(pickField(row, ['Pedido de cliente (documento precedente)', 'Pedido del cliente', 'Pedido de cliente', 'Pedido']));
      if (!codigo || !solicitud || !pedidoCliente) return null;
      const lineaPedidoCliente = text(pickField(row, ['ID de partida individual', 'Posición de pedido de cliente', 'Posicion de pedido de cliente', 'Línea', 'Linea']));
      const articulo = text(pickField(row, ['Producto', 'Artículo', 'Articulo', 'Material', 'SKU']));
      const descripcionArticulo = text(pickField(row, ['Producto descripción', 'Producto descripcion', 'Artículo descripción', 'Articulo descripcion', 'Descripción del artículo', 'Descripcion del articulo', 'Descripción', 'Descripcion']));
      const cantidadSolicitadaOriginal = num(pickField(row, ['Cantidad solicitada', 'Cantidad', 'Cant solicitada']));
      const cantidadCompletada = num(pickField(row, ['Cantidad procesada', 'Cantidad completada', 'Cantidad facturada', 'Cantidad entregada']));
      const cantidadPendienteServirRaw = pickField(row, ['Cantidad pendiente de servir', 'Cantidad pendiente', 'Pendiente']);
      const cantidadPendienteServir = cantidadPendienteServirRaw !== '' ? num(cantidadPendienteServirRaw) : Math.max(cantidadSolicitadaOriginal - cantidadCompletada, 0);
      const cantidadPendienteSinStock = num(pickField(row, ['Cantidad pendiente sin stock', 'Cantidad sin stock', 'Pendiente sin stock', 'Cant pendiente sin stock']));
      const cantidadSolicitada = getUsableRequestedQty(cantidadPendienteServir, cantidadPendienteSinStock);
      const cantidadPendiente = Math.max(cantidadSolicitada - cantidadCompletada, 0);
      const fecha = toDateLabel(pickField(row, ['Fecha de entrega planificada', 'Fecha de envío planificada', 'Fecha de envio planificada', 'Fecha de liberación', 'Fecha de liberacion'])) || fechaToStr(new Date());
      return {
        codigo,
        cliente,
        solicitud,
        pedidoCliente,
        lineaPedidoCliente,
        articulo,
        descripcionArticulo,
        cantidadSolicitadaOriginal,
        cantidadPendienteServir,
        cantidadPendienteSinStock,
        cantidadSolicitada,
        cantidadCompletada,
        cantidadPendiente,
        estadoComunicacion: text(pickField(row, ['Estado de comunicación', 'Estado de comunicacion'])),
        estadoProceso: text(pickField(row, ['Estado de procesamiento', 'Estado proceso', 'Estado'])),
        fechaLiberacion: toDateLabel(pickField(row, ['Fecha de creación', 'Fecha de creacion', 'Fecha de liberación', 'Fecha de liberacion'])),
        fechaFinalizada: toDateLabel(pickField(row, ['Fecha finalizada'])),
        fechaEnvio: fecha,
        ubicacion: text(pickField(row, ['Ubicación de procedencia', 'Ubicacion de procedencia'])),
        observaciones: text(pickField(row, ['Observaciones', 'Nota'])),
        motivoNoPreparada: text(pickField(row, ['Motivo no preparada', 'Motivo no preparación', 'Motivo no preparacion', 'Razón no preparada', 'Razon no preparada'])),
        estado: cantidadPendiente <= 0 ? 'Completada' : cantidadCompletada > 0 ? 'Parcial' : 'Pendiente',
        costeSolicitud: num(APP.warehouseSettings.costoSolicitud || 0),
        sapMatchKey: [pedidoCliente, lineaPedidoCliente, articulo, codigo].map(normKey).join('|')
      };
    }).filter(Boolean), item => [item.codigo, item.solicitud, item.pedidoCliente, item.lineaPedidoCliente, item.articulo, item.fechaEnvio].join('|'));
  }

  window.parsearSolicitudesRows = parseWarehouseRows;

  window.procesarSolicitudesAlmacen = function procesarSolicitudesAlmacenV2(file, mode) {
    if (!file) return;
    mode = mode || 'plan';
    const reader = new FileReader();
    reader.onload = function (event) {
      try {
        const wb = XLSX.read(new Uint8Array(event.target.result), { type: 'array', cellDates: true });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = rowsFromWorksheet(ws);
        const parsed = parseWarehouseRows(rows).map(item => ({
          ...item,
          tipoSolicitudArchivo: mode === 'control' ? 'control diario' : 'plan semanal'
        }));
        if (!parsed.length) throw new Error('No se encontraron solicitudes válidas. Revisa las columnas de cliente, solicitud y pedido. Los datos anteriores se conservaron.');
        pushUndoState(mode === 'control' ? 'importar solicitudes de control' : 'importar solicitudes de planificación');
        if (mode === 'control') {
          APP.solicitudesControlAlmacen = parsed;
          APP.importFiles.solicitudesControl = file.name;
        } else {
          APP.solicitudesPlanAlmacen = parsed;
          APP.importFiles.solicitudesPlan = file.name;
        }
        APP.solicitudesAlmacen = parsed;
        APP.solicitudesLoaded = true;
        APP.solicitudesFileName = file.name;
        APP.solicitudesCompare = buildSolicitudesComparison();
        matchWarehouseToOrders();
        rebuildDerivedState();
        registerSolicitudesSnapshot(file.name);
        updateSolicitudesImportStatus();
        renderSolicitudesAlmacen();
        renderAlmacen();
        renderCalendario();
        actualizarEstadoBanner();
        saveLocalSnapshot();
        window.guardarEnSupabase().catch(e => console.warn('Error guardando solicitudes:', e));
        alert(`Solicitudes ${mode === 'control' ? 'de control diario' : 'de planificación'} cargadas: ${parsed.length}`);
      } catch (error) {
        console.error('Error procesando solicitudes:', error);
        alert('No se pudo procesar el archivo de solicitudes: ' + error.message);
      } finally {
        ['solicitudesPlanFileImport', 'solicitudesControlFileImport', 'solicitudesFile'].forEach(id => {
          const input = document.getElementById(id);
          if (input) input.value = '';
        });
      }
    };
    reader.onerror = () => alert('No se pudo leer el archivo de solicitudes. Intenta seleccionarlo nuevamente.');
    reader.readAsArrayBuffer(file);
  };

  function buildSolicitudesComparison() {
    const planMap = new Map(APP.solicitudesPlanAlmacen.map(item => [[item.codigo, item.solicitud, item.pedidoCliente, item.lineaPedidoCliente || '', item.articulo].join('|'), item]).entries());
    const controlMap = new Map(APP.solicitudesControlAlmacen.map(item => [[item.codigo, item.solicitud, item.pedidoCliente, item.lineaPedidoCliente || '', item.articulo].join('|'), item]).entries());
    const keys = new Set([...planMap.keys(), ...controlMap.keys()]);
    return [...keys].map(key => {
      const plan = planMap.get(key);
      const control = controlMap.get(key);
      const current = control || plan;
      const solicitada = (plan && plan.cantidadSolicitada) || (control && control.cantidadSolicitada) || 0;
      const completada = (control && control.cantidadCompletada) || 0;
      const pendiente = Math.max(solicitada - completada, 0);
      return {
        key,
        fecha: (control && control.fechaEnvio) || (plan && plan.fechaEnvio) || fechaToStr(new Date()),
        codigo: current ? current.codigo : '',
        cliente: current ? current.cliente : '',
        solicitud: current ? current.solicitud : '',
        pedidoCliente: current ? current.pedidoCliente : '',
        articulo: current ? current.articulo : '',
        descripcionArticulo: current ? current.descripcionArticulo : '',
        cantidadSolicitada: solicitada,
        cantidadCompletada: completada,
        cantidadPendiente: pendiente,
        estado: pendiente <= 0 ? 'Completada' : completada > 0 ? 'Parcial' : 'Pendiente',
        plan,
        control
      };
    }).sort((a, b) => fechaToDate(a.fecha) - fechaToDate(b.fecha));
  }

  function renderWarehouseCard(item) {
    const badgeClass = item.estado === 'Completada' ? 'badge-ok' : item.estado === 'Parcial' ? 'badge-warn' : 'badge-pend';
    return `<div class="sol-card" style="${item.cantidadPendiente > 0 ? 'border-left:3px solid #f59e0b;' : ''}">
      <div class="sol-card-head">
        <span>Solicitud ${item.solicitud}</span>
        <span class="badge ${badgeClass}">${item.estado}</span>
      </div>
      <div class="sol-card-meta">
        Pedido: <strong>${item.pedidoCliente || '—'}</strong>${item.lineaPedidoCliente ? ' · Línea ' + item.lineaPedidoCliente : ''} · Artículo: <strong>${item.articulo || '—'}</strong><br>
        ${item.descripcionArticulo || 'Sin descripción'}<br>
        Solicitada: ${item.cantidadSolicitada} · Completada: ${item.cantidadCompletada} · Pendiente: ${item.cantidadPendiente}<br>
        ${item.observaciones ? 'Obs.: ' + item.observaciones + '<br>' : ''}
        Procedencia: ${item.ubicacion || '—'}
      </div>
    </div>`;
  }

  window.renderSolicitudCard = renderWarehouseCard;

  function getWarehouseReportContext() {
    return {plan:APP.solicitudesPlanAlmacen,control:APP.solicitudesControlAlmacen,legacy:APP.solicitudesAlmacen,lineItems:APP.lineItems,files:[APP.importFiles.solicitudesPlan,APP.importFiles.solicitudesControl,APP.solicitudesFileName],author:getCalendarNoteAuthor()};
  }

  window.getWarehouseExecutiveContext = function (scope) {
    if (!hasPermission('solicitudesAlmacen', 'ver')) throw new Error('Tu perfil no puede consultar las solicitudes a almacén.');
    return safeClone({...getWarehouseReportContext(),mode:scope==='all'?'programadas':APP.solicitudesVista||'programadas',search:scope==='all'?'':text(document.getElementById('solSearch')?.value)});
  };

  function getWarehouseRequestAmount(item) {
    return getCommercialLineAmount(item);
  }

  function getWarehouseRowsForView(mode) {
    return TMSWarehouseReportDomain.rows({...getWarehouseReportContext(),mode}).map(item=>({...item,montoProgramado:getWarehouseRequestAmount(item)}));
  }

  function renderWarehouseProgrammedCard(item, showReason) {
    const badgeClass = item.estadoVista === 'Completada' ? 'badge-ok' : item.estadoVista === 'Parcial' ? 'badge-warn' : 'badge-pend';
    return `<div class="sol-card" style="${item.estadoVista !== 'Completada' ? 'border-left:3px solid #f59e0b;' : ''}">
      <div class="sol-card-head"><span>Solicitud ${escapeHtml(item.solicitud || '—')}</span><span class="badge ${badgeClass}">${escapeHtml(item.estadoVista)}</span></div>
      <div class="sol-card-meta">
        Pedido: <strong>${escapeHtml(item.pedidoCliente || '—')}</strong>${item.lineaPedidoCliente ? ' · Línea ' + escapeHtml(item.lineaPedidoCliente) : ''} · Artículo: <strong>${escapeHtml(item.articulo || '—')}</strong><br>
        ${escapeHtml(item.descripcionArticulo || 'Sin descripción')}<br>
        Solicitada: ${num(item.cantidadSolicitada)} · Completada: ${num(item.cantidadCompletada)} · Pendiente: ${num(item.cantidadPendiente)} · Monto: ${formatMonto(item.montoProgramado)}<br>
        En calendario: <strong>${escapeHtml(item.fechaProgramada)}</strong> · Archivo: ${escapeHtml(item.tipoSolicitudArchivo || '—')}
        ${showReason ? `<div style="margin-top:8px;"><label style="display:block;font-size:11px;font-weight:800;color:var(--muted);margin-bottom:4px;">Motivo de no preparación</label><input class="form-control" value="${escapeHtml(item.motivoNoPreparada || '')}" placeholder="Ej. falta stock, documento pendiente, no liberada..." onchange="actualizarMotivoSolicitud('${jsString(item.solicitud)}','${jsString(item.pedidoCliente)}','${jsString(item.articulo)}','${jsString(item.codigo)}',this.value)"></div>` : ''}
      </div>
    </div>`;
  }

  function renderWarehouseGroupedByDate(rows, mode) {
    const search = text((document.getElementById('solSearch') || {}).value).toLowerCase();
    const filtered = rows.filter(item => {
      if (!search) return true;
      return [item.codigo, item.clienteNombreVista, item.solicitud, item.pedidoCliente, item.articulo, item.descripcionArticulo]
        .some(value => text(value).toLowerCase().includes(search));
    });
    if (!filtered.length) return '<div class="empty-state"><div class="empty-icon">🔍</div><p>Sin resultados para esta vista.</p></div>';
    const byDate = new Map();
    filtered.forEach(item => {
      const date = item.fechaProgramada || 'Sin fecha';
      if (!byDate.has(date)) byDate.set(date, new Map());
      const clients = byDate.get(date);
      const code = item.codigo || 'sin-codigo';
      if (!clients.has(code)) clients.set(code, []);
      clients.get(code).push(item);
    });
    return [...byDate.entries()].sort((a, b) => fechaToDate(a[0]) - fechaToDate(b[0])).map(([date, clients]) => {
      const allItems = [...clients.values()].flat();
      const amount = allItems.reduce((sum, item) => sum + num(item.montoProgramado), 0);
      return `<div class="card" style="margin-bottom:14px;">
        <div class="card-title" style="display:flex;justify-content:space-between;gap:10px;align-items:center;"><span>Entrega: ${escapeHtml(date)}</span><span class="badge badge-pend">${new Set(allItems.map(item=>JSON.stringify([item.codigo,item.solicitud]))).size} solicitudes · ${allItems.length} líneas · ${formatMonto(amount)}</span></div>
        ${[...clients.entries()].sort((a, b) => text(a[1][0].clienteNombreVista).localeCompare(text(b[1][0].clienteNombreVista))).map(([code, items]) => {
          const clientAmount = items.reduce((sum, item) => sum + num(item.montoProgramado), 0);
          return `<details style="margin-bottom:10px;" open><summary style="cursor:pointer;font-weight:800;color:var(--primary);margin-bottom:8px;">${escapeHtml(items[0].clienteNombreVista)} · ${escapeHtml(code)} · ${new Set(items.map(item=>item.solicitud)).size} solicitudes · ${items.length} líneas · ${formatMonto(clientAmount)}</summary>${items.map(item => renderWarehouseProgrammedCard(item, mode === 'pendientes')).join('')}</details>`;
        }).join('')}
      </div>`;
    }).join('');
  }

  function buildWarehouseThursdaySummary(rows) {
    const pending = rows.filter(item => item.estadoVista !== 'Completada');
    if (!pending.length) return 'Resumen jueves: no hay solicitudes pendientes de preparar.';
    const withoutReason = pending.filter(item => !text(item.motivoNoPreparada)).length;
    return `Resumen jueves: ${pending.length} líneas pendientes de preparar. ${withoutReason} sin motivo registrado.`;
  }

  window.actualizarMotivoSolicitud = function actualizarMotivoSolicitud(solicitud, pedidoCliente, articulo, codigo, value) {
    if (!hasPermission('solicitudesAlmacen', 'editar')) return alert('Tu rol no puede editar solicitudes.');
    const apply = item => {
      if (text(item.solicitud) === text(solicitud) && text(item.pedidoCliente) === text(pedidoCliente) && text(item.articulo) === text(articulo) && text(item.codigo) === text(codigo)) item.motivoNoPreparada = text(value);
    };
    pushUndoState('actualizar motivo solicitud');
    [...(APP.solicitudesAlmacen || []), ...(APP.solicitudesPlanAlmacen || []), ...(APP.solicitudesControlAlmacen || [])].forEach(apply);
    saveLocalSnapshot();
    scheduleAutoSave();
  };

  window.cambiarVistaSolicitudes = function cambiarVistaSolicitudes(mode) {
    APP.solicitudesVista = mode || 'programadas';
    renderSolicitudesAlmacen();
  };

  window.renderSolicitudCard = renderWarehouseCard;

  window.renderSolicitudesAlmacen = function renderSolicitudesAlmacenV2() {
    const cont = document.getElementById('solicitudesContainer');
    const resumen = document.getElementById('solicitudesResumen');
    if (!cont || !resumen) return;
    const baseRows = getWarehouseRowsForView('programadas');
    window.TMSWarehouseReports?.refresh();
    resumen.textContent = APP.solicitudesLoaded ? `${new Set(baseRows.map(row=>JSON.stringify([row.codigo,row.solicitud]))).size} solicitudes · ${baseRows.length} líneas` : 'Sin archivo';
    if (!APP.solicitudesLoaded || !baseRows.length) {
      cont.innerHTML = '<div class="empty-state"><div class="empty-icon">📦</div><p>No hay solicitudes registradas.</p></div>';
      return;
    }
    const mode = APP.solicitudesVista || 'programadas';
    const planRows = getWarehouseRowsForView('programadas');
    const pendingRows = planRows.filter(item => item.estadoVista !== 'Completada');
    const completedRows = getWarehouseRowsForView('completadas').filter(item => item.estadoVista === 'Completada');
    const rowsByMode = { programadas: planRows, pendientes: pendingRows, completadas: completedRows };
    const activeRows = rowsByMode[mode] || planRows;
    const totalAmount = activeRows.reduce((sum, item) => sum + num(item.montoProgramado), 0);
    cont.innerHTML = `
      <div class="card" style="border-left:4px solid var(--secondary);margin-bottom:14px;">
        <div class="card-title">Solicitudes programadas</div>
        <div style="font-size:12px;color:var(--muted);line-height:1.45;margin-bottom:10px;">Agrupadas por la fecha de entrega definida en Calendario. Usa pendientes para registrar por qué no se prepararon antes del resumen de jueves.</div>
        <div class="view-toolbar" style="gap:8px;">
          <button class="filter-btn ${mode === 'programadas' ? 'active' : ''}" onclick="cambiarVistaSolicitudes('programadas')">Todas las solicitudes</button>
          <button class="filter-btn ${mode === 'pendientes' ? 'active' : ''}" onclick="cambiarVistaSolicitudes('pendientes')">Pendientes de preparar</button>
          <button class="filter-btn ${mode === 'completadas' ? 'active' : ''}" onclick="cambiarVistaSolicitudes('completadas')">Completadas</button>
          <span class="badge badge-c1">${new Set(activeRows.map(item=>JSON.stringify([item.codigo,item.solicitud]))).size} solicitudes · ${activeRows.length} líneas</span>
          <span class="badge badge-ok">${formatMonto(totalAmount)}</span>
        </div>
        <div class="import-report" style="margin-top:8px;">${escapeHtml(buildWarehouseThursdaySummary(pendingRows))}</div>
      </div>
      ${renderWarehouseGroupedByDate(activeRows, mode)}
    `;
  };

  window.renderAlmacen = function renderAlmacenV2() {
    const cont = document.getElementById('almContainer');
    if (!cont) return;
    const search = text((document.getElementById('almSearch') || {}).value).toLowerCase();
    const list = APP.clientes.filter(item => {
      if (!search) return true;
      return [item.codigo, item.nombre, item.zona].some(value => text(value).toLowerCase().includes(search));
    });
    document.getElementById('ak1').textContent = APP.lineItems.length;
    document.getElementById('ak2').textContent = APP.lineItems.filter(item => item.camionAsignado === 'CAMION 1').length;
    document.getElementById('ak3').textContent = APP.lineItems.filter(item => item.camionAsignado === 'CAMION 2').length;
    const nextDate = [...new Set(APP.lineItems.map(item => item.fechaPlanificada).filter(Boolean))].sort((a, b) => fechaToDate(a) - fechaToDate(b))[0];
    document.getElementById('ak4').textContent = nextDate ? fechaLabel(nextDate) : '—';
    document.getElementById('ak4b').textContent = nextDate || '';
    if (!list.length) {
      cont.innerHTML = '<div class="empty-state"><div class="empty-icon">🏭</div><p>Sin datos cargados todavía.</p></div>';
      return;
    }
    const byDate = {};
    APP.lineItems.forEach(item => {
      const key = item.fechaPlanificada || 'Sin fecha';
      if (!byDate[key]) byDate[key] = [];
      byDate[key].push(item);
    });
    cont.innerHTML = Object.keys(byDate).sort((a, b) => fechaToDate(a) - fechaToDate(b)).map(date => {
      const items = byDate[date];
      return `<div style="margin-bottom:18px;">
        <div style="background:var(--primary);color:#fff;padding:8px 12px;border-radius:8px;font-weight:700;margin-bottom:10px;">📅 ${date}</div>
        ${getTruckOptions().map(camion => {
          const truckItems = items.filter(item => item.camionAsignado === camion);
          if (!truckItems.length) return '';
          return `<div class="card">
            <div class="card-title">${getTruckLabel(camion)} · ${truckItems.length} líneas</div>
            ${truckItems.map(item => {
              const solicitudes = APP.solicitudesAlmacen.filter(sol => sol.codigo === item.clienteId);
              return `<div class="ruta-item">
                <div style="display:flex;justify-content:space-between;gap:12px;">
                  <div>
                    <div class="ruta-item-name">${item.clienteNombre} · Pedido ${item.pedidoCliente || '—'}</div>
                    <div class="ruta-item-detail">${item.articulo || 'Sin artículo'} · ${item.descripcionArticulo || 'Sin descripción'} · ${item.rutaNombre || 'Sin ruta'}</div>
                  </div>
                  <div style="text-align:right;">
                    <div class="badge ${getTruckBadgeClass(camion)}">${deriveItemStatus(item)}</div>
                    <div style="font-size:11px;color:var(--muted);margin-top:4px;">${solicitudes.length} solicitudes</div>
                  </div>
                </div>
              </div>`;
            }).join('')}
          </div>`;
        }).join('')}
      </div>`;
    }).join('');
  };

  function getCommercialWarehouseSource() {
    const source = APP.solicitudesPlanAlmacen.length ? APP.solicitudesPlanAlmacen : (APP.solicitudesAlmacen || []);
    const known = new Set(source.map(TMSDomain.orderKey));
    const missing = TMSDomain.latestOrders(APP).filter(line => !known.has(TMSDomain.orderKey(line))).map(line => ({
      ...line, codigo: line.clienteId, cliente: line.clienteNombre, auditWithoutWarehouse: true,
      fechaEnvio: line.fechaPlanificada || '', cantidadAlmacenSolicitada: 0, cantidadAlmacenProcesada: 0
    }));
    return [...source, ...missing];
  }

  function findOrderLineForWarehouseItem(item) {
    const targetKey = [
      item.pedidoCliente || '',
      item.lineaPedidoCliente || '',
      item.articulo || '',
      item.codigo || item.clienteId || ''
    ].map(normKey).join('|');
    const candidates = TMSDomain.latestOrders(APP);
    return candidates.find(line => {
      const lineKey = [
        line.pedidoCliente || '',
        line.lineaPedidoCliente || '',
        line.articulo || '',
        line.clienteId || ''
      ].map(normKey).join('|');
      return lineKey === targetKey;
    }) || null;
  }

  function getCommercialWarehouseQty(item) {
    if (item.auditWithoutWarehouse) return 0;
    const requested = num(item.cantidadAlmacenSolicitada !== undefined ? item.cantidadAlmacenSolicitada : item.cantidadSolicitada);
    const processed = num(item.cantidadAlmacenProcesada !== undefined ? item.cantidadAlmacenProcesada : item.cantidadCompletada);
    return requested > 0 ? requested : processed;
  }

  function getCommercialLineAmount(item) {
    const orderLine = item.clienteId ? item : findOrderLineForWarehouseItem(item);
    if (!orderLine) return 0;
    const orderQty = num(orderLine.cantidadSolicitada);
    const warehouseQty = getCommercialWarehouseQty(item);
    const amount = getOperationalAmount(orderLine);
    if (warehouseQty <= 0) return 0;
    if (orderQty > 0 && warehouseQty < orderQty) return amount * (warehouseQty / orderQty);
    return amount;
  }

  function getCommercialPlannedQty(item) {
    return getCommercialWarehouseQty(item);
  }

  function getCommercialDateRange() {
    const dates = getCommercialWarehouseSource().map(item => item.fechaEnvio || item.fechaLiberacion).filter(Boolean).sort((a, b) => fechaToDate(a) - fechaToDate(b));
    return { first: dates[0] || '', last: dates[dates.length - 1] || '' };
  }

  function getCommercialRouteOptions() {
    const warehouseRouteNames = getCommercialWarehouseSource().map(item => {
      const orderLine = item.clienteId ? item : findOrderLineForWarehouseItem(item);
      const cfg = getClienteConfigV2(item.codigo || item.clienteId, item.cliente || item.clienteNombre || '');
      return (orderLine && (orderLine.rutaNombre || orderLine.zona || orderLine.camionAsignado)) || cfg.rutaAsignada || cfg.camionPermitido || '';
    });
    return [...new Set([
      ...warehouseRouteNames,
      ...APP.lineItems.map(item => item.rutaNombre || item.zona),
      ...APP.planLineItems.map(item => item.rutaNombre || item.zona),
      ...APP.controlLineItems.map(item => item.rutaNombre || item.zona),
      ...APP.lineItems.map(item => item.camionAsignado),
      ...Object.values(APP.clienteConfig || {}).map(cfg => cfg.rutaAsignada),
      ...APP.routeConfigs.map(route => route.nombre || route.zona)
    ].filter(Boolean))].sort();
  }

  function syncCommercialRouteFilterOptions() {
    const select = document.getElementById('cfComRuta');
    if (!select) return;
    const current = select.value;
    const options = getCommercialRouteOptions();
    select.innerHTML = '<option value="">Todas las rutas/camiones</option>' + options.map(route => `<option value="${route}">${route}</option>`).join('');
    if (current && options.includes(current)) select.value = current;
  }

  function isoToFechaInput(value) {
    if (!value) return '';
    if (/^\d{4}-\d{2}-\d{2}$/.test(value)) return value;
    const d = fechaToDate(value);
    if (Number.isNaN(d.getTime())) return '';
    return d.toISOString().slice(0, 10);
  }

  function commercialFilterDateToDate(value) {
    if (!value) return null;
    if (/^\d{4}-\d{2}-\d{2}$/.test(value)) {
      const parts = value.split('-').map(Number);
      return new Date(parts[0], parts[1] - 1, parts[2]);
    }
    return fechaToDate(value);
  }

  function commercialRowsFromItems(items) {
    return items.map(item => {
      const orderLine = item.clienteId ? item : findOrderLineForWarehouseItem(item);
      const cfg = getClienteConfigV2(item.codigo || item.clienteId, item.cliente || item.clienteNombre || '');
      const warehouseQty = getCommercialWarehouseQty(item);
      const section = warehouseQty > 0 ? 'en_ruta' : 'no_considerado';
      const routeName = (orderLine && (orderLine.rutaNombre || orderLine.zona)) || cfg.rutaAsignada || '';
      const truckName = (orderLine && orderLine.camionAsignado) || cfg.camionPermitido || '';
      return {
        fecha: item.fechaEnvio || item.fechaLiberacion || (orderLine && orderLine.fechaPlanificada) || '',
        cliente: item.cliente || item.clienteNombre || '',
        codigoCliente: item.codigo || item.clienteId || '',
        ruta: routeName,
        camion: getTruckLabel(truckName || ''),
        pedido: item.pedidoCliente || '',
        referencia: item.articulo || '',
        descripcion: item.descripcionArticulo || '',
        solicitud: item.solicitud || item.solicitudAlmacen || '',
        cantidadPedida: orderLine ? num(orderLine.cantidadSolicitadaOriginal ?? orderLine.cantidadSolicitada) : num(item.cantidadSolicitadaOriginal || item.cantidadSolicitada),
        cantidadPlanificada: warehouseQty,
        cantidadFacturada: orderLine ? num(orderLine.cantidadFacturada) : num(item.cantidadCompletada),
        monto: getCommercialLineAmount(item),
        transitNote: orderLine ? TMSDomain.transitForLine(orderLine, APP.transitMaterials).note : '',
        pendingWithoutStock: orderLine ? TMSDomain.transitNeed(orderLine) : 0,
        estado: section === 'en_ruta' ? text(item.estado || item.estadoAlmacen || deriveItemStatus(item)) : 'No considerado en ruta',
        section
      };
    });
  }

  function renderCommercialRowsTable(rows, extraClass) {
    if (!rows.length) return '';
    return `<div class="commercial-table-wrap ${extraClass || ''}"><table class="commercial-detail-table">
      <thead><tr><th>Pedido</th><th>Solicitud</th><th>Ref.</th><th>Descripción</th><th>Pedida</th><th>En ruta</th><th>Fact.</th><th>Monto</th></tr></thead>
      <tbody>${rows.map(row => `<tr><td>${escapeHtml(row.pedido || '—')}</td><td>${escapeHtml(row.solicitud || '—')}</td><td>${escapeHtml(row.referencia || '—')}</td><td>${escapeHtml(row.descripcion || '—')}</td><td>${row.cantidadPedida}</td><td>${row.cantidadPlanificada}</td><td>${row.cantidadFacturada}</td><td>${formatMonto(row.monto)}</td></tr>`).join('')}</tbody>
    </table></div>${rows.filter(row => row.transitNote || row.pendingWithoutStock > 0).map(row => `<div class="commercial-transit-note"><strong>Pedido ${escapeHtml(row.pedido)} · ${escapeHtml(row.referencia)}</strong><p>${escapeHtml(row.transitNote || `${row.pendingWithoutStock} uds sin confirmar · Sin coincidencia de tránsito identificada`)}</p></div>`).join('')}`;
  }

  function getCommercialFilteredItems() {
    const clientFilter = text((document.getElementById('cfComCliente') || {}).value).toLowerCase();
    const quickDate = text((document.getElementById('cfcol_fecha') || {}).value);
    const dateStart = text((document.getElementById('cfComFechaInicio') || {}).value);
    const dateEnd = text((document.getElementById('cfComFechaFin') || {}).value);
    const routeFilter = text((document.getElementById('cfComRuta') || {}).value).toLowerCase();
    const stateFilter = text((document.getElementById('cfComEstado') || {}).value).toLowerCase();
    return getCommercialWarehouseSource().filter(item => {
      const orderLine = item.clienteId ? item : findOrderLineForWarehouseItem(item);
      const cfg = getClienteConfigV2(item.codigo || item.clienteId, item.cliente || item.clienteNombre || '');
      const itemDateText = item.fechaEnvio || item.fechaLiberacion || (orderLine && orderLine.fechaPlanificada) || '';
      const itemDate = fechaToDate(itemDateText || '');
      const routeName = (orderLine && (orderLine.rutaNombre || orderLine.zona || orderLine.camionAsignado)) || cfg.rutaAsignada || cfg.camionPermitido || '';
      const startDate = commercialFilterDateToDate(dateStart);
      const endDate = commercialFilterDateToDate(dateEnd);
      if (clientFilter && ![item.cliente || item.clienteNombre, item.codigo || item.clienteId, item.pedidoCliente, item.solicitud, item.articulo, item.descripcionArticulo].some(value => text(value).toLowerCase().includes(clientFilter))) return false;
      if (quickDate && !text(itemDateText).includes(quickDate)) return false;
      if (startDate && itemDate < startDate) return false;
      if (endDate && itemDate > endDate) return false;
      if (routeFilter && !text(routeName).toLowerCase().includes(routeFilter)) return false;
      const warehouseQty = getCommercialWarehouseQty(item);
      const commercialState = warehouseQty > 0 ? text(item.estado || item.estadoAlmacen || deriveItemStatus(item)) : 'No considerado en ruta';
      if (stateFilter && !commercialState.toLowerCase().includes(stateFilter)) return false;
      return true;
    }).sort((a, b) => fechaToDate(a.fechaEnvio || a.fechaLiberacion) - fechaToDate(b.fechaEnvio || b.fechaLiberacion) || text(a.cliente || a.clienteNombre).localeCompare(text(b.cliente || b.clienteNombre)) || text(a.pedidoCliente).localeCompare(text(b.pedidoCliente)));
  }

  function setCommercialFilterDates(start, end) {
    const startEl = document.getElementById('cfComFechaInicio');
    const endEl = document.getElementById('cfComFechaFin');
    if (startEl) startEl.value = isoToFechaInput(start);
    if (endEl) endEl.value = isoToFechaInput(end || start);
    renderComercial();
  }

  window.filtrarCom = function filtrarComV2(mode) {
    document.querySelectorAll('#comercial .filter-btn').forEach(btn => btn.classList.remove('active'));
    const active = document.getElementById('cf_' + mode);
    if (active) active.classList.add('active');
    const range = getCommercialDateRange();
    const dates = [...new Set(getCommercialWarehouseSource().map(item => item.fechaEnvio || item.fechaLiberacion).filter(Boolean))].sort((a, b) => fechaToDate(a) - fechaToDate(b));
    const routeEl = document.getElementById('cfComRuta');
    if (routeEl && !['c1', 'c2'].includes(mode)) routeEl.value = '';
    if (mode === 'todas') setCommercialFilterDates('', '');
    if (mode === 'sem1') setCommercialFilterDates(dates[0] || range.first, dates[Math.min(4, dates.length - 1)] || range.last);
    if (mode === 'sem2') setCommercialFilterDates(dates[5] || range.first, dates[Math.min(9, dates.length - 1)] || range.last);
    if (mode === 'sem3') setCommercialFilterDates(dates[10] || range.first, dates[Math.min(14, dates.length - 1)] || range.last);
    if (mode === 'c1' || mode === 'c2') {
      if (routeEl) routeEl.value = mode === 'c1' ? 'CAMION 1' : 'CAMION 2';
      renderComercial();
    }
  };

  window.limpiarFiltrosCom = function limpiarFiltrosComV2() {
    ['cfComCliente', 'cfComFechaInicio', 'cfComFechaFin', 'cfComRuta', 'cfComEstado', 'cfcol_fecha'].forEach(id => {
      const el = document.getElementById(id);
      if (el) el.value = '';
    });
    document.querySelectorAll('#comercial .filter-btn').forEach(btn => btn.classList.remove('active'));
    const all = document.getElementById('cf_todas');
    if (all) all.classList.add('active');
    renderComercial();
  };

  window.renderComercial = function renderComercialV2() {
    const mount = document.getElementById('comercialV2Mount');
    if (!mount) return;
    syncCommercialRouteFilterOptions();
    const items = getCommercialFilteredItems();
    const rows = commercialRowsFromItems(items);
    const deliveryRows = rows.filter(row => row.section === 'en_ruta');
    const totalMonto = deliveryRows.reduce((sum, row) => sum + row.monto, 0);
    const totalPlanificada = deliveryRows.reduce((sum, row) => sum + row.cantidadPlanificada, 0);
    const totalFacturada = deliveryRows.reduce((sum, row) => sum + row.cantidadFacturada, 0);
    const pedidos = new Set(rows.map(row => row.codigoCliente+'|'+row.pedido).filter(Boolean));

    const ck1 = document.getElementById('ck1');
    const ck2 = document.getElementById('ck2');
    const ck3 = document.getElementById('ck3');
    const ck4 = document.getElementById('ck4');
    if (ck1) ck1.textContent = new Set(rows.map(row => row.codigoCliente)).size;
    if (ck2) ck2.textContent = pedidos.size;
    if (ck3) ck3.textContent = totalPlanificada;
    if (ck4) ck4.textContent = formatMonto(totalMonto);

    if (!rows.length) {
      const message = APP.solicitudesLoaded
        ? 'No hay productos con cantidad solicitada al almacén para los filtros aplicados.'
        : 'Carga primero las solicitudes realizadas al almacén para construir la vista comercial.';
      mount.innerHTML = `<div class="empty-state"><div class="empty-icon">👔</div><p>${message}</p></div>`;
      return;
    }

    const byDate = {};
    rows.forEach(row => {
      const date = row.fecha || 'Sin fecha';
      if (!byDate[date]) byDate[date] = [];
      byDate[date].push(row);
    });

    mount.innerHTML = `
      <div id="comercialExportArea" class="commercial-calendar">
        ${Object.keys(byDate).sort((a, b) => fechaToDate(a) - fechaToDate(b)).map(date => {
          const dayRows = byDate[date];
          const dayMonto = dayRows.reduce((sum, row) => sum + row.monto, 0);
          const dayPedidos = new Set(dayRows.map(row => row.pedido).filter(Boolean)).size;
          const byClient = {};
          dayRows.forEach(row => {
            const key = row.codigoCliente + '|' + row.cliente;
            if (!byClient[key]) byClient[key] = [];
            byClient[key].push(row);
          });
          return `<section class="commercial-day">
            <div class="commercial-day-head">
              <div><strong>${date === 'Sin fecha' ? 'Pendiente de programar' : fechaLabel(date)}</strong><span>${escapeHtml(date)}</span></div>
              <div>${Object.keys(byClient).length} clientes · ${dayPedidos} pedidos · ${formatMonto(dayMonto)}</div>
            </div>
            <div class="commercial-client-grid">
              ${Object.keys(byClient).sort().map(key => {
                const clientRows = byClient[key];
                const routeRows = clientRows.filter(row => row.section === 'en_ruta');
                const excludedRows = clientRows.filter(row => row.section !== 'en_ruta');
                const visibleRows = routeRows.length ? routeRows : clientRows;
                const clientMonto = routeRows.reduce((sum, row) => sum + row.monto, 0);
                const clientPedidos = new Set(clientRows.map(row => row.pedido).filter(Boolean)).size;
                return `<article class="commercial-client-card">
                  <div class="commercial-client-head">
                    <div><strong>${visibleRows[0].cliente}</strong><span>${visibleRows[0].codigoCliente} · ${visibleRows[0].ruta || 'Sin ruta'} · ${visibleRows[0].camion || 'Sin camión'}</span></div>
                    <div>${clientPedidos} pedidos<br>${formatMonto(clientMonto)}</div>
                  </div>
                  ${routeRows.length ? `<div class="commercial-section-label">En ruta según solicitudes a almacén</div>${renderCommercialRowsTable(routeRows, '')}` : ''}
                  ${excludedRows.length ? `<div class="commercial-section-label muted">Pendiente de confirmar / sin solicitud de almacén</div>${renderCommercialRowsTable(excludedRows, 'commercial-muted-table')}` : ''}
                </article>`;
              }).join('')}
            </div>
          </section>`;
        }).join('')}
      </div>
    `;
  };

  window.exportarComercialExcel = function exportarComercialExcelV2() {
    const data = commercialRowsFromItems(getCommercialFilteredItems()).map(row => ({
      'Fecha entrega': row.fecha,
      'Cliente': row.cliente,
      'Código cliente': row.codigoCliente,
      'Ruta': row.ruta,
      'Camión': row.camion,
      'Pedido': row.pedido,
      'Referencia': row.referencia,
      'Descripción': row.descripcion,
      'Cantidad pedida': row.cantidadPedida,
      'Solicitud almacén': row.solicitud,
      'Cantidad planificada entrega': row.cantidadPlanificada,
      'Cantidad facturada': row.cantidadFacturada,
      'Monto': row.monto,
      'Estado': row.estado,
      'Pendiente sin stock': row.pendingWithoutStock,
      'Información de tránsito': row.transitNote,
      'Sección': row.section === 'en_ruta' ? 'En ruta' : 'No considerado en ruta'
    }));
    if (!data.length) {
      alert('No hay datos comerciales para exportar.');
      return;
    }
    const ws = XLSX.utils.json_to_sheet(data);
    ws['!cols'] = [
      { wch: 14 }, { wch: 28 }, { wch: 14 }, { wch: 18 }, { wch: 12 }, { wch: 12 },
      { wch: 14 }, { wch: 42 }, { wch: 14 }, { wch: 22 }, { wch: 16 }, { wch: 14 }, { wch: 12 }
    ];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Vista Comercial');
    XLSX.writeFile(wb, 'TMS Vista Comercial.xlsx');
  };

  window.exportarComercialPDF = async function exportarComercialPDFV2() {
    const area = document.getElementById('comercialExportArea');
    if (!area || !area.innerHTML.trim()) {
      alert('No hay vista comercial para exportar.');
      return;
    }
    let pdfTools;
    try {
      pdfTools = await ensurePdfTools();
    } catch (error) {
      console.error('Error cargando PDF comercial:', error);
      alert(error.message || 'La librería de PDF no está disponible en este momento.');
      return;
    }
    const wrapper = document.createElement('div');
    wrapper.className = 'commercial-pdf-stage';
    wrapper.innerHTML = `<div class="commercial-pdf-title"><strong>Vista Comercial</strong><span>${new Date().toLocaleDateString('es-DO')}</span></div>`;
    const clone = area.cloneNode(true);
    clone.classList.add('commercial-pdf-export');
    wrapper.appendChild(clone);
    document.body.appendChild(wrapper);
    try {
      await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
      const canvas = await pdfTools.html2canvas(wrapper, {
        scale: 2,
        useCORS: true,
        backgroundColor: '#ffffff',
        width: wrapper.scrollWidth,
        height: wrapper.scrollHeight,
        windowWidth: wrapper.scrollWidth,
        windowHeight: wrapper.scrollHeight,
        scrollX: 0,
        scrollY: 0
      });
      if (!canvasHasVisibleContent(canvas)) {
        throw new Error('La captura de la vista comercial salió vacía.');
      }
      const pdf = new pdfTools.JsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' });
      const pageW = pdf.internal.pageSize.getWidth();
      const pageH = pdf.internal.pageSize.getHeight();
      const margin = 8;
      const imgW = pageW - margin * 2;
      const imgH = canvas.height * imgW / canvas.width;
      const pageImgH = pageH - margin * 2;
      let remaining = imgH;
      let position = margin;
      pdf.addImage(canvas.toDataURL('image/jpeg', 0.95), 'JPEG', margin, position, imgW, imgH);
      remaining -= pageImgH;
      while (remaining > 0) {
        pdf.addPage('a4', 'portrait');
        position = margin - (imgH - remaining);
        pdf.addImage(canvas.toDataURL('image/jpeg', 0.95), 'JPEG', margin, position, imgW, imgH);
        remaining -= pageImgH;
      }
      downloadPdf(pdf, 'TMS Vista Comercial.pdf');
    } catch (error) {
      console.error('Error exportando vista comercial:', error);
      alert('No se pudo exportar la vista comercial: ' + error.message);
    } finally {
      wrapper.remove();
    }
  };

  function parseReceptionDays(raw) {
    const map = { '1': 1, '2': 2, '3': 3, '4': 4, '5': 5, '6': 6, sab: 6, sabado: 6, lun: 1, lunes: 1, mar: 2, martes: 2, mie: 3, miercoles: 3, miercoles: 3, mié: 3, jue: 4, jueves: 4, vie: 5, viernes: 5 };
    return text(raw).split(/[,;/]+/).map(part => map[normKey(part)]).filter(Boolean);
  }

  function clienteTieneConfigV2(codigo) {
    const cfg = getClienteConfigV2(codigo);
    return !!(cfg.rutaAsignada || cfg.contacto || cfg.observaciones || cfg.condicionesEspeciales || cfg.diasRecepcion.length || cfg.horarioAlmacen);
  }

  window.clienteTieneConfig = clienteTieneConfigV2;

  window.renderConfigClientes = function renderConfigClientesV2() {
    const list = document.getElementById('configClientList');
    const resumen = document.getElementById('configResumen');
    if (!list || !resumen) return;
    const search = text((document.getElementById('configSearch') || {}).value).toLowerCase();
    const baseClients = getRouteCatalogClients();
    const routeFilter = document.getElementById('configRouteFilter');
    const selectedRoute = routeFilter ? routeFilter.value : '';
    if (routeFilter) {
      routeFilter.innerHTML = '<option value="">Todas las rutas</option><option value="__unassigned__">Sin ruta asignada</option>' + getRouteAssignmentOptions().map(route => `<option value="${escapeHtml(route)}">${escapeHtml(route)}</option>`).join('');
      routeFilter.value = [...routeFilter.options].some(option => option.value === selectedRoute) ? selectedRoute : '';
    }
    const chosen = routeFilter ? routeFilter.value : '';
    const filtered = baseClients.filter(item => (!search || [item.codigo, item.nombre, item.razonSocial].some(value => text(value).toLowerCase().includes(search))) && (!chosen || (chosen === '__unassigned__' ? !item.cfg.rutaAsignada : item.cfg.rutaAsignada === chosen)));
    const unassigned = baseClients.filter(item => !item.cfg.rutaAsignada).length;
    resumen.textContent = `${filtered.length} clientes · ${unassigned} sin ruta`;
    if (!filtered.length) {
      list.innerHTML = '<div class="empty-state"><p>No hay clientes que coincidan con los filtros.</p></div>';
      document.getElementById('configEditor').innerHTML = '<div class="empty-state"><p>Elige otra ruta o cambia la búsqueda.</p></div>';
      renderConfigAuxSections();
      return;
    }
    if (!APP.configClienteSel || !filtered.some(item => item.codigo === APP.configClienteSel)) APP.configClienteSel = filtered[0].codigo;
    const pendingHelp = '<div class="config-help-note"><strong>Pendiente</strong> significa que falta guardar la configuración completa del cliente: ruta asignada, días de recepción y horario de almacén.</div>';
    const canAssign = hasPermission('configuracion', 'editar');
    const routes = getRouteAssignmentOptions();
    list.innerHTML = filtered.map(item => {
      const cfg = item.cfg;
      const route = text(cfg.rutaAsignada);
      return `<div class="config-client-row ${APP.configClienteSel === item.codigo ? 'active' : ''}">
        <button type="button" class="config-client-item" data-config-client="${escapeHtml(item.codigo)}" aria-pressed="${APP.configClienteSel === item.codigo}" title="${escapeHtml(item.nombre)} · ${escapeHtml(item.razonSocial || 'Razón social no disponible')} · ${escapeHtml(item.codigo)}">
          <strong>${escapeHtml(item.nombre)}</strong><span class="config-client-legal"> · ${escapeHtml(item.razonSocial || 'Razón social no disponible')}</span>
        </button>
        <label class="config-route-quick"><span>Ruta de ${escapeHtml(item.nombre)}</span><select class="form-control" data-config-route="${escapeHtml(item.codigo)}" ${canAssign ? '' : 'disabled'} aria-label="Ruta de ${escapeHtml(item.nombre)}"><option value="">Sin ruta</option>${routes.map(name => `<option value="${escapeHtml(name)}" ${route === name ? 'selected' : ''}>${escapeHtml(name)}</option>`).join('')}</select></label>
      </div>`;
    }).join('') + pendingHelp;
    list.onclick = event => {
      const button = event.target.closest('[data-config-client]');
      if (!button) return;
      seleccionarConfigCliente(button.dataset.configClient);
      if (window.matchMedia('(max-width: 900px)').matches) document.getElementById('configEditor')?.scrollIntoView({block:'start',behavior:'smooth'});
    };
    list.onchange = event => {
      const select = event.target.closest('[data-config-route]');
      if (!select) return;
      if (!hasPermission('configuracion', 'editar')) { renderConfigClientes(); return; }
      commitClienteRutaAssignment(select.dataset.configRoute, select.value, 'asignar ruta desde configuración');
    };
    renderConfigEditor();
    renderConfigAuxSections();
  };

  window.renderConfigEditor = function renderConfigEditorV2() {
    const editor = document.getElementById('configEditor');
    if (!editor) return;
    const client = getRouteCatalogClients().find(item => item.codigo === APP.configClienteSel) || null;
    if (!client) {
      editor.innerHTML = '<div class="empty-state"><div class="empty-icon">👈</div><p>Selecciona un cliente.</p></div>';
      return;
    }
    const cfg = getClienteConfigV2(client.codigo, client.nombre);
    const routeOptions = dedupeBy([
      ...APP.routeConfigs,
      { id: '', nombre: client.zona || inferRouteName(client.nombre, client.codigo), zona: client.zona || '', activa: true }
    ], item => item.nombre || item.zona);
    editor.innerHTML = `
      <div class="card-title" style="margin-bottom:4px;">${escapeHtml(client.nombre)}</div>
      <div class="config-editor-meta">${escapeHtml(client.codigo)} · ${escapeHtml(cfg.rutaAsignada || 'Sin ruta')}<br>Razón social: ${escapeHtml(client.razonSocial || 'No disponible')}</div>
      <div class="config-editor-fields"><div class="form-row"><label>Ruta / zona asignada</label>
        <select id="cfgRuta" class="form-control">
          <option value="">Sin asignar</option>
          ${routeOptions.map(route => `<option value="${route.nombre || route.zona}" ${cfg.rutaAsignada === (route.nombre || route.zona) ? 'selected' : ''}>${route.nombre || route.zona}</option>`).join('')}
        </select>
      </div>
      <div class="form-row"><label>Días de recepción</label><input id="cfgDias" class="form-control" value="${(cfg.diasRecepcion || []).join(',')}" placeholder="1,2,4,5 = Lun,Mar,Jue,Vie"></div>
      <div class="form-row"><label>Horario almacén</label><input id="cfgHorario" class="form-control" value="${escapeHtml(cfg.horarioAlmacen || '')}" placeholder="08:00 - 14:00"></div>
      <div class="form-row"><label>Contacto</label><input id="cfgContacto" class="form-control" value="${escapeHtml(cfg.contacto || '')}" placeholder="Nombre / teléfono / correo"></div>
      <div class="form-row"><label>Condiciones especiales</label><textarea id="cfgCondiciones" class="form-control" rows="2">${escapeHtml(cfg.condicionesEspeciales || '')}</textarea></div>
      <div class="form-row"><label>Observaciones</label><textarea id="cfgNota" class="form-control" rows="2">${escapeHtml(cfg.observaciones || '')}</textarea></div>
      </div><div class="config-editor-actions">
        <button class="btn btn-primary" onclick="guardarConfigCliente()">Guardar configuración</button>
        <button class="btn btn-outline" onclick="limpiarConfigCliente()">Limpiar</button>
      </div>
    `;
  };

  window.guardarConfigCliente = function guardarConfigClienteV2() {
    if (!hasPermission('configuracion', 'editar')) return;
    const codigo = APP.configClienteSel;
    if (!codigo) return;
    pushUndoState('guardar configuración de cliente');
    const client = getRouteCatalogClients().find(item => item.codigo === codigo) || { nombre: (APP.clienteConfig[codigo] || {}).nombreCliente || '' };
    const rutaAsignada = text(document.getElementById('cfgRuta').value);
    const diasRecepcion = text(document.getElementById('cfgDias').value).split(',').map(part => parseInt(part, 10)).filter(Boolean);
    APP.clienteConfig[codigo] = {
      ...getClienteConfigV2(codigo, client.nombre),
      codigoCliente: codigo,
      nombreCliente: client.nombre || '',
      rutaAsignada,
      diasRecepcion,
      horarioAlmacen: text(document.getElementById('cfgHorario').value),
      contacto: text(document.getElementById('cfgContacto').value),
      observaciones: text(document.getElementById('cfgNota').value),
      condicionesEspeciales: text(document.getElementById('cfgCondiciones').value),
      configuracionCompleta: !!(rutaAsignada && diasRecepcion.length && text(document.getElementById('cfgHorario').value))
    };
    if (rutaAsignada) ensureRouteConfig(rutaAsignada);
    applyClientRouteToLineItems(codigo, rutaAsignada);
    rebuildDerivedState();
    refreshRouteCostHistoryFromSchedule();
    renderConfigClientes();
    renderRouteCatalog();
    renderCalendario();
    renderRutas();
    renderComercial();
    scheduleAutoSave();
  };

  window.limpiarConfigCliente = function limpiarConfigClienteV2() {
    if (!hasPermission('configuracion', 'editar')) return;
    if (!APP.configClienteSel) return;
    pushUndoState('limpiar configuración de cliente');
    const code = APP.configClienteSel;
    applyClientRouteToLineItems(code, '');
    delete APP.clienteConfig[code];
    rebuildDerivedState();
    renderConfigClientes();
    renderRouteCatalog();
    renderCalendario();
    renderRutas();
    renderComercial();
    scheduleAutoSave();
  };

  window.recalcularPlanConConfig = function recalcularPlanConConfigV2() {
    if (!APP.planLineItems.length) {
      alert('Importa una planificación semanal antes de recalcular.');
      return;
    }
    pushUndoState('recalcular plan con configuración');
    APP.lineItems = APP.planLineItems.map(item => ({ ...item }));
    schedulePlanItems(APP.lineItems, APP.planFecha || fechaToStr(new Date()));
    rebuildDerivedState();
    actualizarDashboard();
    renderCalendario();
    renderRutas();
    renderComercial();
    renderConfigClientes();
    scheduleAutoSave();
  };

  window.exportarConfigClientes = function exportarConfigClientesV2() {
    const rows = Object.values(APP.clienteConfig).map(cfg => ({
      'Código cliente': cfg.codigoCliente || cfg.codigo,
      'Cliente': cfg.nombreCliente || '',
      'Ruta': cfg.rutaAsignada || '',
      'Días de recepción': (cfg.diasRecepcion || []).join(','),
      'Horario almacén': cfg.horarioAlmacen || '',
      'Contacto': cfg.contacto || '',
      'Observaciones': cfg.observaciones || '',
      'Condiciones especiales': cfg.condicionesEspeciales || ''
    }));
    if (!rows.length) return alert('No hay configuraciones para exportar.');
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Configuracion');
    XLSX.writeFile(wb, 'TMS Configuracion.xlsx');
  };

  window.importarConfigClientes = function importarConfigClientesV2(file) {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = function (event) {
      try {
        let rows = [];
        if (file.name.toLowerCase().endsWith('.json')) {
          const parsed = JSON.parse(event.target.result);
          rows = Array.isArray(parsed) ? parsed : Object.values(parsed);
        } else {
          const wb = XLSX.read(new Uint8Array(event.target.result), { type: 'array', cellDates: true });
          rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: '' });
        }
        let created = 0;
        let updated = 0;
        const errors = [];
        pushUndoState('importar configuración de clientes');
        rows.forEach((row, index) => {
          const codigo = text(pickField(row, ['Código cliente', 'Codigo cliente', 'Código', 'Codigo']));
          if (!codigo) {
            errors.push(index + 1);
            return;
          }
          const exists = !!APP.clienteConfig[codigo];
          APP.clienteConfig[codigo] = {
            ...getClienteConfigV2(codigo, text(pickField(row, ['Cliente', 'Nombre cliente']))),
            codigoCliente: codigo,
            nombreCliente: text(pickField(row, ['Cliente', 'Nombre cliente'])),
            rutaAsignada: text(pickField(row, ['Ruta', 'Zona'])),
            diasRecepcion: parseReceptionDays(pickField(row, ['Días de recepción', 'Dias de recepcion'])),
            horarioAlmacen: text(pickField(row, ['Horario almacén', 'Horario almacen'])),
            contacto: text(pickField(row, ['Contacto'])),
            observaciones: text(pickField(row, ['Observaciones'])),
            condicionesEspeciales: text(pickField(row, ['Condiciones especiales'])),
            configuracionCompleta: true
          };
          APP.clienteConfig[codigo].configuracionCompleta = !!(
            APP.clienteConfig[codigo].rutaAsignada &&
            (APP.clienteConfig[codigo].diasRecepcion || []).length &&
            text(APP.clienteConfig[codigo].horarioAlmacen)
          );
          if (APP.clienteConfig[codigo].rutaAsignada) ensureRouteConfig(APP.clienteConfig[codigo].rutaAsignada);
          applyClientRouteToLineItems(codigo, APP.clienteConfig[codigo].rutaAsignada);
          if (exists) updated += 1;
          else created += 1;
        });
        rebuildDerivedState();
        renderConfigClientes();
        renderRouteCatalog();
        renderCalendario();
        renderRutas();
        renderComercial();
        alert(`Importación completada.\nNuevos: ${created}\nActualizados: ${updated}\nFilas con error: ${errors.length}`);
        scheduleAutoSave();
      } catch (error) {
        console.error('Error importando configuración:', error);
        alert('No se pudo importar la configuración: ' + error.message);
      }
    };
    if (file.name.toLowerCase().endsWith('.json')) reader.readAsText(file);
    else reader.readAsArrayBuffer(file);
  };

  const accessUi = { tab: 'users', search: '', role: '', status: '' };

  function accessAccountStatus(profile) {
    const account = getProfileAccountMeta(profile);
    if (profile.activo === false) return { key: 'inactive', label: 'Inactivo' };
    if (account.authNeedsConfirmation) return { key: 'pending', label: 'Confirmar correo' };
    if (account.passwordChangeRequired) return { key: 'pending', label: 'Cambiar contraseña' };
    return { key: 'active', label: 'Activo' };
  }

  function renderAccessSettings(roleOptions) {
    const profiles = APP.userProfiles || [], admin = isAdminUser(), disabled = admin ? '' : 'disabled';
    const pending = profiles.filter(profile => accessAccountStatus(profile).key === 'pending').length;
    const active = profiles.filter(profile => accessAccountStatus(profile).key === 'active').length;
    return `<section id="accessSettings" class="card access-settings" aria-labelledby="accessTitle">
      <header class="access-heading"><div><p class="access-eyebrow">ADMINISTRACIÓN</p><h2 id="accessTitle">Equipo y accesos</h2><p>Gestiona tu equipo y lo que puede hacer cada rol.</p></div><span class="access-admin-tag">${admin ? 'Administración de accesos' : 'Consulta de accesos'}</span></header>
      <dl class="access-overview"><div><dt>Usuarios</dt><dd>${profiles.length}</dd></div><div><dt>Accesos activos</dt><dd>${active}</dd></div><div><dt>Acción pendiente</dt><dd>${pending}</dd></div><div><dt>Roles</dt><dd>${roleOptions.length}</dd></div></dl>
      <div class="access-tabs" role="tablist" aria-label="Administración de accesos"><button id="accessUsersTab" type="button" role="tab" aria-controls="accessUsersPanel" aria-selected="${accessUi.tab === 'users'}" tabindex="${accessUi.tab === 'users' ? 0 : -1}" onclick="cambiarPestanaAccesos('users')" onkeydown="navegarPestanasAccesos(event)">Usuarios <span>${profiles.length}</span></button><button id="accessRolesTab" type="button" role="tab" aria-controls="accessRolesPanel" aria-selected="${accessUi.tab === 'roles'}" tabindex="${accessUi.tab === 'roles' ? 0 : -1}" onclick="cambiarPestanaAccesos('roles')" onkeydown="navegarPestanasAccesos(event)">Roles y permisos <span>${roleOptions.length}</span></button></div>
      <div id="accessUsersPanel" role="tabpanel" aria-labelledby="accessUsersTab" ${accessUi.tab !== 'users' ? 'hidden' : ''}>
        <div class="access-section-head"><div><h3>Directorio de usuarios</h3><p>Busca una persona o filtra por rol y estado.</p></div><button type="button" class="btn btn-primary" onclick="abrirAltaUsuario()" ${disabled}>+ Nuevo usuario</button></div>
        <details id="accessCreateUser" class="access-create"><summary>Crear acceso de usuario</summary><div class="access-create-body"><div class="access-form-grid">
          <label>Nombre completo<input id="userNameInput" class="form-control" placeholder="Nombre y apellido" autocomplete="off" ${disabled}></label>
          <label>Correo electrónico<input id="userEmailInput" class="form-control" type="email" placeholder="nombre@empresa.com" autocomplete="off" ${disabled}></label>
          <label>Contraseña temporal<span class="password-field-wrap"><input id="userPasswordInput" class="form-control" type="password" minlength="6" placeholder="Mínimo 6 caracteres" autocomplete="new-password" ${disabled}><button type="button" class="btn btn-outline" aria-label="Mostrar contraseña temporal" aria-pressed="false" onclick="toggleUserPasswordVisibility()" ${disabled}>Ver</button></span></label>
          <label>Rol asignado<select id="userRoleInput" class="form-control" ${disabled}>${roleOptions.map(role => `<option value="${escapeHtml(role)}" ${role === 'Solo lectura' ? 'selected' : ''}>${escapeHtml(role)}</option>`).join('')}</select></label>
        </div><div class="access-form-footer"><p>El usuario deberá cambiar la contraseña temporal al entrar.</p><button class="btn btn-primary" onclick="crearUsuarioPerfil()" ${disabled}>Crear usuario</button></div></div></details>
        <div class="access-filters"><label class="access-search">Buscar usuario<input id="accessUserSearch" class="form-control" type="search" placeholder="Nombre o correo" value="${escapeHtml(accessUi.search)}" oninput="filtrarUsuariosAccesos()"></label><label>Rol<select id="accessFilterRole" class="form-control" onchange="filtrarUsuariosAccesos()"><option value="">Todos</option>${roleOptions.map(role => `<option value="${escapeHtml(role)}" ${role === accessUi.role ? 'selected' : ''}>${escapeHtml(role)}</option>`).join('')}</select></label><label>Estado<select id="accessFilterStatus" class="form-control" onchange="filtrarUsuariosAccesos()"><option value="">Todos</option>${[['active','Activo'],['pending','Pendiente'],['inactive','Inactivo']].map(([key,label]) => `<option value="${key}" ${key === accessUi.status ? 'selected' : ''}>${label}</option>`).join('')}</select></label></div>
        <p id="accessResultCount" class="access-result-count" role="status"></p><div class="access-user-grid">${profiles.map((profile,index) => {
          const status = accessAccountStatus(profile), perms = getPermissionsForRole(profile.rol), modules = Object.entries(MODULE_LABELS).filter(([key]) => perms[key] && (perms[key].ver || perms[key].editar || perms[key].importar));
          const initials = text(profile.nombre || profile.email || '?').split(/\s+/).slice(0,2).map(word => word[0]).join('').toUpperCase();
          return `<article class="access-user" data-user-index="${index}" data-user-search="${escapeHtml((profile.nombre + ' ' + profile.email).toLocaleLowerCase('es'))}" data-user-role="${escapeHtml(profile.rol)}" data-user-status="${status.key}"><header><span class="access-avatar" aria-hidden="true">${escapeHtml(initials)}</span><div><h4>${escapeHtml(profile.nombre || 'Sin nombre')}</h4><p>${escapeHtml(profile.email || 'Sin correo')}</p></div><span class="access-status access-status-${status.key}">${status.label}</span></header><div class="access-user-meta"><span class="access-role-tag">${escapeHtml(profile.rol)}</span><span>${profile.rol === 'Admin' ? 'Acceso total' : modules.length + ' módulos habilitados'}</span></div><details class="access-user-permissions"><summary>Ver permisos del rol</summary><ul>${modules.map(([key,label]) => `<li><span>${escapeHtml(label)}</span><strong>${perms[key].importar ? 'Importar' : perms[key].editar ? 'Editar' : 'Ver'}</strong></li>`).join('') || '<li>Sin módulos habilitados</li>'}</ul></details><footer>${profile.rol === 'Admin' ? '<span class="access-protected">Cuenta administradora</span>' : `<button type="button" class="btn btn-outline" onclick="enviarResetPasswordUsuario(${index})" ${disabled}>Restablecer contraseña</button><button type="button" class="btn btn-outline access-delete" aria-label="Eliminar usuario ${escapeHtml(profile.nombre)}" onclick="eliminarUsuarioPerfil(${index})" ${disabled}>Eliminar</button>`}</footer></article>`;
        }).join('')}</div><div id="accessNoResults" class="access-empty" hidden><strong>No encontramos usuarios</strong><p>Prueba otro nombre, correo o filtro.</p><button class="btn btn-outline" onclick="limpiarFiltrosAccesos()">Limpiar filtros</button></div>
      </div>
      <div id="accessRolesPanel" role="tabpanel" aria-labelledby="accessRolesTab" ${accessUi.tab !== 'roles' ? 'hidden' : ''}>
        <div class="access-section-head"><div><h3>Permisos por rol</h3><p>Define los módulos y acciones disponibles para cada perfil.</p></div><button class="btn btn-primary" onclick="guardarPermisosRol()" ${disabled}>Guardar permisos</button></div>
        <div class="access-role-controls"><label>Rol a configurar<select id="rolePermissionSelect" class="form-control" onchange="seleccionarRolPermisos(this.value)">${roleOptions.map(role => `<option value="${escapeHtml(role)}" ${role === APP.selectedRolePermission ? 'selected' : ''}>${escapeHtml(role)}</option>`).join('')}</select></label><p id="accessRoleAssignment">${profiles.filter(profile => profile.rol === APP.selectedRolePermission).length} usuarios con este rol</p><details class="access-new-role"><summary>Crear rol</summary><div><label>Nombre del rol<input id="newRoleNameInput" class="form-control" placeholder="Ej. Supervisor" ${disabled}></label><button class="btn btn-outline" onclick="agregarRolPermisos()" ${disabled}>Crear rol</button></div></details></div>
        <p class="access-permission-help">Ver permite consultar. Editar permite modificar. Importar permite cargar archivos.</p>
        <div class="access-matrix-wrap"><table class="data-table role-permission-table access-matrix"><caption class="sr-only">Permisos del rol seleccionado por módulo</caption><thead><tr><th scope="col">Módulo</th><th scope="col">Ver</th><th scope="col">Editar</th><th scope="col" aria-label="Importar archivos">Cargar</th></tr></thead><tbody id="accessRoleMatrix">${renderRolePermissionRows(APP.selectedRolePermission)}</tbody></table></div>
        <footer class="access-role-footer"><p class="access-permission-help">Los cambios se aplican a todos los usuarios de este rol al guardar. Admin mantiene acceso total al sistema.</p><button class="btn btn-primary" onclick="guardarPermisosRol()" ${disabled}>Guardar cambios del rol</button></footer>
      </div>
    </section>`;
  }

  window.cambiarPestanaAccesos = function (tab) {
    accessUi.tab = tab === 'roles' ? 'roles' : 'users';
    [['users','Users'],['roles','Roles']].forEach(([key,id]) => {
      const selected = key === accessUi.tab, button = document.getElementById('access'+id+'Tab');
      button.setAttribute('aria-selected',String(selected)); button.tabIndex = selected ? 0 : -1;
      document.getElementById('access'+id+'Panel').hidden = !selected;
    });
  };
  window.navegarPestanasAccesos = function (event) {
    if (!['ArrowLeft','ArrowRight','Home','End'].includes(event.key)) return;
    event.preventDefault(); const tab = event.key === 'Home' ? 'users' : event.key === 'End' ? 'roles' : accessUi.tab === 'users' ? 'roles' : 'users';
    cambiarPestanaAccesos(tab); document.getElementById(tab === 'users' ? 'accessUsersTab' : 'accessRolesTab').focus();
  };
  window.abrirAltaUsuario = function () {
    const form = document.getElementById('accessCreateUser'); form.open = true; form.scrollIntoView({block:'nearest',behavior:'smooth'}); document.getElementById('userNameInput').focus();
  };
  window.filtrarUsuariosAccesos = function () {
    const search = document.getElementById('accessUserSearch'); if (!search) return;
    accessUi.search = search.value; accessUi.role = document.getElementById('accessFilterRole').value; accessUi.status = document.getElementById('accessFilterStatus').value;
    let count = 0; document.querySelectorAll('#accessSettings [data-user-index]').forEach(card => {
      const match = normKey(card.dataset.userSearch).includes(normKey(accessUi.search)) && (!accessUi.role || card.dataset.userRole === accessUi.role) && (!accessUi.status || card.dataset.userStatus === accessUi.status);
      card.hidden = !match; if (match) count++;
    });
    document.getElementById('accessResultCount').textContent = count + ' de ' + APP.userProfiles.length + ' usuarios';
    document.getElementById('accessNoResults').hidden = count > 0;
  };
  window.limpiarFiltrosAccesos = function () {
    ['accessUserSearch','accessFilterRole','accessFilterStatus'].forEach(id => { document.getElementById(id).value = ''; }); filtrarUsuariosAccesos();
  };

  function renderConfigAuxSections() {
    const mount = document.getElementById('configExtrasMount');
    if (!mount) return;
    const days = [
      { value: 1, label: 'Lun' },
      { value: 2, label: 'Mar' },
      { value: 3, label: 'Mié' },
      { value: 4, label: 'Jue' },
      { value: 5, label: 'Vie' },
      { value: 6, label: 'Sáb' }
    ];
    ensureRolePermissions();
    const roleOptions = Object.keys(APP.rolePermissions);
    if (!APP.selectedRolePermission || !APP.rolePermissions[APP.selectedRolePermission]) {
      APP.selectedRolePermission = roleOptions[0] || 'Solo lectura';
    }
    mount.innerHTML = `
      <div class="card" style="margin-top:16px;">
        <div class="view-toolbar" style="justify-content:space-between;">
          <div class="card-title" style="margin-bottom:0;">Catálogo de rutas y costos</div>
          <button class="btn btn-primary btn-sm" onclick="guardarConfigRutas()">Guardar cambios de rutas</button>
        </div>
        <div class="config-help-note" style="margin-bottom:12px;">Aquí se crean rutas, días de operación y costos. La asignación diaria de clientes a rutas se hace más rápido en la vista Rutas.</div>
        <div class="route-add-form">
          <input id="newRouteNameInput" class="form-control" placeholder="Nueva ruta / zona">
          <input id="newRouteCostInput" class="form-control" type="number" step="0.01" min="0" placeholder="Coste">
          <button class="btn btn-success btn-sm" onclick="agregarRutaConfig()">Agregar ruta</button>
        </div>
        <div class="table-wrap"><table class="data-table">
          <thead><tr><th>Nombre</th><th>Días operación</th><th>Coste</th><th>Activa</th><th>Observaciones</th></tr></thead>
          <tbody>${APP.routeConfigs.length ? APP.routeConfigs.map((route, index) => `<tr>
            <td><input class="form-control" id="routeName_${index}" value="${route.nombre || route.zona || ''}" style="min-width:150px;"></td>
            <td><div style="display:flex;gap:6px;flex-wrap:wrap;min-width:220px;">${days.map(day => `<label style="font-size:11px;display:flex;align-items:center;gap:3px;"><input type="checkbox" class="routeDay_${index}" value="${day.value}" ${(route.diasOperacion || []).includes(day.value) ? 'checked' : ''}>${day.label}</label>`).join('')}</div></td>
            <td><input class="form-control" id="routeCost_${index}" type="number" step="0.01" value="${route.costeRuta || 0}" style="min-width:95px;"></td>
            <td><input id="routeActive_${index}" type="checkbox" ${route.activa === false ? '' : 'checked'}></td>
            <td><input class="form-control" id="routeObs_${index}" value="${route.observaciones || ''}" style="min-width:180px;"></td>
          </tr>`).join('') : '<tr><td colspan="5">Sin rutas configuradas aún. Se crearán automáticamente al importar o asignar clientes.</td></tr>'}</tbody>
        </table></div>
      </div>
      ${renderAccessSettings(roleOptions)}
      <div class="card">
        <div class="card-title">Costes operativos</div>
        <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:12px;">
          <label class="form-row">Coste por solicitud de almacén
            <input id="warehouseCostInput" class="form-control" type="number" step="0.01" value="${APP.warehouseSettings.costoSolicitud || 0}">
          </label>
        </div>
        <div style="margin-top:10px;">
          <button class="btn btn-primary btn-sm" onclick="guardarCostesOperativos()">Guardar costes</button>
        </div>
      </div>
    `;
    filtrarUsuariosAccesos();
  }

  window.sincronizarPermisosPorRol = function sincronizarPermisosPorRol() {
    const role = text((document.getElementById('userRoleInput') || {}).value);
    return getPermissionsForRole(role);
  };


  window.toggleUserPasswordVisibility = function toggleUserPasswordVisibility() {
    const input = document.getElementById('userPasswordInput');
    if (!input) return;
    input.type = input.type === 'password' ? 'text' : 'password';
    const button = input.parentElement.querySelector('button');
    if (button) { const shown = input.type === 'text'; button.textContent = shown ? 'Ocultar' : 'Ver'; button.setAttribute('aria-pressed',String(shown)); button.setAttribute('aria-label',shown ? 'Ocultar contraseña temporal' : 'Mostrar contraseña temporal'); }
  };

  function renderRolePermissionRows(role) {
    const perms = getPermissionsForRole(role);
    return Object.entries(MODULE_LABELS).map(([module, label]) => {
      const actions = perms[module] || {};
      const canImport = module === 'importar' || module === 'configuracion' || module === 'packingMiami' || module === 'eur1' || module === 'fiscalXml';
      return `<tr>
        <th scope="row">${escapeHtml(label)}</th>
        <td><label class="access-check"><input type="checkbox" class="rolePerm" aria-label="Ver ${escapeHtml(label)}" data-module="${module}" data-action="ver" ${actions.ver ? 'checked' : ''} ${isAdminUser() ? '' : 'disabled'}><span aria-hidden="true"></span></label></td>
        <td>${module === 'auditoriaJamaica' ? '<span class="access-unavailable" aria-label="No aplica">—</span>' : `<label class="access-check"><input type="checkbox" class="rolePerm" aria-label="Editar ${escapeHtml(label)}" data-module="${module}" data-action="editar" ${actions.editar ? 'checked' : ''} ${isAdminUser() ? '' : 'disabled'}><span aria-hidden="true"></span></label>`}</td>
        <td>${canImport ? `<label class="access-check"><input type="checkbox" class="rolePerm" aria-label="Importar ${escapeHtml(label)}" data-module="${module}" data-action="importar" ${actions.importar ? 'checked' : ''} ${isAdminUser() ? '' : 'disabled'}><span aria-hidden="true"></span></label>` : '<span class="access-unavailable" aria-label="No aplica">—</span>'}</td>
      </tr>`;
    }).join('');
  }

  window.seleccionarRolPermisos = function seleccionarRolPermisos(role) {
    APP.selectedRolePermission = role;
    document.getElementById('accessRoleMatrix').innerHTML = renderRolePermissionRows(role);
    document.getElementById('accessRoleAssignment').textContent = APP.userProfiles.filter(profile => profile.rol === role).length + ' usuarios con este rol';
  };

  window.agregarRolPermisos = function agregarRolPermisos() {
    const input = document.getElementById('newRoleNameInput');
    const role = text(input && input.value);
    if (!role) return alert('Escribe el nombre del nuevo rol.');
    if (normKey(role) === 'operaciones') return alert('El rol Operaciones fue retirado. Elige otro nombre.');
    if (APP.rolePermissions[role]) return alert('Ese rol ya existe.');
    pushUndoState('crear rol');
    APP.rolePermissions[role] = buildPermissions('read_only', role);
    APP.selectedRolePermission = role;
    renderConfigAuxSections();
    scheduleAutoSave();
  };

  window.guardarPermisosRol = function guardarPermisosRol() {
    if (!requireAdminUser('Guardar permisos')) return;
    const role = text((document.getElementById('rolePermissionSelect') || {}).value) || APP.selectedRolePermission;
    if (!role) return;
    pushUndoState('guardar permisos de rol');
    const perms = {};
    Object.keys(MODULE_LABELS).forEach(module => {
      perms[module] = { ver: false, editar: false, importar: false };
    });
    document.querySelectorAll('.rolePerm').forEach(input => {
      const module = input.dataset.module;
      const action = input.dataset.action;
      if (!module || !action) return;
      perms[module][action] = !!input.checked;
    });
    Object.keys(perms).forEach(module => {
      if (perms[module].editar || perms[module].importar) perms[module].ver = true;
    });
    APP.rolePermissions[role] = normalizePermissions(perms);
    APP.userProfiles.forEach(profile => {
      if (profile.rol === role) profile.permisosPorModulo = getPermissionsForRole(role);
    });
    renderConfigAuxSections();
    scheduleAutoSave();
    alert('Permisos del rol actualizados.');
  };

  function summarizePermissions(perms) {
    const entries = Object.entries(perms || {}).filter(([module]) => MODULE_LABELS[module]);
    if (!entries.length) return 'Sin permisos definidos';
    const editable = entries.filter(([, actions]) => actions && (actions.editar || actions.importar)).map(([module]) => MODULE_LABELS[module] || module);
    if (editable.length === entries.length) return 'Ver y editar todo';
    if (!editable.length) return 'Solo lectura';
    return 'Edita: ' + editable.join(', ');
  }

  function renderPermissionChips(perms) {
    const entries = Object.entries(perms || {}).filter(([module]) => MODULE_LABELS[module]);
    if (!entries.length) return '<span class="permission-chip muted">Sin permisos</span>';
    return entries.map(([module, actions]) => {
      const label = MODULE_LABELS[module] || module;
      const canImport = !!(actions && actions.importar);
      const canEdit = !!(actions && actions.editar);
      const canView = !!(actions && actions.ver);
      const status = canImport ? 'Importa' : (canEdit ? 'Edita' : (canView ? 'Ver' : 'Sin acceso'));
      const cls = canImport || canEdit ? 'edit' : (canView ? 'view' : 'off');
      return `<span class="permission-chip ${cls}">${label}: ${status}</span>`;
    }).join('');
  }

  window.agregarRutaConfig = function agregarRutaConfig() {
    const nameInput = document.getElementById('newRouteNameInput');
    const costInput = document.getElementById('newRouteCostInput');
    const routeName = text(nameInput && nameInput.value);
    if (!routeName) return alert('Escribe el nombre de la ruta.');
    if (routeExistsByName(routeName)) return alert('Esa ruta ya existe en Configuración.');
    pushUndoState('agregar ruta');
    APP.routeConfigs.push({
      id: 'route-' + normKey(routeName),
      nombre: routeName,
      zona: routeName,
      diasOperacion: [],
      costeRuta: num(costInput && costInput.value),
      activa: true,
      observaciones: 'Creada manualmente'
    });
    if (nameInput) nameInput.value = '';
    if (costInput) costInput.value = '';
    renderConfigAuxSections();
    renderConfigEditor();
    initRouteFilterOptions();
    scheduleAutoSave();
  };

  window.guardarConfigRutas = function guardarConfigRutas() {
    pushUndoState('guardar configuración de rutas');
    APP.routeConfigs = APP.routeConfigs.map((route, index) => {
      const nombre = text((document.getElementById('routeName_' + index) || {}).value) || route.nombre || route.zona;
      const diasOperacion = [...document.querySelectorAll('.routeDay_' + index + ':checked')].map(input => parseInt(input.value, 10)).filter(Boolean);
      return {
        ...route,
        nombre,
        zona: nombre,
        diasOperacion,
        costeRuta: num((document.getElementById('routeCost_' + index) || {}).value),
        activa: !!((document.getElementById('routeActive_' + index) || {}).checked),
        observaciones: text((document.getElementById('routeObs_' + index) || {}).value)
      };
    });
    APP.lineItems.forEach(item => {
      const cfg = getClienteConfigV2(item.clienteId, item.clienteNombre);
      if (cfg.rutaAsignada) {
        item.rutaNombre = cfg.rutaAsignada;
        item.zona = cfg.rutaAsignada;
      }
    });
    rebuildDerivedState();
    renderConfigClientes();
    renderRouteCatalog();
    renderCalendario();
    renderRutas();
    scheduleAutoSave();
    alert('Rutas actualizadas. Si una ruta se usa fuera de sus días de operación, se marcará en rojo en el calendario.');
  };

  window.guardarCostesOperativos = function guardarCostesOperativos() {
    pushUndoState('guardar costes operativos');
    APP.warehouseSettings.costoSolicitud = num(document.getElementById('warehouseCostInput').value);
    registerSolicitudesSnapshot(APP.importFiles.solicitudes);
    scheduleAutoSave();
    renderConfigAuxSections();
  };

  function buildPermissions(scope, role) {
    const all = {
      importar: { ver: true, editar: true, importar: true },
      dashboard: { ver: true, editar: true },
      calendario: { ver: true, editar: true },
      reportes: { ver: true, editar: true },
      comercial: { ver: true, editar: true },
      rutas: { ver: true, editar: true },
      importaciones: { ver: true, editar: true, importar: true },
      materialesTransito: { ver: true, editar: true, importar: true },
      prioridades: { ver: role === 'Admin' || scope === 'full', editar: role === 'Admin' || scope === 'full', importar: false },
      incidenciasDespacho: { ver: role === 'Admin' || scope === 'full', editar: role === 'Admin' || scope === 'full', importar: false },
      configuracion: { ver: true, editar: true, importar: true },
      solicitudesAlmacen: { ver: true, editar: true },
      almacen: { ver: true, editar: true },
      inventario: { ver: true, editar: true, importar: true },
      auditoriaJamaica: { ver: true, editar: false, importar: false },
      packingMiami: { ver: true, editar: true, importar: true },
      eur1: { ver: true, editar: true, importar: true },
      fiscalXml: { ver: role === 'Admin', editar: role === 'Admin', importar: role === 'Admin' },
      showroom: { ver: true, editar: true, importar: true }
    };
    if (role === 'Admin' || scope === 'full') return all;
    if (scope === 'read_only') {
      return {
        importar: { ver: false, editar: false, importar: false },
        dashboard: { ver: true, editar: false, importar: false },
        calendario: { ver: true, editar: false, importar: false },
        reportes: { ver: true, editar: false, importar: false },
        comercial: { ver: true, editar: false, importar: false },
        rutas: { ver: false, editar: false, importar: false },
        importaciones: { ver: false, editar: false, importar: false },
        materialesTransito: { ver: false, editar: false, importar: false },
        prioridades: { ver: false, editar: false, importar: false },
        incidenciasDespacho: { ver: false, editar: false, importar: false },
        configuracion: { ver: false, editar: false, importar: false },
        solicitudesAlmacen: { ver: false, editar: false, importar: false },
        almacen: { ver: false, editar: false, importar: false }
      };
    }
    if (scope === 'commercial') {
      return {
        importar: { ver: false, editar: false, importar: false },
        dashboard: { ver: false, editar: false },
        calendario: { ver: false, editar: false },
        reportes: { ver: false, editar: false },
        comercial: { ver: true, editar: false },
        rutas: { ver: false, editar: false },
        importaciones: { ver: false, editar: false, importar: false },
        materialesTransito: { ver: false, editar: false, importar: false },
        prioridades: { ver: false, editar: false, importar: false },
        incidenciasDespacho: { ver: false, editar: false, importar: false },
        configuracion: { ver: false, editar: false, importar: false },
        solicitudesAlmacen: { ver: false, editar: false },
        almacen: { ver: false, editar: false }
      };
    }
    if (scope === 'warehouse') {
      return {
        importar: { ver: false, editar: false, importar: false },
        dashboard: { ver: true, editar: false },
        calendario: { ver: true, editar: false },
        reportes: { ver: true, editar: false },
        comercial: { ver: false, editar: false },
        rutas: { ver: false, editar: false },
        importaciones: { ver: false, editar: false, importar: false },
        materialesTransito: { ver: false, editar: false, importar: false },
        prioridades: { ver: false, editar: false, importar: false },
        incidenciasDespacho: { ver: false, editar: false, importar: false },
        configuracion: { ver: false, editar: false, importar: false },
        solicitudesAlmacen: { ver: true, editar: true },
        almacen: { ver: true, editar: true }
      };
    }
    return {
      importar: { ver: true, editar: true, importar: true },
      dashboard: { ver: true, editar: false },
      calendario: { ver: true, editar: true },
      reportes: { ver: true, editar: true },
      comercial: { ver: true, editar: false },
      rutas: { ver: true, editar: true },
      importaciones: { ver: true, editar: true, importar: true },
      materialesTransito: { ver: true, editar: true, importar: true },
      prioridades: { ver: false, editar: false, importar: false },
      incidenciasDespacho: { ver: false, editar: false, importar: false },
      configuracion: { ver: false, editar: false, importar: false },
      solicitudesAlmacen: { ver: true, editar: true },
      almacen: { ver: true, editar: true }
    };
  }

  async function createAuthUserForProfile(email, password, nombre, rol) {
    const client = getSupabaseClient();
    if (!client || !client.functions) {
      throw new Error('No hay función administrativa disponible para crear usuarios. Despliega supabase/functions/admin-create-user.');
    }
    const { data, error } = await client.functions.invoke('admin-create-user', {
      body: {
        email,
        password,
        nombre,
        rol,
        permisosPorModulo: getPermissionsForRole(rol)
      }
    });
    if (error) {
      let detail = error.message || String(error);
      const response = error.context || error.response;
      if (response && typeof response.clone === 'function') {
        try {
          const body = await response.clone().json();
          detail = body.error || body.message || detail;
        } catch (_) {
          try { detail = await response.clone().text() || detail; } catch (_) {}
        }
      }
      throw new Error(detail);
    }
    if (data && data.error) throw new Error(data.error);
    return {
      userId: (data && data.userId) || '',
      needsConfirmation: !!(data && data.needsConfirmation)
    };
  }

  window.crearUsuarioPerfil = async function crearUsuarioPerfil() {
    if (!requireAdminUser('Crear usuarios')) return;
    const nombre = text(document.getElementById('userNameInput').value);
    const email = text(document.getElementById('userEmailInput').value);
    const password = String((document.getElementById('userPasswordInput') || {}).value || '');
    const rol = text(document.getElementById('userRoleInput').value) || 'Solo lectura';
    if (!nombre || !email || !password) {
      alert('Completa nombre, email y contraseña para crear el usuario.');
      return;
    }
    if (!isValidLoginEmail(email)) {
      alert('Escribe un correo completo y válido. Ejemplo: usuario@hbyalvarez.com');
      return;
    }
    if (password.length < 6) {
      alert('La contraseña debe tener al menos 6 caracteres.');
      return;
    }
    if (APP.userProfiles.some(profile => text(profile.email).toLowerCase() === email.toLowerCase())) {
      alert('Ya existe un usuario con ese email.');
      return;
    }
    let authUserId = '';
    let authNeedsConfirmation = false;
    try {
      const authResult = await createAuthUserForProfile(email, password, nombre, rol);
      authUserId = authResult.userId || '';
      authNeedsConfirmation = !!authResult.needsConfirmation;
    } catch (error) {
      console.error('No se pudo crear el acceso del usuario:', error);
      alert('No se pudo crear el acceso real en Supabase Auth. No se guardó un perfil incompleto. Detalle: ' + (error.message || error));
      return;
    }
    pushUndoState('crear usuario');
    APP.userProfiles.push({
      userId: authUserId || 'user-' + Date.now(),
      authUserId,
      nombre,
      email,
      rol,
      permisosPorModulo: getPermissionsForRole(rol),
      passwordConfigured: !authNeedsConfirmation,
      authNeedsConfirmation,
      passwordChangeRequired: !authNeedsConfirmation,
      accountStatus: authNeedsConfirmation ? 'Pendiente de confirmar correo' : 'Contraseña temporal'
    });
    const passwordInput = document.getElementById('userPasswordInput');
    if (passwordInput) passwordInput.value = '';
    renderConfigAuxSections();
    scheduleAutoSave();
    alert(authNeedsConfirmation
      ? 'Usuario creado. Debe confirmar el correo antes de acceder con la contraseña temporal.'
      : 'Usuario creado. Al primer acceso tendrá que cambiar la contraseña temporal.');
  };

  window.enviarResetPasswordUsuario = async function enviarResetPasswordUsuario(index) {
    if (!requireAdminUser('Enviar reset de contraseña')) return;
    const profile = APP.userProfiles[index];
    if (!profile || !profile.email) return;
    const client = getSupabaseClient();
    if (!client || !client.auth) return alert('No hay conexión de autenticación disponible.');
    try {
      const { error } = await client.auth.resetPasswordForEmail(profile.email, {
        redirectTo: window.location.origin + window.location.pathname
      });
      if (error) throw error;
      alert('Se envió un correo de recuperación a ' + profile.email + '.');
    } catch (error) {
      console.error('No se pudo enviar recuperación:', error);
      alert('No se pudo enviar el correo de recuperación: ' + (error.message || error));
    }
  };

  window.eliminarUsuarioPerfil = function eliminarUsuarioPerfil(index) {
    if (!requireAdminUser('Eliminar usuarios')) return;
    const profile = APP.userProfiles[index];
    if (!profile || profile.rol === 'Admin') return;
    pushUndoState('eliminar usuario');
    APP.userProfiles.splice(index, 1);
    renderConfigAuxSections();
    scheduleAutoSave();
  };

  function buildRouteCostRowsFromSchedule(items) {
    const grouped = new Map();
    items.forEach(item => {
      const fecha = item.fechaPlanificada || '';
      const routeName = item.rutaNombre || item.zona || inferRouteName(item.clienteNombre, item.clienteId);
      const camion = item.camionAsignado || chooseTruckForItem(item);
      if (!fecha || !routeName) return;
      const key = [fecha, routeName, camion].join('|');
      if (!grouped.has(key)) grouped.set(key, { fecha, rutaNombre: routeName, camion, items: [] });
      grouped.get(key).items.push(item);
    });
    return [...grouped.values()].map(row => {
      const routeCfg = getRouteConfigByName(row.rutaNombre);
      const summary = calcProgressSummary(row.items);
      const evidence = getRouteEvidenceFromItems(row.items);
      const importePlanificado = row.items.reduce((sum, item) => sum + getOperationalAmount(item), 0);
      const importeReal = row.items.reduce((sum, item) => {
        const requested = item.cantidadSolicitada || 0;
        const deliveredRatio = requested > 0 ? Math.min((item.cantidadFacturada || 0) / requested, 1) : 0;
        return sum + getOperationalAmount(item) * deliveredRatio;
      }, 0);
      const coste = routeCfg ? num(routeCfg.costeRuta) : 0;
      return {
        fecha: row.fecha,
        rutaId: (routeCfg && routeCfg.id) || row.rutaNombre,
        rutaNombre: row.rutaNombre,
        camion: row.camion,
        coste,
        costePendienteConfig: !routeCfg || coste <= 0,
        costeAlerta: !routeCfg ? 'Ruta no existe en Configuración' : (coste <= 0 ? 'Coste de ruta en cero' : ''),
        fuenteControlDiario: APP.importFiles.control || '',
        pedidosAsociados: uniqueTexts(row.items.map(item => item.pedidoCliente)),
        cumplimiento: summary.pct,
        precintoDespacho: evidence.precintoDespacho,
        comentarioRuta: evidence.comentarioRuta,
        choferRuta: evidence.choferRuta,
        fotoCamion: evidence.fotoCamion,
        fotoCamionAdjunta: !!evidence.fotoCamion,
        fotoCamionNombre: evidence.fotoCamionNombre,
        importePlanificado,
        importeReal,
        diferencia: importePlanificado - importeReal
      };
    });
  }

  function getRouteEvidenceFromItems(items) {
    const first = (items || []).find(item => item.precintoDespacho || item.comentarioRuta || item.choferRuta || item.fotoCamion || item.fotoCamionNombre) || {};
    return {
      precintoDespacho: first.precintoDespacho || '',
      comentarioRuta: first.comentarioRuta || '',
      choferRuta: first.choferRuta || '',
      fotoCamion: first.fotoCamion || '',
      fotoCamionNombre: first.fotoCamionNombre || '',
      fechaCierreRuta: first.fechaCierreRuta || ''
    };
  }

  function normalizeRouteCostRow(row) {
    const routeCfg = getRouteConfigByName(row.rutaNombre || row.ruta || '') || null;
    const importePlanificado = num(row.importePlanificado);
    const importeReal = num(row.importeReal);
    const coste = row.coste !== undefined && row.coste !== null ? num(row.coste) : (routeCfg ? num(routeCfg.costeRuta) : 0);
    return {
      ...row,
      rutaId: (routeCfg && routeCfg.id) || row.rutaId || row.rutaNombre || '',
      camion: row.camion || '',
      coste,
      costePendienteConfig: !routeCfg || coste <= 0,
      costeAlerta: !routeCfg ? 'Ruta no existe en Configuración' : (coste <= 0 ? 'Coste de ruta en cero' : ''),
      importePlanificado,
      importeReal,
      diferencia: importePlanificado - importeReal
    };
  }

  function refreshRouteCostHistoryFromSchedule() {
    const rows = buildRouteCostRowsFromSchedule(APP.lineItems || []);
    const keys = new Set(rows.map(row => [row.fecha, row.rutaNombre, row.camion || ''].join('|')));
    const routeDateKeys = new Set(rows.map(row => [row.fecha, row.rutaNombre].join('|')));
    APP.routeCostHistory = [
      ...(APP.routeCostHistory || []).map(normalizeRouteCostRow).filter(row => {
        const exactKey = [row.fecha, row.rutaNombre, row.camion || ''].join('|');
        const legacyKey = [row.fecha, row.rutaNombre].join('|');
        return !keys.has(exactKey) && !routeDateKeys.has(legacyKey);
      }),
      ...rows
    ];
    return rows;
  }

  function buildWarehouseRowsForReport() {
    if (!(APP.solicitudesAlmacen || []).length) return APP.solicitudesHistory || [];
    return (APP.solicitudesAlmacen || []).map(item => ({
      fecha: item.fechaLiberacion || item.fechaEnvio || fechaToStr(new Date()),
      clienteId: item.codigo,
      clienteNombre: item.cliente,
      pedidoCliente: item.pedidoCliente || '',
      articulo: item.articulo || '',
      descripcionArticulo: item.descripcionArticulo || '',
      cantidadSolicitada: item.cantidadSolicitada || 0,
      cantidadSolicitadaOriginal: item.cantidadSolicitadaOriginal || item.cantidadSolicitada || 0,
      cantidadPendienteServir: item.cantidadPendienteServir || item.cantidadSolicitada || 0,
      cantidadPendienteSinStock: item.cantidadPendienteSinStock || 0,
      cantidadCompletada: item.cantidadCompletada || 0,
      cantidadPendiente: item.cantidadPendiente || 0,
      estado: item.estado || '',
      costeSolicitud: num(item.costeSolicitud || APP.warehouseSettings.costoSolicitud || 0),
      fuente: APP.importFiles.solicitudesControl || APP.importFiles.solicitudesPlan || APP.importFiles.solicitudes || '',
      tipo: item.tipoSolicitudArchivo || ''
    }));
  }

  function summarizeRouteCostIssues(rows) {
    const grouped = new Map();
    rows.forEach(row => {
      const key = [row.rutaNombre, row.costeAlerta].join('|');
      if (!grouped.has(key)) grouped.set(key, { ...row, fechas: [], count: 0 });
      const current = grouped.get(key);
      current.count += 1;
      current.fechas = uniqueTexts([...current.fechas, row.fecha]);
    });
    return [...grouped.values()];
  }

  window.generarReporte = function generarReporteV2() {
    const output = document.getElementById('reporteOutput');
    if (!output) return;
    const clientQuery = text((document.getElementById('repSearch') || {}).value).toLowerCase();
    const routeFilter = text((document.getElementById('repRouteFilter') || {}).value);
    const start = text((document.getElementById('repDateStart') || {}).value);
    const end = text((document.getElementById('repDateEnd') || {}).value);

    const items = APP.lineItems.filter(item => {
      if (clientQuery && ![item.clienteId, item.clienteNombre, item.pedidoCliente].some(value => text(value).toLowerCase().includes(clientQuery))) return false;
      if (routeFilter && text(item.rutaNombre || item.zona) !== routeFilter) return false;
      const date = item.fechaPlanificada ? fechaStrToISO(item.fechaPlanificada) : '';
      if (start && date && date < start) return false;
      if (end && date && date > end) return false;
      return true;
    });

    refreshRouteCostHistoryFromSchedule();
    const routeHistory = (APP.routeCostHistory || []).filter(row => {
      const iso = fechaStrToISO(row.fecha);
      if (routeFilter && row.rutaNombre !== routeFilter) return false;
      if (start && iso < start) return false;
      if (end && iso > end) return false;
      return true;
    });
    const warehouseHistory = buildWarehouseRowsForReport().filter(row => {
      const iso = fechaStrToISO(row.fecha);
      if (clientQuery && ![row.clienteId, row.clienteNombre].some(value => text(value).toLowerCase().includes(clientQuery))) return false;
      if (start && iso < start) return false;
      if (end && iso > end) return false;
      return true;
    });

    const progress = calcProgressSummary(items);
    const routeCostTotal = routeHistory.reduce((sum, row) => sum + num(row.coste), 0);
    const warehouseCostTotal = warehouseHistory.reduce((sum, row) => sum + num(row.costeSolicitud), 0);
    const routeCostIssues = summarizeRouteCostIssues(routeHistory.filter(row => row.costePendienteConfig));
    const routeEvidenceRows = routeHistory.filter(row => row.precintoDespacho || row.comentarioRuta || row.choferRuta || row.fotoCamion);
    const routeEvidenceByDate = routeEvidenceRows.reduce((map, row) => {
      if (!map.has(row.fecha)) map.set(row.fecha, []);
      map.get(row.fecha).push(row);
      return map;
    }, new Map());
    const warehouseSummary = {
      solicitudes: warehouseHistory.length,
      clientes: new Set(warehouseHistory.map(row => row.clienteId)).size,
      pendientes: warehouseHistory.reduce((sum, row) => sum + num(row.cantidadPendiente), 0),
      completadas: warehouseHistory.reduce((sum, row) => sum + num(row.cantidadCompletada), 0)
    };
    output.innerHTML = `
      <div class="card">
        <div class="card-title">Resumen operativo</div>
        <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:12px;">
          <div class="kpi-card"><div class="kpi-label">Clientes</div><div class="kpi-val">${new Set(items.map(item => item.clienteId)).size}</div></div>
          <div class="kpi-card"><div class="kpi-label">Pedidos / líneas</div><div class="kpi-val">${items.length}</div></div>
          <div class="kpi-card"><div class="kpi-label">% cumplimiento</div><div class="kpi-val">${progress.pct}%</div></div>
          <div class="kpi-card"><div class="kpi-label">Gasto rutas</div><div class="kpi-val">${formatMonto(routeCostTotal)}</div></div>
          <div class="kpi-card"><div class="kpi-label">Gasto almacén</div><div class="kpi-val">${formatMonto(warehouseCostTotal)}</div></div>
        </div>
      </div>
      ${routeCostIssues.length ? `<div class="card route-cost-alert">
        <div class="card-title">Rutas con coste pendiente</div>
        <div style="font-size:12px;color:var(--muted);line-height:1.45;margin-bottom:10px;">Si aparece <strong>BAVARO</strong>, normalmente significa que el sistema infirió esa ruta desde el nombre del cliente, pero no existe una ruta configurada con ese nombre exacto y coste. Asígnala en Configuración a la ruta correcta, por ejemplo PUNTA CANA / BAVARO, BARCELO- BAVARO o la que aplique.</div>
        <div class="route-cost-alert-list">
          ${routeCostIssues.map(row => `<div class="route-cost-alert-item">
            <strong>${row.rutaNombre}</strong>
            <span>${row.count} día(s): ${row.fechas.join(', ')} · ${row.costeAlerta}</span>
          </div>`).join('')}
        </div>
      </div>` : ''}
      ${routeEvidenceRows.length ? `<div class="card">
        <div class="card-title">Evidencias de despacho por día</div>
        <div class="route-evidence-report">
          ${[...routeEvidenceByDate.entries()].sort((a, b) => fechaToDate(a[0]) - fechaToDate(b[0])).map(([date, rows]) => `<div class="route-evidence-day">
            <div class="route-evidence-day-title"><strong>${fechaLabel(date)} ${date}</strong><span>${rows.length} evidencia(s)</span></div>
            <div class="route-evidence-grid">
              ${rows.map(row => `<div class="route-evidence-card">
                ${row.fotoCamion ? `<img src="${row.fotoCamion}" alt="Evidencia ${row.rutaNombre}">` : '<div class="route-evidence-placeholder">Sin foto</div>'}
                <div class="route-evidence-info">
                  <strong>${row.rutaNombre}</strong>
                  <span>${getTruckLabel(row.camion)} · Coste ${formatMonto(row.coste)}</span>
                  <span>Precinto: ${row.precintoDespacho || '—'}</span>
                  <span>Chofer/recibido: ${row.choferRuta || '—'}</span>
                  <span>${row.comentarioRuta || 'Sin observación'}</span>
                </div>
              </div>`).join('')}
            </div>
          </div>`).join('')}
        </div>
      </div>` : ''}
      <div class="card">
        <div class="card-title">Gasto teórico / real de rutas</div>
        <div style="font-size:12px;color:var(--muted);line-height:1.45;margin-bottom:10px;">Planificado usa el monto operativo: confirmado no entregado + entregado no facturado. Real estima la porción entregada usando ese mismo monto y el avance facturado por línea.</div>
        ${routeHistory.length ? `<div class="table-wrap"><table class="data-table">
          <thead><tr><th>Fecha</th><th>Ruta</th><th>Camión</th><th>Coste</th><th>Estado coste</th><th>Cumplimiento</th><th>Precinto</th><th>Chofer/recibido</th><th>Comentario</th><th>Foto</th><th>Planificado</th><th>Real</th><th>Diferencia</th></tr></thead>
          <tbody>${routeHistory.map(row => `<tr>
            <td>${row.fecha}</td>
            <td>${row.rutaNombre}</td>
            <td>${getTruckLabel(row.camion)}</td>
            <td>${formatMonto(row.coste)}</td>
            <td>${row.costePendienteConfig ? `<span class="badge badge-warn">${row.costeAlerta}</span>` : '<span class="badge badge-ok">Configurado</span>'}</td>
            <td>${row.cumplimiento}%</td>
            <td>${row.precintoDespacho || '—'}</td>
            <td>${row.choferRuta || '—'}</td>
            <td>${row.comentarioRuta || '—'}</td>
            <td>${row.fotoCamion ? `<img src="${row.fotoCamion}" alt="Foto ${row.rutaNombre}" class="route-evidence-thumb">` : (row.fotoCamionAdjunta ? (row.fotoCamionNombre || 'Adjunta') : '—')}</td>
            <td>${formatMonto(row.importePlanificado)}</td>
            <td>${formatMonto(row.importeReal)}</td>
            <td>${formatMonto(row.diferencia)}</td>
          </tr>`).join('')}</tbody>
        </table></div>` : '<div class="empty-state" style="padding:20px;"><p>No hay histórico de rutas para ese rango.</p></div>'}
      </div>
      <div class="card">
        <div class="card-title">Solicitudes a almacén por fecha de liberación</div>
        <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:10px;margin-bottom:12px;">
          <div class="kpi-card"><div class="kpi-label">Solicitudes / líneas</div><div class="kpi-val">${warehouseSummary.solicitudes}</div></div>
          <div class="kpi-card"><div class="kpi-label">Clientes</div><div class="kpi-val">${warehouseSummary.clientes}</div></div>
          <div class="kpi-card"><div class="kpi-label">Pendientes</div><div class="kpi-val">${warehouseSummary.pendientes}</div></div>
          <div class="kpi-card"><div class="kpi-label">Completadas</div><div class="kpi-val">${warehouseSummary.completadas}</div></div>
        </div>
        ${warehouseHistory.length ? `<div class="table-wrap"><table class="data-table">
          <thead><tr><th>Fecha liberación</th><th>Cliente</th><th>Artículo</th><th>Solicitada</th><th>Completada</th><th>Pendiente</th><th>Estado</th><th>Coste</th></tr></thead>
          <tbody>${warehouseHistory.map(row => `<tr>
            <td>${row.fecha}</td>
            <td>${row.clienteNombre || row.clienteId}</td>
            <td>${row.articulo || row.descripcionArticulo || '—'}</td>
            <td>${row.cantidadSolicitada}</td>
            <td>${row.cantidadCompletada}</td>
            <td>${row.cantidadPendiente}</td>
            <td>${row.estado}</td>
            <td>${formatMonto(row.costeSolicitud)}</td>
          </tr>`).join('')}</tbody>
        </table></div>` : '<div class="empty-state" style="padding:20px;"><p>No hay histórico de solicitudes para ese rango.</p></div>'}
      </div>
    `;
  };

  window.exportarReporteExcel = function exportarReporteExcelV2() {
    const wb = XLSX.utils.book_new();
    const wsRoutes = XLSX.utils.json_to_sheet((APP.routeCostHistory || []).map(row => ({
      Fecha: row.fecha,
      Ruta: row.rutaNombre,
      Camion: getTruckLabel(row.camion),
      Coste: row.coste,
      EstadoCoste: row.costeAlerta || 'Configurado',
      Cumplimiento: row.cumplimiento,
      Precinto: row.precintoDespacho || '',
      ChoferRecibidoPor: row.choferRuta || '',
      ComentarioRuta: row.comentarioRuta || '',
      FotoCamion: row.fotoCamionAdjunta ? (row.fotoCamionNombre || 'Adjunta') : '',
      Planificado: row.importePlanificado,
      Real: row.importeReal,
      Diferencia: row.diferencia
    })));
    const wsWarehouse = XLSX.utils.json_to_sheet(APP.solicitudesHistory);
    XLSX.utils.book_append_sheet(wb, wsRoutes, 'Rutas');
    XLSX.utils.book_append_sheet(wb, wsWarehouse, 'Almacen');
    XLSX.writeFile(wb, 'TMS Reportes.xlsx');
  };

  window.exportarSolicitudesAlmacenExcel = function exportarSolicitudesAlmacenExcelV2() {
    const rows = getWarehouseRowsForView(APP.solicitudesVista || 'programadas');
    if (!rows.length) return alert('No hay solicitudes para exportar.');
    const ws = XLSX.utils.json_to_sheet(rows.map(item => ({
      FechaProgramada: item.fechaProgramada,
      Codigo: item.codigo,
      Cliente: item.clienteNombreVista,
      Solicitud: item.solicitud,
      Pedido: item.pedidoCliente,
      Articulo: item.articulo,
      Descripcion: item.descripcionArticulo,
      Solicitada: item.cantidadSolicitada,
      Completada: item.cantidadCompletada,
      Pendiente: item.cantidadPendiente,
      Estado: item.estadoVista,
      Monto: item.montoProgramado,
      MotivoNoPreparada: item.motivoNoPreparada || ''
    })));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Solicitudes');
    XLSX.writeFile(wb, 'TMS Solicitudes Almacen.xlsx');
  };

  window.exportarExcelRutas = function exportarExcelRutasV2() {
    if (!APP.rutaFecha || !APP.rutas[APP.rutaFecha]) return alert('Selecciona una fecha para exportar.');
    const wb = XLSX.utils.book_new();
    const summaryRows = [];
    getTruckOptions().forEach(camion => {
      const sourceRows = APP.rutas[APP.rutaFecha][camion] || [];
      const rows = sourceRows.map(group => ({
        'Cliente': group.nombre,
        'Código': group.codigo,
        'Pedido': group.pedidoCliente,
        'Ruta': group.rutaNombre,
        'Líneas': group.items.length,
        'Solicitada': group.cantidadSolicitada,
        'Facturada': group.cantidadFacturada,
        'Pendiente': group.cantidadPendiente,
        'Precinto': group.precintoDespacho || '',
        'Chofer / recibido por': group.choferRuta || '',
        'Comentario cierre': group.comentarioRuta || '',
        'Foto camión': group.fotoCamionNombre || (group.fotoCamion ? 'Adjunta' : '')
      }));
      if (!rows.length) return;
      summaryRows.push({
        'Fecha': APP.rutaFecha,
        'Carril': getTruckLabel(camion),
        'Pedidos': sourceRows.length,
        'Líneas': sourceRows.reduce((sum, group) => sum + group.items.length, 0),
        'Pendiente': sourceRows.reduce((sum, group) => sum + (group.cantidadPendiente || 0), 0)
      });
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), camion.replace(/\s+/g, ''));
    });
    if (summaryRows.length) {
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(summaryRows), 'Resumen');
    }
    XLSX.writeFile(wb, 'TMS Rutas ' + APP.rutaFecha.replace(/\//g, '-') + '.xlsx');
  };

  window.exportarAlmacenExcel = function exportarAlmacenExcelV2() {
    const ws = XLSX.utils.json_to_sheet(APP.solicitudesHistory.length ? APP.solicitudesHistory : APP.solicitudesAlmacen);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Almacen');
    XLSX.writeFile(wb, 'TMS Almacen.xlsx');
  };

  window.exportarPlanVsRealExcel = function exportarPlanVsRealExcelV2() {
    const data = APP.lineItems.map(item => ({
      'Cliente': item.clienteNombre,
      'Pedido': item.pedidoCliente,
      'Línea': item.lineaPedidoCliente,
      'Artículo': item.articulo,
      'Solicitada': item.cantidadSolicitada,
      'Facturada': item.cantidadFacturada,
      'Pendiente': item.cantidadPendiente,
      'Estado': deriveItemStatus(item),
      'Fecha': item.fechaPlanificada,
      'Camión': item.camionAsignado
    }));
    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'PlanVsReal');
    XLSX.writeFile(wb, 'TMS Plan vs Real.xlsx');
  };

  // Shared with Hoy: keep exactly the same source, grouping and positive-only ranking as the Dashboard.
  function rankConfirmedUndeliveredClients(clients) {
    const byClient = new Map();
    clients.forEach(client => {
      const current = byClient.get(client.codigo) || { ...client, montoOperativo: 0 };
      current.montoOperativo += getClientConfirmedUndelivered(client);
      byClient.set(client.codigo, current);
    });
    return [...byClient.values()]
      .filter(client => client.montoOperativo > 0)
      .sort((a, b) => b.montoOperativo - a.montoOperativo)
      .slice(0, 10);
  }

  function readHoyDispatchAmounts(market) {
    // The RD Dashboard uses the RD operational snapshot; Jamaica has no comparable source.
    if (market !== 'DO' || ['JM','MX'].includes(window.TMSCountryContext?.get())) return { status: 'unsupported' };
    const profile = APP.currentUserProfile;
    if (!profile || profile.activo === false || profile.rol === 'Sin perfil' || !hasPermission('dashboard', 'ver')) {
      return { status: 'restricted' };
    }
    const badge = document.getElementById('tmsSyncBadge');
    if (badge?.textContent?.trim() !== 'Sincronizado' || !/^Versión compartida \d+$/.test(badge.title || '')) {
      return { status: 'notSynced' };
    }
    if (!APP.planLoaded && !APP.controlLoaded) return { status: 'noSource' };
    const rows = rankConfirmedUndeliveredClients(aggregateClientRows(TMSDomain.latestOrders(APP))).map(client => ({
      name: client.nombre || client.codigo || 'Cliente sin nombre',
      amount: formatMonto(client.montoOperativo)
    }));
    return { status: 'ready', rows };
  }

  const originalActualizarDashboard = window.actualizarDashboard;
  window.actualizarDashboard = function actualizarDashboardV2() {
    if (viewingMexico()) return;
    if (typeof originalActualizarDashboard === 'function') originalActualizarDashboard();
    const clients = aggregateClientRows(TMSDomain.latestOrders(APP));
    const confirmedTotal = clients.reduce((sum, client) => sum + getClientConfirmedUndelivered(client), 0);
    const deliveredPendingTotal = clients.reduce((sum, client) => sum + getClientDeliveredNotInvoiced(client), 0);
    const operationalTotal = clients.reduce((sum, client) => sum + getClientOperationalAmount(client), 0);
    const confirmedEl = document.getElementById('dashConfirmado');
    const pendingEl = document.getElementById('dashPendiente');
    const totalEl = document.getElementById('dashTotal');
    if (confirmedEl) confirmedEl.textContent = formatMonto(confirmedTotal);
    if (pendingEl) pendingEl.textContent = formatMonto(deliveredPendingTotal);
    if (totalEl) totalEl.textContent = formatMonto(operationalTotal);
    const clientsEl = document.getElementById('dashClientes');
    if (clientsEl) clientsEl.textContent = new Set(clients.map(client => client.codigo)).size;
    renderControlHistoryPanel();
    const topDiv = document.getElementById('dashTopClientes');
    if (topDiv) {
      const top10 = rankConfirmedUndeliveredClients(clients);      const max = top10[0] ? top10[0].montoOperativo : 1;
      topDiv.innerHTML = top10.length ? top10.map(client => {
        const pct = Math.max(2, Math.round(client.montoOperativo / max * 100));
        const camColor = client.camion === 'CAMION 1' ? 'var(--c1)' : client.camion === 'CAMION 2' ? 'var(--c2)' : 'var(--calmacen)';
        return `<div class="prog-row">
          <div class="prog-label" title="${client.nombre}">${client.nombre}</div>
          <div class="prog-bar-bg"><div class="prog-bar-fill" style="width:${pct}%;background:${camColor};"></div></div>
          <div class="prog-val">${formatMonto(client.montoOperativo)}</div>
        </div>`;
      }).join('') : '<div class="empty-state" style="padding:16px;"><p>Sin montos pendientes para mostrar.</p></div>';
    }
    const empty = !APP.lineItems.length;
    const dashContent = document.getElementById('dashContent');
    if (empty && dashContent) {
      dashContent.innerHTML = '<div class="empty-state"><div class="empty-icon">📊</div><p>No hay datos cargados todavía.</p></div>';
    }
    window.dispatchEvent(new Event('tms-dispatch-amounts-updated'));
  };


  async function enforcePasswordChangeIfNeeded() {
    const profile = APP.currentUserProfile;
    if (!profile || !getProfileAccountMeta(profile).passwordChangeRequired) return;
    const client = getSupabaseClient();
    if (!client || !client.auth) return;
    let nextPassword = '';
    let confirmPassword = '';
    while (true) {
      nextPassword = window.prompt('Debes cambiar tu contraseña temporal. Escribe una nueva contraseña de al menos 6 caracteres:') || '';
      if (!nextPassword) {
        await client.auth.signOut();
        alert('Debes cambiar la contraseña para acceder al sistema.');
        location.reload();
        return;
      }
      confirmPassword = window.prompt('Confirma la nueva contraseña:') || '';
      if (nextPassword.length < 6) alert('La contraseña debe tener al menos 6 caracteres.');
      else if (nextPassword !== confirmPassword) alert('Las contraseñas no coinciden.');
      else break;
    }
    const { error } = await client.auth.updateUser({ password: nextPassword });
    if (error) {
      alert('No se pudo cambiar la contraseña: ' + error.message);
      await client.auth.signOut();
      location.reload();
      return;
    }
    profile.passwordChangeRequired = false;
    profile.passwordConfigured = true;
    profile.authNeedsConfirmation = false;
    profile.accountStatus = 'Activo';
    alert('Contraseña actualizada. Ya puedes usar el sistema.');
    await window.guardarEnSupabase();
  }

  function buildCloudPayload() {
    const user = cloudUser;
    if (!user) return {};
    const adminCanManageUsers = isAdminUser();
    const canWriteImports = adminCanManageUsers || hasPermission('importar', 'editar') || hasPermission('importar', 'importar');
    const canWriteRoutes = adminCanManageUsers || hasPermission('rutas', 'editar');
    const canWriteConfig = adminCanManageUsers || hasPermission('configuracion', 'editar') || hasPermission('configuracion', 'importar');
    const canWriteWarehousePlan = adminCanManageUsers || canWriteImports || hasPermission('solicitudesAlmacen', 'editar');
    const canWriteWarehouseControl = adminCanManageUsers || canWriteImports || hasPermission('almacen', 'editar');
    const canWriteWarehouseHistory = adminCanManageUsers || hasPermission('solicitudesAlmacen', 'editar') || hasPermission('almacen', 'editar');
    const canWriteCalendarNotes = adminCanManageUsers || hasPermission('calendario', 'editar');
    const canWriteDispatchIncidents = adminCanManageUsers && hasPermission('incidenciasDespacho', 'editar');
    const canWriteTransitMaterials = adminCanManageUsers || hasPermission('materialesTransito', 'editar') || hasPermission('materialesTransito', 'importar');
    const canWriteAppState = adminCanManageUsers || canWriteImports || canWriteWarehousePlan || canWriteWarehouseControl || canWriteConfig || canWriteRoutes || canWriteCalendarNotes || canWriteDispatchIncidents || canWriteTransitMaterials;
    const settingsRows = [
      ...((adminCanManageUsers || canWriteWarehouseHistory) ? [{ clave: 'warehouse', valor: safeClone(APP.warehouseSettings || { costoSolicitud: 0 }) }] : []),
      ...(adminCanManageUsers ? [{ clave: 'role_permissions', valor: safeClone(APP.rolePermissions || buildDefaultRolePermissions()) }] : []),
      ...(canWriteAppState ? [{
        clave: 'app_state',
        valor: safeClone({
          planLoaded: !!APP.planLoaded,
          planFecha: APP.planFecha || null,
          controlLoaded: !!APP.controlLoaded,
          controlFecha: APP.controlFecha || null,
          solicitudesLoaded: !!APP.solicitudesLoaded,
          solicitudesFileName: APP.solicitudesFileName || '',
          camionExtraEnabled: !!APP.camionExtraEnabled,
          feriadosRD: APP.feriadosRD || [],
          importFiles: APP.importFiles || {},
          importShipments: APP.importShipments || [],
          transitMaterials: APP.transitMaterials || [],
          dailyPriorities: APP.dailyPriorities || [],
          prioritySpainTopics: APP.prioritySpainTopics || [],
          calendarNotes: APP.calendarNotes || [],
          dispatchIncidents: APP.dispatchIncidents || [],
          controlHistory: APP.controlHistory || [],
          costSettings: APP.costSettings || {},
          visualTheme: APP.visualTheme || 'light'
        })
      }] : [])
    ];

    const userRows = APP.userProfiles.map(profile => userProfileDbPayload(
      profile,
      text(profile.email).toLowerCase() === text(user.email).toLowerCase() ? user.id : null
    ));
    const currentUserProfileRow = APP.currentUserProfile && APP.currentUserProfile.email
      ? userProfileDbPayload(APP.currentUserProfile, user.id)
      : null;
    if (currentUserProfileRow && !adminCanManageUsers) {
      // Account-status updates must preserve server-owned identity and module
      // permissions, even when the global role template has since changed.
      currentUserProfileRow.permisos_por_modulo = {
        ...safeClone(APP.currentUserProfile.permisosPorModulo || {}),
        __account: currentUserProfileRow.permisos_por_modulo.__account
      };
    }

    const routeRows = APP.routeConfigs.map(route => {
      const payload = {
        nombre: route.nombre || route.zona || '',
        zona: route.zona || route.nombre || '',
        dias_operacion: route.diasOperacion || [],
        coste_ruta: num(route.costeRuta),
        activa: route.activa !== false,
        observaciones: route.observaciones || ''
      };
      if (isUuid(route.id)) payload.id = route.id;
      return payload;
    }).filter(route => route.nombre);

    const clientRows = Object.values(APP.clienteConfig || {}).map(cfg => ({
      codigo_cliente: cfg.codigoCliente || cfg.codigo || '',
      nombre_cliente: cfg.nombreCliente || '',
      ruta_asignada: cfg.rutaAsignada || '',
      dias_recepcion: cfg.diasRecepcion || [],
      horario_almacen: cfg.horarioAlmacen || '',
      contacto: cfg.contacto || '',
      observaciones: cfg.observaciones || '',
      condiciones_especiales: cfg.condicionesEspeciales || '',
      camion_permitido: cfg.camionPermitido || 'CUALQUIERA',
      configuracion_completa: !!cfg.configuracionCompleta,
      no_miercoles: !!cfg.noMiercoles,
      no_ultima_semana: !!cfg.noUltimaSemana
    })).filter(cfg => cfg.codigo_cliente);

    const orderRows = [
      ...buildOrderLineDbRows(APP.lineItems, 'current'),
      ...buildOrderLineDbRows(APP.planLineItems, 'plan'),
      ...buildOrderLineDbRows(APP.controlLineItems, 'control')
    ];

    const routeHistoryRows = APP.routeCostHistory.map(row => ({
      fecha: fechaStrToISO(row.fecha),
      ruta_id: isUuid(row.rutaId) ? row.rutaId : null,
      ruta_nombre: row.rutaNombre || '',
      camion: row.camion || '',
      coste: num(row.coste),
      fuente_control_diario: row.fuenteControlDiario || '',
      pedidos_asociados: safeClone(row.pedidosAsociados || []),
      cumplimiento: num(row.cumplimiento),
      importe_planificado: num(row.importePlanificado),
      importe_real: num(row.importeReal),
      diferencia: num(row.diferencia)
    })).filter(row => row.fecha && row.ruta_nombre);

    const warehousePlanRows = buildWarehousePlanDbRows(APP.solicitudesPlanAlmacen);
    const warehouseControlRows = buildWarehouseControlDbRows(APP.solicitudesControlAlmacen);
    const warehouseHistoryRows = APP.solicitudesHistory.map(row => ({
      fecha: fechaStrToISO(row.fecha),
      cliente_id: row.clienteId || '',
      cliente_nombre: row.clienteNombre || '',
      pedido_cliente: row.pedidoCliente || '',
      solicitud_id: row.solicitud || '',
      articulo: row.articulo || '',
      descripcion_articulo: row.descripcionArticulo || '',
      cantidad_solicitada: num(row.cantidadSolicitada),
      cantidad_completada: num(row.cantidadCompletada),
      cantidad_pendiente: num(row.cantidadPendiente),
      estado: row.estado || '',
      coste_solicitud: num(row.costeSolicitud),
      observaciones: row.observaciones || '',
      fuente: row.fuente || ''
    })).filter(row => row.fecha && row.cliente_id);


    return {
      ...(settingsRows.length ? {tms_settings:settingsRows} : {}),
      ...(adminCanManageUsers ? {tms_user_profiles:userRows} : (currentUserProfileRow ? {tms_user_profiles:[currentUserProfileRow]} : {})),
      ...((adminCanManageUsers || canWriteConfig || canWriteRoutes) ? {tms_route_configs:routeRows,tms_client_configs:clientRows} : {}),
      ...((adminCanManageUsers || canWriteImports || hasPermission('calendario','editar') || canWriteRoutes) ? {tms_order_lines:orderRows} : {}),
      ...((adminCanManageUsers || canWriteRoutes) ? {tms_route_cost_history:routeHistoryRows} : {}),
      ...(canWriteWarehousePlan ? {tms_warehouse_plan:warehousePlanRows} : {}),
      ...(canWriteWarehouseControl ? {tms_warehouse_control:warehouseControlRows} : {}),
      ...(canWriteWarehouseHistory ? {tms_warehouse_history:warehouseHistoryRows} : {})
    };
  }

  let businessConfigRequest = 0;
  async function refreshBusinessDefaults(user) {
    const request = ++businessConfigRequest;
    if (!user || !window.TMSDomain?.setBusinessDefaults) return;
    const allowed = isAdminUser() || hasPermission('dashboard','ver') || hasPermission('reportes','ver');
    if (!allowed) { TMSDomain.setBusinessDefaults(null); return; }
    try {
      const {data,error} = await getSupabaseClient().rpc('tms_business_defaults_read');
      if (request !== businessConfigRequest || cloudUser?.id !== user.id) return;
      if (error) throw error;
      TMSDomain.setBusinessDefaults(data);
    } catch (error) {
      if (request !== businessConfigRequest || cloudUser?.id !== user.id) return;
      TMSDomain.setBusinessDefaults(null);
      console.warn('Tarifas privadas no disponibles; no se imputarán importes sin confirmar.');
    }
  }
  function clearBusinessDefaults() {
    businessConfigRequest++;
    window.TMSDomain?.setBusinessDefaults?.(null);
  }

  // Do not overwrite existing route/vehicle mappings when the private rate
  // catalogue is unavailable. A failed read must not become an empty save.
  document.addEventListener('click',event=>{
    if(event.target.closest?.('[data-audit="save-tariffs"]') && !window.TMSDomain?.hasBusinessDefaults?.()){
      event.preventDefault();event.stopImmediatePropagation();
      alert('No se pudieron cargar las tarifas. Actualiza la sesión antes de guardar.');
    }
  },true);

  async function applyCloudSnapshot(snapshot) {
    const user = cloudUser;
    const tables = snapshot.tables;
    if (!tables) throw new Error('No se recibió una versión compartida completa.');
    const lineRows = tables.tms_order_lines || [];
    const clientConfigRows = tables.tms_client_configs || [];
    const routeConfigRows = tables.tms_route_configs || [];
    const routeCostRows = tables.tms_route_cost_history || [];
    const warehousePlanRows = tables.tms_warehouse_plan || [];
    const warehouseControlRows = tables.tms_warehouse_control || [];
    const warehouseHistoryRows = tables.tms_warehouse_history || [];
    const userProfileRows = tables.tms_user_profiles || [];
    const settingsRows = tables.tms_settings || [];
    APP.clienteConfig = {};
    clientConfigRows.forEach(row => {
      APP.clienteConfig[row.codigo_cliente] = {
        ...buildClientConfigDefault(row.codigo_cliente, row.nombre_cliente || ''),
        codigoCliente: row.codigo_cliente,
        nombreCliente: row.nombre_cliente || '',
        rutaAsignada: row.ruta_asignada || '',
        diasRecepcion: row.dias_recepcion || [],
        horarioAlmacen: row.horario_almacen || '',
        contacto: row.contacto || '',
        observaciones: row.observaciones || '',
        condicionesEspeciales: row.condiciones_especiales || '',
        camionPermitido: row.camion_permitido || 'CUALQUIERA',
        noMiercoles: !!row.no_miercoles,
        noUltimaSemana: !!row.no_ultima_semana,
        configuracionCompleta: !!row.configuracion_completa
      };
    });

    APP.routeConfigs = routeConfigRows.map(row => ({
      id: row.id,
      nombre: row.nombre,
      zona: row.zona || '',
      diasOperacion: row.dias_operacion || [],
      costeRuta: num(row.coste_ruta),
      activa: row.activa !== false,
      observaciones: row.observaciones || ''
    }));

    APP.userProfiles = userProfileRows.map(row => {
      const account = row.permisos_por_modulo && row.permisos_por_modulo.__account ? row.permisos_por_modulo.__account : {};
      return {
        userId: row.id,
        authUserId: row.auth_user_id || '',
        nombre: row.nombre,
        email: row.email,
        rol: row.rol,
        permisosPorModulo: row.permisos_por_modulo || buildPermissions('read_only', row.rol),
        activo: row.activo !== false,
        passwordChangeRequired: !!account.passwordChangeRequired,
        authNeedsConfirmation: !!account.authNeedsConfirmation,
        passwordConfigured: account.passwordConfigured !== false,
        accountStatus: account.accountStatus || ''
      };
    });

    APP.importShipments = []; APP.transitMaterials = []; APP.dailyPriorities = [];
    APP.prioritySpainTopics = []; APP.calendarNotes = []; APP.dispatchIncidents = [];
    APP.controlHistory = []; APP.costSettings = {};
    const settingsMap = Object.fromEntries(settingsRows.map(row => [row.clave, row.valor || {}]));
    APP.sapPendingSync = settingsMap.sap_pending_sync || null;
    APP.warehouseSettings = settingsMap.warehouse || { costoSolicitud: 0 };
    APP.rolePermissions = settingsMap.role_permissions || APP.rolePermissions || buildDefaultRolePermissions();
    ensureRolePermissions();
    if (settingsMap.app_state) {
      APP.planLoaded = !!settingsMap.app_state.planLoaded;
      APP.planFecha = settingsMap.app_state.planFecha || null;
      APP.controlLoaded = !!settingsMap.app_state.controlLoaded;
      APP.controlFecha = settingsMap.app_state.controlFecha || null;
      APP.solicitudesLoaded = !!settingsMap.app_state.solicitudesLoaded;
      APP.solicitudesFileName = settingsMap.app_state.solicitudesFileName || '';
      APP.camionExtraEnabled = !!settingsMap.app_state.camionExtraEnabled;
      APP.feriadosRD = settingsMap.app_state.feriadosRD || APP.feriadosRD;
      APP.importFiles = { ...APP.importFiles, ...(settingsMap.app_state.importFiles || {}) };
      APP.importShipments = Array.isArray(settingsMap.app_state.importShipments) ? settingsMap.app_state.importShipments : (APP.importShipments || []);
      APP.transitMaterials = Array.isArray(settingsMap.app_state.transitMaterials) ? settingsMap.app_state.transitMaterials : (APP.transitMaterials || []);
      APP.dailyPriorities = Array.isArray(settingsMap.app_state.dailyPriorities) ? settingsMap.app_state.dailyPriorities : (APP.dailyPriorities || []);
      APP.prioritySpainTopics = Array.isArray(settingsMap.app_state.prioritySpainTopics) ? settingsMap.app_state.prioritySpainTopics : (APP.prioritySpainTopics || []);
      APP.calendarNotes = Array.isArray(settingsMap.app_state.calendarNotes) ? settingsMap.app_state.calendarNotes : (APP.calendarNotes || []);
      APP.dispatchIncidents = Array.isArray(settingsMap.app_state.dispatchIncidents) ? settingsMap.app_state.dispatchIncidents : (APP.dispatchIncidents || []);
      APP.controlHistory = settingsMap.app_state.controlHistory || APP.controlHistory || [];
      APP.costSettings = settingsMap.app_state.costSettings || APP.costSettings || {};
      APP.visualTheme = normalizeVisualTheme(settingsMap.app_state.visualTheme || APP.visualTheme || localStorage.getItem(THEME_KEY));
      applyVisualTheme(APP.visualTheme, true);
    }

    const currentItems = [];
    const planItems = [];
    const controlItems = [];
    lineRows.forEach(row => {
      const item = mapDbOrderLine(row);
      const dataset = text((row.metadata || {}).dataset) || (row.fecha_control ? 'control' : 'current');
      if (dataset === 'plan') planItems.push(item);
      else if (dataset === 'control') controlItems.push(item);
      else currentItems.push(item);
    });

    APP.planLineItems = planItems;
    APP.controlLineItems = controlItems;
    const sapClosed = new Set((APP.sapPendingSync?.closedKeys || []).map(parts=>JSON.stringify(parts)));
    currentItems.forEach(item=>{if(item.archivedAt&&sapClosed.has(JSON.stringify([String(item.pedidoCliente),String(item.lineaPedidoCliente)])))item.sapPendingClosed=true;});
    APP.lineItems = currentItems.length ? currentItems : (planItems.length ? planItems.map(item => ({ ...item })) : []);
    APP.planLoaded = APP.planLoaded || APP.planLineItems.length > 0;
    APP.controlLoaded = APP.controlLoaded || APP.controlLineItems.length > 0;
    APP.planFecha = APP.planFecha || (APP.planLineItems[0] && APP.planLineItems[0].fechaPlanificada) || null;
    APP.controlFecha = APP.controlFecha || (APP.controlLineItems[0] && APP.controlLineItems[0].fechaControl) || null;

    APP.routeCostHistory = routeCostRows.map(row => ({
      fecha: isoToFechaStr(row.fecha),
      rutaId: row.ruta_id || '',
      rutaNombre: row.ruta_nombre || '',
      camion: row.camion || '',
      coste: num(row.coste),
      fuenteControlDiario: row.fuente_control_diario || '',
      pedidosAsociados: row.pedidos_asociados || [],
      cumplimiento: num(row.cumplimiento),
      importePlanificado: num(row.importe_planificado),
      importeReal: num(row.importe_real),
      diferencia: num(row.diferencia)
    }));

    APP.solicitudesPlanAlmacen = warehousePlanRows.map(mapDbWarehousePlan);
    APP.solicitudesControlAlmacen = warehouseControlRows.map(mapDbWarehouseControl);
    APP.solicitudesAlmacen = APP.solicitudesControlAlmacen.length ? APP.solicitudesControlAlmacen : APP.solicitudesPlanAlmacen;
    APP.solicitudesHistory = warehouseHistoryRows.map(row => ({
      fecha: isoToFechaStr(row.fecha),
      clienteId: row.cliente_id,
      clienteNombre: row.cliente_nombre || '',
      pedidoCliente: row.pedido_cliente || '',
      solicitud: row.solicitud_id || '',
      articulo: row.articulo || '',
      descripcionArticulo: row.descripcion_articulo || '',
      cantidadSolicitada: num(row.cantidad_solicitada),
      cantidadCompletada: num(row.cantidad_completada),
      cantidadPendiente: num(row.cantidad_pendiente),
      estado: row.estado || '',
      costeSolicitud: num(row.coste_solicitud),
      observaciones: row.observaciones || '',
      fuente: row.fuente || ''
    }));
    APP.solicitudesCompare = buildSolicitudesComparison();
    APP.solicitudesLoaded = APP.solicitudesLoaded || !!(APP.solicitudesPlanAlmacen.length || APP.solicitudesControlAlmacen.length);

    ensureAdminProfile();
    setCurrentUserProfileFromAuth(user, 'Sin perfil');
    await refreshBusinessDefaults(user);
    if (cloudUser?.id !== user?.id) return;

    rebuildDerivedState();
    updateSolicitudesImportStatus();
    actualizarEstadoBanner();
    // Only build the visible view. Other modules render when selected, so a
    // shared update stays current without blocking entry on hidden screens.
    if (typeof location !== 'undefined' && new URLSearchParams(location.search).has('modulo') && cloudSync?.getState().revision !== null) {
      const currentView = document.querySelector('.view.active')?.id;
      const renderers = {dashboard:actualizarDashboard,calendario:renderCalendario,rutas:renderRutas,comercial:renderComercial,configClientes:renderConfigClientes,solicitudesAlmacen:renderSolicitudesAlmacen,almacen:renderAlmacen,prioridades:renderPrioridades,materialesTransito:renderMaterialesTransito,incidenciasDespacho:renderIncidenciasDespacho};
      renderers[currentView]?.();
    }
    applyPermissionUi();
  }

  function hasUnsubmittedDraft() {
    for (const control of unsubmittedDrafts) if (!control.isConnected) unsubmittedDrafts.delete(control);
    return unsubmittedDrafts.size > 0;
  }

  function trackUnsubmittedDraft(event) {
    const control = event.target;
    if (!control || !control.matches || !control.matches('input,textarea,select')) return;
    // Bitácora uses its own draft guard and shared endpoint.
    if (control.closest('#tmsIncidentLogMount, [data-tms-mx-mount]') || control.id === 'calMesPicker' || control.matches('[data-calendar-scope-control]')) return;
    if ((!control.closest('#mainLayout') && !control.closest('#calendarDayNoteDialog, #transitEtaDialog, #transitNoteDialog')) || control.closest('#inventario, #showroom, [data-jm-transit]') || control.closest('#packingMiami, #auditoriaSistema, #eur1')) return;
    if (control.type === 'search' || control.id === 'tmsOperationCountry' || /search|filter|groupmode|^mobileModule|^rolePermissionSelect$|^prio(Date|PeriodFrom|PeriodTo)$|^(auditCost|incident|commercial|prio)(From|To)$/i.test(control.id || '') || control.classList.contains('search-input')) return;
    // Default to preserving editable controls, including id-less checkboxes,
    // file inputs and new forms added by other modules.
    unsubmittedDrafts.add(control);
    if (cloudSync) cloudSync.markDirty();
  }

  document.addEventListener('input',trackUnsubmittedDraft,true);
  document.addEventListener('change',trackUnsubmittedDraft,true);

  function captureFormDrafts() {
    return [...unsubmittedDrafts].filter(control => control.isConnected && control.type !== 'password').map(control => ({
      field:control.id,label:control.name || control.className || control.type,
      value:control.type === 'file' ? [...control.files].map(file=>file.name) : control.value,
      checked:control.type === 'checkbox' || control.type === 'radio' ? control.checked : undefined,
      ...(control.closest?.('#transitEtaDialog, #transitNoteDialog')?{transitInvoice:control.closest('#transitEtaDialog, #transitNoteDialog').dataset.invoice}:{})
    }));
  }

  function restoreFormDrafts(drafts) {
    (drafts || []).forEach(draft => {
      if(draft.field==='transitInvoiceEta'&&draft.transitInvoice)window.TMSTransitEtaEditor?.open(draft.transitInvoice,draft.value);
      if(draft.field==='transitInvoiceNote'&&draft.transitInvoice)window.TMSTransitNoteEditor?.open(draft.transitInvoice,draft.value);
      const control = draft.field && document.getElementById(draft.field);
      if (!control || control.type === 'file' || control.type === 'password') return;
      control.value = draft.value;
      if (draft.checked !== undefined) control.checked = draft.checked;
      unsubmittedDrafts.add(control);
    });
  }

  function downloadPendingChanges() {
    if (!cloudSync) return;
    const pending = cloudSync.exportPending();
    const blob = new Blob([JSON.stringify(pending,null,2)],{type:'application/json'});
    const link = document.createElement('a');
    const url = URL.createObjectURL(blob);
    link.href = url; link.download = 'TMS-cambios-pendientes-' + new Date().toISOString().slice(0,10) + '.json';
    link.click(); setTimeout(() => URL.revokeObjectURL(url),1000);
  }

  function addRecoveryControl() {
    if (!new URL(location.href).searchParams.has('recuperar') || document.getElementById('tmsImportRecovery')) return;
    const header = document.getElementById('appHeader');
    if (!header) return;
    const input = document.createElement('input'); input.type='file'; input.accept='.json,application/json'; input.hidden=true;
    const button = document.createElement('button'); button.id='tmsImportRecovery'; button.textContent='Recuperar cambios descargados';
    button.addEventListener('click',()=>input.click());
    input.addEventListener('change',async()=>{
      try {
        const file=input.files && input.files[0];
        if (!file || file.size > 50*1024*1024) throw new Error('Selecciona un respaldo JSON de hasta 50 MB.');
        if (!cloudSync) throw new Error('Inicia sesión y espera a que termine la carga compartida.');
        const state=await cloudSync.importPending(JSON.parse(await file.text()));
        if (state.dirty) await cloudSync.save();
        alert(state.draft ? 'El borrador se ha recuperado. Termina y guarda el formulario antes de cerrar esta pestaña.' : 'Los cambios recuperados se han guardado. Comprueba que el estado indique Sincronizado.');
      } catch (error) { alert(error.message || 'No se pudo recuperar el respaldo. Conserva el archivo.'); }
      finally { input.value=''; }
    });
    header.append(button,input);
  }
  addRecoveryControl();

  function showSyncStatus(state) {
    const labels = {loading:'Cargando datos compartidos…',saving:'Guardando…',synced:'Sincronizado',pending:'Cambios pendientes',offline:'Sin conexión · cambios conservados',conflict:'Cambios de otra sesión'};
    let badge = document.getElementById('tmsSyncBadge');
    if (!badge) {
      badge = document.createElement('span'); badge.id = 'tmsSyncBadge'; badge.setAttribute('role','status');
      badge.style.cssText = 'font-size:11px;padding:4px 8px;border-radius:6px;background:#1e293b;color:#fff;';
      const header = document.getElementById('appHeader'); if (header) header.appendChild(badge);
    }
    badge.textContent = state.phase === 'offline' && state.storageError ? 'Sin conexión · descarga tus cambios' : (labels[state.phase] || 'Sincronización pendiente');
    badge.title = state.revision === null ? '' : 'Versión compartida ' + state.revision;
    const btn = document.getElementById('saveStateBtn');
    if (btn) { btn.disabled = state.phase === 'loading' || state.saving; btn.textContent = state.phase === 'saving' ? 'Guardando…' : 'Guardar cambios'; }
    let panel = document.getElementById('tmsSyncPanel');
    if (!panel) {
      panel = document.createElement('div'); panel.id = 'tmsSyncPanel'; panel.setAttribute('role','alert');
      panel.style.cssText = 'padding:12px 18px;background:#fff4d6;border-bottom:1px solid #e0ba61;color:#493300;font-size:13px;';
      const layout = document.getElementById('mainLayout'); if (layout) layout.before(panel);
    }
    panel.hidden = !['conflict','offline'].includes(state.phase) && !state.error && !state.storageError;
    if (!panel.hidden) {
      panel.replaceChildren();
      const textNode = document.createElement('span');
      textNode.textContent = state.conflict
        ? 'Otra sesión guardó cambios. Tus cambios locales siguen conservados. Descárgalos para revisarlos antes de cargar la versión compartida.'
        : state.phase === 'offline' || state.error
        ? 'No se pudo completar la sincronización. ' + (state.error || 'Se reintentará al recuperar la conexión.')
        : state.storageError
        ? 'No se pudo crear el respaldo en este dispositivo. Descarga tus cambios y mantén la pestaña abierta hasta confirmar que se han sincronizado.'
        : 'Hay una actualización compartida pendiente. Termina o cancela el formulario para conservar lo que estás escribiendo antes de actualizar.';
      panel.appendChild(textNode);
      if (state.dirty || state.draft) {
        const backup = document.createElement('button'); backup.className='btn btn-outline btn-sm'; backup.textContent='Descargar mis cambios'; backup.addEventListener('click',downloadPendingChanges); panel.appendChild(backup);
      }
      const retry = document.createElement('button'); retry.className='btn btn-outline btn-sm';
      retry.textContent = state.conflict ? 'Cargar versión compartida' : 'Reintentar';
      retry.addEventListener('click',async () => {
        try {
          if (state.conflict) {
            if (!window.confirm('¿Cargar la versión compartida? Se conservará además un respaldo de tus cambios locales en este dispositivo.')) return;
            await cloudSync.discardAndReload();
            unsubmittedDrafts.clear();
          } else if (!cloudSync || !cloudUser) await window.cargarDesdeSupabase();
          else if (cloudSync.getState().revision === null) await cloudSync.start(cloudUser);
          else if (cloudSync.getState().dirty) await cloudSync.save();
          else await cloudSync.refresh();
        } catch (error) { console.warn('Sincronización pendiente:',error); }
      });
      panel.appendChild(retry);
    }
  }

  function getCloudSync() {
    if (!cloudSync) {
      if (!window.TMSSessionSync) throw new Error('No se cargó el componente de sincronización. Recarga la página.');
      cloudSync = window.TMSSessionSync.create({snapshotCache:window.TMSSnapshotCache,getClient:getSupabaseClient,capture:buildCloudPayload,applySnapshot:applyCloudSnapshot,onStatus:showSyncStatus,hasDraft:hasUnsubmittedDraft,captureDrafts:captureFormDrafts,restoreDrafts:restoreFormDrafts});
    }
    return cloudSync;
  }

  window.cargarDesdeSupabase = async function cargarDesdeSupabaseV2(authenticatedUser) {
    try {
      APP.currentUserProfile = {userId:'',email:'',nombre:'Usuario',rol:'Sin perfil',activo:true};
      const user = authenticatedUser || await getAuthenticatedUser();
      if (!user) throw new Error('Inicia sesión para cargar los datos compartidos.');
      if (cloudUser?.id !== user.id) clearBusinessDefaults();
      cloudUser = user;
      APP.currentUserProfile = {userId:user.id,authUserId:user.id,email:user.email||'',nombre:user.email||'Usuario',rol:'Sin perfil',activo:true};
      await getCloudSync().start(user);
      await enforcePasswordChangeIfNeeded();
      const state = cloudSync.getState();
      if (state.dirty && !state.conflict) window.scheduleAutoSave();
    } catch (error) {
      console.warn('No se pudo cargar la versión compartida:',error);
      showSyncStatus({phase:'offline',revision:null,dirty:false,error:error.message});
    }
  };

  window.guardarEnSupabase = async function guardarEnSupabaseV2() {
    if (viewingMexico()) throw new Error('Los registros de México no se guardan en la operación compartida de RD.');
    saveLocalSnapshot();
    return getCloudSync().save();
  };

  // Closing or changing accounts must not let an old async request publish into
  // another account's interface or reuse another user's cached data.
  const originalCerrarSesion = window.cerrarSesion;
  window.cerrarSesion = async function cerrarSesionSincronizada() {
    document.getElementById('calendarDispatchDialog')?.close();
    if (window._autoSaveTimer) clearTimeout(window._autoSaveTimer);
    if (cloudUser?.id) ['tms','tms_inventory','tms_showroom'].forEach(namespace=>window.TMSSnapshotCache?.remove(namespace+':'+cloudUser.id));
    if (cloudSync) cloudSync.stop();
    clearBusinessDefaults();
    cloudUser = null;
    return originalCerrarSesion();
  };
  window.addEventListener('beforeunload',function (event) {
    if (cloudSync && (cloudSync.getState().dirty || hasUnsubmittedDraft())) { event.preventDefault(); event.returnValue=''; }
  });
  const authClient = getSupabaseClient();
  if (authClient && authClient.auth && authClient.auth.onAuthStateChange) {
    authClient.auth.onAuthStateChange(function (event,session) {
      if (!cloudSync || !cloudUser) return;
      if (event === 'SIGNED_OUT' || (session && session.user && session.user.id !== cloudUser.id)) {
        clearBusinessDefaults();
        cloudSync.stop(); cloudUser = null;
        if (window._autoSaveTimer) clearTimeout(window._autoSaveTimer);
        location.reload();
      }
    });
  }

  function initImportSolicitudesCard() {
    const importView = document.getElementById('importar');
    if (!importView || document.getElementById('solicitudesImportCard')) return;
    const card = document.createElement('div');
    card.id = 'solicitudesImportCard';
    card.className = 'card';
    card.style.borderLeft = '4px solid #C2410C';
    card.innerHTML = `
      <div style="display:flex;align-items:center;gap:10px;margin-bottom:4px;">
        <span style="font-size:20px;">📦</span>
        <div>
          <div class="card-title" style="margin-bottom:0;color:#C2410C;">Solicitudes a Almacén</div>
          <div style="font-size:12px;color:var(--muted);">Sube las solicitudes realizadas al almacén en XLSX o XML y compara lo pendiente vs. preparado.</div>
        </div>
      </div>
      <div class="view-toolbar" style="margin-top:14px;align-items:flex-start;">
        <div style="display:flex;flex-direction:column;gap:8px;">
          <input type="file" id="solicitudesPlanFileImport" accept=".xlsx,.xls,.xml" style="display:none" onchange="procesarSolicitudesAlmacen(this.files[0],'plan')">
          <button class="btn btn-warning" onclick="document.getElementById('solicitudesPlanFileImport').click()">Solicitudes realizadas al almacén</button>
          <div id="solPlanImportStatus" style="font-size:12px;color:var(--muted);">Sin archivo de planificación</div>
        </div>
        <div style="display:flex;flex-direction:column;gap:8px;">
          <input type="file" id="solicitudesControlFileImport" accept=".xlsx,.xls,.xml" style="display:none" onchange="procesarSolicitudesAlmacen(this.files[0],'control')">
          <button class="btn btn-outline" onclick="document.getElementById('solicitudesControlFileImport').click()">Control diario de almacén</button>
          <div id="solCtrlImportStatus" style="font-size:12px;color:var(--muted);">Sin archivo de control</div>
        </div>
        <span style="font-size:12px;color:var(--muted);" id="solicitudesImportHint"><strong id="solNewRequestsCount">0</strong> nuevas solicitudes detectadas</span>
      </div>`;
    importView.appendChild(card);
  }

  function updateSolicitudesImportStatus() {
    const planStatus = document.getElementById('solPlanImportStatus');
    const ctrlStatus = document.getElementById('solCtrlImportStatus');
    if (planStatus) planStatus.textContent = APP.importFiles.solicitudesPlan || 'Sin archivo de planificación';
    if (ctrlStatus) ctrlStatus.textContent = APP.importFiles.solicitudesControl || 'Sin archivo de control';
    const newCount = document.getElementById('solNewRequestsCount');
    if (newCount) newCount.textContent = getSolicitudesNewCount();
    const source = APP.solicitudesPlanAlmacen || [];
    const unmatched = source.filter(item => !findOrderLineForWarehouseItem(item)).length;
    if (planStatus && source.length) planStatus.textContent += unmatched
      ? ` · ${unmatched} líneas pendientes de cruce: carga los pedidos correspondientes para calcular su monto.`
      : ' · Todas las líneas cruzadas con pedidos.';
    updateImportExcelTableStatus();
  }


  function getSolicitudesNewCount() {
    const controlKeys = new Set((APP.solicitudesControlAlmacen || []).map(item => [item.codigo, item.solicitud, item.pedidoCliente, item.lineaPedidoCliente || '', item.articulo].join('|')));
    const planKeys = new Set((APP.solicitudesPlanAlmacen || []).map(item => [item.codigo, item.solicitud, item.pedidoCliente, item.lineaPedidoCliente || '', item.articulo].join('|')));
    const source = controlKeys.size ? controlKeys : planKeys;
    const base = controlKeys.size ? planKeys : new Set();
    return [...source].filter(key => !base.has(key)).length;
  }

  function statusBadgeHtml(status, tone) {
    return `<span class="import-table-badge ${tone || ''}">${status}</span>`;
  }

  function initImportExcelTable() {
    const importView = document.getElementById('importar');
    if (!importView || document.getElementById('importExcelTableCard')) return;
    importView.classList.add('import-table-mode');
    const title = importView.querySelector('.view-title');
    const tableCard = document.createElement('div');
    tableCard.id = 'importExcelTableCard';
    tableCard.className = 'sap-import-workspace';
    tableCard.innerHTML = `
      <p class="sap-import-intro">Selecciona el documento que deseas actualizar. <span>Excel / XML</span></p>
      <div class="sap-import-grid">
        <section class="sap-import-tile" data-sap-kind="plan">
          <header><span class="sap-tile-icon" aria-hidden="true">01</span><div><h2>Programación</h2><p>Pedidos y calendario</p></div></header>
          <div id="importTablePlanStatus" class="sap-file-status" role="status">Sin archivo</div>
          <button id="sapPlanUpload" type="button" class="btn btn-primary" data-sap-upload="plan" onclick="document.getElementById('sapFile').click()">Cargar programación</button>
          <div class="sap-import-feedback" id="sapPlanFeedback"></div>
        </section>
        <section class="sap-import-tile" data-sap-kind="control">
          <header><span class="sap-tile-icon" aria-hidden="true">02</span><div><h2>Control diario</h2><p>Facturado y pendiente del día</p></div></header>
          <div id="importTableCtrlStatus" class="sap-file-status" role="status">Sin archivo</div>
          <button id="sapControlUpload" type="button" class="btn btn-success" data-sap-upload="control" onclick="abrirControlDiario()">Cargar control diario</button>
          <div class="sap-import-feedback" id="sapControlFeedback"></div>
        </section>
        <section class="sap-import-tile" data-sap-kind="warehouse">
          <header><span class="sap-tile-icon" aria-hidden="true">03</span><div><h2>Solicitudes a almacén</h2><p>Solicitado y preparado</p></div></header>
          <div id="importTableSolStatus" class="sap-file-status" role="status">Sin archivo</div>
          <div class="sap-warehouse-actions"><button type="button" class="btn btn-primary" data-sap-upload="warehouse-plan" onclick="document.getElementById('solicitudesPlanFileImport').click()">Cargar solicitudes</button><button type="button" class="btn btn-outline" data-sap-upload="warehouse-control" onclick="document.getElementById('solicitudesControlFileImport').click()">Cargar control</button></div>
          <small id="importTableNewCount" class="sap-import-count"></small><button type="button" class="btn btn-outline warehouse-report-trigger" data-warehouse-report="all" onclick="TMSWarehouseReports.open('all')" disabled>Informe</button>
        </section>
      </div>
      <details class="sap-import-help"><summary>Ayuda de importación</summary><p>Programación: archivo SAP de pedidos de cliente. Control diario: cierre SAP; requiere una programación cargada. Almacén: solicitudes y su control de preparación.</p><p>Cada carga actualiza su documento. Revisa el archivo antes de reemplazarlo.</p></details>`;
    for (const [target, ids] of Object.entries({sapPlanFeedback:['sapLoading','sapSuccessBanner'],sapControlFeedback:['ctrlSinPlan','ctrlLoading','ctrlSuccessBanner']})) {
      ids.forEach(id => { const node = document.getElementById(id); if (node) tableCard.querySelector('#'+target).appendChild(node); });
    }
    if (title && title.nextSibling) importView.insertBefore(tableCard, title.nextSibling);
    else importView.prepend(tableCard);
    updateImportExcelTableStatus();
  }

  function updateImportExcelTableStatus() {
    const planStatus = document.getElementById('importTablePlanStatus');
    const ctrlStatus = document.getElementById('importTableCtrlStatus');
    const solStatus = document.getElementById('importTableSolStatus');
    const newCount = document.getElementById('importTableNewCount');
    if (!planStatus || !ctrlStatus || !solStatus) return;

    const fileMeta = (file, date, detail) => `<span class="sap-file-name" title="${escapeHtml(file || '')}">${escapeHtml(file || 'Archivo cargado')}</span><small>${escapeHtml([date,detail].filter(Boolean).join(' · '))}</small>`;
    planStatus.innerHTML = APP.planLoaded
      ? `${statusBadgeHtml('Cargada', 'ok')}${fileMeta(APP.importFiles.plan, APP.planFecha, APP.planLineItems.length+' línea'+(APP.planLineItems.length===1?'':'s'))}`
      : '<span>Sin programación</span>';
    const partialRoutes = APP.controlLoaded ? partialRouteCount() : 0;
    ctrlStatus.innerHTML = APP.controlLoaded
      ? `${statusBadgeHtml('Cargado', 'ok')}${fileMeta(APP.importFiles.control, APP.controlFecha, APP.controlLineItems.length+' línea'+(APP.controlLineItems.length===1?'':'s'))}${partialRoutes ? statusBadgeHtml(partialRoutes+' ruta(s): Entregado parcial','warn') : ''}`
      : `<span>${APP.planLoaded ? 'Sin control diario' : 'Carga primero la programación'}</span>`;
    const warehouseFiles = [APP.importFiles.solicitudesPlan,APP.importFiles.solicitudesControl].filter(Boolean);
    solStatus.innerHTML = warehouseFiles.length || APP.solicitudesLoaded
      ? `${statusBadgeHtml('Cargadas', 'ok')}<span class="sap-file-name" title="${escapeHtml(warehouseFiles.join(' · '))}">${escapeHtml(warehouseFiles.join(' · ') || APP.solicitudesFileName || 'Archivo cargado')}</span><small>${APP.solicitudesAlmacen.length} línea${APP.solicitudesAlmacen.length===1?'':'s'}</small>`
      : '<span>Sin solicitudes</span>';
    const count = getSolicitudesNewCount();
    if (newCount) newCount.textContent = count ? `${count} nuevas líneas de solicitud` : '';
    const canImport = isAdminUser() || hasPermission('importar','editar') || hasPermission('importar','importar');
    document.querySelectorAll('[data-sap-upload]').forEach(button => {
      const kind = button.dataset.sapUpload;
      const allowed = canImport || (kind==='warehouse-plan' && hasPermission('solicitudesAlmacen','editar')) || (kind==='warehouse-control' && hasPermission('almacen','editar'));
      button.disabled = !allowed || (kind==='control' && !APP.planLoaded);
      button.title = !allowed ? 'Tu rol no permite esta carga' : kind==='control' && !APP.planLoaded ? 'Carga primero la programación' : '';
    });
    const planButton = document.getElementById('sapPlanUpload'), controlButton = document.getElementById('sapControlUpload');
    if (planButton) planButton.textContent = APP.planLoaded ? 'Reemplazar programación' : 'Cargar programación';
    if (controlButton) controlButton.textContent = APP.controlLoaded ? 'Reemplazar control diario' : 'Cargar control diario';
  }


  function initCalendarActions() {
    const toolbar = document.getElementById('dispatchToolbarDO');
    if (!toolbar || document.getElementById('addTruckBtn')) return;
    const button = document.createElement('button');
    button.id = 'addTruckBtn';
    button.type = 'button';
    button.className = 'btn btn-outline btn-sm';
    const syncButton = () => { button.textContent = APP.camionExtraEnabled ? '− Camión' : '+ Camión'; button.title = APP.camionExtraEnabled ? 'Quitar camión adicional' : 'Agregar camión adicional'; button.setAttribute('aria-label',button.title); };
    button.onclick = function () {
      if (!hasPermission('calendario','editar')) return;
      if (APP.camionExtraEnabled && APP.lineItems.some(item => item.camionAsignado === 'CAMION 3') && !window.confirm('Quitar el camión adicional y reasignar sus pedidos?')) return;
      pushUndoState(APP.camionExtraEnabled ? 'quitar camión adicional' : 'agregar camión adicional');
      APP.camionExtraEnabled = !APP.camionExtraEnabled;
      if (!APP.camionExtraEnabled) {
        APP.lineItems.forEach(item => {
          if (item.camionAsignado === 'CAMION 3') item.camionAsignado = chooseTruckForItem(item);
        });
      }
      syncMoveOptions();
      rebuildDerivedState();
      renderCalendario();
      renderRutas();
      scheduleAutoSave();
      syncButton();
    };
    toolbar.appendChild(button);
    syncButton();
  }

  function initCommercialMount() {
    const view = document.getElementById('comercial');
    const card = document.querySelector('#comercial .card');
    if (!view || !card || document.getElementById('comercialV2Mount')) return;
    const kpis = view.querySelectorAll('.kpi-label');
    if (kpis[0]) kpis[0].textContent = 'Clientes';
    if (kpis[1]) kpis[1].textContent = 'Pedidos';
    if (kpis[2]) kpis[2].textContent = 'Cant. planificada';
    if (kpis[3]) kpis[3].textContent = 'Monto';

    const routeOptions = getCommercialRouteOptions();
    card.innerHTML = `
      <button type="button" class="tms-mobile-toggle" aria-controls="comMobileFilters" aria-expanded="false">Filtros y exportación</button>
      <div id="comMobileFilters" class="tms-mobile-options tms-options-inline"><div class="commercial-toolbar">
        <div class="commercial-quick">
          <span>Acceso rápido:</span>
          <button id="cf_todas" class="filter-btn active" onclick="filtrarCom('todas')">Todas</button>
          <button id="cf_sem1" class="filter-btn" onclick="filtrarCom('sem1')">Semana 1</button>
          <button id="cf_sem2" class="filter-btn" onclick="filtrarCom('sem2')">Semana 2</button>
          <button id="cf_sem3" class="filter-btn" onclick="filtrarCom('sem3')">Semana 3</button>
          <button id="cf_c1" class="filter-btn" onclick="filtrarCom('c1')">C1</button>
          <button id="cf_c2" class="filter-btn" onclick="filtrarCom('c2')">C2</button>
        </div>
        <div class="commercial-actions">
          <button class="btn btn-outline btn-sm" onclick="limpiarFiltrosCom()">Limpiar</button>
          <button class="btn btn-outline btn-sm" onclick="exportarComercialPDF()">PDF vertical</button>
          <button class="btn btn-success btn-sm" onclick="exportarComercialExcel()">Excel XLSX</button>
        </div>
      </div>
      <div class="commercial-filter-grid">
        <input id="cfComCliente" class="search-input" placeholder="Cliente, pedido o referencia" oninput="renderComercial()">
        <input id="cfComFechaInicio" class="search-input" type="date" onchange="renderComercial()">
        <input id="cfComFechaFin" class="search-input" type="date" onchange="renderComercial()">
        <select id="cfComRuta" class="search-input" onchange="renderComercial()">
          <option value="">Todas las rutas/camiones</option>
          ${routeOptions.map(route => `<option value="${route}">${route}</option>`).join('')}
        </select>
        <select id="cfComEstado" class="search-input" onchange="renderComercial()">
          <option value="">Todos</option>
          <option value="pendiente">Pendiente</option>
          <option value="parcial">Parcial</option>
          <option value="entregado">Entregado</option>
          <option value="no considerado">No considerado</option>
        </select>
      </div>
      </div>
      <input id="cfcol_fecha" type="hidden">
      <div id="comercialV2Mount" style="margin-top:12px;"></div>
    `;
  }

  function initReportFilters() {
    const toolbar = document.querySelector('#dashReportPanel .view-toolbar');
    if (!toolbar || document.getElementById('repDateStart')) return;
    toolbar.insertAdjacentHTML('beforeend', `
      <input type="date" id="repDateStart" class="search-input" style="max-width:160px;">
      <input type="date" id="repDateEnd" class="search-input" style="max-width:160px;">
      <select id="repRouteFilter" class="search-input" style="max-width:180px;"><option value="">Todas las rutas</option></select>
    `);
  }

  function initThemeSettings() {
    const view = document.getElementById('configClientes');
    if (!view || document.getElementById('visualThemeCard')) return;
    const card = document.createElement('div');
    card.id = 'visualThemeCard';
    card.className = 'card theme-settings-card';
    card.innerHTML = `
      <div class="theme-settings-head"><div><div class="card-title">Tema visual</div><div class="theme-settings-sub">Elige cómo quieres ver el sistema.</div></div><span id="themeCurrentLabel" class="badge badge-outline">${getThemeLabel(APP.visualTheme)}</span></div>
      <label class="theme-select-label" for="themeSelect">Apariencia</label>
      <select id="themeSelect" class="form-control" onchange="setVisualTheme(this.value)">
        <option value="light">Claro operativo</option><option value="dark">Oscuro</option><option value="brand">Alvarez color</option>
      </select>
    `;
    const toolbarCard = view.querySelector('.card');
    view.insertBefore(card, toolbarCard || view.firstChild);
    syncThemeButtons();
  }

  function initConfigExtras() {
    const view = document.getElementById('configClientes');
    if (!view || document.getElementById('configExtrasMount')) return;
    const mount = document.createElement('div');
    mount.id = 'configExtrasMount';
    view.appendChild(mount);
  }

  function initUiLabels() {
    const navConfig = document.querySelector('#nav-configClientes .nav-label');
    if (navConfig) navConfig.textContent = 'Configuración';
    const titleConfig = document.querySelector('#configClientes .view-title');
    if (titleConfig) titleConfig.textContent = 'Configuración';
    const titleImport = document.querySelector('#importar .view-title');
    if (titleImport) titleImport.textContent = 'Importar SAP';
    const planTitle = document.querySelector('#uploadZone')?.closest('.card')?.querySelector('.card-title');
    if (planTitle) planTitle.textContent = 'Programación mensual / pedidos de cliente';
    const planSub = document.querySelector('#uploadZone .upload-sub');
    if (planSub) planSub.textContent = 'Archivo SAP CRMSLOIB01_Q0001 en XLSX o XML';
    const controlSub = document.querySelector('#ctrlUploadZone .upload-sub');
    if (controlSub) controlSub.textContent = 'Cierre diario SAP en XLSX o XML';
  }

  function enhanceImportUi() {
    const importView = document.getElementById('importar');
    if (!importView) return;
    importView.classList.add('import-view-shell');
    const statusBanner = document.getElementById('sapEstadoBanner');
    if (statusBanner) statusBanner.classList.add('import-status-banner');
    ['planEstadoCard', 'ctrlEstadoCard'].forEach(id => {
      const card = document.getElementById(id);
      if (card) card.classList.add('import-status-card');
    });
    ['uploadZone', 'ctrlUploadZone'].forEach(id => {
      const zone = document.getElementById(id);
      if (zone) zone.classList.add('upload-zone-premium');
    });
    const importCards = importView.querySelectorAll('.card');
    importCards.forEach(card => card.classList.add('import-card-shell'));
    const rutasView = document.getElementById('rutas');
    if (rutasView) rutasView.classList.add('routes-view-shell');
  }

  function initRouteFilterOptions() {
    const select = document.getElementById('repRouteFilter');
    if (!select) return;
    const options = [...new Set([
      ...APP.routeConfigs.map(route => route.nombre || route.zona),
      ...APP.lineItems.map(item => item.rutaNombre || item.zona)
    ].filter(Boolean))].sort();
    select.innerHTML = '<option value="">Todas las rutas</option>' + options.map(route => `<option value="${route}">${route}</option>`).join('');
  }

  function injectV2Styles() {
    if (document.getElementById('tmsV2Styles')) return;
    const style = document.createElement('style');
    style.id = 'tmsV2Styles';
    style.textContent = `
      .form-row { display:flex; flex-direction:column; gap:6px; margin-bottom:12px; }
      .form-control { padding:8px 10px; border:1px solid var(--border); border-radius:8px; background:var(--surface, #fff); }
      #undoStateBtn { border:1px solid rgba(255,255,255,0.32); background:rgba(255,255,255,0.14); color:#fff; border-radius:8px; padding:8px 12px; font-size:12px; font-weight:800; cursor:pointer; }
      #undoStateBtn:disabled { opacity:.45; cursor:not-allowed; }
      .queue-card { border:1px solid var(--border); border-radius:8px; padding:12px; background:var(--surface, #fff); margin-bottom:10px; box-shadow:var(--shadow-sm, 0 1px 2px rgba(15,23,42,0.05)); }
      .queue-route-header { display:flex; align-items:center; justify-content:space-between; gap:8px; }
      .queue-route-header .btn { background:rgba(255,255,255,0.92); color:var(--primary); border-color:rgba(255,255,255,0.7); }
      .queue-card-title { font-weight:700; color:var(--primary); font-size:13px; }
      .queue-card-meta { font-size:11px; color:var(--muted); }
      .route-evidence-line { font-size:10px; color:#166534; font-weight:800; margin-top:5px; overflow-wrap:anywhere; }
      .badge-primary { background: var(--primary); color: #fff; }
      .badge-outline { background: #fff; color: var(--muted); border: 1px solid var(--border); }
      .config-help-note { color:var(--muted); font-size:12px; line-height:1.45; border:1px solid var(--border); border-radius:8px; padding:10px 12px; background:var(--surface-2, #F8FAFC); }
      .route-add-form { display:grid; grid-template-columns:minmax(180px, 1fr) minmax(110px, 160px) auto; gap:8px; align-items:center; margin-bottom:12px; }
      .role-permission-toolbar { display:grid; grid-template-columns:minmax(180px, 240px) minmax(180px, 1fr) auto auto; gap:10px; align-items:end; margin-bottom:12px; }
      .role-permission-table th,
      .role-permission-table td { text-align:center; }
      .role-permission-table th:first-child,
      .role-permission-table td:first-child { text-align:left; }
      .role-permission-table input[type="checkbox"] { width:16px; height:16px; }
      .permission-guide { display:grid; grid-template-columns:repeat(auto-fit,minmax(210px,1fr)); gap:8px; margin-top:12px; }
      .permission-guide-item { border:1px solid var(--border); border-radius:8px; padding:10px 12px; background:var(--surface-2, #F8FAFC); }
      .permission-guide-item strong { display:block; font-size:13px; color:var(--text); }
      .permission-guide-item span { display:block; font-size:11px; font-weight:800; color:var(--primary); text-transform:uppercase; margin-top:2px; }
      .permission-guide-item p { color:var(--muted); font-size:12px; line-height:1.35; margin-top:6px; }
      .permission-chip { display:inline-flex; align-items:center; border:1px solid var(--border); border-radius:999px; padding:3px 7px; margin:2px; font-size:10px; font-weight:800; white-space:nowrap; }
      .password-field-wrap { display:flex; gap:8px; align-items:center; }
      .password-field-wrap .form-control { min-width:0; flex:1; }
      .password-field-wrap .btn { flex:0 0 auto; }
      .permission-chip.edit { background:#EAF7EF; color:#166534; border-color:#B7E4C7; }
      .permission-chip.view { background:#EFF6FF; color:#1D4ED8; border-color:#BFDBFE; }
      .permission-chip.off,
      .permission-chip.muted { background:#F3F4F6; color:#6B7280; border-color:#E5E7EB; }
      .brand-login-logo {
        display:block;
        margin:0 auto 12px;
        font-size:0 !important;
      }
      .brand-login-logo img {
        display:block;
        width:min(300px, 82vw);
        height:auto;
        margin:0 auto;
      }
      .brand-header-logo {
        display:inline-flex !important;
        align-items:center;
        justify-content:center;
        width:176px;
        min-width:142px;
        height:38px;
        padding:4px 8px;
        border-radius:6px;
        background:#fff;
        overflow:hidden;
      }
      .brand-header-logo img {
        display:block;
        width:100%;
        height:100%;
        object-fit:contain;
      }
      .app-view-footer {
        margin:28px 0 4px;
        padding:12px 4px 0;
        border-top:1px solid var(--border);
        color:var(--muted);
        font-size:11px;
        line-height:1.35;
        text-align:center;
      }
      .view-title { letter-spacing:0; }
      .card, .kpi-card, .stat-box, .chart-card { box-shadow:0 10px 24px rgba(15,23,42,.06); }
      .import-module { display:grid; gap:14px; }
      .import-hero { display:flex; justify-content:space-between; gap:16px; align-items:flex-start; padding:18px; border:1px solid var(--border); border-radius:10px; background:linear-gradient(135deg, var(--surface), var(--surface-2)); box-shadow:var(--shadow-sm); }
      .import-hero h2 { margin:0; font-size:18px; color:var(--text); }
      .import-hero p { margin:4px 0 0; color:var(--muted); font-size:12px; line-height:1.45; }
      .import-kpis { display:grid; grid-template-columns:repeat(auto-fit, minmax(150px, 1fr)); gap:10px; }
      .import-kpi { border:1px solid var(--border); border-radius:10px; padding:12px; background:var(--surface); }
      .import-kpi strong { display:block; font-size:22px; color:var(--primary); }
      .import-kpi span { display:block; margin-top:2px; color:var(--muted); font-size:11px; text-transform:uppercase; font-weight:800; }
      .import-form-grid { display:grid; grid-template-columns:repeat(auto-fit, minmax(170px, 1fr)); gap:10px; }
      .import-stage-board { display:grid; grid-template-columns:repeat(auto-fit, minmax(260px, 1fr)); gap:12px; align-items:start; }
      .import-stage { border:1px solid var(--border); border-radius:10px; background:var(--surface); overflow:hidden; min-height:160px; }
      .import-stage-head { padding:10px 12px; background:var(--primary); color:#fff; display:flex; justify-content:space-between; gap:8px; font-size:12px; font-weight:800; }
      .import-stage-body { display:grid; gap:9px; padding:10px; }
      .import-card { border:1px solid var(--border); border-radius:9px; padding:10px; background:var(--surface-2); display:grid; gap:7px; }
      .import-card.alert { border-color:#F59E0B; background:#FFFBEB; }
      .import-card.overdue { border-color:#DC2626; background:#FEF2F2; }
      .import-card-title { display:flex; justify-content:space-between; gap:8px; font-size:13px; font-weight:800; color:var(--text); }
      .import-card-meta { color:var(--muted); font-size:11px; line-height:1.35; }
      .import-field-grid { display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:6px; }
      .import-field-grid div { border:1px solid var(--border); border-radius:7px; background:var(--surface); padding:6px 7px; min-width:0; }
      .import-field-grid small { display:block; color:var(--muted); font-size:9px; text-transform:uppercase; font-weight:800; margin-bottom:2px; }
      .import-field-grid strong { display:block; color:var(--text); font-size:11px; line-height:1.25; overflow-wrap:anywhere; }
      .import-docs { display:flex; flex-wrap:wrap; gap:5px; }
      .import-doc-chip { border:1px solid var(--border); border-radius:999px; padding:3px 7px; font-size:10px; font-weight:800; background:#fff; color:var(--muted); }
      .import-doc-chip.ok { color:#166534; background:#F0FDF4; border-color:#BBF7D0; }
      .import-bulk-box { border:1px dashed var(--border); border-radius:10px; background:var(--surface-2); padding:12px; display:grid; gap:10px; }
      .import-bulk-box strong { font-size:13px; color:var(--text); }
      .import-bulk-box small { color:var(--muted); font-size:11px; line-height:1.4; }
      .import-bulk-actions { display:flex; flex-wrap:wrap; gap:8px; align-items:center; }
      .import-bulk-text { width:100%; min-height:82px; resize:vertical; }
      .import-bulk-status { color:var(--muted); font-size:12px; min-height:18px; }
      .import-actions { display:flex; flex-wrap:wrap; gap:6px; }
      .import-report { border:1px solid var(--border); border-radius:10px; background:var(--surface); padding:12px; white-space:pre-wrap; color:var(--text); font-size:12px; line-height:1.5; }
      .priorities-module { display:grid; gap:14px; }
      .priority-hero { display:flex; justify-content:space-between; gap:16px; align-items:flex-start; padding:18px; border:1px solid var(--border); border-radius:10px; background:linear-gradient(135deg, var(--surface), var(--surface-2)); box-shadow:var(--shadow-sm); }
      .priority-hero h2 { margin:0; font-size:18px; color:var(--text); }
      .priority-hero p { margin:4px 0 0; color:var(--muted); font-size:12px; line-height:1.45; }
      .priority-top-actions, .priority-form, .priority-actions { display:flex; flex-wrap:wrap; gap:8px; align-items:center; }
      .priority-period-field { display:grid; gap:3px; color:var(--muted); font-size:10px; font-weight:800; text-transform:uppercase; }
      .priority-period-field input { min-width:132px; }
      .priority-form .form-control { min-width:180px; flex:1; }
      .priority-voice-status { margin-top:8px; font-size:12px; color:var(--muted); }
      .priority-kpis { display:grid; grid-template-columns:repeat(auto-fit,minmax(140px,1fr)); gap:10px; }
      .priority-kpi { border:1px solid var(--border); border-radius:10px; background:var(--surface); padding:12px; }
      .priority-kpi strong { display:block; font-size:22px; color:var(--primary); }
      .priority-kpi span { color:var(--muted); font-size:11px; text-transform:uppercase; font-weight:800; }
      .priority-board { display:grid; grid-template-columns:repeat(auto-fit,minmax(250px,1fr)); gap:12px; align-items:start; }
      .priority-column { border:1px solid var(--border); border-radius:10px; background:var(--surface); overflow:hidden; min-height:180px; }
      .priority-column.drag-over { outline:2px solid var(--warning); outline-offset:2px; }
      .priority-column-head { padding:10px 12px; background:var(--primary); color:#fff; display:flex; justify-content:space-between; gap:8px; font-size:12px; font-weight:800; }
      .priority-column.status-pendiente .priority-column-head { background:#7F1D1D; }
      .priority-column.status-proceso .priority-column-head { background:#92400E; }
      .priority-column.status-completada .priority-column-head { background:#166534; }
      .priority-column-body { display:grid; gap:9px; padding:10px; }
      .priority-card { border:1px solid var(--border); border-left:4px solid var(--primary); border-radius:8px; background:var(--surface-2); padding:10px; display:grid; gap:7px; cursor:grab; }
      .priority-card.status-pendiente { border-left-color:#DC2626; }
      .priority-card.status-proceso { border-left-color:#F59E0B; }
      .priority-card.status-completada { border-left-color:#16A34A; }
      .priority-status-dot { width:9px; height:9px; border-radius:999px; display:inline-block; margin-right:6px; vertical-align:-1px; background:var(--primary); }
      .priority-status-dot.status-pendiente { background:#DC2626; }
      .priority-status-dot.status-proceso { background:#F59E0B; }
      .priority-status-dot.status-completada { background:#16A34A; }
      .priority-card-title { font-size:13px; font-weight:800; color:var(--text); line-height:1.25; }
      .priority-card-note { font-size:12px; color:var(--muted); line-height:1.35; }
      .priority-card-meta { display:flex; justify-content:space-between; gap:8px; color:var(--muted); font-size:10px; font-weight:800; text-transform:uppercase; }
      .priority-report { border:1px solid var(--border); border-radius:10px; background:var(--surface); padding:12px; }
      .priority-report pre { margin:0; white-space:pre-wrap; color:var(--text); font-size:12px; line-height:1.5; font-family:inherit; }
      .priority-insights-grid { display:grid; grid-template-columns:minmax(280px,1.25fr) minmax(260px,.85fr); gap:12px; align-items:stretch; }
      .priority-chart { border:1px solid var(--border); border-radius:10px; background:var(--surface); padding:12px; display:grid; gap:12px; }
      .priority-chart-head { display:flex; justify-content:space-between; gap:10px; align-items:flex-start; }
      .priority-chart-head strong { font-size:13px; color:var(--text); }
      .priority-chart-head span { font-size:11px; color:var(--muted); }
      .priority-trend-wrap { position:relative; height:172px; border:1px solid var(--border); border-radius:8px; background:linear-gradient(180deg, rgba(148,163,184,.10), rgba(248,250,252,.55)); overflow:hidden; }
      .priority-trend-svg { position:absolute; inset:0; width:100%; height:100%; }
      .priority-trend-axis { position:absolute; left:10px; right:10px; bottom:10px; display:grid; grid-template-columns:repeat(7,1fr); gap:4px; font-size:10px; color:var(--muted); text-align:center; }
      .priority-trend-point { position:absolute; width:9px; height:9px; margin:-4px 0 0 -4px; border-radius:999px; background:#16A34A; box-shadow:0 0 0 3px rgba(22,163,74,.14); }
      .priority-trend-value { position:absolute; transform:translate(-50%,-100%); margin-top:-8px; font-size:10px; font-weight:800; color:#166534; }
      .priority-trend-legend { display:flex; flex-wrap:wrap; gap:8px; font-size:10px; color:var(--muted); }
      .priority-trend-legend span { display:inline-flex; align-items:center; gap:5px; }
      .priority-trend-legend i { width:8px; height:8px; border-radius:999px; display:inline-block; }
      .priority-trend-legend .done { background:#16A34A; }
      .priority-trend-legend .started { background:#64748B; }
      .priority-trend-legend .carried { background:#F59E0B; }
      .priority-mini-stats { display:grid; grid-template-columns:repeat(7,1fr); gap:6px; }
      .priority-mini-day { border:1px solid var(--border); border-radius:7px; padding:6px; display:grid; gap:3px; min-width:0; }
      .priority-mini-day strong { font-size:10px; color:var(--text); }
      .priority-mini-day span { font-size:9px; color:var(--muted); white-space:nowrap; }
      .priority-spain-panel { border:1px solid var(--border); border-radius:10px; background:var(--surface); padding:12px; display:grid; gap:10px; }
      .priority-spain-head { display:flex; justify-content:space-between; gap:10px; align-items:flex-start; }
      .priority-spain-head strong { font-size:13px; color:var(--text); }
      .priority-spain-head span { font-size:11px; color:var(--muted); }
      .priority-spain-form { display:grid; grid-template-columns:1fr auto; gap:8px; }
      .priority-spain-list { display:grid; gap:7px; max-height:260px; overflow:auto; }
      .priority-spain-item { border:1px solid var(--border); border-radius:8px; background:var(--surface-2); padding:8px; display:grid; grid-template-columns:auto 1fr auto; gap:8px; align-items:start; }
      .priority-spain-item.done { opacity:.62; }
      .priority-spain-item strong { display:block; font-size:12px; color:var(--text); overflow-wrap:anywhere; }
      .priority-spain-item small { display:block; margin-top:2px; font-size:10px; color:var(--muted); }
      .priority-spain-item input { margin-top:2px; accent-color:var(--secondary); }
      @media (max-width: 760px) { .priority-insights-grid { grid-template-columns:1fr; } .priority-spain-form { grid-template-columns:1fr; } }
      #appHeader {
        min-height:62px;
      }
      #appHeader h1 { display:none !important; }
      .route-cost-alert { border-left:4px solid var(--warning); }
      .route-cost-alert-list { display:grid; grid-template-columns:repeat(auto-fit,minmax(220px,1fr)); gap:8px; }
      .route-cost-alert-item { border:1px solid var(--border); border-radius:8px; padding:10px 12px; background:#FFF8EC; }
      .route-cost-alert-item strong { display:block; color:var(--text); font-size:13px; margin-bottom:3px; }
      .route-cost-alert-item span { display:block; color:var(--muted); font-size:12px; }
      .route-evidence-report { display:flex; flex-direction:column; gap:14px; }
      .route-evidence-day { border:1px solid var(--border); border-radius:8px; overflow:hidden; background:var(--surface, #fff); }
      .route-evidence-day-title { display:flex; align-items:center; justify-content:space-between; gap:10px; padding:10px 12px; background:var(--surface-2, #F8FAFC); border-bottom:1px solid var(--border); color:var(--text); }
      .route-evidence-day-title span { color:var(--muted); font-size:12px; font-weight:700; }
      .route-evidence-grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(220px,1fr)); gap:10px; padding:12px; }
      .route-evidence-card { border:1px solid var(--border); border-radius:8px; overflow:hidden; background:var(--surface, #fff); display:flex; flex-direction:column; min-height:100%; }
      .route-evidence-card img, .route-evidence-placeholder { width:100%; height:150px; object-fit:cover; background:var(--surface-2, #F8FAFC); border-bottom:1px solid var(--border); }
      .route-evidence-placeholder { display:flex; align-items:center; justify-content:center; color:var(--muted); font-size:12px; font-weight:800; }
      .route-evidence-info { display:flex; flex-direction:column; gap:4px; padding:10px 12px; font-size:12px; color:var(--muted); line-height:1.35; }
      .route-evidence-info strong { color:var(--text); font-size:13px; }
      .route-evidence-thumb { width:74px; height:52px; object-fit:cover; border-radius:6px; border:1px solid var(--border); display:block; }
      .import-view-shell { align-content:start; }
      .import-table-mode > #sapEstadoBanner,
      .import-table-mode > .card:not(#importExcelTableCard) { display:none !important; }
      .import-table-mode > #importExcelTableCard { display:block !important; width:100%; }
      .import-excel-card { border:1px solid var(--border) !important; box-shadow:var(--shadow-sm, 0 1px 2px rgba(15,23,42,0.05)); padding:0; overflow:hidden; background:var(--surface, #fff); }
      .import-excel-header { display:flex; align-items:center; justify-content:space-between; gap:12px; padding:14px 16px; border-bottom:1px solid var(--border); background:var(--surface, #fff); }
      .import-excel-subtitle { font-size:12px; color:var(--muted); margin-top:2px; }
      .import-excel-meta { font-size:11px; font-weight:800; color:var(--primary); border:1px solid var(--border); border-radius:999px; padding:5px 10px; background:var(--surface-2, #F8FAFC); white-space:nowrap; }
      .import-excel-wrap { overflow-x:auto; }
      .import-excel-table { width:100%; border-collapse:collapse; table-layout:fixed; font-size:12px; }
      .import-excel-table th { text-align:left; background:var(--surface-2, #F8FAFC); color:#334155; font-size:10px; letter-spacing:0; text-transform:uppercase; padding:9px 10px; border-bottom:1px solid var(--border); }
      .import-excel-table th:nth-child(1), .import-excel-table td:nth-child(1) { width:28%; }
      .import-excel-table th:nth-child(2), .import-excel-table td:nth-child(2) { width:28%; }
      .import-excel-table th:nth-child(3), .import-excel-table td:nth-child(3) { width:28%; }
      .import-excel-table th:nth-child(4), .import-excel-table td:nth-child(4) { width:16%; }
      .import-excel-table td { padding:10px; border-bottom:1px solid var(--border); vertical-align:middle; color:var(--text); overflow-wrap:anywhere; }
      .import-excel-table tr:last-child td { border-bottom:none; }
      .import-excel-table td:first-child strong { display:block; font-size:12px; color:var(--primary); margin-bottom:3px; }
      .import-excel-table td:first-child span,
      .import-excel-table td[id^=importTable] span:not(.import-table-badge) { display:block; color:var(--muted); font-size:11px; line-height:1.3; }
      .import-table-badge { display:inline-flex; align-items:center; border-radius:999px; padding:3px 7px; font-size:10px; font-weight:800; margin-bottom:5px; border:1px solid var(--border); color:var(--muted); background:#fff; }
      .import-table-badge.ok { color:#166534; background:#F0FDF4; border-color:#BBF7D0; }
      .import-table-badge.wait { color:#92400E; background:#FFFBEB; border-color:#FDE68A; }
      .import-table-badge.info { color:#1D4ED8; background:#EFF6FF; border-color:#BFDBFE; }
      .import-table-actions { display:flex; gap:5px; flex-wrap:wrap; }
      .import-table-actions .btn, .import-excel-table td:nth-child(4) .btn { width:100%; justify-content:center; padding:6px 8px; font-size:11px; }
      .import-excel-foot { display:flex; align-items:center; justify-content:space-between; gap:10px; padding:10px 16px; background:var(--surface-2, #F8FAFC); border-top:1px solid var(--border); font-size:12px; color:var(--muted); flex-wrap:wrap; }
      .import-excel-foot span:first-child { color:#C2410C; font-weight:800; }
      @media (max-width: 900px) {
        .import-excel-header { align-items:flex-start; flex-direction:column; }
      }
      .calendar-toolbar { flex-wrap: wrap; gap: 10px; }
      .calendar-topbar {
        display:flex;
        align-items:center;
        justify-content:space-between;
        gap:12px;
        margin:0 0 10px 2px;
        flex-wrap:wrap;
      }
      .calendar-selection-bar { display:flex; align-items:center; gap:8px; flex-wrap:wrap; }
      #calendario .dispatch-calendar-heading .view-title { margin-bottom: 0; }
      #calendario .dispatch-calendar-heading .country-local { margin:4px 0 14px; padding:0; border:0; background:none; color:var(--muted); letter-spacing:0; font-size:13px; }
      #calendario .dispatch-calendar-toolbar {
        min-width:0; padding:11px 12px; display:flex; align-items:center; flex-wrap:wrap; gap:8px 14px;
        margin-bottom:12px; overflow:visible;
      }
      #calendario .dispatch-calendar-toolbar [hidden], #calendario .cal-semana[hidden] { display:none !important; }
      #calendario #dispatchCountryTabs { margin:0; padding:0 9px 0 0; border:0; border-right:1px solid var(--border); border-radius:0; background:none; }
      #dispatchToolbarDO, #dispatchToolbarJM { display:flex; flex:1 1 510px; flex-wrap:wrap; gap:7px; align-items:center; margin:0; min-width:0; }
      #dispatchToolbarDO #calSearch, #dispatchToolbarJM #jmCalSearch { flex:1 0 135px; min-width:0; width:auto; margin:0; }
      #dispatchToolbarDO .calendar-month-controls, #dispatchToolbarJM .calendar-month-controls { display:flex; gap:4px; align-items:center; }
      #calMesPicker, #jmCalMonth { max-width:100%; min-width:0; font-family:inherit; }
      #calendario .dispatch-calendar-toolbar .calendar-toolbar-menu { position:relative; }
      #calendario .dispatch-calendar-toolbar .calendar-toolbar-menu summary { list-style:none; cursor:pointer; }
      #calendario .dispatch-calendar-toolbar .calendar-toolbar-menu summary::-webkit-details-marker { display:none; }
      #calendario .dispatch-calendar-toolbar .calendar-toolbar-menu summary::after { content:' ▾'; margin-left:4px; }
      #calendario .dispatch-calendar-toolbar .calendar-toolbar-menu > div {
        position:absolute; right:0; z-index:5; top:calc(100% + 5px); min-width:130px;
        padding:6px; border:1px solid var(--border); border-radius:9px; background:var(--surface,#fff);
        box-shadow:var(--shadow-sm); display:grid; gap:4px;
      }
      #calendario .dispatch-calendar-toolbar .calendar-toolbar-menu > div button { white-space:nowrap; }
      #calendario .calendar-topbar { justify-content:flex-end; }
      #calendario .calendar-selection-notice { margin-right:auto; color:var(--muted); font-size:12px; }
      #calendario .calendar-selection-notice:empty { display:none; }
      #calendario .cal-week-title { flex-direction:row; align-items:center; padding:4px 8px; gap:5px; }
      #calendario .calendar-week-closed .cal-week-title {
        background:var(--surface-2,#f2f6ff); color:var(--text);
      }
      #calendario .calendar-week-toggle {
        border:0; background:transparent; color:inherit; font:inherit; cursor:pointer;
        flex:1 1 auto; min-width:0; display:flex; flex-wrap:wrap; align-items:center; gap:4px 12px;
        text-align:left; padding:7px 5px;
      }
      #calendario .calendar-week-toggle .calendar-fold-sign { font-size:18px; min-width:16px; }
      #calendario .calendar-week-png { white-space:nowrap; }
      #calendario .calendar-week-closed .calendar-week-png { border:1px solid var(--border); }
      #calendario .cal-carril-title { flex-wrap:wrap; }
      #calendario .calendar-lane-check {
        display:inline-flex; align-items:center; align-self:center; gap:4px; min-height:20px; background:transparent;
        border:0; padding:0; white-space:normal;
      }
      #calendario .calendar-lane-check input { width:15px; height:15px; margin:0; accent-color:var(--primary); cursor:pointer; }
      @media(max-width:720px) {
        #calendario #dispatchCountryTabs { border-right:0; }
        #calendario .dispatch-controls { flex-basis:100%; }
        #dispatchToolbarDO #calSearch, #dispatchToolbarJM #jmCalSearch { flex-basis:100%; }
        #calendario .dispatch-calendar-toolbar .calendar-toolbar-menu > div { right:auto; left:0; }
        #calendario .calendar-week-png { white-space:normal; max-width:42%; font-size:10px; }
      }
      .calendar-month-label { font-size:13px; font-weight:700; color:var(--muted); margin-right:4px; align-self:center; }
      .month-filter { border-radius:12px; padding:8px 16px; font-size:13px; }
      .cal-month-section { margin-bottom:18px; border:1px solid var(--border); border-radius:8px; overflow:hidden; background:var(--surface, #fff); box-shadow:var(--shadow-sm, 0 1px 2px rgba(15,23,42,0.05)); }
      .cal-week-title { background:var(--primary); color:#fff; font-size:14px; font-weight:800; padding:9px 12px; display:flex; align-items:center; justify-content:space-between; gap:10px; }
      .cal-week-title span { font-size:12px; font-weight:700; opacity:.9; }
      .cal-month-section .cal-semana { margin:0; padding:0; gap:0; }
      .cal-month-section .cal-dia-col { border-right:1px solid var(--border); padding:0 6px 10px; }
      .cal-month-section .cal-dia-header { background:var(--surface-2, #F8FAFC); color:var(--text); border-bottom:1px solid var(--border); padding:7px 6px; display:flex; align-items:center; justify-content:space-between; gap:6px; min-height:34px; }
      .cal-month-section .cal-dia-header strong { font-size:12px; }
      .cal-month-section .cal-dia-header small { font-size:10px; color:var(--muted); font-weight:600; }
      .cal-month-section .cal-dia-col:last-child { border-right:none; }
      .calendar-pdf-stage {
        position:fixed;
        left:0;
        top:0;
        width:1800px;
        max-width:none;
        background:#fff;
        color:#111827;
        padding:18px;
        z-index:2147483647;
        pointer-events:none;
      }
      .calendar-pdf-title {
        display:flex;
        align-items:flex-end;
        justify-content:space-between;
        gap:16px;
        margin-bottom:10px;
        color:#1B4F72;
        font-size:24px;
      }
      .calendar-pdf-title span { color:#475569; font-size:16px; font-weight:700; }
      .calendar-pdf-export .calendar-topbar { margin-bottom:6px; }
      .calendar-pdf-export .calendar-topbar > div:first-child { font-size:11px !important; }
      .calendar-pdf-export .cal-month-section { margin-bottom:8px; border-radius:6px; break-inside:avoid; }
      .calendar-pdf-export .cal-week-title { font-size:13px; padding:7px 10px; }
      .calendar-pdf-export .cal-dia-header { font-size:11px; padding:6px 4px; }
      .calendar-pdf-export .cal-dia-header small { font-size:9px; }
      .calendar-pdf-export .cal-dia-col { padding:0 4px 6px; }
      .calendar-pdf-export .cal-carril { margin-top:5px; }
      .calendar-pdf-export .cal-carril-header { font-size:9px; padding:3px 5px; }
      .calendar-pdf-export .cal-card {
        padding:5px;
        margin-top:4px;
        border-radius:5px;
        box-shadow:none;
        min-height:0;
      }
      .calendar-pdf-export .cal-card-name { font-size:9px; line-height:1.15; }
      .calendar-pdf-export .queue-card-meta,
      .calendar-pdf-export .cal-card-monto { font-size:8px; line-height:1.2; }
      .calendar-pdf-export .cal-card-topline,
      .calendar-pdf-export .cal-card-actions,
      .calendar-pdf-export .calendar-selection-bar,
      .calendar-pdf-export button,
      .calendar-pdf-export input { display:none !important; }
      .cal-carril-title {
        display:flex;
        align-items:center;
        justify-content:space-between;
        gap:8px;
      }
      .calendar-lane-select {
        border:1px solid rgba(255,255,255,0.35);
        border-radius:999px;
        background:rgba(255,255,255,0.2);
        color:inherit;
        cursor:pointer;
        font-size:9px;
        font-weight:800;
        line-height:1;
        padding:4px 7px;
        text-transform:none;
        white-space:nowrap;
      }
      .calendar-lane-select:hover { background:rgba(255,255,255,0.32); }
      .cal-card-topline {
        display:flex;
        align-items:center;
        justify-content:space-between;
        gap:8px;
        margin-bottom:4px;
      }
      .cal-card-check {
        display:flex;
        align-items:center;
        gap:6px;
        font-size:10px;
        color:var(--muted);
      }
      .cal-card-check input { accent-color: var(--primary); }
      .cal-card-selected {
        background: #FFF8D8;
        box-shadow: 0 0 0 2px rgba(245,197,66,0.55);
      }
      .calendar-notes-wrap {
        margin:8px 0 10px;
        display:grid;
        gap:6px;
      }
      .calendar-notes-head {
        display:flex;
        align-items:center;
        justify-content:space-between;
        gap:6px;
        font-size:10px;
        color:var(--muted);
        font-weight:800;
        text-transform:uppercase;
      }
      .calendar-note-add {
        border:1px solid #FACC15;
        background:#FEF3C7;
        color:#713F12;
        border-radius:999px;
        padding:3px 7px;
        font-size:10px;
        font-weight:800;
        cursor:pointer;
      }
      .calendar-dispatch-name { border:0; background:transparent; color:var(--text); font:inherit; font-size:12px; font-weight:800; text-align:left; padding:0; cursor:pointer; width:100%; overflow-wrap:anywhere; }
      .calendar-dispatch-code { color:var(--muted); font-size:10px; margin:3px 0 7px; }
      .calendar-dispatch-metrics { display:grid; grid-template-columns:repeat(2,minmax(0,1fr)); gap:7px 5px; margin:8px 0; }
      .calendar-dispatch-metrics div { min-width:0; }
      .calendar-dispatch-metrics dt { color:var(--muted); font-size:9px; line-height:1.3; }
      .calendar-dispatch-metrics dd { margin:2px 0 0; font-size:11px; font-weight:800; color:var(--text); overflow-wrap:anywhere; }
      .calendar-transit-chip { display:block; width:100%; border:1px solid color-mix(in srgb,var(--warning) 50%,var(--border)); border-radius:6px; background:color-mix(in srgb,var(--warning) 12%,var(--surface)); color:var(--text); padding:6px 7px; text-align:left; font:inherit; font-size:10px; line-height:1.5; margin:6px 0; cursor:pointer; overflow-wrap:anywhere; }
      .calendar-transit-chip:hover { border-color:var(--warning); }
      .cal-card:focus-visible,.calendar-dispatch-name:focus-visible,.calendar-transit-chip:focus-visible { outline:2px solid var(--primary); outline-offset:2px; }
      .calendar-dispatch-dialog { margin:auto; width:min(940px,calc(100% - 28px)); max-width:calc(100% - 28px); max-height:88vh; overflow:auto; border:1px solid var(--border); border-radius:14px; padding:22px; background:var(--glass-solid,var(--surface)); color:var(--text); box-shadow:0 22px 65px #0004; }
      .calendar-dispatch-dialog::backdrop { background:rgba(15,23,42,.5); }
      .calendar-dispatch-dialog header { display:flex; justify-content:space-between; gap:14px; align-items:flex-start; margin-bottom:16px; }
      .calendar-dispatch-dialog h2 { margin:3px 0 7px; font-size:21px; overflow-wrap:anywhere; }
      .calendar-dispatch-dialog h3 { font-size:14px; margin:18px 0 8px; }
      .calendar-dispatch-dialog p { font-size:12px; color:var(--muted); line-height:1.6; }
      .calendar-dispatch-dialog .calendar-detail-eyebrow { text-transform:uppercase; font-size:10px; font-weight:800; color:var(--secondary); letter-spacing:.8px; margin:0; }
      .calendar-dispatch-dialog .calendar-dispatch-metrics { grid-template-columns:repeat(4,minmax(0,1fr)); gap:12px; padding:14px; border:1px solid var(--border); border-radius:8px; }
      .calendar-dispatch-dialog .calendar-dispatch-metrics dt { font-size:11px; }
      .calendar-dispatch-dialog .calendar-dispatch-metrics dd { font-size:15px; }
      .calendar-dispatch-dialog .table-wrap { overflow-x:auto; max-width:100%; }
      .calendar-dispatch-dialog table { width:100%; }
      .calendar-dispatch-dialog td small { display:block; color:var(--muted); margin-top:4px; }
      .calendar-dispatch-extra { border-top:1px solid var(--border); margin-top:16px; }
      @media(max-width:600px) { .calendar-dispatch-dialog { padding:14px; } .calendar-dispatch-dialog .calendar-dispatch-metrics { grid-template-columns:repeat(2,minmax(0,1fr)); } }
      .calendar-note-list {
        display:grid;
        gap:5px;
      }
      .calendar-note-postit {
        text-align:left;
        border:1px solid #FDE68A;
        border-left:4px solid #F59E0B;
        border-radius:7px;
        background:#FFFBEB;
        color:#3F2B08;
        padding:7px 8px;
        box-shadow:0 1px 2px rgba(146,64,14,.08);
        cursor:pointer;
        width:100%;
      }
      .calendar-note-postit span {
        display:block;
        font-size:11px;
        line-height:1.35;
        font-weight:700;
        white-space:normal;
        overflow-wrap:anywhere;
      }
      .calendar-note-postit small {
        display:block;
        margin-top:4px;
        font-size:9px;
        color:#92400E;
        font-weight:800;
        text-transform:uppercase;
      }
      .commercial-toolbar {
        display:flex;
        align-items:center;
        justify-content:space-between;
        gap:10px;
        flex-wrap:wrap;
        margin-bottom:12px;
      }
      .commercial-quick,
      .commercial-actions { display:flex; align-items:center; gap:6px; flex-wrap:wrap; }
      .commercial-quick span { font-size:11px; font-weight:700; color:var(--muted); }
      .commercial-filter-grid {
        display:grid;
        grid-template-columns: minmax(220px, 1.4fr) repeat(4, minmax(140px, 1fr));
        gap:8px;
        margin-bottom:12px;
      }
      .commercial-calendar { display:flex; flex-direction:column; gap:14px; }
      .commercial-day {
        border:1px solid var(--border);
        border-radius:10px;
        overflow:hidden;
        background:var(--surface, #fff);
        box-shadow:var(--shadow-sm, 0 1px 2px rgba(15,23,42,0.05));
      }
      .commercial-day-head {
        display:flex;
        align-items:center;
        justify-content:space-between;
        gap:12px;
        padding:10px 12px;
        background:var(--primary);
        color:#fff;
        font-size:13px;
        font-weight:700;
      }
      .commercial-day-head span { display:block; font-size:11px; font-weight:500; opacity:.86; margin-top:2px; }
      .commercial-client-grid { display:grid; grid-template-columns:repeat(auto-fit, minmax(420px, 1fr)); gap:10px; padding:10px; }
      .commercial-client-card { border:1px solid var(--border); border-radius:8px; background:var(--surface, #fff); overflow:hidden; box-shadow:var(--shadow-sm, 0 1px 2px rgba(15,23,42,0.05)); }
      .commercial-client-head {
        display:flex;
        align-items:flex-start;
        justify-content:space-between;
        gap:10px;
        padding:10px 12px;
        background:var(--surface-2, #F8FAFC);
        border-bottom:1px solid var(--border);
        font-size:12px;
      }
      .commercial-client-head strong { color:var(--primary); font-size:13px; }
      .commercial-client-head span { display:block; color:var(--muted); font-size:11px; margin-top:2px; }
      .commercial-client-head > div:last-child { text-align:right; font-weight:800; color:var(--text); white-space:nowrap; }
      .commercial-table-wrap { overflow:auto; }
      .commercial-detail-table { width:100%; border-collapse:collapse; font-size:11px; min-width:760px; }
      .commercial-detail-table th { background:#F8FAFC; color:#334155; text-align:left; padding:7px 8px; border-bottom:1px solid var(--border); font-size:10px; text-transform:uppercase; }
      .commercial-detail-table td { padding:7px 8px; border-bottom:1px solid var(--border); vertical-align:top; }
      .commercial-detail-table tr:last-child td { border-bottom:none; }
      .commercial-detail-table th:nth-child(4),
      .commercial-detail-table td:nth-child(4) { min-width:260px; }
      .commercial-section-label { padding:8px 12px; font-size:11px; font-weight:800; text-transform:uppercase; color:#166534; background:#F0FDF4; border-bottom:1px solid var(--border); }
      .commercial-section-label.muted { color:#6B7280; background:#F8FAFC; border-top:1px solid var(--border); }
      .commercial-muted-table { opacity:.74; }
      .commercial-muted-table .commercial-detail-table td { color:var(--muted); }
      .commercial-pdf-stage {
        position:fixed;
        left:-10000px;
        top:0;
        width:900px;
        background:#fff;
        color:#111827;
        padding:20px;
        z-index:-1;
      }
      .commercial-pdf-title {
        display:flex;
        align-items:flex-end;
        justify-content:space-between;
        gap:16px;
        margin-bottom:12px;
        color:#1B4F72;
        font-size:22px;
      }
      .commercial-pdf-title span { color:#475569; font-size:12px; font-weight:700; }
      .commercial-pdf-export .commercial-day { margin-bottom:12px; break-inside:avoid; }
      .commercial-pdf-export .commercial-client-grid { display:block; padding:8px; }
      .commercial-pdf-export .commercial-client-card { margin-bottom:8px; break-inside:avoid; }
      .commercial-pdf-export .commercial-detail-table { min-width:0; font-size:8px; }
      .commercial-pdf-export .commercial-detail-table th,
      .commercial-pdf-export .commercial-detail-table td { padding:4px; }
      .commercial-pdf-export .commercial-detail-table th:nth-child(3),
      .commercial-pdf-export .commercial-detail-table td:nth-child(3) { min-width:180px; }
      @media (max-width: 980px) {
        .commercial-filter-grid { grid-template-columns:1fr 1fr; }
        .commercial-client-grid { grid-template-columns:1fr; }
      }
      @media (max-width: 620px) {
        .commercial-filter-grid { grid-template-columns:1fr; }
        .commercial-day-head,
        .commercial-client-head { align-items:flex-start; flex-direction:column; }
        .commercial-client-head > div:last-child { text-align:left; }
      }

      .route-catalog-board { display:grid; grid-template-columns:repeat(auto-fit, minmax(280px, 1fr)); gap:12px; align-items:start; }
      .route-catalog-col { border:1px solid var(--border); border-radius:8px; background:var(--surface, #fff); overflow:hidden; min-height:140px; box-shadow:var(--shadow-sm); }
      .route-catalog-col.drag-over { box-shadow:0 0 0 2px rgba(0,166,118,.25); border-color:var(--secondary); }
      .route-catalog-col.pending { border-color:#FDE68A; }
      .route-catalog-head { display:flex; justify-content:space-between; gap:10px; align-items:flex-start; padding:10px 12px; background:var(--primary); color:#fff; }
      .route-catalog-head strong { font-size:13px; overflow-wrap:anywhere; }
      .route-catalog-head span { font-size:11px; font-weight:700; opacity:.86; white-space:nowrap; }
      .route-catalog-col.pending .route-catalog-head { background:#92400E; }
      .route-catalog-body { display:grid; gap:8px; padding:10px; }
      .route-client-card { width:100%; border:1px solid var(--border); background:var(--surface, #fff); border-radius:8px; padding:9px 10px; display:flex; justify-content:space-between; gap:10px; text-align:left; cursor:pointer; color:var(--text); }
      .route-client-card:hover { border-color:var(--secondary); box-shadow:0 1px 4px rgba(15,23,42,.10); }
      .route-client-card span { min-width:0; }
      .route-client-card strong { display:block; font-size:12px; overflow-wrap:anywhere; }
      .route-client-card small { display:block; color:var(--muted); font-size:11px; margin-top:3px; }
      .route-client-card em { align-self:flex-start; border-radius:999px; padding:3px 7px; font-size:10px; font-style:normal; font-weight:800; background:#F0FDF4; color:#166534; white-space:nowrap; }
      .route-card-actions { display:flex; flex-direction:column; align-items:flex-end; gap:6px; flex:0 0 150px; }
      .route-assign-select { width:150px; max-width:100%; border:1px solid var(--border); border-radius:8px; padding:6px 8px; font-size:11px; background:var(--surface, #fff); color:var(--text); }
      .route-client-card.pending { background:#FFFBEB; border-color:#FDE68A; }
      .route-client-card.pending em { background:#FEF3C7; color:#92400E; }
      .route-catalog-empty { color:var(--muted); font-size:12px; padding:8px; text-align:center; }
      .control-history-head { display:flex; justify-content:space-between; align-items:center; gap:10px; margin-bottom:8px; }
      .control-history-panel { margin-bottom:16px; }
      .control-history-table { min-width:720px; }
      .routes-view-shell #rutasContainer::before {
        content: 'Exporta la fecha activa a Excel con un resumen por carril y el detalle por ruta.';
        display:block;
        margin-bottom:12px;
        padding:12px 14px;
        border:1px solid var(--border);
        border-radius:12px;
        background:#fff;
        color:var(--muted);
        font-size:12px;
      }
      @media (max-width: 760px) {
        #calMesNav {
          display:flex;
          gap:6px;
          overflow-x:auto;
          flex-wrap:nowrap;
          padding-bottom:6px;
          -webkit-overflow-scrolling:touch;
        }
        #calMesNav .month-filter,
        #calMesNav .filter-btn {
          flex:0 0 auto;
          white-space:nowrap;
          padding:7px 10px;
          font-size:12px;
        }
        .calendar-topbar {
          align-items:stretch;
          flex-direction:column;
          gap:8px;
          margin-left:0;
        }
        .calendar-selection-bar {
          display:grid;
          grid-template-columns:1fr 1fr;
          gap:8px;
        }
        .calendar-selection-bar .badge {
          grid-column:1 / -1;
          text-align:center;
          padding:6px 8px;
        }
        .calendar-selection-bar .btn {
          width:100%;
          justify-content:center;
        }
        .cal-month-section {
          border-radius:8px;
          overflow:hidden;
          margin-bottom:14px;
        }
        .cal-week-title {
          align-items:flex-start;
          flex-direction:column;
          gap:2px;
          font-size:13px;
        }
        .cal-month-section .cal-semana {
          display:grid !important;
          grid-template-columns:1fr !important;
        }
        .cal-month-section .cal-dia-col {
          border-right:none !important;
          border-bottom:1px solid var(--border);
          padding:0 8px 10px;
        }
        .cal-month-section .cal-dia-col:last-child { border-bottom:none; }
        .cal-month-section .cal-dia-header {
          position:sticky;
          top:0;
          z-index:2;
          margin:0 -8px 8px;
          padding:8px 10px;
        }
        .cal-carril {
          margin-top:8px;
          border:1px solid var(--border);
          border-radius:8px;
          padding:8px;
          background:#fff;
        }
        .cal-carril-header {
          display:block;
          text-align:center;
          margin:-8px -8px 8px;
          border-radius:8px 8px 0 0;
          padding:7px 8px;
        }
        .cal-card {
          min-height:0;
          padding:10px !important;
          margin-top:8px;
          border-radius:8px;
        }
        .cal-card-name {
          font-size:13px;
          line-height:1.25;
          overflow-wrap:anywhere;
        }
        .cal-card-actions {
          display:grid;
          grid-template-columns:1fr 1fr 44px;
          gap:6px;
          align-items:center;
        }
        .cal-card-actions .btn {
          width:100%;
          justify-content:center;
        }
        .queue-route-header,
        .import-excel-header,
        .commercial-toolbar,
        .commercial-quick,
        .commercial-actions,
        .theme-settings-head {
          align-items:stretch;
          flex-direction:column;
        }
        .queue-route-header .btn,
        .commercial-actions .btn,
        .commercial-quick .filter-btn {
          width:100%;
          justify-content:center;
        }
        .queue-card {
          border-radius:8px;
          padding:10px;
        }
        .route-add-form,
        .role-permission-toolbar,
        .commercial-filter-grid {
          grid-template-columns:1fr !important;
        }
        .data-table input.form-control,
        .data-table select.form-control {
          min-width:120px !important;
        }
        .role-permission-table {
          min-width:520px;
        }
        .permission-chip {
          white-space:normal;
          overflow-wrap:anywhere;
        }
        .import-excel-table {
          min-width:0;
          table-layout:auto;
        }
        .import-excel-table thead { display:none; }
        .import-excel-table,
        .import-excel-table tbody,
        .import-excel-table tr,
        .import-excel-table td {
          display:block;
          width:100% !important;
        }
        .import-excel-table tr {
          border-bottom:1px solid var(--border);
          padding:8px 0;
        }
        .import-excel-table td {
          border-bottom:none;
          padding:7px 10px;
        }
        .import-excel-table td:nth-child(4) .btn,
        .import-table-actions .btn {
          width:100%;
        }
        .commercial-client-grid {
          grid-template-columns:1fr;
          padding:8px;
        }
        .commercial-day-head,
        .commercial-client-head {
          align-items:flex-start;
          flex-direction:column;
        }
        .commercial-client-head > div:last-child {
          text-align:left;
          white-space:normal;
        }
        .commercial-table-wrap {
          margin-left:-8px;
          margin-right:-8px;
          -webkit-overflow-scrolling:touch;
        }
        .commercial-detail-table {
          min-width:760px;
        }
        html,
        body {
          width:100%;
          max-width:100%;
          overflow-x:hidden;
        }
        #mainLayout,
        #content,
        .view,
        .card {
          min-width:0;
          max-width:100%;
        }
        #sidebar {
          position:fixed !important;
          left:0 !important;
          right:0 !important;
          bottom:0 !important;
          width:100% !important;
          height:92px !important;
          min-height:92px !important;
          max-height:92px !important;
          display:flex !important;
          flex-direction:row !important;
          gap:8px !important;
          padding:8px 10px calc(8px + env(safe-area-inset-bottom)) !important;
          overflow-x:auto !important;
          overflow-y:hidden !important;
          -webkit-overflow-scrolling:touch;
        }
        .nav-btn {
          flex:0 0 118px !important;
          min-width:118px !important;
          width:118px !important;
          min-height:70px !important;
          height:70px !important;
          padding:8px 8px !important;
          font-size:12px !important;
          flex-direction:column;
          gap:4px;
          text-align:center;
          white-space:normal;
        }
        .nav-btn span.nav-label {
          display:block !important;
          line-height:1.12;
        }
        .nav-icon::before {
          font-size:20px !important;
        }
        .brand-header-logo {
          width:154px;
          min-width:132px;
          height:34px;
          order:0;
        }
        #appHeader h1 { display:none !important; }
        #mainLayout {
          padding-bottom:104px !important;
        }
        #content,
        .view.active {
          min-height:calc(100vh - 170px);
        }
        .password-field-wrap {
          display:grid;
          grid-template-columns:1fr auto;
        }
        .route-cost-alert-list {
          grid-template-columns:1fr;
        }
        .theme-option-grid {
          grid-template-columns:1fr !important;
        }
      }
      @media (max-width: 420px) {
        .calendar-selection-bar,
        .cal-card-actions {
          grid-template-columns:1fr;
        }
        .cal-card-actions span {
          text-align:center;
        }
        .commercial-detail-table,
        .data-table {
          min-width:680px;
        }
      }
      body.theme-light {
        --primary:#111827;
        --secondary:#00A676;
        --warning:#F5C542;
        --danger:#B42318;
        --bg:#EEF2F6;
        --card:#FFFFFF;
        --border:#D6DEE8;
        --text:#17212B;
        --muted:#667085;
        --soft:#F8FAFC;
        --header:#0B1220;
        --icon:#17212B;
        --surface:#FFFFFF;
        --surface-2:#F8FAFC;
        --shadow-sm:0 1px 2px rgba(15,23,42,0.05);
      }
      body.theme-dark {
        --primary:#D7E7F5;
        --secondary:#7FD49B;
        --warning:#F7C948;
        --danger:#FF9B8D;
        --bg:#0F141A;
        --card:#171E26;
        --border:#2A3440;
        --text:#E7EDF3;
        --muted:#A5B1BE;
        --soft:#111820;
        --header:#101820;
        --icon:#F8FAFC;
        --surface:#171E26;
        --surface-2:#111820;
        --shadow-sm:0 1px 2px rgba(0,0,0,0.22);
      }
      body.theme-brand {
        --primary:#161616;
        --secondary:#1F7A3A;
        --warning:#C28A00;
        --danger:#B42318;
        --bg:#F7F6F1;
        --card:#FFFFFF;
        --border:#DDD8C8;
        --text:#181818;
        --muted:#68635B;
        --soft:#FFF7D6;
        --header:#F4C900;
        --icon:#111111;
        --surface:#FFFFFF;
        --surface-2:#FFFDF3;
        --shadow-sm:0 1px 2px rgba(85,70,0,0.08);
      }
      body.theme-light {
        background:var(--bg);
      }
      body.theme-dark {
        background:var(--bg);
      }
      body.theme-brand {
        background:var(--bg);
      }
      body.theme-dark,
      body.theme-dark #content { color:var(--text); }
      body.theme-dark .card,
      body.theme-dark .stat-box,
      body.theme-dark .kpi-card,
      body.theme-dark .chart-card,
      body.theme-dark .queue-card,
      body.theme-dark .sol-card,
      body.theme-dark .commercial-day,
      body.theme-dark .commercial-client-card,
      body.theme-dark .config-client-list,
      body.theme-dark .config-client-item,
      body.theme-dark .import-excel-card,
      body.theme-dark .import-excel-header { background:var(--surface) !important; color:var(--text); border-color:var(--border) !important; }
      body.theme-dark .search-input,
      body.theme-dark .form-control,
      body.theme-dark .nota-input,
      body.theme-dark input,
      body.theme-dark select,
      body.theme-dark textarea { background:#111820 !important; color:var(--text) !important; border-color:var(--border) !important; }
      body.theme-dark .data-table td,
      body.theme-dark .commercial-detail-table td,
      body.theme-dark .import-excel-table td { background:rgba(23,30,38,0.62); color:var(--text); border-color:var(--border); }
      body.theme-dark .data-table th,
      body.theme-dark .commercial-detail-table th,
      body.theme-dark .import-excel-table th,
      body.theme-dark .com-th { background:#222C36 !important; color:#F8FAFC !important; }
      body.theme-dark .cal-month-section,
      body.theme-dark .cal-dia-col,
      body.theme-dark .cal-card { background:var(--surface) !important; border-color:var(--border) !important; color:var(--text); }
      body.theme-dark .cal-dia-header,
      body.theme-dark .commercial-day-head { background:#111820 !important; color:var(--text); border-color:var(--border); }
      body.theme-brand #appHeader { background:var(--header); color:#111; border-bottom:1px solid #D7B400; }
      body.theme-brand #saveStateBtn,
      body.theme-brand #sapHeaderInfo { color:#111; border-color:rgba(0,0,0,.24); background:rgba(255,255,255,.36); }
      #appHeader .logo { font-size:20px; color:currentColor; filter:grayscale(1); }
      body.theme-brand .btn-primary,
      body.theme-brand .data-table th,
      body.theme-brand .cal-week-title,
      body.theme-brand .com-th { background:#161616 !important; color:#fff !important; }
      body.theme-brand .nav-btn.active { background:#161616; color:#fff; }
      body.theme-brand .stat-value,
      body.theme-brand .kpi-val,
      body.theme-brand .card-title,
      body.theme-brand .view-title { color:#161616; }
      body.theme-dark #appHeader { background:var(--header); color:var(--text); border-color:var(--border); }
      body.theme-dark #sidebar { background:var(--surface); color:var(--text); border-color:var(--border); }
      body.theme-dark .nav-btn { color:var(--text); }
      body.theme-dark .nav-btn:hover { background:#1D2630; }
      body.theme-dark .nav-btn.active { background:#E7EDF3; color:#101820; }
      body.theme-dark .btn-outline { background:#111820; color:var(--text); border-color:var(--border); }
      body.theme-light #appHeader { background:var(--header); }
      body.theme-light #sidebar { background:#0F172A; border-color:#1E293B; }
      body.theme-light .nav-btn { color:#D7DEE8; }
      body.theme-light .nav-btn:hover { background:#182235; color:#fff; }
      body.theme-light .nav-btn.active { background:var(--warning); color:#111827; }
      body.theme-brand #sidebar { background:var(--surface); }
      .nav-icon {
        width:22px;
        display:inline-flex;
        justify-content:center;
        color:currentColor;
        font-size:0 !important;
        line-height:1;
      }
      .nav-icon::before { font-size:17px; font-weight:800; color:currentColor; }
      #nav-importar .nav-icon::before { content:'↓'; }
      #nav-dashboard .nav-icon::before { content:'▥'; }
      #nav-calendario .nav-icon::before { content:'□'; }
      #nav-comercial .nav-icon::before { content:'$'; }
      #nav-rutas .nav-icon::before { content:'⇄'; }
      #nav-importaciones .nav-icon::before { content:'↗'; }
      #nav-materialesTransito .nav-icon::before { content:'⇥'; }
      #nav-prioridades .nav-icon::before { content:'!'; }
      #nav-incidenciasDespacho .nav-icon::before { content:'⚠'; }
      #nav-configClientes .nav-icon::before { content:'⚙'; }
      #nav-solicitudesAlmacen .nav-icon::before { content:'▤'; }
      #nav-almacen .nav-icon::before { content:'▦'; }
      .theme-settings-card { padding:16px; }
      .theme-settings-head { display:flex; align-items:flex-start; justify-content:space-between; gap:12px; margin-bottom:12px; }
      .theme-settings-sub { color:var(--muted); font-size:12px; margin-top:-6px; }
      .theme-option-grid { display:grid; grid-template-columns:repeat(3, minmax(0, 1fr)); gap:10px; }
      .theme-option {
        background:var(--surface);
        border:1px solid var(--border);
        color:var(--text);
        border-radius:10px;
        padding:10px;
        text-align:left;
        cursor:pointer;
        display:grid;
        gap:5px;
        box-shadow:var(--shadow-sm);
      }
      .theme-option:hover, .theme-option.active { border-color:var(--primary); box-shadow:0 0 0 2px color-mix(in srgb, var(--primary) 16%, transparent); }
      .theme-option strong { font-size:13px; }
      .theme-option small { color:var(--muted); font-size:11px; line-height:1.35; }
      .theme-preview { height:34px; border-radius:7px; border:1px solid var(--border); display:block; }
      .theme-preview-light { background:linear-gradient(90deg,#123F5D 0 24%,#fff 24% 66%,#F5F6F8 66%); }
      .theme-preview-dark { background:linear-gradient(90deg,#101820 0 24%,#171E26 24% 66%,#0F141A 66%); }
      .theme-preview-brand { background:linear-gradient(90deg,#F4C900 0 24%,#fff 24% 66%,#161616 66%); }
      @media (max-width: 760px) { .route-add-form, .role-permission-toolbar, .incident-form-grid, .incident-report-grid { grid-template-columns:1fr; } }
      @media (max-width: 760px) { .theme-option-grid { grid-template-columns:1fr; } }


      .transit-module { display:grid; gap:14px; }
      .transit-hero { display:flex; justify-content:space-between; gap:14px; align-items:flex-start; padding:18px; border:1px solid var(--border); border-radius:12px; background:var(--surface); box-shadow:var(--shadow-sm); }
      .transit-hero h2 { margin:0 0 4px; font-size:20px; }
      .transit-hero p { margin:0; color:var(--muted); font-size:13px; max-width:760px; line-height:1.5; }
      .transit-form-grid { display:grid; grid-template-columns:repeat(4, minmax(0, 1fr)); gap:10px; align-items:end; }
      .transit-kpis { display:grid; grid-template-columns:repeat(4, minmax(0, 1fr)); gap:10px; }
      .transit-kpi { border:1px solid var(--border); border-radius:10px; padding:12px; background:var(--surface); box-shadow:var(--shadow-sm); }
      .transit-kpi strong { display:block; font-size:22px; }
      .transit-kpi span { color:var(--muted); font-size:11px; text-transform:uppercase; font-weight:800; }
      .transit-table-wrap { overflow:auto; border:1px solid var(--border); border-radius:10px; background:var(--surface); }
      .transit-table { width:100%; border-collapse:collapse; font-size:12px; }
      .transit-table th, .transit-table td { padding:8px 10px; border-bottom:1px solid var(--border); text-align:left; vertical-align:top; }
      .transit-table th { font-size:10px; text-transform:uppercase; letter-spacing:.04em; color:var(--muted); background:var(--bg); }
      .transit-alert { margin-top:6px; padding:6px 8px; border-radius:8px; border:1px solid color-mix(in srgb, var(--warning) 45%, var(--border)); background:color-mix(in srgb, var(--warning) 14%, transparent); color:var(--text); font-size:11px; line-height:1.35; }
      @media (max-width: 760px) { .transit-hero { display:grid; } .transit-form-grid, .transit-kpis { grid-template-columns:1fr; } }
      .incident-module { display:grid; gap:14px; }
      .incident-hero { display:flex; justify-content:space-between; gap:14px; align-items:flex-start; padding:18px; border:1px solid var(--border); border-radius:12px; background:var(--surface); box-shadow:var(--shadow-sm); }
      .incident-hero h2 { margin:0 0 4px; font-size:20px; }
      .incident-hero p { margin:0; color:var(--muted); font-size:13px; max-width:760px; line-height:1.5; }
      .incident-form-grid { display:grid; grid-template-columns:repeat(4, minmax(0, 1fr)); gap:10px; align-items:end; }
      .incident-form-grid .wide { grid-column:span 2; }
      .incident-form-grid textarea { min-height:76px; resize:vertical; }
      .incident-kpis { display:grid; grid-template-columns:repeat(4, minmax(0, 1fr)); gap:10px; }
      .incident-kpi { border:1px solid var(--border); border-radius:10px; padding:12px; background:var(--surface); box-shadow:var(--shadow-sm); }
      .incident-kpi strong { display:block; font-size:22px; }
      .incident-kpi span { color:var(--muted); font-size:11px; text-transform:uppercase; font-weight:800; }
      .incident-report-grid { display:grid; grid-template-columns:minmax(260px, .85fr) minmax(360px, 1.15fr); gap:10px; }
      .incident-chart-card { border:1px solid var(--border); border-radius:10px; padding:12px; background:var(--surface); box-shadow:var(--shadow-sm); min-height:260px; }
      .incident-chart-card h3 { margin:0 0 10px; font-size:14px; }
      .incident-chart-card svg { width:100%; height:auto; display:block; }
      .incident-list { display:grid; gap:10px; }
      .incident-card { border:1px solid var(--border); border-radius:10px; background:var(--surface); padding:12px; display:grid; grid-template-columns:minmax(0, 1fr) auto; gap:10px; box-shadow:var(--shadow-sm); }
      .incident-card-title { display:flex; flex-wrap:wrap; gap:8px; align-items:center; font-weight:900; }
      .incident-card-meta { color:var(--muted); font-size:12px; line-height:1.5; margin-top:5px; }
      .incident-evidence { width:84px; height:64px; border-radius:8px; border:1px solid var(--border); object-fit:cover; background:var(--bg); }
      .incident-type-chip { display:inline-flex; align-items:center; border-radius:999px; padding:3px 8px; font-size:11px; font-weight:900; background:color-mix(in srgb, var(--danger) 12%, transparent); color:var(--danger); }
      .incident-status-chip { display:inline-flex; align-items:center; border-radius:999px; padding:3px 8px; font-size:11px; font-weight:900; background:color-mix(in srgb, var(--primary) 10%, transparent); color:var(--primary); }
      .incident-photo-preview { max-width:130px; max-height:92px; object-fit:cover; border:1px solid var(--border); border-radius:8px; display:none; }
      @media (max-width: 760px) {
        .incident-hero, .incident-card { grid-template-columns:1fr; display:grid; }
        .incident-form-grid .wide { grid-column:auto; }
        .incident-kpis { grid-template-columns:repeat(2, minmax(0, 1fr)); }
        .incident-evidence { width:100%; height:150px; }
      }
      details summary { list-style:none; }
      details summary::-webkit-details-marker { display:none; }
    `;
    document.head.appendChild(style);
  }



  function ensureTransitMaterials() {
    APP.transitMaterials = Array.isArray(APP.transitMaterials) ? APP.transitMaterials : [];
    APP.transitMaterials.forEach(item => {
      item.id = item.id || ('tm-' + Date.now() + '-' + Math.random().toString(16).slice(2));
      item.factura = text(item.factura || item.invoice || item.documento);
      item.eta = parseImportBulkDate(item.eta || item.fechaLlegada || item.fecha || '');
      item.codigoMaterial = text(item.codigoMaterial || item.material || item.articulo || item.codigo);
      item.descripcion = text(item.descripcion || item.descripcionMaterial || item.descripcionArticulo);
      item.cantidad = num(item.cantidad || item.qty || item.quantity);
      item.cliente = text(item.cliente || item.clienteNombre || item.destino);
      item.importacionId = text(item.importacionId || '');
      item.createdAt = item.createdAt || nowIso();
      item.updatedAt = item.updatedAt || item.createdAt;
    });
    APP.transitMaterials = APP.transitMaterials.filter(item => item.codigoMaterial && item.cantidad > 0);
  }

  function transitMaterialKey(value) {
    return normKey(value);
  }

  function transitMaterialStatus(item) {
    if (!item.eta) return 'Sin ETA';
    const state = importEtaState({ eta: item.eta, etapa: 'embarcado' });
    return state.label;
  }

  function getTransitMatchesForLine(line) {
    ensureTransitMaterials();
    const materialKey = transitMaterialKey(line && line.articulo);
    if (!materialKey) return { total: 0, complete: false, eta: '', facturas: [], rows: [] };
    const rows = APP.transitMaterials
      .filter(item => TMSDomain.activeTransit(item) && transitMaterialKey(item.codigoMaterial) === materialKey && (!item.cliente || [line.clienteId, line.clienteNombre].some(value => normKey(value) === normKey(item.cliente))))
      .sort((a, b) => text(a.eta || '9999-99-99').localeCompare(text(b.eta || '9999-99-99')));
    const pending = num(line && line.cantidadPendiente);
    let running = 0;
    let eta = '';
    const used = [];
    rows.forEach(item => {
      if (running < pending) {
        running += num(item.cantidad);
        eta = item.eta || eta;
        used.push(item);
      }
    });
    return {
      total: rows.reduce((sum, item) => sum + num(item.cantidad), 0),
      complete: pending > 0 && running >= pending,
      eta,
      facturas: uniqueTexts(used.map(item => item.factura).filter(Boolean)),
      rows
    };
  }

  function transitRecommendationForLines(lines) {
    return (lines || []).map(row => {
      const line = row.item || row;
      const info = TMSDomain.transitForLine(line, APP.transitMaterials);
      return info.note ? `Pedido ${line.pedidoCliente || 'sin identificar'} · ${line.articulo || ''}: ${info.note}` : '';
    }).filter(Boolean).join(' · ');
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
      createdAt: nowIso(),
      updatedAt: nowIso()
    };
  }

  function parseTransitRowsFromObjects(rows, defaults) {
    return (rows || []).map(row => {
      const material = pickField(row, ['Referencia', 'REF', 'Código material', 'Codigo material', 'Material', 'Artículo', 'Articulo', 'SKU', 'Producto']);
      const descripcion = pickField(row, ['Descripción', 'Descripcion', 'Descripción material', 'Descripcion material', 'Texto breve', 'Producto descripción', 'Producto descripcion']);
      const cantidad = pickField(row, ['Cantidad', 'Cantidad factura', 'Qty', 'Quantity', 'Unidades']);
      const factura = pickField(row, ['Factura', 'Invoice', 'Documento', 'Factura importación', 'Factura importacion', 'Referencia factura']) || defaults.factura;
      const eta = pickField(row, ['ETA', 'Fecha llegada', 'Fecha ETA', 'Llegada']) || defaults.eta;
      const cliente = pickField(row, ['Cliente', 'Destino', 'Solicitante']) || defaults.cliente;
      return normalizeTransitMaterial({ factura, eta, codigoMaterial: material, descripcion, cantidad, cliente });
    }).filter(Boolean);
  }

  function transitMaterialIdentity(row) {
    return JSON.stringify([TMSDomain.invoiceKey(row), text(row.codigoMaterial).toUpperCase(), text(row.eta), normKey(row.cliente)]);
  }

  function transitEntryHeader(matrix) {
    const fields = {code:['codigoclientedelproducto'],description:['descripciondeproducto','descripciondelproducto','descripcionproducto'],quantity:['cantidadsolicitada'],invoice:['facturano','nofactura','numerodefactura','factura'],eta:['eta','fechallegada','fechaeta','llegada'],client:['clienteasignado'],order:['pedidodom'],supplierReference:['referenciaproveedor'],packslip:['packslip'],supplier:['proveedor'],shipment:['referenciaembarque']};
    for(let row=0;row<Math.min(matrix.length,60);row++){
      const labels=(matrix[row]||[]).map(normKey), mapping={};
      Object.entries(fields).forEach(([field,aliases])=>{const column=labels.findIndex(label=>aliases.includes(label));if(column>=0)mapping[field]=column;});
      if(mapping.code!==undefined && mapping.quantity!==undefined && mapping.invoice!==undefined)return {row,mapping};
    }
    return null;
  }

  function parseTransitEntryRows(matrix, header, defaults, source) {
    const result=[];const map=header.mapping;
    for(let index=header.row+1;index<matrix.length;index++){
      const row=matrix[index]||[];if(!row.some(value=>text(value)))continue;
      const get=field=>map[field]===undefined?'':row[map[field]];
      const rawCode=get('code'), code=text(rawCode), rawQuantity=get('quantity');
      if(normKey(code)==='codigoclientedelproducto' && normKey(rawQuantity)==='cantidadsolicitada')continue;
      if(!code && /^(total|subtotal|totalgeneral)$/.test(normKey(row.find(value=>text(value)))))continue;
      if(!code && !text(rawQuantity) && !text(get('invoice')))continue;
      const where=`Hoja ${source.sheet}, fila ${index+1}`;
      if(!code)throw new Error(`${where}: falta el código del producto.`);
      if(typeof rawCode==='number' && !Number.isSafeInteger(rawCode))throw new Error(`${where}: guarda el código del producto como texto.`);
      if(!text(rawQuantity) || (typeof rawQuantity==='number' && !Number.isFinite(rawQuantity)) || (typeof rawQuantity!=='number' && !/^[+\-\d.,\s]+$/.test(text(rawQuantity))))throw new Error(`${where}: cantidad solicitada no válida.`);
      let numeric=typeof rawQuantity==='number'?rawQuantity:text(rawQuantity).replace(/\s/g,'');
      if(typeof numeric==='string'){
        if(numeric.includes(',')&&numeric.includes('.'))numeric=numeric.lastIndexOf(',')>numeric.lastIndexOf('.')?numeric.replace(/\./g,'').replace(',','.'):numeric.replace(/,/g,'');
        else if(numeric.includes(','))numeric=/^[+-]?\d{1,3}(,\d{3})+$/.test(numeric)?numeric.replace(/,/g,''):numeric.replace(',','.');
      }
      const quantity=Number(numeric);if(!Number.isFinite(quantity)||quantity<0)throw new Error(`${where}: cantidad solicitada no válida.`);if(quantity===0)continue;
      const invoice=text(get('invoice')||defaults.factura);if(!invoice)throw new Error(`${where}: falta Factura No.; indícala en la planilla o en el formulario.`);
      let eta=get('eta')||defaults.eta||'';
      if(typeof eta==='number'){
        const date=XLSX.SSF.parse_date_code(eta,{date1904:!!source.date1904});
        if(!date)throw new Error(`${where}: ETA no válida.`);
        eta=`${date.y}-${String(date.m).padStart(2,'0')}-${String(date.d).padStart(2,'0')}`;
      }
      eta=parseImportBulkDate(eta);
      if(eta){const date=new Date(eta+'T12:00:00Z');if(!/^\d{4}-\d{2}-\d{2}$/.test(eta)||!Number.isFinite(date.getTime())||date.toISOString().slice(0,10)!==eta)throw new Error(`${where}: ETA no válida.`);}
      const item=normalizeTransitMaterial({codigoMaterial:code,descripcion:get('description'),cantidad:quantity,factura:invoice,eta,cliente:get('client')||defaults.cliente});
      item.entradaMercancia={lineas:[{archivo:source.fileName,hoja:source.sheet,fila:index+1,pedidoDom:text(get('order')),referenciaProveedor:text(get('supplierReference')),packslip:text(get('packslip')),proveedor:text(get('supplier')),referenciaEmbarque:text(get('shipment'))}]};
      result.push(item);
    }
    return result;
  }

  function consolidateTransitEntryRows(rows) {
    const grouped=new Map();
    rows.forEach(row=>{
      const key=transitMaterialIdentity(row), prior=grouped.get(key);
      if(prior){prior.cantidad=Math.round((prior.cantidad+row.cantidad)*1e10)/1e10;prior.entradaMercancia.lineas.push(...row.entradaMercancia.lineas);}
      else grouped.set(key,row);
    });
    return [...grouped.values()];
  }

  function parseTransitMaterialsFromText(rawText, defaults) {
    const rows = String(rawText || '').replace(/\r/g, '\n').split('\n').map(line => text(line)).filter(Boolean);
    return rows.map(line => {
      const clean = line.replace(/\s{2,}/g, ' ');
      const match = clean.match(/^([A-Z0-9._-]{4,})\s+(.+?)\s+(-?\d+(?:[,.]\d+)?)$/i);
      if (!match) return null;
      return normalizeTransitMaterial({ factura: defaults.factura, eta: defaults.eta, codigoMaterial: match[1], descripcion: match[2], cantidad: match[3], cliente: defaults.cliente });
    }).filter(Boolean);
  }

  async function extractPdfText(file) {
    if (!window.pdfjsLib) {
      await loadScriptOnce('https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js');
      if (window.pdfjsLib && window.pdfjsLib.GlobalWorkerOptions) {
        window.pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
      }
    }
    if (!window.pdfjsLib) throw new Error('No se pudo cargar el lector PDF.');
    const buffer = await readArrayBufferFile(file);
    const pdf = await window.pdfjsLib.getDocument({ data: buffer, isEvalSupported: false }).promise;
    const parts = [];
    for (let pageNum = 1; pageNum <= pdf.numPages; pageNum += 1) {
      const page = await pdf.getPage(pageNum);
      const content = await page.getTextContent();
      const lines = {};
      content.items.forEach(item => {
        const y = Math.round((item.transform && item.transform[5]) || 0);
        const x = (item.transform && item.transform[4]) || 0;
        const key = String(y);
        lines[key] = lines[key] || [];
        lines[key].push({ x, text: item.str });
      });
      Object.keys(lines).sort((a, b) => Number(b) - Number(a)).forEach(key => {
        parts.push(lines[key].sort((a, b) => a.x - b.x).map(part => part.text).join(' '));
      });
    }
    return parts.join('\n');
  }

  async function parseTransitMaterialsFile(file, defaults) {
    const name = (file.name || '').toLowerCase();
    if (/\.(xlsx|xls|xml|csv)$/.test(name)) {
      const buffer = await readArrayBufferFile(file);
      const wb = XLSX.read(buffer, { type: 'array', cellDates: false, cellNF: true, raw: true });
      const templates=[];
      for(const name of wb.SheetNames){
        const sheet=wb.Sheets[name], matrix=XLSX.utils.sheet_to_json(sheet,{header:1,defval:'',raw:true,range:0}), header=transitEntryHeader(matrix);
        if(header){
          // Identifier formatting may carry leading zeroes; quantities stay numeric.
          for(let row=header.row+1;row<matrix.length;row++){
            const column=header.mapping.code, value=matrix[row]?.[column], cell=sheet[XLSX.utils.encode_cell({r:row,c:column})];
            if(Number.isSafeInteger(value) && /^0{2,}$/.test(cell?.z||''))matrix[row][column]=String(value).padStart(cell.z.length,'0');
          }
          templates.push({matrix,header,source:{sheet:name,fileName:file.name,date1904:wb.Workbook?.WBProps?.date1904}});
        }
      }
      if(templates.length)return consolidateTransitEntryRows(templates.flatMap(entry=>parseTransitEntryRows(entry.matrix,entry.header,defaults,entry.source)));
      const sheet = wb.Sheets[wb.SheetNames[0]];
      return parseTransitRowsFromObjects(XLSX.utils.sheet_to_json(sheet, { defval: '' }), defaults);
    }
    if (/\.pdf$/.test(name) || file.type === 'application/pdf') return parseTransitMaterialsFromText(await extractPdfText(file), defaults);
    if (/\.(csv|txt)$/.test(name) || /^text\//.test(file.type || '')) return parseTransitMaterialsFromText(await readTextFile(file), defaults);
    throw new Error('Sube un archivo Excel, PDF, CSV o TXT.');
  }

  function upsertTransitMaterials(rows) {
    ensureTransitMaterials();
    let created = 0;
    let updated = 0;
    rows.forEach(next => {
      const key = transitMaterialIdentity(next);
      const idx = APP.transitMaterials.findIndex(item => transitMaterialIdentity(item) === key);
      if (idx >= 0) {
        APP.transitMaterials[idx] = { ...APP.transitMaterials[idx], ...next, id: APP.transitMaterials[idx].id || next.id, createdAt: APP.transitMaterials[idx].createdAt || nowIso(), updatedAt: nowIso() };
        updated += 1;
      } else {
        APP.transitMaterials.push(next);
        created += 1;
      }
    });
    return { created, updated };
  }

  function transitAnalysis() {
    ensureTransitMaterials();
    const active = APP.transitMaterials.filter(TMSDomain.activeTransit);
    const totalQty = active.reduce((sum, item) => sum + num(item.cantidad), 0);
    const nextEta = active.map(item => item.eta).filter(Boolean).sort()[0] || '';
    const materials = new Set(active.map(item => transitMaterialKey(item.codigoMaterial))).size;
    const matches = (APP.queueSemana || []).map(item => getTransitMatchesForLine(item)).filter(match => match.total > 0);
    return { totalQty, nextEta, materials, matches };
  }

  function renderTransitMaterialRows(rows) {
    return rows.length ? rows.map(item => `<tr><td><strong>${escapeHtml(item.codigoMaterial)}</strong><br><small>${escapeHtml(item.descripcion || '')}</small></td><td>${escapeHtml(item.factura || 'Sin factura')}</td><td>${escapeHtml(item.eta || 'Sin ETA')}<br><small>${escapeHtml(transitMaterialStatus(item))}</small></td><td>${escapeHtml(item.cliente || 'No asignado')}</td><td style="text-align:right;"><strong>${num(item.cantidad).toLocaleString('es-DO')}</strong></td><td><button class="btn btn-outline btn-sm" onclick="eliminarMaterialTransito('${jsString(item.id)}')">Eliminar</button></td></tr>`).join('') : '<tr><td colspan="6" style="text-align:center;color:var(--muted);padding:18px;">Sin materiales en tránsito.</td></tr>';
  }

  window.renderMaterialesTransito = function renderMaterialesTransito() {
    if (viewingMexico()) return;
    const mount = document.getElementById('materialesTransitoMount');
    if (!mount) return;
    ensureTransitMaterials();
    const canEdit = hasPermission('materialesTransito', 'editar');
    const q = text((document.getElementById('transitSearch') || {}).value).toLowerCase();
    const rows = APP.transitMaterials.filter(item => !q || [item.codigoMaterial, item.descripcion, item.factura, item.cliente].some(value => text(value).toLowerCase().includes(q)));
    const analysis = transitAnalysis();
    mount.innerHTML = `<div class="transit-module"><section class="transit-hero"><div><h2>Materiales en tránsito</h2><p>Carga materiales de facturas de importación con ETA. En Excel usa Referencia para el código de material y Cantidad para lo que llegará; el TMS cruza esos datos contra la queue y recomienda esperar la importación cuando puede convertir un despacho parcial en completo.</p></div><div class="import-actions"><button class="btn btn-success btn-sm" onclick="exportarMaterialesTransitoExcel()">Excel</button></div></section><section class="card" style="display:${canEdit ? 'block' : 'none'};"><div class="card-title">Cargar factura / material en tránsito</div><div class="transit-form-grid"><input id="transitFactura" class="form-control" placeholder="Factura importación"><label class="form-row">ETA<input id="transitEta" class="form-control" type="date"></label><input id="transitCliente" class="form-control" placeholder="Cliente opcional"><input id="transitFile" class="form-control" type="file" accept=".xlsx,.xls,.csv,.txt,.pdf"></div><div class="import-actions" style="margin-top:12px;"><button class="btn btn-primary btn-sm" onclick="importarMaterialesTransito()">Importar materiales</button><span id="transitStatus" class="import-bulk-status"></span></div></section><section class="transit-kpis"><div class="transit-kpi"><strong>${APP.transitMaterials.length}</strong><span>Líneas en tránsito</span></div><div class="transit-kpi"><strong>${analysis.materials}</strong><span>Materiales únicos</span></div><div class="transit-kpi"><strong>${analysis.totalQty.toLocaleString('es-DO')}</strong><span>Cantidad total</span></div><div class="transit-kpi"><strong>${analysis.matches.length}</strong><span>Matches en queue</span></div></section><section class="card"><div class="view-toolbar" style="justify-content:space-between;"><input id="transitSearch" class="search-input" value="${escapeHtml(q)}" placeholder="Buscar material, factura o cliente" oninput="renderMaterialesTransito()" style="max-width:340px;"><span class="badge badge-warn">${analysis.nextEta ? 'Próxima ETA ' + analysis.nextEta : 'Sin ETA próxima'}</span></div></section><section class="transit-table-wrap"><table class="transit-table"><thead><tr><th>Material</th><th>Factura</th><th>ETA</th><th>Cliente</th><th style="text-align:right;">Cantidad</th><th></th></tr></thead><tbody>${renderTransitMaterialRows(rows)}</tbody></table></section></div>`;
  };

  // Reuse the revision-checked shared snapshot; never replace a dirty session.
  window.importarPackingEUR1 = async function importarPackingEUR1(documents, caseId) {
    if (!hasPermission('eur1', 'ver') || !hasPermission('materialesTransito', 'importar')) throw new Error('Necesitas permiso para importar materiales en tránsito.');
    if (!cloudSync || !cloudUser) throw new Error('Espera a que se cargue la información compartida.');
    const userId = cloudUser.id;
    let state = cloudSync.getState();
    if (state.dirty || state.draft || state.conflict || state.saving || state.revision === null) throw new Error('Hay cambios pendientes o una sincronización en curso. Guárdalos o resuelve el conflicto antes de enviar el packing.');
    await cloudSync.refresh();
    state = cloudSync.getState();
    if (!cloudUser || cloudUser.id !== userId || state.dirty || state.draft || state.conflict || state.saving || state.phase !== 'synced') throw new Error('La información compartida cambió o tiene cambios pendientes. Revisa la sincronización y vuelve a intentarlo.');
    if (!hasPermission('eur1', 'ver') || !hasPermission('materialesTransito', 'importar')) throw new Error('Tu acceso cambió.');
    const result = window.TMSEURTransit.prepare(documents, APP.transitMaterials || [], caseId, () => 'tm-' + crypto.randomUUID(), nowIso());
    if (!result.rows.length) return result;
    pushUndoState('añadir packing EUR.1 a materiales en tránsito');
    APP.transitMaterials.push(...result.rows);
    construirQueueSemana(); renderMaterialesTransito(); renderCalendario();
    cloudSync.markDirty();
    await window.guardarEnSupabase();
    return result;
  };

  window.importarMaterialesTransito = async function importarMaterialesTransito() {
    if (viewingMexico()) return;
    if (!hasPermission('materialesTransito', 'importar')) return alert('Tu rol no puede importar materiales en tránsito.');
    const file = (document.getElementById('transitFile') || {}).files?.[0];
    if (!file) return alert('Selecciona un archivo Excel o PDF.');
    const defaults = { factura: text((document.getElementById('transitFactura') || {}).value), eta: text((document.getElementById('transitEta') || {}).value), cliente: text((document.getElementById('transitCliente') || {}).value) };
    try {
      const status = document.getElementById('transitStatus');
      if (status) status.textContent = 'Procesando archivo...';
      const rows = await parseTransitMaterialsFile(file, defaults);
      if (!rows.length) throw new Error('No detecté materiales y cantidades. Usa una factura con Referencia y Cantidad o la planilla de entrada con Código cliente del producto, Cantidad solicitada y Factura No.');
      pushUndoState('importar materiales en tránsito');
      const result = upsertTransitMaterials(rows);
      construirQueueSemana();
      renderMaterialesTransito();
      renderCalendario();
      scheduleAutoSave();
      const missingEta=rows.filter(row=>!row.eta).length;
      alert(`Materiales en tránsito cargados: ${rows.length} líneas · ${result.created} nuevas · ${result.updated} actualizadas.${missingEta?' '+missingEta+' sin ETA. Puedes indicar la llegada estimada al importar.':''}`);
    } catch (error) {
      console.error('Error importando materiales en tránsito:', error);
      const status = document.getElementById('transitStatus');
      if (status) status.textContent = 'Error: ' + error.message;
      alert('No se pudieron importar los materiales en tránsito: ' + error.message);
    }
  };

  window.eliminarMaterialTransito = function eliminarMaterialTransito(id) {
    if (!hasPermission('materialesTransito', 'editar')) return alert('Tu rol no puede editar materiales en tránsito.');
    if (!confirm('¿Eliminar este material en tránsito?')) return;
    pushUndoState('eliminar material en tránsito');
    APP.transitMaterials = (APP.transitMaterials || []).filter(item => item.id !== id);
    construirQueueSemana();
    renderMaterialesTransito();
    renderCalendario();
    scheduleAutoSave();
  };

  window.exportarMaterialesTransitoExcel = function exportarMaterialesTransitoExcel() {
    if (viewingMexico()) return;
    ensureTransitMaterials();
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(APP.transitMaterials.map(item => ({ Factura: item.factura, ETA: item.eta, Material: item.codigoMaterial, Descripcion: item.descripcion, Cantidad: item.cantidad, Cliente: item.cliente, Estado:({active:'En tránsito',received:'Recibido',accounted:'Contabilizado'})[TMSDomain.transitState(item)], 'Fecha recepción':item.receivedAt || '', 'Recibido por':item.receivedBy || '', 'Fecha contabilización SAP':item.accountedAt || '', 'Contabilizado por':item.accountedBy || '' }))), 'Materiales transito');
    XLSX.writeFile(wb, 'TMS Materiales Transito.xlsx');
  };


  const IMPORT_STAGES = [
    { key: 'embarcado', label: 'Embarcado' },
    { key: 'pdte_embarque', label: 'Pdte embarque' },
    { key: 'pdte_bl_eur1', label: 'Pdte BL + EUR1' },
    { key: 'pdte_eur1', label: 'Pdte EUR1' },
    { key: 'pdte_carga', label: 'Pdte Carga' },
    { key: 'en_aduana', label: 'En aduana' },
    { key: 'en_transito_ct', label: 'En transito a CT' },
    { key: 'pdte_entrada_sap', label: 'Pdte entrada SAP' },
    { key: 'factura_proveedor_contabilizada', label: 'Factura proveedor Contabilizada' },
    { key: 'proceso_completado', label: 'Proceso Completado' }
  ];

  const IMPORT_LEGACY_STAGE_MAP = {
    pedido: 'pdte_carga',
    docs_origen: 'pdte_bl_eur1',
    miami_consolidacion: 'pdte_embarque',
    transito: 'embarcado',
    aduana_rd: 'en_aduana',
    transporte_almacen: 'en_transito_ct',
    recepcion_sap: 'pdte_entrada_sap'
  };

  const IMPORT_DOCS = {
    espana: [
      ['eur1', 'EUR1'], ['seguro', 'Seguro'], ['waybill', 'Waybill / BL'], ['facturaProveedor', 'Factura proveedor'], ['packingList', 'Packing list'], ['preliquidacion', 'Preliquidación'], ['pin', 'PIN pagado'], ['liquidacion', 'Liquidación pagada'], ['facturaSap', 'Factura proveedor SAP'], ['gastosSap', 'Gastos SAP']
    ],
    miami: [
      ['po', 'PO'], ['trackingUsa', 'Tracking proveedor-Miami'], ['reciboMiami', 'Recibido en Miami'], ['consolidacionMiami', 'Consolidación Miami'], ['facturaProveedor', 'Factura proveedor'], ['packingList', 'Packing list'], ['bl', 'BL / guía marítima'], ['preliquidacion', 'Preliquidación'], ['pin', 'PIN pagado'], ['liquidacion', 'Liquidación pagada'], ['facturaSap', 'Factura proveedor SAP'], ['gastosSap', 'Gastos SAP']
    ]
  };


  const IMPORT_BULK_HEADERS = [
    'EXPEDIENTE', 'Nº BOOKING', 'PARTNER', 'DESTINO', 'POA', 'VESSEL', 'ETD', 'ETA', 'EQUIPO', 'FECHA CARGA', 'HORA CARGA', 'SITUACION', 'POD', 'Nº CONTENEDOR'
  ];

  const IMPORT_BULK_ALIASES = {
    expediente: ['EXPEDIENTE', 'Expediente', 'REF', 'Referencia'],
    booking: ['Nº BOOKING', 'N° BOOKING', 'NO BOOKING', 'BOOKING', 'N BOOKING', 'Numero Booking'],
    partner: ['PARTNER', 'Transitario', 'Agente'],
    destino: ['DESTINO', 'Destino'],
    poa: ['POA'],
    vessel: ['VESSEL', 'Buque', 'Barco'],
    etd: ['ETD'],
    eta: ['ETA'],
    equipo: ['EQUIPO', 'Equipo'],
    fechaCarga: ['FECHA CARGA', 'Fecha carga', 'Fecha de carga'],
    horaCarga: ['HORA CARGA', 'Hora carga', 'Hora de carga'],
    situacion: ['SITUACION', 'SITUACIÓN', 'Estado', 'Status'],
    pod: ['POD'],
    contenedor: ['Nº CONTENEDOR', 'N° CONTENEDOR', 'NO CONTENEDOR', 'CONTENEDOR', 'Container']
  };

  function getBulkAliasValue(row, field) {
    const aliases = IMPORT_BULK_ALIASES[field] || [field];
    for (const alias of aliases) {
      const direct = row && row[alias];
      if (direct !== undefined && direct !== null && text(direct)) return text(direct);
      const normalized = normalizeRow(row || {});
      const key = normKey(alias);
      if (normalized[key] !== undefined && normalized[key] !== null && text(normalized[key])) return text(normalized[key]);
    }
    return '';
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

  function normalizeImportSituation(value) {
    const status = stripAccents(text(value).toLowerCase());
    if (status.includes('anulado')) return 'Anulado';
    if (status.includes('pdte bl') || status.includes('pendiente bl')) return 'Pdte BL + EUR1';
    if (status.includes('pdte eur1') || status.includes('pendiente eur1')) return 'Pdte EUR1';
    if (status.includes('pdte embarque') || status.includes('pendiente embarque')) return 'Pdte embarque';
    if (status.includes('pdte carga') || status.includes('pendiente carga')) return 'Pdte Carga';
    if (status.includes('cargado')) return 'Cargado';
    if (status.includes('embarcado')) return 'Embarcado';
    if (status.includes('aduana')) return 'En aduana';
    if (status.includes('transito') && status.includes('ct')) return 'En transito a CT';
    if (status.includes('entrada sap')) return 'Pdte entrada SAP';
    if (status.includes('factura') && status.includes('contabilizada')) return 'Factura proveedor Contabilizada';
    if (status.includes('completado') || status.includes('completadp')) return 'Proceso Completado';
    return text(value);
  }

  function importStageFromSituation(value) {
    const status = stripAccents(text(value).toLowerCase());
    if (status.includes('completado') || status.includes('completadp') || status.includes('anulado')) return 'proceso_completado';
    if (status.includes('factura') && status.includes('contabilizada')) return 'factura_proveedor_contabilizada';
    if (status.includes('entrada sap')) return 'pdte_entrada_sap';
    if (status.includes('transito') && status.includes('ct')) return 'en_transito_ct';
    if (status.includes('aduana')) return 'en_aduana';
    if (status.includes('pdte bl') || status.includes('pendiente bl')) return 'pdte_bl_eur1';
    if (status.includes('pdte eur1') || status.includes('pendiente eur1')) return 'pdte_eur1';
    if (status.includes('embarcado')) return 'embarcado';
    if (status.includes('cargado')) return 'pdte_bl_eur1';
    if (status.includes('pdte embarque') || status.includes('pendiente embarque')) return 'pdte_embarque';
    if (status.includes('pdte carga') || status.includes('pendiente carga')) return 'pdte_carga';
    return 'pdte_carga';
  }

  function normalizeBulkShipment(raw) {
    const expediente = text(raw.expediente || raw.referencia);
    const booking = text(raw.booking || raw.po);
    const contenedor = text(raw.contenedor || raw.bl);
    if (!expediente && !booking && !contenedor) return null;
    const situacion = normalizeImportSituation(raw.situacion);
    const eta = parseImportBulkDate(raw.eta);
    const etd = parseImportBulkDate(raw.etd);
    const fechaCarga = parseImportBulkDate(raw.fechaCarga);
    const id = 'imp-bulk-' + normKey([expediente, contenedor || booking].filter(Boolean).join('-'));
    const detailParts = [
      raw.destino ? 'Destino: ' + raw.destino : '',
      raw.poa ? 'POA: ' + raw.poa : '',
      raw.vessel ? 'Vessel: ' + raw.vessel : '',
      etd ? 'ETD: ' + etd : '',
      raw.equipo ? 'Equipo: ' + raw.equipo : '',
      fechaCarga ? 'Carga: ' + fechaCarga + (raw.horaCarga ? ' ' + raw.horaCarga : '') : '',
      situacion ? 'Situación: ' + situacion : '',
      raw.pod ? 'POD: ' + raw.pod : '',
      contenedor ? 'Contenedor: ' + contenedor : ''
    ].filter(Boolean);
    return {
      id,
      origen: 'espana',
      etapa: importStageFromSituation(situacion),
      referencia: expediente || booking || contenedor,
      proveedor: text(raw.partner) || 'RAMINATRANS',
      po: booking,
      factura: '',
      bl: contenedor || booking,
      tracking: text(raw.vessel || raw.partner),
      eta,
      fechaMiami: '',
      fechaAduana: '',
      fechaSalidaAduana: '',
      fechaAlmacen: '',
      valor: 0,
      notas: detailParts.join(' · '),
      booking,
      partner: text(raw.partner),
      destino: text(raw.destino),
      poa: text(raw.poa),
      vessel: text(raw.vessel),
      etd,
      equipo: text(raw.equipo),
      fechaCarga,
      horaCarga: text(raw.horaCarga),
      situacion,
      pod: text(raw.pod),
      contenedor,
      docs: { waybill: !!(booking || contenedor), bl: !!(booking || contenedor) },
      source: 'bulk-import',
      updatedAt: nowIso()
    };
  }

  function shipmentKey(item) {
    return normKey([item.referencia, item.contenedor || item.bl, item.booking || item.po].filter(Boolean).join('|'));
  }

  function parseBulkRowsFromObjects(rows) {
    return (rows || []).map(row => normalizeBulkShipment({
      expediente: getBulkAliasValue(row, 'expediente'),
      booking: getBulkAliasValue(row, 'booking'),
      partner: getBulkAliasValue(row, 'partner'),
      destino: getBulkAliasValue(row, 'destino'),
      poa: getBulkAliasValue(row, 'poa'),
      vessel: getBulkAliasValue(row, 'vessel'),
      etd: getBulkAliasValue(row, 'etd'),
      eta: getBulkAliasValue(row, 'eta'),
      equipo: getBulkAliasValue(row, 'equipo'),
      fechaCarga: getBulkAliasValue(row, 'fechaCarga'),
      horaCarga: getBulkAliasValue(row, 'horaCarga'),
      situacion: getBulkAliasValue(row, 'situacion'),
      pod: getBulkAliasValue(row, 'pod'),
      contenedor: getBulkAliasValue(row, 'contenedor')
    })).filter(Boolean);
  }

  function normalizeShipmentOcrLine(line) {
    return text(line)
      .replace(/\s+/g, ' ')
      .replace(/\bH\s+([0-9O]{5,})\b/gi, (_, digits) => 'H' + digits.replace(/O/gi, '0'))
      .replace(/\bH([0-9O]{5,})\b/gi, (_, digits) => 'H' + digits.replace(/O/gi, '0'))
      .replace(/\bRANINATRANS\b/gi, 'RAMINATRANS')
      .replace(/\bRAMINATRAN5\b/gi, 'RAMINATRANS')
      .replace(/\bALVAREZ\s+DOMINCANA\b/gi, 'ALVAREZ DOMINICANA')
      .replace(/\bPote\s+Carga\b/gi, 'Pdte Carga')
      .replace(/\bPote\s+embarque\b/gi, 'Pdte embarque')
      .replace(/\bPdte\s+BL\s*\+?\s*EUR1\b/gi, 'Pdte BL + EUR1')
      .replace(/\bVaLENCIA\b/gi, 'VALENCIA')
      .trim();
  }

  function extractShipmentExpediente(line) {
    const match = normalizeShipmentOcrLine(line).match(/^H[0-9O]{5,}/i);
    return match ? match[0].replace(/O/gi, '0').toUpperCase() : '';
  }

  function splitShipmentOcrRecords(rawText) {
    const normalized = normalizeShipmentOcrLine(String(rawText || '').replace(/\r/g, ' '));
    const chunks = normalized
      .replace(/(?=H\d{5,}\b)/gi, '\n')
      .split('\n')
      .map(part => normalizeShipmentOcrLine(part))
      .filter(part => /^H\d{5,}/i.test(part));
    if (chunks.length) return chunks;
    return String(rawText || '')
      .replace(/\r/g, '\n')
      .split('\n')
      .map(line => normalizeShipmentOcrLine(line))
      .filter(Boolean);
  }

  function parseCompactShipmentLine(line) {
    const original = normalizeShipmentOcrLine(line);
    const expediente = extractShipmentExpediente(original);
    if (!expediente) return null;
    let rest = text(original.slice(expediente.length));
    const bookingMatch = rest.match(/^([A-Z0-9]{5,}|\d{5,})\b/i);
    const booking = bookingMatch ? bookingMatch[1] : '';
    if (booking) rest = text(rest.slice(booking.length));
    const partnerMatch = rest.match(/^(RAMINATRANS|[A-Z][A-Z0-9&. -]{2,}?)(?=\s+ALVAREZ|\s+CLIENTE|\s+[A-Z]+\s+[A-Z]+)/i);
    const partner = partnerMatch ? partnerMatch[1] : 'RAMINATRANS';
    if (partnerMatch) rest = text(rest.slice(partnerMatch[0].length));

    const dateMatches = [...rest.matchAll(/\b\d{1,2}\s*[-/]\s*(?:ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic|jan|apr|aug|dec|\d{1,2})\b/ig)];
    const etdRaw = dateMatches[0] ? dateMatches[0][0] : '';
    const etaRaw = dateMatches[1] ? dateMatches[1][0] : '';
    const beforeDates = etdRaw ? text(rest.slice(0, dateMatches[0].index)) : rest;
    const afterEtaStart = dateMatches[1] ? dateMatches[1].index + dateMatches[1][0].length : (dateMatches[0] ? dateMatches[0].index + dateMatches[0][0].length : 0);
    let tail = afterEtaStart ? text(rest.slice(afterEtaStart)) : '';

    const poaOptions = ['SANTO DOMINGO', 'CAUCEDO', 'MORELOS', 'KINGSTON'];
    let poa = '';
    let poaIndex = -1;
    poaOptions.forEach(option => {
      const idx = stripAccents(beforeDates.toUpperCase()).indexOf(stripAccents(option));
      if (idx >= 0 && (poaIndex < 0 || idx < poaIndex)) {
        poa = option;
        poaIndex = idx;
      }
    });
    const destino = poaIndex >= 0 ? text(beforeDates.slice(0, poaIndex)).replace(/\s+-\s*$/, '') : '';
    const vessel = (poaIndex >= 0 ? text(beforeDates.slice(poaIndex + poa.length)) : beforeDates)
      .replace(/^[-–]+\s*/, '')
      .replace(/\s*\(\s*/g, ' (')
      .replace(/\s*\)\s*/g, ')')
      .trim();

    const equipoMatch = tail.match(/^(LCL|20|40\s*HC|40HC|40|45\s*HC)\b/i);
    const equipo = equipoMatch ? equipoMatch[1].replace(/\s+/g, ' ').toUpperCase() : '';
    if (equipoMatch) tail = text(tail.slice(equipoMatch[0].length));
    const fechaCargaMatch = tail.match(/^(\d{1,2}[\/.-]\d{1,2}[\/.-]\d{2,4}|-)\b/);
    const fechaCarga = fechaCargaMatch ? fechaCargaMatch[1] : '';
    if (fechaCargaMatch) tail = text(tail.slice(fechaCargaMatch[0].length));
    const horaMatch = tail.match(/^(\d{1,2}:\d{2}|-)\b/);
    const horaCarga = horaMatch ? horaMatch[1] : '';
    if (horaMatch) tail = text(tail.slice(horaMatch[0].length));
    const situacionMatch = tail.match(/^(Pdte\s+BL\s*\+\s*EUR1|Pdte\s+EUR1|Pdte\s+embarque|Pdte\s+Carga|En\s+aduana|En\s+transito\s+a\s+CT|Pdte\s+entrada\s+SAP|Factura\s+proveedor\s+Contabilizada|Proceso\s+Completad[op]|Embarcado|Cargado|Anulado|Pote\s+Carga)\b/i);
    const situacion = situacionMatch ? normalizeImportSituation(situacionMatch[1].replace(/^Pote/i, 'Pdte')) : '';
    if (situacionMatch) tail = text(tail.slice(situacionMatch[0].length));
    const podMatch = tail.match(/^(VALENCIA|CAUCEDO|SANTO DOMINGO|KINGSTON|MORELOS)\b/i);
    const pod = podMatch ? podMatch[1].toUpperCase() : '';
    if (podMatch) tail = text(tail.slice(podMatch[0].length));
    const contenedor = (tail || ((original.match(/[A-Z]{4}\d{7}/i) || [''])[0]))
      .replace(/^[-–]+\s*/, '')
      .replace(/\s{2,}/g, ' ')
      .trim();

    return normalizeBulkShipment({
      expediente,
      booking,
      partner,
      destino,
      poa,
      vessel,
      etd: etdRaw,
      eta: etaRaw,
      equipo,
      fechaCarga,
      horaCarga,
      situacion,
      pod,
      contenedor
    });
  }

  function parseBulkShipmentsFromText(rawText) {
    const lines = splitShipmentOcrRecords(rawText)
      .filter(line => !IMPORT_BULK_HEADERS.some(header => normKey(line) === normKey(header)));
    const compact = lines.map(parseCompactShipmentLine).filter(Boolean);
    const expedienteCount = lines.filter(line => /^H\d{5,}/i.test(line)).length;
    if (compact.length && compact.length >= Math.max(1, Math.floor(expedienteCount * 0.6))) return compact;
    const records = [];
    let current = [];
    lines.forEach(line => {
      if (/^H\d{5,}/i.test(line) && current.length) {
        records.push(current);
        current = [];
      }
      current.push(line);
    });
    if (current.length) records.push(current);
    const compactFromRecords = records.map(parts => parseCompactShipmentLine(parts.join(' '))).filter(Boolean);
    if (compactFromRecords.length) return compactFromRecords;
    const sequential = records
      .filter(parts => parts.length > 1)
      .map(parts => normalizeBulkShipment({
        expediente: parts[0],
        booking: parts[1],
        partner: parts[2],
        destino: parts[3],
        poa: parts[4],
        vessel: parts[5],
        etd: parts[6],
        eta: parts[7],
        equipo: parts[8],
        fechaCarga: parts[9],
        horaCarga: parts[10],
        situacion: parts[11],
        pod: parts[12],
        contenedor: parts[13]
      })).filter(Boolean);
    if (sequential.length) return sequential;
    return lines.filter(line => /^H\d{5,}/i.test(line)).map(line => {
      const expediente = (line.match(/H\d{5,}/i) || [''])[0];
      const contenedor = (line.match(/[A-Z]{4}\d{7}/i) || [''])[0];
      const situacion = (line.match(/Pdte\s+Carga|Pdte\s+embarque|Embarcado|Cargado|Anulado/i) || [''])[0];
      const eta = (line.match(/\b\d{1,2}[-/](?:ene|feb|mar|abr|may|jun|jul|ago|sep|oct|nov|dic|\d{1,2})\b/i) || [''])[0];
      return normalizeBulkShipment({ expediente, eta, situacion, contenedor, partner: 'RAMINATRANS', vessel: line.replace(expediente, '').replace(contenedor, '').trim() });
    }).filter(Boolean);
  }

  function upsertBulkImportShipments(shipments) {
    ensureImportShipments();
    let created = 0;
    let updated = 0;
    shipments.forEach(next => {
      const key = shipmentKey(next);
      const idx = APP.importShipments.findIndex(item => item.id === next.id || (key && shipmentKey(item) === key));
      if (idx >= 0) {
        APP.importShipments[idx] = {
          ...APP.importShipments[idx],
          ...next,
          docs: { ...(APP.importShipments[idx].docs || {}), ...(next.docs || {}) },
          createdAt: APP.importShipments[idx].createdAt || nowIso(),
          updatedAt: nowIso()
        };
        updated += 1;
      } else {
        APP.importShipments.push({ ...next, createdAt: nowIso(), updatedAt: nowIso() });
        created += 1;
      }
    });
    return { created, updated };
  }

  function loadTesseractScript() {
    if (window.Tesseract) return Promise.resolve();
    if (window._tmsTesseractLoading) return window._tmsTesseractLoading;
    window._tmsTesseractLoading = new Promise((resolve, reject) => {
      const script = document.createElement('script');
      script.src = 'https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js';
      script.onload = () => resolve();
      script.onerror = () => reject(new Error('No se pudo cargar el lector OCR. Revisa la conexión e intenta de nuevo.'));
      document.head.appendChild(script);
    });
    return window._tmsTesseractLoading;
  }

  function readTextFile(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = event => resolve(event.target.result || '');
      reader.onerror = () => reject(reader.error || new Error('No se pudo leer el archivo.'));
      reader.readAsText(file);
    });
  }

  function readArrayBufferFile(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = event => resolve(event.target.result);
      reader.onerror = () => reject(reader.error || new Error('No se pudo leer el archivo.'));
      reader.readAsArrayBuffer(file);
    });
  }

  function updateBulkImportStatus(message) {
    const status = document.getElementById('impBulkStatus');
    if (status) status.textContent = message || '';
  }

  async function parseImportShipmentsFile(file) {
    const name = (file.name || '').toLowerCase();
    if (/\.(xlsx|xls|xml)$/.test(name)) {
      const buffer = await readArrayBufferFile(file);
      const wb = XLSX.read(buffer, { type: 'array', cellDates: false });
      const sheet = wb.Sheets[wb.SheetNames[0]];
      return parseBulkRowsFromObjects(XLSX.utils.sheet_to_json(sheet, { defval: '' }));
    }
    if (/\.(csv|txt)$/.test(name) || /^text\//.test(file.type || '')) {
      return parseBulkShipmentsFromText(await readTextFile(file));
    }
    if (/^image\//.test(file.type || '')) {
      updateBulkImportStatus('Leyendo imagen con OCR... puede tardar unos segundos.');
      await loadTesseractScript();
      const result = await window.Tesseract.recognize(file, 'spa+eng', {
        logger: event => {
          if (event && event.status) {
            const pct = event.progress ? ` ${Math.round(event.progress * 100)}%` : '';
            updateBulkImportStatus('OCR: ' + event.status + pct);
          }
        }
      });
      const ocrText = result && result.data ? result.data.text : '';
      APP.lastImportOcrText = ocrText;
      return parseBulkShipmentsFromText(ocrText);
    }
    return parseBulkShipmentsFromText(await readTextFile(file));
  }

  window.importarEmbarquesDesdeArchivo = async function importarEmbarquesDesdeArchivo(file) {
    if (!file) return;
    if (!hasPermission('importaciones', 'editar')) return alert('Tu rol no puede editar importaciones.');
    try {
      updateBulkImportStatus('Procesando archivo...');
      const shipments = await parseImportShipmentsFile(file);
      if (!shipments.length) throw new Error('OCR completado, pero no detecté expedientes H######. Prueba con una captura más nítida o pega la tabla como texto.');
      pushUndoState('importar embarques');
      const result = upsertBulkImportShipments(shipments);
      renderImportaciones();
      const message = `Carga procesada: ${shipments.length} expedientes detectados · ${result.created} fichas nuevas · ${result.updated} actualizadas.`;
      updateBulkImportStatus(message);
      alert(message);
      scheduleAutoSave();
    } catch (error) {
      console.error('Error importando embarques:', error);
      updateBulkImportStatus('Error: ' + error.message);
      alert('No se pudieron importar los embarques: ' + error.message);
    } finally {
      const input = document.getElementById('impBulkFile');
      if (input) input.value = '';
    }
  };

  window.importarEmbarquesDesdeTexto = function importarEmbarquesDesdeTexto() {
    if (!hasPermission('importaciones', 'editar')) return alert('Tu rol no puede editar importaciones.');
    const textarea = document.getElementById('impBulkText');
    const raw = textarea ? textarea.value : '';
    const shipments = parseBulkShipmentsFromText(raw);
    if (!shipments.length) return alert('No pude detectar embarques en el texto pegado.');
    pushUndoState('importar embarques pegados');
    const result = upsertBulkImportShipments(shipments);
    if (textarea) textarea.value = '';
    renderImportaciones();
    const message = `Carga procesada: ${shipments.length} expedientes detectados · ${result.created} fichas nuevas · ${result.updated} actualizadas.`;
    updateBulkImportStatus(message);
    alert(message);
    scheduleAutoSave();
  };

  function ensureImportShipments() {
    APP.importShipments = Array.isArray(APP.importShipments) ? APP.importShipments : [];
    APP.importShipments.forEach(item => {
      item.docs = item.docs || {};
      item.origen = item.origen || 'espana';
      item.etapa = IMPORT_LEGACY_STAGE_MAP[item.etapa] || item.etapa || importStageFromSituation(item.situacion);
      if (!IMPORT_STAGES.some(stage => stage.key === item.etapa)) {
        item.etapa = importStageFromSituation(item.situacion);
      }
    });
  }

  function importStageLabel(stage) {
    const found = IMPORT_STAGES.find(item => item.key === stage);
    return found ? found.label : 'Sin etapa';
  }

  function importOriginLabel(origin) {
    return origin === 'miami' ? 'EE. UU. / Miami' : 'España';
  }

  function importEtaState(item) {
    if (!item.eta) return { cls: '', label: 'Sin ETA', days: null };
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    const eta = commercialFilterDateToDate(item.eta);
    if (!eta || Number.isNaN(eta.getTime())) return { cls: '', label: 'ETA inválida', days: null };
    eta.setHours(0, 0, 0, 0);
    const days = Math.round((eta - today) / 86400000);
    if (days < 0 && item.etapa !== 'proceso_completado') return { cls: 'overdue', label: `ETA vencida hace ${Math.abs(days)} días`, days };
    if (days <= 5 && item.etapa !== 'proceso_completado') return { cls: 'alert', label: days === 0 ? 'ETA hoy' : `ETA en ${days} días`, days };
    return { cls: '', label: `ETA ${item.eta}`, days };
  }

  function importRequiredDocs(origin) {
    return IMPORT_DOCS[origin] || IMPORT_DOCS.espana;
  }

  function importDocsProgress(item) {
    const docs = importRequiredDocs(item.origen);
    const done = docs.filter(([key]) => !!(item.docs && item.docs[key])).length;
    return { done, total: docs.length, pct: docs.length ? Math.round((done / docs.length) * 100) : 0 };
  }

  function getImportFormValue(id) {
    return text((document.getElementById(id) || {}).value);
  }

  function importDocsFormHtml(origin, current) {
    return importRequiredDocs(origin).map(([key, label]) => `<label class="import-doc-chip ${current && current[key] ? 'ok' : ''}" style="cursor:pointer;"><input type="checkbox" class="importDocInput" value="${key}" ${current && current[key] ? 'checked' : ''}> ${label}</label>`).join('');
  }

  window.cambiarDocsImportacionOrigen = function cambiarDocsImportacionOrigen() {
    const origin = getImportFormValue('impOrigen') || 'espana';
    const wrap = document.getElementById('impDocsWrap');
    if (wrap) wrap.innerHTML = importDocsFormHtml(origin, {});
  };

  function clearImportForm() {
    APP.importEditingId = '';
    ['impReferencia', 'impProveedor', 'impPO', 'impFactura', 'impBL', 'impTracking', 'impETA', 'impMiami', 'impAduana', 'impSalidaAduana', 'impAlmacen', 'impValor', 'impNotas'].forEach(id => {
      const el = document.getElementById(id);
      if (el) el.value = '';
    });
    const origin = document.getElementById('impOrigen');
    if (origin) origin.value = 'espana';
    const stage = document.getElementById('impEtapa');
    if (stage) stage.value = 'pdte_carga';
    cambiarDocsImportacionOrigen();
    const btn = document.getElementById('impSaveBtn');
    if (btn) btn.textContent = 'Crear embarque';
  }

  window.clearImportForm = clearImportForm;

  window.editarImportacion = function editarImportacion(id) {
    if (!hasPermission('importaciones', 'editar')) return alert('Tu rol no puede editar importaciones.');
    ensureImportShipments();
    const item = APP.importShipments.find(row => row.id === id);
    if (!item) return;
    APP.importEditingId = id;
    const set = (fieldId, value) => { const el = document.getElementById(fieldId); if (el) el.value = value || ''; };
    set('impOrigen', item.origen || 'espana');
    set('impEtapa', item.etapa || 'pdte_carga');
    set('impReferencia', item.referencia);
    set('impProveedor', item.proveedor);
    set('impPO', item.po);
    set('impFactura', item.factura);
    set('impBL', item.bl);
    set('impTracking', item.tracking);
    set('impETA', item.eta);
    set('impMiami', item.fechaMiami);
    set('impAduana', item.fechaAduana);
    set('impSalidaAduana', item.fechaSalidaAduana);
    set('impAlmacen', item.fechaAlmacen);
    set('impValor', item.valor);
    set('impNotas', item.notas);
    const wrap = document.getElementById('impDocsWrap');
    if (wrap) wrap.innerHTML = importDocsFormHtml(item.origen || 'espana', item.docs || {});
    const btn = document.getElementById('impSaveBtn');
    if (btn) btn.textContent = 'Guardar cambios';
    document.getElementById('importacionesMount')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  };

  window.eliminarImportacion = function eliminarImportacion(id) {
    if (!hasPermission('importaciones', 'editar')) return alert('Tu rol no puede editar importaciones.');
    if (!confirm('¿Eliminar este embarque del seguimiento?')) return;
    pushUndoState('eliminar importación');
    APP.importShipments = (APP.importShipments || []).filter(item => item.id !== id);
    renderImportaciones();
    scheduleAutoSave();
  };

  window.avanzarImportacion = function avanzarImportacion(id) {
    if (!hasPermission('importaciones', 'editar')) return alert('Tu rol no puede editar importaciones.');
    const item = (APP.importShipments || []).find(row => row.id === id);
    if (!item) return;
    const idx = IMPORT_STAGES.findIndex(stage => stage.key === item.etapa);
    if (idx < IMPORT_STAGES.length - 1) {
      pushUndoState('avanzar importación');
      item.etapa = IMPORT_STAGES[idx + 1].key;
      item.updatedAt = nowIso();
      renderImportaciones();
      scheduleAutoSave();
    }
  };

  window.guardarImportacion = function guardarImportacion() {
    if (viewingMexico()) return;
    if (!hasPermission('importaciones', 'editar')) return alert('Tu rol no puede editar importaciones.');
    ensureImportShipments();
    const docs = {};
    document.querySelectorAll('.importDocInput').forEach(input => { docs[input.value] = !!input.checked; });
    const id = APP.importEditingId || ('imp-' + Date.now());
    const existing = APP.importShipments.find(row => row.id === id) || {};
    const item = {
      ...existing,
      id,
      origen: getImportFormValue('impOrigen') || 'espana',
      etapa: getImportFormValue('impEtapa') || 'pdte_carga',
      referencia: getImportFormValue('impReferencia') || id,
      proveedor: getImportFormValue('impProveedor'),
      po: getImportFormValue('impPO'),
      factura: getImportFormValue('impFactura'),
      bl: getImportFormValue('impBL'),
      tracking: getImportFormValue('impTracking'),
      eta: getImportFormValue('impETA'),
      fechaMiami: getImportFormValue('impMiami'),
      fechaAduana: getImportFormValue('impAduana'),
      fechaSalidaAduana: getImportFormValue('impSalidaAduana'),
      fechaAlmacen: getImportFormValue('impAlmacen'),
      valor: num(getImportFormValue('impValor')),
      notas: getImportFormValue('impNotas'),
      docs: { ...(existing.docs || {}), ...docs },
      booking: getImportFormValue('impPO') || existing.booking,
      contenedor: getImportFormValue('impBL') || existing.contenedor,
      partner: getImportFormValue('impProveedor') || existing.partner,
      updatedAt: nowIso()
    };
    pushUndoState(APP.importEditingId ? 'editar importación' : 'crear importación');
    const idx = APP.importShipments.findIndex(row => row.id === id);
    if (idx >= 0) APP.importShipments[idx] = item;
    else APP.importShipments.push(item);
    clearImportForm();
    renderImportaciones();
    scheduleAutoSave();
  };

  function importCardHtml(item) {
    const eta = importEtaState(item);
    const progress = importDocsProgress(item);
    const docsHtml = importRequiredDocs(item.origen).slice(0, 6).map(([key, label]) => `<span class="import-doc-chip ${item.docs && item.docs[key] ? 'ok' : ''}">${item.docs && item.docs[key] ? '✓' : '·'} ${label}</span>`).join('');
    const fields = [
      ['Expediente', item.referencia || '—'],
      ['Booking', item.booking || item.po || '—'],
      ['Partner', item.partner || item.proveedor || '—'],
      ['Destino', item.destino || '—'],
      ['POA', item.poa || '—'],
      ['Vessel', item.vessel || '—'],
      ['ETD', item.etd || '—'],
      ['ETA', item.eta || '—'],
      ['Equipo', item.equipo || '—'],
      ['Carga', `${item.fechaCarga || '—'} ${item.horaCarga || ''}`.trim()],
      ['Situación', item.situacion || '—'],
      ['POD', item.pod || '—'],
      ['Contenedor', item.contenedor || item.bl || '—']
    ];
    return `<article class="import-card ${eta.cls}">
      <div class="import-card-title"><span>${item.referencia || 'Sin ref.'}</span><span>${progress.done}/${progress.total}</span></div>
      <div class="import-card-meta"><strong>Factura:</strong> ${item.factura || 'Pendiente'} · <strong>Estado ficha:</strong> ${importStageLabel(item.etapa)} · <strong>ETA:</strong> ${eta.label}</div>
      <div class="import-field-grid">${fields.map(([label, value]) => `<div><small>${label}</small><strong>${escapeHtml(value)}</strong></div>`).join('')}</div>
      <div class="import-docs">${docsHtml}</div>
      <div class="import-card-meta">Miami: ${item.fechaMiami || '—'} · Aduana: ${item.fechaAduana || '—'} · Salida: ${item.fechaSalidaAduana || '—'} · Almacén: ${item.fechaAlmacen || '—'}</div>
      ${item.notas ? `<div class="import-card-meta">${escapeHtml(item.notas)}</div>` : ''}
      <div class="import-actions">
        <button class="btn btn-outline btn-sm" onclick="editarImportacion('${jsString(item.id)}')">Editar</button>
        ${hasPermission('importaciones','editar') ? `<button class="btn btn-primary btn-sm" onclick="TMSImportDocuments.open('DO','${jsString(item.id)}')">Generar documentos</button>` : ''}
        <button class="btn btn-primary btn-sm" onclick="avanzarImportacion('${jsString(item.id)}')">Avanzar</button>
        <button class="btn btn-outline btn-sm" onclick="eliminarImportacion('${jsString(item.id)}')">Eliminar</button>
      </div>
    </article>`;
  }

  function buildImportDailyReport() {
    ensureImportShipments();
    const active = APP.importShipments.filter(item => item.etapa !== 'proceso_completado');
    const overdue = active.filter(item => importEtaState(item).cls === 'overdue');
    const alerts = active.filter(item => importEtaState(item).cls === 'alert');
    const missingSap = APP.importShipments.filter(item => item.etapa === 'pdte_entrada_sap' && !(item.docs && item.docs.facturaSap && item.docs.gastosSap));
    const byStage = IMPORT_STAGES.map(stage => `${stage.label}: ${APP.importShipments.filter(item => item.etapa === stage.key).length}`).join('\n');
    return `Reporte diario de importaciones\n\nEmbarques activos: ${active.length}\nETA vencida: ${overdue.length}\nETA próxima: ${alerts.length}\nPendientes de registro SAP: ${missingSap.length}\n\nPor etapa:\n${byStage}\n\nSeguimiento prioritario:\n${[...overdue, ...alerts, ...missingSap].slice(0, 10).map(item => `- ${item.referencia || item.id}: ${importStageLabel(item.etapa)} · ${importEtaState(item).label} · ${item.notas || 'Sin nota'}`).join('\n') || '- Sin alertas críticas.'}`;
  }

  window.exportarImportacionesExcel = function exportarImportacionesExcel() {
    if (viewingMexico()) return;
    ensureImportShipments();
    const rows = APP.importShipments.map(item => ({
      Referencia: item.referencia,
      Origen: importOriginLabel(item.origen),
      Etapa: importStageLabel(item.etapa),
      Proveedor: item.proveedor,
      Booking: item.booking || item.po,
      PO: item.po,
      Factura: item.factura,
      BL_Waybill: item.bl,
      Contenedor: item.contenedor || '',
      Vessel: item.vessel || '',
      ETD: item.etd || '',
      Equipo: item.equipo || '',
      Fecha_Carga: item.fechaCarga || '',
      Hora_Carga: item.horaCarga || '',
      Situacion: item.situacion || '',
      Destino: item.destino || '',
      POA: item.poa || '',
      POD: item.pod || '',
      Tracking: item.tracking,
      ETA: item.eta,
      Estado_ETA: importEtaState(item).label,
      Llegada_Miami: item.fechaMiami,
      Fecha_Aduana: item.fechaAduana,
      Salida_Aduana: item.fechaSalidaAduana,
      Llegada_Almacen: item.fechaAlmacen,
      Docs: `${importDocsProgress(item).done}/${importDocsProgress(item).total}`,
      Valor: item.valor,
      Notas: item.notas
    }));
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows), 'Importaciones');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet([{ Reporte: buildImportDailyReport() }]), 'Reporte diario');
    XLSX.writeFile(wb, 'TMS Importaciones.xlsx');
  };


  const PRIORITY_STATUSES = [
    { key: 'pendiente', label: 'Pendiente' },
    { key: 'proceso', label: 'En proceso' },
    { key: 'completada', label: 'Completada' }
  ];

  function todayIsoDate() {
    return new Intl.DateTimeFormat('en-CA',{timeZone:'America/Santo_Domingo',year:'numeric',month:'2-digit',day:'2-digit'}).format(new Date());
  }

  let prioritySessionDay='';
  function syncPriorityDay() {
    const today=todayIsoDate();if(prioritySessionDay===today)return false;
    prioritySessionDay=today;APP.prioritiesDate=today;
    const input=document.getElementById('prioDate');if(input)input.value=today;
    return true;
  }
  function refreshPriorityDay() {
    if(!syncPriorityDay())return;
    if(document.querySelector('.view.active')?.id==='prioridades'&&!hasUnsubmittedDraft())window.renderPrioridades();
  }
  window.addEventListener('focus',refreshPriorityDay);
  document.addEventListener('visibilitychange',()=>{if(!document.hidden)refreshPriorityDay();});
  setInterval(refreshPriorityDay,60000);
  window.verPrioridadesHoy=function(){APP.prioritiesDate=todayIsoDate();const input=document.getElementById('prioDate');if(input)input.value=APP.prioritiesDate;window.renderPrioridades();};

  function priorityStatusLabel(status) {
    return (PRIORITY_STATUSES.find(item => item.key === status) || PRIORITY_STATUSES[0]).label;
  }

  function selectedPriorityDate() {
    const date = text((document.getElementById('prioDate') || {}).value) || APP.prioritiesDate || todayIsoDate();
    APP.prioritiesDate = date;
    return date;
  }

  function isoDateFromAny(value, fallback) {
    const raw = text(value);
    if (/^\d{4}-\d{2}-\d{2}$/.test(raw)) return raw;
    if (raw) {
      const d = new Date(raw);
      if (!Number.isNaN(d.getTime())) return d.toISOString().slice(0, 10);
    }
    return fallback || todayIsoDate();
  }

  function ensureDailyPriorities() {
    APP.dailyPriorities = Array.isArray(APP.dailyPriorities) ? APP.dailyPriorities : [];
    if (isAdminUser() && typeof TMSDomain !== 'undefined') TMSDomain.reminderSeeds().forEach(seed => {
      if (!APP.dailyPriorities.some(row => row.id === seed.id)) APP.dailyPriorities.push({ ...seed, orden: APP.dailyPriorities.length + 1 });
    });
    APP.dailyPriorities.forEach(item => {
      item.id = item.id || ('prio-' + Date.now() + '-' + Math.random().toString(16).slice(2));
      item.fecha = isoDateFromAny(item.fecha || item.createdAt, todayIsoDate());
      item.estado = PRIORITY_STATUSES.some(status => status.key === item.estado) ? item.estado : 'pendiente';
      item.titulo = text(item.titulo || item.texto || 'Tarea sin título');
      item.notas = text(item.notas || '');
      item.createdAt = item.createdAt || nowIso();
      item.updatedAt = item.updatedAt || item.createdAt;
      if (item.estado === 'completada') {
        item.completedDate = isoDateFromAny(item.completedDate || item.completedAt || item.updatedAt, item.fecha);
        item.completedAt = item.completedAt || item.updatedAt || nowIso();
      }
    });
  }

  function ensurePrioritySpainTopics() {
    APP.prioritySpainTopics = Array.isArray(APP.prioritySpainTopics) ? APP.prioritySpainTopics : [];
    APP.prioritySpainTopics.forEach(item => {
      item.id = item.id || ('spain-' + Date.now() + '-' + Math.random().toString(16).slice(2));
      item.titulo = text(item.titulo || item.texto || 'Tema pendiente');
      item.notas = text(item.notas || '');
      item.done = !!item.done;
      item.createdAt = item.createdAt || nowIso();
      item.updatedAt = item.updatedAt || item.createdAt;
      if (item.done) item.completedAt = item.completedAt || item.updatedAt;
    });
  }

  function taskIsVisibleOnPriorityDate(item, date) {
    if (item.fecha > date) return false;
    if (item.estado === 'completada') return item.completedDate === date;
    return true;
  }

  function getPrioritiesForSelectedDate() {
    ensureDailyPriorities();
    const date = selectedPriorityDate();
    return APP.dailyPriorities
      .filter(item => taskIsVisibleOnPriorityDate(item, date))
      .sort((a, b) => {
        const stateOrder = { pendiente: 1, proceso: 2, completada: 3 };
        return (stateOrder[a.estado] || 9) - (stateOrder[b.estado] || 9) || (a.orden || 0) - (b.orden || 0) || text(a.titulo).localeCompare(text(b.titulo));
      });
  }

  function getPriorityMetricsForDate(date) {
    ensureDailyPriorities();
    const started = APP.dailyPriorities.filter(item => item.fecha === date).length;
    const completed = APP.dailyPriorities.filter(item => item.estado === 'completada' && item.completedDate === date).length;
    const pending = APP.dailyPriorities.filter(item => item.estado === 'pendiente' && item.fecha <= date).length;
    const progress = APP.dailyPriorities.filter(item => item.estado === 'proceso' && item.fecha <= date).length;
    const carried = APP.dailyPriorities.filter(item => item.estado !== 'completada' && item.fecha < date).length;
    return { date, started, completed, pending, progress, carried };
  }

  function priorityDateRange(centerDate) {
    const base = new Date(centerDate + 'T00:00:00');
    return Array.from({ length: 7 }).map((_, index) => {
      const d = new Date(base);
      d.setDate(base.getDate() - 6 + index);
      return d.toISOString().slice(0, 10);
    });
  }

  function renderPriorityChart(selectedDate) {
    const metrics = priorityDateRange(selectedDate).map(getPriorityMetricsForDate);
    const max = Math.max(1, ...metrics.map(row => row.completed));
    const points = metrics.map((row, index) => {
      const x = 8 + (index * 84 / Math.max(metrics.length - 1, 1));
      const y = 78 - (row.completed / max * 56);
      return { ...row, x, y };
    });
    const path = points.map((point, index) => `${index ? 'L' : 'M'} ${point.x.toFixed(2)} ${point.y.toFixed(2)}`).join(' ');
    return `<section class="priority-chart">
      <div class="priority-chart-head"><div><strong>Tendencia semanal</strong><span>Completadas por día con lectura horizontal</span></div></div>
      <div class="priority-trend-wrap">
        <svg class="priority-trend-svg" viewBox="0 0 100 86" preserveAspectRatio="none" aria-hidden="true">
          <line x1="8" y1="78" x2="92" y2="78" stroke="#CBD5E1" stroke-width=".7" />
          <line x1="8" y1="22" x2="92" y2="22" stroke="#E2E8F0" stroke-width=".5" stroke-dasharray="2 2" />
          <path d="${path}" fill="none" stroke="#16A34A" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" vector-effect="non-scaling-stroke" />
        </svg>
        ${points.map(point => `<span class="priority-trend-point" style="left:${point.x}%;top:${point.y}%;"></span><span class="priority-trend-value" style="left:${point.x}%;top:${point.y}%">${point.completed}</span>`).join('')}
        <div class="priority-trend-axis">${points.map(point => `<span>${point.date.slice(5)}</span>`).join('')}</div>
      </div>
      <div class="priority-trend-legend"><span><i class="done"></i>Completadas</span><span><i class="started"></i>Iniciadas</span><span><i class="carried"></i>Arrastradas</span></div>
      <div class="priority-mini-stats">${metrics.map(row => `<div class="priority-mini-day"><strong>${row.date.slice(5)}</strong><span>Ini ${row.started}</span><span>Arr ${row.carried}</span><span>Proc ${row.progress}</span></div>`).join('')}</div>
    </section>`;
  }

  function priorityCardHtml(item) {
    const statusClass = 'status-' + (item.estado || 'pendiente');
    const carried = item.estado !== 'completada' && item.fecha < (APP.prioritiesDate || todayIsoDate());
    return `<div class="priority-card ${statusClass}" draggable="true" ondragstart="dragPriorityTask(event,'${item.id}')">
      <div class="priority-card-title">${escapeHtml(item.titulo)}</div>
      ${item.notas ? `<div class="priority-card-note">${escapeHtml(item.notas)}</div>` : ''}
      <div class="priority-card-meta"><span><i class="priority-status-dot ${statusClass}"></i>${priorityStatusLabel(item.estado)}${carried ? ' · Arrastrada' : ''}</span><span>${item.estado === 'completada' ? 'Cerrada ' + (item.completedDate || '') : 'Inicio ' + item.fecha}</span></div>
      <div class="priority-actions">
        ${PRIORITY_STATUSES.map(status => `<button class="btn btn-outline btn-sm" onclick="moverPrioridad('${item.id}','${status.key}')" ${item.estado === status.key ? 'disabled' : ''}>${status.label}</button>`).join('')}
        <button class="btn btn-outline btn-sm" onclick="editarPrioridad('${item.id}')">Editar</button>
        <button class="btn btn-outline btn-sm" onclick="eliminarPrioridad('${item.id}')">Eliminar</button>
      </div>
    </div>`;
  }

  function renderSpainTopicsHtml() {
    ensurePrioritySpainTopics();
    const open = APP.prioritySpainTopics.filter(item => !item.done).length;
    const done = APP.prioritySpainTopics.filter(item => item.done).length;
    return `<section class="priority-spain-panel">
      <div class="priority-spain-head"><div><strong>Temas pendientes de verificar con España</strong><span>${open} abiertos · ${done} cerrados</span></div></div>
      <div class="priority-spain-form">
        <input id="spainTopicInput" class="form-control" placeholder="Tema a hablar o cerrar">
        <button class="btn btn-primary btn-sm" onclick="agregarTemaEspana()">Agregar</button>
      </div>
      <div class="priority-spain-list">
        ${APP.prioritySpainTopics.length ? APP.prioritySpainTopics.map(item => `<div class="priority-spain-item ${item.done ? 'done' : ''}">
          <input type="checkbox" ${item.done ? 'checked' : ''} onchange="toggleTemaEspana('${item.id}')">
          <span><strong>${escapeHtml(item.titulo)}</strong>${item.notas ? `<small>${escapeHtml(item.notas)}</small>` : ''}<small>${item.done ? 'Cerrado' : 'Pendiente'} · ${new Date(item.updatedAt || item.createdAt || nowIso()).toLocaleDateString('es-DO')}</small></span>
          <button class="btn btn-outline btn-sm" onclick="editarTemaEspana('${item.id}')">Editar</button>
        </div>`).join('') : '<div class="route-catalog-empty">Sin temas pendientes.</div>'}
      </div>
    </section>`;
  }

  function priorityPeriodFromUi() {
    const selected = APP.prioritiesDate || todayIsoDate();
    const monthStart = selected.slice(0, 8) + '01';
    const from = text((document.getElementById('prioPeriodFrom') || {}).value) || APP.priorityReportFrom || monthStart;
    const to = text((document.getElementById('prioPeriodTo') || {}).value) || APP.priorityReportTo || selected;
    APP.priorityReportFrom = from <= to ? from : to;
    APP.priorityReportTo = to >= from ? to : from;
    return { from: APP.priorityReportFrom, to: APP.priorityReportTo };
  }

  function daysBetweenIso(start, end) {
    const a = new Date(start + 'T00:00:00');
    const b = new Date(end + 'T00:00:00');
    if (Number.isNaN(a.getTime()) || Number.isNaN(b.getTime())) return 0;
    return Math.max(0, Math.round((b - a) / 86400000));
  }

  function priorityRowsForPeriod(from, to) {
    ensureDailyPriorities();
    return APP.dailyPriorities.filter(item => {
      if (item.fecha >= from && item.fecha <= to) return true;
      if (item.completedDate && item.completedDate >= from && item.completedDate <= to) return true;
      return item.estado !== 'completada' && item.fecha <= to;
    });
  }

  function buildPriorityAnalysis(period) {
    ensureDailyPriorities();
    ensurePrioritySpainTopics();
    const from = period.from;
    const to = period.to;
    const rows = priorityRowsForPeriod(from, to);
    const started = rows.filter(item => item.fecha >= from && item.fecha <= to);
    const completed = rows.filter(item => item.estado === 'completada' && item.completedDate >= from && item.completedDate <= to);
    const open = APP.dailyPriorities.filter(item => item.estado !== 'completada' && item.fecha <= to);
    const inProgress = open.filter(item => item.estado === 'proceso');
    const pending = open.filter(item => item.estado === 'pendiente');
    const carried = open.filter(item => item.fecha < from);
    const closeDays = completed.map(item => daysBetweenIso(item.fecha, item.completedDate)).filter(value => value >= 0);
    const avgClose = closeDays.length ? closeDays.reduce((sum, value) => sum + value, 0) / closeDays.length : 0;
    const closeRate = started.length ? Math.round((completed.length / started.length) * 100) : (completed.length ? 100 : 0);
    const estimated = open.map(item => {
      const age = daysBetweenIso(item.fecha, to);
      const remaining = Math.max(1, Math.ceil(avgClose || 2) - age);
      const estimatedDate = new Date(to + 'T00:00:00');
      estimatedDate.setDate(estimatedDate.getDate() + remaining);
      return { ...item, age, estimatedClose: estimatedDate.toISOString().slice(0, 10), remaining };
    });
    const metrics = priorityDateRange(to).map(getPriorityMetricsForDate);
    const spainOpen = APP.prioritySpainTopics.filter(item => !item.done);
    const spainDone = APP.prioritySpainTopics.filter(item => item.done);
    const risk = open.filter(item => daysBetweenIso(item.fecha, to) > Math.max(2, Math.ceil(avgClose || 2))).length;
    return { from, to, rows, started, completed, open, inProgress, pending, carried, avgClose, closeRate, estimated, metrics, spainOpen, spainDone, risk };
  }

  function priorityAnalysisText(analysis) {
    const estLines = analysis.estimated.slice(0, 12).map(item => `- ${item.titulo}: ${item.estado}, ${item.age} días abierta, cierre estimado ${item.estimatedClose}`).join('\n') || '- Sin tareas abiertas.';
    const completedLines = analysis.completed.slice(0, 12).map(item => `- ${item.titulo}: cerrada ${item.completedDate}, duración ${daysBetweenIso(item.fecha, item.completedDate)} días`).join('\n') || '- Sin tareas completadas en el periodo.';
    const spainLines = analysis.spainOpen.map(item => `- ${item.titulo}${item.notas ? ' · ' + item.notas : ''}`).join('\n') || '- Sin temas abiertos.';
    return `Reporte analítico de prioridades\nPeriodo: ${analysis.from} a ${analysis.to}\n\nResumen ejecutivo:\nTareas iniciadas: ${analysis.started.length}\nTareas completadas: ${analysis.completed.length}\nPendientes actuales: ${analysis.pending.length}\nEn proceso actuales: ${analysis.inProgress.length}\nArrastradas desde antes del periodo: ${analysis.carried.length}\nTasa de cierre del periodo: ${analysis.closeRate}%\nTiempo promedio de cierre: ${analysis.avgClose.toFixed(1)} días\nTareas con riesgo por antigüedad: ${analysis.risk}\n\nEstimación de cierre de tareas abiertas:\n${estLines}\n\nTareas completadas del periodo:\n${completedLines}\n\nTemas pendientes de verificar con España:\n${spainLines}`;
  }

  function priorityAnalysisHtml(analysis) {
    const report = priorityAnalysisText(analysis);
    const cards = [
      ['Iniciadas', analysis.started.length],
      ['Completadas', analysis.completed.length],
      ['Abiertas', analysis.open.length],
      ['Prom. cierre', analysis.avgClose.toFixed(1) + ' días'],
      ['Tasa cierre', analysis.closeRate + '%'],
      ['Riesgo', analysis.risk]
    ];
    return `<div style="background:#fff;color:#111827;font-family:Arial,sans-serif;padding:24px;width:760px;">
      <h1 style="font-size:22px;margin:0 0 4px;">Reporte analítico de prioridades</h1>
      <div style="font-size:12px;color:#64748B;margin-bottom:16px;">Periodo ${escapeHtml(analysis.from)} a ${escapeHtml(analysis.to)}</div>
      <div style="display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin-bottom:16px;">
        ${cards.map(([label, value]) => `<div style="border:1px solid #E2E8F0;border-radius:8px;padding:10px;"><strong style="display:block;font-size:20px;">${escapeHtml(value)}</strong><span style="font-size:10px;color:#64748B;text-transform:uppercase;font-weight:700;">${escapeHtml(label)}</span></div>`).join('')}
      </div>
      <pre style="white-space:pre-wrap;font-family:Arial,sans-serif;font-size:12px;line-height:1.5;margin:0;">${escapeHtml(report)}</pre>
    </div>`;
  }

  function buildPriorityReport(rows) {
    ensurePrioritySpainTopics();
    const pending = rows.filter(item => item.estado === 'pendiente').length;
    const progress = rows.filter(item => item.estado === 'proceso').length;
    const done = rows.filter(item => item.estado === 'completada').length;
    const carried = rows.filter(item => item.estado !== 'completada' && item.fecha < (APP.prioritiesDate || todayIsoDate())).length;
    const lines = PRIORITY_STATUSES.map(status => {
      const items = rows.filter(item => item.estado === status.key);
      return `${status.label}: ${items.length}\n${items.map(item => '- ' + item.titulo + (item.notas ? ' · ' + item.notas : '')).join('\n') || '- Sin tareas'}`;
    }).join('\n\n');
    const spain = APP.prioritySpainTopics.map(item => `- [${item.done ? 'x' : ' '}] ${item.titulo}${item.notas ? ' · ' + item.notas : ''}`).join('\n') || '- Sin temas';
    return `Reporte diario de prioridades\nFecha: ${APP.prioritiesDate || todayIsoDate()}\n\nResumen:\nPendientes: ${pending}\nEn proceso: ${progress}\nCompletadas del día: ${done}\nArrastradas de días previos: ${carried}\nTotal visible: ${rows.length}\n\n${lines}\n\nTemas pendientes de verificar con España:\n${spain}`;
  }

  function parsePriorityDictation(transcript) {
    let value = text(transcript)
      .replace(/^agregar\s+(tarea|prioridad)\s+/i, '')
      .replace(/^crear\s+(tarea|prioridad)\s+/i, '')
      .replace(/^tarea\s+/i, '');
    const parts = value.split(/\s+(?:nota|notas|observacion|observación)\s+/i);
    return { titulo: text(parts[0]), notas: text(parts.slice(1).join(' ')) };
  }

  window.renderPrioridades = function renderPrioridades() {
    const mount = document.getElementById('prioridadesMount');
    if (!mount) return;
    if (!isAdminUser()) {
      mount.innerHTML = '<div class="empty-state"><div class="empty-icon">!</div><p>Este módulo es solo para administradores.</p></div>';
      return;
    }
    ensureDailyPriorities();
    ensurePrioritySpainTopics();
    syncPriorityDay();
    APP.prioritiesDate = APP.prioritiesDate || todayIsoDate();
    const rows = getPrioritiesForSelectedDate();
    const selectedDate = APP.prioritiesDate;
    const counts = Object.fromEntries(PRIORITY_STATUSES.map(status => [status.key, rows.filter(item => item.estado === status.key).length]));
    const carried = rows.filter(item => item.estado !== 'completada' && item.fecha < selectedDate).length;
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    mount.innerHTML = `<div class="priorities-module">
      <section class="priority-hero">
        <div><h2>Prioridades del día</h2><p>Las tareas pendientes o en proceso se arrastran automáticamente hasta que se marquen como completadas. El histórico muestra las completadas por día.</p></div>
        <div class="priority-top-actions">
          <label class="priority-period-field">Día<input id="prioDate" class="form-control" type="date" value="${APP.prioritiesDate}" onchange="APP.prioritiesDate=this.value;renderPrioridades()"></label><button class="btn btn-outline btn-sm" onclick="verPrioridadesHoy()">Hoy</button>
          <label class="priority-period-field">Desde<input id="prioPeriodFrom" class="form-control" type="date" value="${APP.priorityReportFrom || (APP.prioritiesDate || todayIsoDate()).slice(0, 8) + '01'}"></label>
          <label class="priority-period-field">Hasta<input id="prioPeriodTo" class="form-control" type="date" value="${APP.priorityReportTo || APP.prioritiesDate}"></label>
          <button class="btn btn-primary btn-sm" onclick="exportarPrioridadesPdf()">Reporte PDF</button>
          <button class="btn btn-success btn-sm" onclick="exportarPrioridadesExcel()">Excel</button>
        </div>
      </section>
      <section class="priority-insights-grid">
        ${renderPriorityChart(selectedDate)}
        ${renderSpainTopicsHtml()}
      </section>
      <section class="card">
        <div class="priority-form">
          <input id="prioTitle" class="form-control" placeholder="Nueva prioridad del día">
          <input id="prioNotes" class="form-control" placeholder="Nota opcional">
          <button class="btn btn-primary btn-sm" onclick="agregarPrioridad()">Agregar</button>
          <button id="prioVoiceBtn" class="btn btn-outline btn-sm" onclick="iniciarDictadoPrioridades()" ${SpeechRecognition ? '' : 'disabled'}>${SpeechRecognition ? 'Dictar' : 'Dictado no disponible'}</button>
        </div>
        <div id="prioVoiceStatus" class="priority-voice-status">${SpeechRecognition ? 'Puedes dictar una tarea y se agregará automáticamente.' : 'Este navegador no expone dictado por voz.'}</div>
      </section>
      <section class="priority-kpis">
        <div class="priority-kpi"><strong>${rows.length}</strong><span>Total visible</span></div>
        <div class="priority-kpi"><strong>${counts.pendiente || 0}</strong><span>Pendientes</span></div>
        <div class="priority-kpi"><strong>${counts.proceso || 0}</strong><span>En proceso</span></div>
        <div class="priority-kpi"><strong>${counts.completada || 0}</strong><span>Completadas del día</span></div>
        <div class="priority-kpi"><strong>${carried}</strong><span>Arrastradas</span></div>
      </section>
      <section class="priority-board">
        ${PRIORITY_STATUSES.map(status => {
          const items = rows.filter(item => item.estado === status.key);
          return `<div class="priority-column status-${status.key}" ondragover="event.preventDefault();this.classList.add('drag-over')" ondragleave="this.classList.remove('drag-over')" ondrop="dropPriorityTask(event,'${status.key}',this)">
            <div class="priority-column-head"><span>${status.label}</span><span>${items.length}</span></div>
            <div class="priority-column-body">${items.length ? items.map(priorityCardHtml).join('') : '<div class="route-catalog-empty">Sin tareas.</div>'}</div>
          </div>`;
        }).join('')}
      </section>
      <section class="priority-report"><pre>${escapeHtml(buildPriorityReport(rows))}</pre></section>
    </div>`;
  };

  window.agregarPrioridad = function agregarPrioridad() {
    if (!requireAdminUser('Crear prioridades')) return;
    const titulo = text((document.getElementById('prioTitle') || {}).value);
    const notas = text((document.getElementById('prioNotes') || {}).value);
    if (!titulo) return alert('Escribe la prioridad que quieres agregar.');
    ensureDailyPriorities();
    pushUndoState('agregar prioridad');
    const fecha = selectedPriorityDate();
    APP.dailyPriorities.push({ id: 'prio-' + Date.now(), fecha, titulo, notas, estado: 'pendiente', orden: APP.dailyPriorities.length + 1, createdAt: nowIso(), updatedAt: nowIso() });
    APP.prioritiesDate = fecha;
    renderPrioridades();
    scheduleAutoSave();
  };

  window.moverPrioridad = function moverPrioridad(id, estado) {
    if (!requireAdminUser('Mover prioridades')) return;
    const item = (APP.dailyPriorities || []).find(row => row.id === id);
    if (!item || item.estado === estado) return;
    pushUndoState('mover prioridad');
    item.estado = estado;
    if (estado === 'completada') {
      item.completedDate = selectedPriorityDate();
      item.completedAt = nowIso();
    } else {
      item.completedDate = '';
      item.completedAt = '';
    }
    item.updatedAt = nowIso();
    renderPrioridades();
    scheduleAutoSave();
  };

  window.dragPriorityTask = function dragPriorityTask(event, id) {
    event.dataTransfer.setData('text/plain', id);
  };

  window.dropPriorityTask = function dropPriorityTask(event, estado, el) {
    event.preventDefault();
    if (el) el.classList.remove('drag-over');
    const id = event.dataTransfer.getData('text/plain');
    moverPrioridad(id, estado);
  };

  window.editarPrioridad = function editarPrioridad(id) {
    if (!requireAdminUser('Editar prioridades')) return;
    const item = (APP.dailyPriorities || []).find(row => row.id === id);
    if (!item) return;
    const titulo = prompt('Editar prioridad', item.titulo);
    if (titulo === null) return;
    const notas = prompt('Nota opcional', item.notas || '');
    pushUndoState('editar prioridad');
    item.titulo = text(titulo) || item.titulo;
    item.notas = text(notas || '');
    item.updatedAt = nowIso();
    renderPrioridades();
    scheduleAutoSave();
  };

  window.eliminarPrioridad = function eliminarPrioridad(id) {
    if (!requireAdminUser('Eliminar prioridades')) return;
    const item = (APP.dailyPriorities || []).find(row => row.id === id);
    if (!item || !confirm('¿Eliminar esta prioridad?')) return;
    pushUndoState('eliminar prioridad');
    APP.dailyPriorities = APP.dailyPriorities.filter(row => row.id !== id);
    renderPrioridades();
    scheduleAutoSave();
  };

  window.agregarTemaEspana = function agregarTemaEspana() {
    if (!requireAdminUser('Agregar tema España')) return;
    const input = document.getElementById('spainTopicInput');
    const titulo = text(input && input.value);
    if (!titulo) return alert('Escribe el tema pendiente.');
    ensurePrioritySpainTopics();
    pushUndoState('agregar tema España');
    APP.prioritySpainTopics.push({ id: 'spain-' + Date.now(), titulo, notas: '', done: false, createdAt: nowIso(), updatedAt: nowIso() });
    renderPrioridades();
    scheduleAutoSave();
  };

  window.toggleTemaEspana = function toggleTemaEspana(id) {
    if (!requireAdminUser('Cerrar tema España')) return;
    const item = (APP.prioritySpainTopics || []).find(row => row.id === id);
    if (!item) return;
    pushUndoState('actualizar tema España');
    item.done = !item.done;
    item.completedAt = item.done ? nowIso() : '';
    item.updatedAt = nowIso();
    renderPrioridades();
    scheduleAutoSave();
  };

  window.editarTemaEspana = function editarTemaEspana(id) {
    if (!requireAdminUser('Editar tema España')) return;
    const item = (APP.prioritySpainTopics || []).find(row => row.id === id);
    if (!item) return;
    const titulo = prompt('Editar tema pendiente. Deja vacío para eliminarlo.', item.titulo);
    if (titulo === null) return;
    pushUndoState('editar tema España');
    if (!text(titulo)) APP.prioritySpainTopics = APP.prioritySpainTopics.filter(row => row.id !== id);
    else {
      const notas = prompt('Nota opcional', item.notas || '');
      item.titulo = text(titulo);
      item.notas = text(notas || '');
      item.updatedAt = nowIso();
    }
    renderPrioridades();
    scheduleAutoSave();
  };

  window.iniciarDictadoPrioridades = function iniciarDictadoPrioridades() {
    if (!requireAdminUser('Dictar prioridades')) return;
    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
    const status = document.getElementById('prioVoiceStatus');
    if (!SpeechRecognition) return alert('El dictado no está disponible en este navegador.');
    const recognition = new SpeechRecognition();
    recognition.lang = 'es-DO';
    recognition.interimResults = false;
    recognition.maxAlternatives = 1;
    if (status) status.textContent = 'Escuchando...';
    recognition.onresult = event => {
      const transcript = event.results && event.results[0] && event.results[0][0] ? event.results[0][0].transcript : '';
      const parsed = parsePriorityDictation(transcript);
      if (!parsed.titulo) {
        if (status) status.textContent = 'No pude detectar una tarea clara. Intenta otra vez.';
        return;
      }
      const titleEl = document.getElementById('prioTitle');
      const notesEl = document.getElementById('prioNotes');
      if (titleEl) titleEl.value = parsed.titulo;
      if (notesEl) notesEl.value = parsed.notas;
      if (status) status.textContent = 'Detectado: ' + parsed.titulo;
      agregarPrioridad();
    };
    recognition.onerror = event => {
      if (status) status.textContent = 'No se pudo usar el dictado: ' + (event.error || 'error desconocido');
    };
    recognition.onend = () => {
      const current = document.getElementById('prioVoiceStatus');
      if (current && current.textContent === 'Escuchando...') current.textContent = 'Dictado detenido.';
    };
    recognition.start();
  };

  window.exportarPrioridadesExcel = function exportarPrioridadesExcel() {
    const rows = getPrioritiesForSelectedDate();
    ensurePrioritySpainTopics();
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(rows.map(item => ({
      Fecha_inicio: item.fecha,
      Fecha_completada: item.completedDate || '',
      Estado: priorityStatusLabel(item.estado),
      Prioridad: item.titulo,
      Notas: item.notas || '',
      Creada: item.createdAt || '',
      Actualizada: item.updatedAt || ''
    }))), 'Prioridades');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(priorityDateRange(APP.prioritiesDate || todayIsoDate()).map(getPriorityMetricsForDate)), 'Resumen');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(APP.prioritySpainTopics.map(item => ({ Tema: item.titulo, Notas: item.notas || '', Estado: item.done ? 'Cerrado' : 'Pendiente', Creado: item.createdAt || '', Cerrado: item.completedAt || '' }))), 'Temas Espana');
    XLSX.writeFile(wb, 'TMS Prioridades ' + (APP.prioritiesDate || todayIsoDate()) + '.xlsx');
  };

  window.exportarPrioridadesPdf = async function exportarPrioridadesPdf() {
    try {
      const period = priorityPeriodFromUi();
      const analysis = buildPriorityAnalysis(period);
      const stage = document.createElement('div');
      stage.style.cssText = 'position:fixed;left:0;top:0;width:820px;background:#fff;z-index:2147483647;padding:0;';
      stage.innerHTML = priorityAnalysisHtml(analysis);
      document.body.appendChild(stage);
      const html2pdfLib = await ensureHtml2Pdf();
      await html2pdfLib().set({
        margin: 8,
        filename: `TMS Prioridades ${period.from} a ${period.to}.pdf`,
        html2canvas: { scale: 2, backgroundColor: '#ffffff', useCORS: true },
        jsPDF: { unit: 'mm', format: 'a4', orientation: 'portrait' }
      }).from(stage.firstElementChild || stage).save();
      setTimeout(() => stage.remove(), 250);
    } catch (error) {
      console.error('Error exportando prioridades PDF:', error);
      alert('No se pudo generar el PDF de prioridades: ' + error.message);
    }
  };

  window.generarReportePrioridades = window.exportarPrioridadesPdf;


  const DISPATCH_INCIDENT_TYPES = ['Rotura', 'Pérdida de material', 'Faltante de origen', 'Diferencia de cantidad', 'Manejo indebido', 'Retraso atribuible', 'Otro'];
  const DISPATCH_INCIDENT_STATUSES = ['Pendiente reclamar', 'Reclamado a Caribetrans', 'Aceptado', 'Rechazado', 'Compensado'];
  const DISPATCH_INCIDENT_RESPONSIBLES = ['Caribetrans', 'Origen'];
  const DISPATCH_INCIDENT_CURRENCIES = ['DOP', 'USD'];

  function ensureDispatchIncidents() {
    APP.dispatchIncidents = Array.isArray(APP.dispatchIncidents) ? APP.dispatchIncidents : [];
    APP.dispatchIncidents.forEach(item => {
      item.tipo = text(item.tipo) || 'Otro';
      item.estado = text(item.estado) || 'Pendiente reclamar';
      item.fecha = item.fecha || todayIsoDate();
      item.monto = num(item.monto);
      item.moneda = DISPATCH_INCIDENT_CURRENCIES.includes(text(item.moneda).toUpperCase()) ? text(item.moneda).toUpperCase() : 'DOP';
      item.responsable = DISPATCH_INCIDENT_RESPONSIBLES.includes(text(item.responsable)) ? text(item.responsable) : 'Caribetrans';
      item.materialRelacionado = text(item.materialRelacionado || item.material);
      item.updatedAt = item.updatedAt || item.createdAt || nowIso();
    });
  }

  function selectedIncidentPeriod() {
    const today = todayIsoDate();
    const monthStart = today.slice(0, 8) + '01';
    const from = text((document.getElementById('incidentFrom') || {}).value) || APP.incidentReportFrom || monthStart;
    const to = text((document.getElementById('incidentTo') || {}).value) || APP.incidentReportTo || today;
    APP.incidentReportFrom = from <= to ? from : to;
    APP.incidentReportTo = to >= from ? to : from;
    APP.incidentGroupMode = text((document.getElementById('incidentGroupMode') || {}).value) || APP.incidentGroupMode || 'diario';
    return { from: APP.incidentReportFrom, to: APP.incidentReportTo, mode: APP.incidentGroupMode };
  }

  function incidentRowsForPeriod(period) {
    ensureDispatchIncidents();
    return APP.dispatchIncidents.filter(item => item.fecha >= period.from && item.fecha <= period.to)
      .sort((a, b) => text(b.fecha).localeCompare(text(a.fecha)) || text(b.createdAt).localeCompare(text(a.createdAt)));
  }

  function incidentBucketLabel(dateIso, mode) {
    const date = new Date((dateIso || todayIsoDate()) + 'T00:00:00');
    if (mode === 'anual') return String(date.getFullYear());
    if (mode === 'mensual') return dateIso.slice(0, 7);
    if (mode === 'semanal') {
      const first = new Date(date.getFullYear(), 0, 1);
      const week = Math.ceil((((date - first) / 86400000) + first.getDay() + 1) / 7);
      return `${date.getFullYear()}-S${String(week).padStart(2, '0')}`;
    }
    return dateIso;
  }

  function buildIncidentAnalysis(period) {
    const rows = incidentRowsForPeriod(period);
    const totalsByCurrency = DISPATCH_INCIDENT_CURRENCIES.reduce((acc, currency) => {
      acc[currency] = rows.filter(item => (item.moneda || 'DOP') === currency).reduce((sum, item) => sum + num(item.monto), 0);
      return acc;
    }, {});
    const totalMonto = totalsByCurrency.DOP || 0;
    const byType = DISPATCH_INCIDENT_TYPES.map(tipo => {
      const items = rows.filter(item => item.tipo === tipo);
      const totals = DISPATCH_INCIDENT_CURRENCIES.reduce((acc, currency) => {
        acc[currency] = items.filter(item => (item.moneda || 'DOP') === currency).reduce((sum, item) => sum + num(item.monto), 0);
        return acc;
      }, {});
      return { tipo, count: items.length, monto: totals.DOP || 0, totalsByCurrency: totals };
    }).filter(row => row.count || row.monto || num(row.totalsByCurrency && row.totalsByCurrency.USD));
    const bucketMap = {};
    rows.forEach(item => {
      const key = incidentBucketLabel(item.fecha, period.mode);
      bucketMap[key] = bucketMap[key] || { label: key, count: 0, monto: 0 };
      bucketMap[key].count += 1;
      bucketMap[key].monto += num(item.monto);
    });
    const timeline = Object.values(bucketMap).sort((a, b) => a.label.localeCompare(b.label));
    const pendiente = rows.filter(item => !['Compensado', 'Rechazado'].includes(item.estado)).length;
    return { period, rows, totalMonto, totalsByCurrency, byType, timeline, pendiente };
  }

  function renderIncidentPie(analysis) {
    const total = analysis.byType.reduce((sum, row) => sum + row.count, 0);
    const colors = ['#123F5D', '#E0B400', '#C2410C', '#64748B', '#059669', '#7C3AED'];
    if (!total) return '<div class="route-catalog-empty">Sin incidencias en el periodo.</div>';
    let offset = 25;
    const slices = analysis.byType.map((row, idx) => {
      const pct = row.count / total;
      const dash = `${pct * 100} ${100 - pct * 100}`;
      const slice = `<circle r="15.9" cx="21" cy="21" fill="transparent" stroke="${colors[idx % colors.length]}" stroke-width="9" stroke-dasharray="${dash}" stroke-dashoffset="${offset}" />`;
      offset -= pct * 100;
      return slice;
    }).join('');
    const legend = analysis.byType.map((row, idx) => {
      const pct = Math.round((row.count / total) * 100);
      return `<div style="display:flex;justify-content:space-between;gap:10px;font-size:12px;margin-top:6px;"><span><i style="display:inline-block;width:9px;height:9px;border-radius:50%;background:${colors[idx % colors.length]};margin-right:6px;"></i>${escapeHtml(row.tipo)}</span><strong>${row.count} · ${pct}%</strong></div>`;
    }).join('');
    return `<svg viewBox="0 0 42 42" role="img" aria-label="Incidencias por tipo">${slices}<circle r="9" cx="21" cy="21" fill="var(--surface)" /><text x="21" y="20" text-anchor="middle" style="font-size:4px;font-weight:800;fill:var(--text);">${total}</text><text x="21" y="25" text-anchor="middle" style="font-size:2.5px;fill:var(--muted);">casos</text></svg>${legend}`;
  }

  function renderIncidentTrend(analysis) {
    const data = analysis.timeline;
    if (!data.length) return '<div class="route-catalog-empty">Sin datos para graficar.</div>';
    const max = Math.max(1, ...data.map(row => row.count));
    const width = 640, height = 230, left = 34, bottom = 32;
    const chartW = width - left - 14, chartH = height - bottom - 14;
    const barW = Math.max(8, chartW / data.length * 0.58);
    const points = data.map((row, idx) => {
      const x = left + (idx + 0.5) * (chartW / data.length);
      const y = 14 + chartH - (row.count / max) * chartH;
      return { ...row, x, y };
    });
    const bars = points.map(point => {
      const h = Math.max(3, 14 + chartH - point.y);
      return `<rect x="${point.x - barW / 2}" y="${point.y}" width="${barW}" height="${h}" rx="4" fill="#123F5D" opacity=".86"><title>${escapeHtml(point.label)}: ${point.count} incidencias</title></rect>`;
    }).join('');
    const step = Math.max(1, Math.ceil(points.length / 8));
    const labels = points.map((point, idx) => idx % step === 0 ? `<text x="${point.x}" y="${height - 10}" text-anchor="middle" style="font-size:10px;fill:var(--muted);">${escapeHtml(point.label.slice(-8))}</text>` : '').join('');
    return `<svg viewBox="0 0 ${width} ${height}" role="img" aria-label="Tendencia de incidencias"><line x1="${left}" y1="${14 + chartH}" x2="${width - 10}" y2="${14 + chartH}" stroke="var(--border)" /><line x1="${left}" y1="14" x2="${left}" y2="${14 + chartH}" stroke="var(--border)" />${bars}<polyline points="${points.map(point => `${point.x},${point.y}`).join(' ')}" fill="none" stroke="#E0B400" stroke-width="3" stroke-linecap="round" stroke-linejoin="round" />${points.map(point => `<circle cx="${point.x}" cy="${point.y}" r="4" fill="#E0B400"><title>${escapeHtml(point.label)}: ${point.count}</title></circle>`).join('')}${labels}</svg>`;
  }

  function formatIncidentAmount(item) {
    const currency = item && item.moneda === 'USD' ? 'USD' : 'DOP';
    return currency === 'USD' ? `USD ${num(item && item.monto).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}` : formatMonto(item && item.monto);
  }

  function formatIncidentTotals(analysis) {
    const totals = analysis.totalsByCurrency || {};
    const parts = [];
    if (num(totals.DOP)) parts.push(formatMonto(totals.DOP));
    if (num(totals.USD)) parts.push(`USD ${num(totals.USD).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`);
    return parts.join(' / ') || formatMonto(0);
  }

  function incidentReportText(analysis) {
    const typeLines = analysis.byType.map(row => `- ${row.tipo}: ${row.count} casos · ${formatIncidentTotals({ totalsByCurrency: row.totalsByCurrency || { DOP: row.monto || 0 } })}`).join('\n') || '- Sin incidencias.';
    const openLines = analysis.rows.filter(item => !['Compensado', 'Rechazado'].includes(item.estado)).slice(0, 12).map(item => `- ${item.fecha} · ${item.tipo} · ${item.factura || 'Sin factura'} · ${formatIncidentAmount(item)} · ${item.responsable || 'Caribetrans'} · ${item.materialRelacionado || 'Sin material'} · ${item.estado}`).join('\n') || '- Sin reclamaciones abiertas.';
    return `Reporte de incidencias en despacho\nPeriodo: ${analysis.period.from} a ${analysis.period.to}\nResponsables: Caribetrans / Origen\n\nResumen:\nIncidencias: ${analysis.rows.length}\nMonto reclamable: ${formatIncidentTotals(analysis)}\nPendientes de cierre: ${analysis.pendiente}\n\nPor tipo:\n${typeLines}\n\nPendientes / seguimiento:\n${openLines}`;
  }

  function incidentReportHtml(analysis) {
    const cards = [['Incidencias', analysis.rows.length], ['Monto reclamable', formatIncidentTotals(analysis)], ['Pendientes', analysis.pendiente], ['Tipos', analysis.byType.length]];
    return `<div style="background:#fff;color:#111827;font-family:Arial,sans-serif;padding:24px;width:780px;">
      <h1 style="font-size:22px;margin:0 0 4px;">Reporte de incidencias en despacho</h1>
      <div style="font-size:12px;color:#64748B;margin-bottom:16px;">Periodo ${escapeHtml(analysis.period.from)} a ${escapeHtml(analysis.period.to)} · Responsables Caribetrans / Origen</div>
      <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:8px;margin-bottom:16px;">${cards.map(([label, value]) => `<div style="border:1px solid #E2E8F0;border-radius:8px;padding:10px;"><strong style="display:block;font-size:18px;">${escapeHtml(value)}</strong><span style="font-size:10px;color:#64748B;text-transform:uppercase;font-weight:700;">${escapeHtml(label)}</span></div>`).join('')}</div>
      <pre style="white-space:pre-wrap;font-family:Arial,sans-serif;font-size:12px;line-height:1.5;margin:0 0 16px;">${escapeHtml(incidentReportText(analysis))}</pre>
      <table style="width:100%;border-collapse:collapse;font-size:11px;"><thead><tr><th style="text-align:left;border-bottom:1px solid #E2E8F0;padding:6px;">Fecha</th><th style="text-align:left;border-bottom:1px solid #E2E8F0;padding:6px;">Tipo</th><th style="text-align:left;border-bottom:1px solid #E2E8F0;padding:6px;">Factura</th><th style="text-align:left;border-bottom:1px solid #E2E8F0;padding:6px;">Material</th><th style="text-align:left;border-bottom:1px solid #E2E8F0;padding:6px;">Responsable</th><th style="text-align:right;border-bottom:1px solid #E2E8F0;padding:6px;">Monto</th><th style="text-align:left;border-bottom:1px solid #E2E8F0;padding:6px;">Estado</th></tr></thead><tbody>${analysis.rows.map(item => `<tr><td style="padding:6px;border-bottom:1px solid #F1F5F9;">${escapeHtml(item.fecha)}</td><td style="padding:6px;border-bottom:1px solid #F1F5F9;">${escapeHtml(item.tipo)}</td><td style="padding:6px;border-bottom:1px solid #F1F5F9;">${escapeHtml(item.factura || '')}</td><td style="padding:6px;border-bottom:1px solid #F1F5F9;">${escapeHtml(item.materialRelacionado || '')}</td><td style="padding:6px;border-bottom:1px solid #F1F5F9;">${escapeHtml(item.responsable || 'Caribetrans')}</td><td style="padding:6px;border-bottom:1px solid #F1F5F9;text-align:right;">${escapeHtml(formatIncidentAmount(item))}</td><td style="padding:6px;border-bottom:1px solid #F1F5F9;">${escapeHtml(item.estado)}</td></tr>`).join('')}</tbody></table>
    </div>`;
  }

  function incidentCardHtml(item) {
    return `<article class="incident-card"><div><div class="incident-card-title"><span>${escapeHtml(item.fecha)}</span><span class="incident-type-chip">${escapeHtml(item.tipo)}</span><span class="incident-status-chip">${escapeHtml(item.estado)}</span><strong>${formatIncidentAmount(item)}</strong></div><div class="incident-card-meta">Factura: <strong>${escapeHtml(item.factura || 'Pendiente')}</strong> · Cliente/embarque: ${escapeHtml(item.cliente || 'No especificado')} · Material: ${escapeHtml(item.materialRelacionado || 'No especificado')} · Responsable: ${escapeHtml(item.responsable || 'Caribetrans')}</div><div class="incident-card-meta">${escapeHtml(item.descripcion || 'Sin descripción')}</div><div class="incident-card-meta">Creada: ${new Date(item.createdAt || item.updatedAt || nowIso()).toLocaleString('es-DO')}</div><div class="import-actions" style="margin-top:8px;"><button class="btn btn-outline btn-sm" onclick="editarIncidenciaDespacho('${jsString(item.id)}')">Editar</button><button class="btn btn-outline btn-sm" onclick="eliminarIncidenciaDespacho('${jsString(item.id)}')">Eliminar</button></div></div>${item.photoDataUrl ? `<img class="incident-evidence" src="${item.photoDataUrl}" alt="Evidencia de incidencia">` : '<div class="incident-evidence" style="display:grid;place-items:center;color:var(--muted);font-size:11px;">Sin foto</div>'}</article>`;
  }

  window.renderIncidenciasDespacho = function renderIncidenciasDespacho() {
    const mount = document.getElementById('incidenciasDespachoMount');
    if (!mount) return;
    if (!isAdminUser()) {
      mount.innerHTML = '<div class="empty-state"><div class="empty-icon">!</div><p>Este módulo es solo para administradores.</p></div>';
      return;
    }
    ensureDispatchIncidents();
    const period = selectedIncidentPeriod();
    const analysis = buildIncidentAnalysis(period);
    const editing = APP.dispatchIncidentEditingId ? APP.dispatchIncidents.find(item => item.id === APP.dispatchIncidentEditingId) : null;
    const q = text((document.getElementById('incidentSearch') || {}).value).toLowerCase();
    const rows = analysis.rows.filter(item => !q || [item.tipo, item.estado, item.factura, item.cliente, item.descripcion].some(value => text(value).toLowerCase().includes(q)));
    mount.innerHTML = `<div class="incident-module">
      <section class="incident-hero"><div><h2>Incidencias en despacho</h2><p>Registro administrativo de roturas, pérdidas, faltantes de origen y gastos reclamables por manejo de mercancía. Cada ficha puede vincular factura, material, moneda, responsable y evidencia para sustentar el seguimiento.</p></div><div class="import-actions"><button class="btn btn-primary btn-sm" onclick="exportarIncidenciasDespachoPdf()">Reporte PDF</button><button class="btn btn-success btn-sm" onclick="exportarIncidenciasDespachoExcel()">Excel</button></div></section>
      <section class="card"><div class="card-title">${editing ? 'Editar incidencia' : 'Nueva incidencia'}</div><div class="incident-form-grid">
        <label class="form-row">Fecha<input id="incidentDate" class="form-control" type="date" value="${editing ? escapeHtml(editing.fecha) : todayIsoDate()}"></label>
        <label class="form-row">Tipo<select id="incidentType" class="form-control">${DISPATCH_INCIDENT_TYPES.map(type => `<option value="${escapeHtml(type)}" ${editing && editing.tipo === type ? 'selected' : ''}>${escapeHtml(type)}</option>`).join('')}</select></label>
        <label class="form-row">Estado<select id="incidentStatus" class="form-control">${DISPATCH_INCIDENT_STATUSES.map(status => `<option value="${escapeHtml(status)}" ${editing && editing.estado === status ? 'selected' : ''}>${escapeHtml(status)}</option>`).join('')}</select></label>
        <label class="form-row">Monto<input id="incidentAmount" class="form-control" type="number" step="0.01" value="${editing ? num(editing.monto) : ''}" placeholder="0.00"></label>
        <label class="form-row">Moneda<select id="incidentCurrency" class="form-control">${DISPATCH_INCIDENT_CURRENCIES.map(currency => `<option value="${currency}" ${(!editing && currency === 'DOP') || (editing && (editing.moneda || 'DOP') === currency) ? 'selected' : ''}>${currency}</option>`).join('')}</select></label>
        <input id="incidentInvoice" class="form-control" value="${editing ? escapeHtml(editing.factura || '') : ''}" placeholder="Factura relacionada">
        <input id="incidentClient" class="form-control" value="${editing ? escapeHtml(editing.cliente || '') : ''}" placeholder="Cliente / embarque / ruta">
        <input id="incidentMaterial" class="form-control" value="${editing ? escapeHtml(editing.materialRelacionado || '') : ''}" placeholder="Material relacionado">
        <label class="form-row">Responsable<select id="incidentResponsible" class="form-control">${DISPATCH_INCIDENT_RESPONSIBLES.map(resp => `<option value="${escapeHtml(resp)}" ${((editing && (editing.responsable || 'Caribetrans') === resp) || (!editing && resp === 'Caribetrans')) ? 'selected' : ''}>${escapeHtml(resp)}</option>`).join('')}</select></label>
        <input id="incidentPhoto" class="form-control" type="file" accept="image/*" onchange="cargarFotoIncidenciaDespacho(this.files[0])">
        <textarea id="incidentDescription" class="form-control wide" placeholder="Descripción de la incidencia y soporte para reclamación">${editing ? escapeHtml(editing.descripcion || '') : ''}</textarea>
        <div><img id="incidentPhotoPreview" class="incident-photo-preview" src="${(APP.pendingDispatchIncidentPhoto && APP.pendingDispatchIncidentPhoto.dataUrl) || (editing && editing.photoDataUrl) || ''}" style="${((APP.pendingDispatchIncidentPhoto && APP.pendingDispatchIncidentPhoto.dataUrl) || (editing && editing.photoDataUrl)) ? 'display:block;' : ''}" alt="Vista previa"></div>
      </div><div class="import-actions" style="margin-top:12px;"><button class="btn btn-primary btn-sm" onclick="guardarIncidenciaDespacho()">${editing ? 'Guardar cambios' : 'Registrar incidencia'}</button><button class="btn btn-outline btn-sm" onclick="limpiarFormularioIncidenciaDespacho()">Limpiar</button></div></section>
      <section class="incident-kpis"><div class="incident-kpi"><strong>${analysis.rows.length}</strong><span>Incidencias</span></div><div class="incident-kpi"><strong>${formatIncidentTotals(analysis)}</strong><span>Monto reclamable</span></div><div class="incident-kpi"><strong>${analysis.pendiente}</strong><span>Pendientes</span></div><div class="incident-kpi"><strong>${analysis.byType.length}</strong><span>Tipos activos</span></div></section>
      <section class="card"><div class="view-toolbar" style="justify-content:space-between;gap:10px;"><input id="incidentSearch" class="search-input" value="${escapeHtml(q)}" placeholder="Buscar factura, cliente, tipo o descripción" oninput="renderIncidenciasDespacho()" style="max-width:340px;"><div class="import-actions"><select id="incidentGroupMode" class="search-input" onchange="renderIncidenciasDespacho()" style="max-width:150px;"><option value="diario" ${period.mode === 'diario' ? 'selected' : ''}>Diario</option><option value="semanal" ${period.mode === 'semanal' ? 'selected' : ''}>Semanal</option><option value="mensual" ${period.mode === 'mensual' ? 'selected' : ''}>Mensual</option><option value="anual" ${period.mode === 'anual' ? 'selected' : ''}>Anual</option></select><label class="priority-period-field">Desde<input id="incidentFrom" class="form-control" type="date" value="${period.from}" onchange="renderIncidenciasDespacho()"></label><label class="priority-period-field">Hasta<input id="incidentTo" class="form-control" type="date" value="${period.to}" onchange="renderIncidenciasDespacho()"></label></div></div></section>
      <section class="incident-report-grid"><div class="incident-chart-card"><h3>Por tipo y porcentaje</h3>${renderIncidentPie(analysis)}</div><div class="incident-chart-card"><h3>Tendencia de incidencias</h3>${renderIncidentTrend(analysis)}</div></section>
      <section class="incident-list">${rows.length ? rows.map(incidentCardHtml).join('') : '<div class="route-catalog-empty">Sin incidencias para este filtro.</div>'}</section>
      <section class="priority-report"><pre>${escapeHtml(incidentReportText(analysis))}</pre></section>
    </div>`;
  };

  function resizeDispatchIncidentPhoto(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onerror = () => reject(new Error('No se pudo leer la foto.'));
      reader.onload = () => {
        const img = new Image();
        img.onerror = () => reject(new Error('No se pudo procesar la foto.'));
        img.onload = () => {
          const maxSide = 1200;
          const ratio = Math.min(1, maxSide / Math.max(img.width || maxSide, img.height || maxSide));
          const canvas = document.createElement('canvas');
          canvas.width = Math.max(1, Math.round((img.width || maxSide) * ratio));
          canvas.height = Math.max(1, Math.round((img.height || maxSide) * ratio));
          const ctx = canvas.getContext('2d');
          ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
          resolve(canvas.toDataURL('image/jpeg', 0.72));
        };
        img.src = reader.result;
      };
      reader.readAsDataURL(file);
    });
  }

  function persistDispatchIncidentsChange() {
    saveLocalSnapshot();
    window.guardarEnSupabase({ silent: false }).catch(error => {
      console.warn('Error guardando incidencias de despacho:', error);
    });
  }

  window.cargarFotoIncidenciaDespacho = async function cargarFotoIncidenciaDespacho(file) {
    if (!file) return;
    if (!file.type || !file.type.startsWith('image/')) return alert('Selecciona una imagen válida.');
    try {
      const dataUrl = await resizeDispatchIncidentPhoto(file);
      APP.pendingDispatchIncidentPhoto = { dataUrl, name: file.name || 'evidencia', type: 'image/jpeg' };
      const preview = document.getElementById('incidentPhotoPreview');
      if (preview) {
        preview.src = dataUrl;
        preview.style.display = 'block';
      }
    } catch (error) {
      alert('No se pudo cargar la foto de la incidencia: ' + error.message);
    }
  };

  window.guardarIncidenciaDespacho = function guardarIncidenciaDespacho() {
    if (!requireAdminUser('Registrar incidencia')) return;
    ensureDispatchIncidents();
    const id = APP.dispatchIncidentEditingId || ('inc-desp-' + Date.now());
    const existing = APP.dispatchIncidents.find(item => item.id === id) || {};
    const item = {
      ...existing,
      id,
      fecha: text((document.getElementById('incidentDate') || {}).value) || todayIsoDate(),
      tipo: text((document.getElementById('incidentType') || {}).value) || 'Otro',
      estado: text((document.getElementById('incidentStatus') || {}).value) || 'Pendiente reclamar',
      monto: num((document.getElementById('incidentAmount') || {}).value),
      moneda: text((document.getElementById('incidentCurrency') || {}).value) || 'DOP',
      factura: text((document.getElementById('incidentInvoice') || {}).value),
      cliente: text((document.getElementById('incidentClient') || {}).value),
      materialRelacionado: text((document.getElementById('incidentMaterial') || {}).value),
      responsable: text((document.getElementById('incidentResponsible') || {}).value) || 'Caribetrans',
      descripcion: text((document.getElementById('incidentDescription') || {}).value),
      photoDataUrl: (APP.pendingDispatchIncidentPhoto && APP.pendingDispatchIncidentPhoto.dataUrl) || existing.photoDataUrl || '',
      photoName: (APP.pendingDispatchIncidentPhoto && APP.pendingDispatchIncidentPhoto.name) || existing.photoName || '',
      createdAt: existing.createdAt || nowIso(),
      updatedAt: nowIso()
    };
    if (!item.descripcion && !item.factura) return alert('Agrega al menos una descripción o factura para identificar la incidencia.');
    pushUndoState(APP.dispatchIncidentEditingId ? 'editar incidencia despacho' : 'registrar incidencia despacho');
    const idx = APP.dispatchIncidents.findIndex(row => row.id === id);
    if (idx >= 0) APP.dispatchIncidents[idx] = item;
    else APP.dispatchIncidents.push(item);
    APP.pendingDispatchIncidentPhoto = null;
    APP.dispatchIncidentEditingId = '';
    renderIncidenciasDespacho();
    persistDispatchIncidentsChange();
  };

  window.editarIncidenciaDespacho = function editarIncidenciaDespacho(id) {
    if (!requireAdminUser('Editar incidencia')) return;
    APP.dispatchIncidentEditingId = id;
    APP.pendingDispatchIncidentPhoto = null;
    renderIncidenciasDespacho();
    document.getElementById('incidenciasDespachoMount')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  };

  window.eliminarIncidenciaDespacho = function eliminarIncidenciaDespacho(id) {
    if (!requireAdminUser('Eliminar incidencia')) return;
    if (!confirm('¿Eliminar esta incidencia de despacho?')) return;
    pushUndoState('eliminar incidencia despacho');
    APP.dispatchIncidents = (APP.dispatchIncidents || []).filter(item => item.id !== id);
    renderIncidenciasDespacho();
    persistDispatchIncidentsChange();
  };

  window.limpiarFormularioIncidenciaDespacho = function limpiarFormularioIncidenciaDespacho() {
    APP.dispatchIncidentEditingId = '';
    APP.pendingDispatchIncidentPhoto = null;
    renderIncidenciasDespacho();
  };

  window.exportarIncidenciasDespachoExcel = function exportarIncidenciasDespachoExcel() {
    const analysis = buildIncidentAnalysis(selectedIncidentPeriod());
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(analysis.rows.map(item => ({
      Fecha: item.fecha,
      Tipo: item.tipo,
      Estado: item.estado,
      Factura: item.factura || '',
      Cliente_Embarque: item.cliente || '',
      Material_Relacionado: item.materialRelacionado || '',
      Responsable: item.responsable || 'Caribetrans',
      Moneda: item.moneda || 'DOP',
      Monto: num(item.monto),
      Descripcion: item.descripcion || '',
      Foto: item.photoName || (item.photoDataUrl ? 'Adjunta en TMS' : '')
    }))), 'Incidencias');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(analysis.byType), 'Por tipo');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(analysis.timeline), 'Tendencia');
    XLSX.writeFile(wb, `TMS Incidencias Despacho ${analysis.period.from} a ${analysis.period.to}.xlsx`);
  };

  window.exportarIncidenciasDespachoPdf = async function exportarIncidenciasDespachoPdf() {
    try {
      const analysis = buildIncidentAnalysis(selectedIncidentPeriod());
      const stage = document.createElement('div');
      stage.style.cssText = 'position:fixed;left:0;top:0;width:820px;background:#fff;z-index:2147483647;padding:0;';
      stage.innerHTML = incidentReportHtml(analysis);
      document.body.appendChild(stage);
      const html2pdfLib = await ensureHtml2Pdf();
      await html2pdfLib().set({
        margin: 8,
        filename: `TMS Incidencias Despacho ${analysis.period.from} a ${analysis.period.to}.pdf`,
        html2canvas: { scale: 2, backgroundColor: '#ffffff', useCORS: true },
        jsPDF: { unit: 'mm', format: 'a4', orientation: 'portrait' }
      }).from(stage.firstElementChild || stage).save();
      setTimeout(() => stage.remove(), 250);
    } catch (error) {
      console.error('Error exportando incidencias:', error);
      alert('No se pudo generar el PDF de incidencias: ' + error.message);
    }
  };


  window.renderImportaciones = function renderImportaciones() {
    if (viewingMexico()) return;
    const mount = document.getElementById('importacionesMount');
    if (!mount) return;
    ensureImportShipments();
    const canEdit = hasPermission('importaciones', 'editar');
    const q = text((document.getElementById('impSearch') || {}).value).toLowerCase();
    const originFilter = text((document.getElementById('impFilterOrigen') || {}).value);
    const rows = APP.importShipments.filter(item => {
      if (originFilter && item.origen !== originFilter) return false;
      if (!q) return true;
      return [item.referencia, item.proveedor, item.po, item.factura, item.bl, item.tracking, item.notas].some(value => text(value).toLowerCase().includes(q));
    });
    const active = APP.importShipments.filter(item => item.etapa !== 'proceso_completado');
    const overdue = APP.importShipments.filter(item => importEtaState(item).cls === 'overdue').length;
    const upcoming = APP.importShipments.filter(item => importEtaState(item).cls === 'alert').length;
    const sapPending = APP.importShipments.filter(item => item.etapa === 'pdte_entrada_sap' && !(item.docs && item.docs.facturaSap && item.docs.gastosSap)).length;
    const currentOrigin = getImportFormValue('impOrigen') || 'espana';
    mount.innerHTML = `<div class="import-module">
      <section class="import-hero">
        <div><h2>Importaciones España y EE. UU. / Miami</h2><p>Seguimiento desde PO, documentación de origen, llegada a Miami, consolidación/envío a RD, aduana, transporte al almacén, recepción y registro de facturas/gastos en SAP.</p></div>
        <div class="import-actions"><button class="btn btn-success btn-sm" onclick="exportarImportacionesExcel()">Exportar reporte</button></div>
      </section>
      <div class="import-kpis">
        <div class="import-kpi"><strong>${active.length}</strong><span>Activos</span></div>
        <div class="import-kpi"><strong>${overdue}</strong><span>ETA vencida</span></div>
        <div class="import-kpi"><strong>${upcoming}</strong><span>ETA próxima</span></div>
        <div class="import-kpi"><strong>${sapPending}</strong><span>Pendiente SAP</span></div>
      </div>
      <section class="card" style="display:${canEdit ? 'block' : 'none'};">
        <div class="card-title">Carga automática de embarques</div>
        <div class="import-bulk-box">
          <strong>Sube Excel/CSV/TXT o una captura de pantalla</strong>
          <small>El TMS buscará expediente, booking, partner, destino, POA, vessel, ETD, ETA, equipo, fecha/hora de carga, situación, POD y contenedor. Si el embarque ya existe, lo actualiza; si no existe, lo crea.</small>
          <div class="import-bulk-actions">
            <input id="impBulkFile" class="form-control" type="file" accept=".xlsx,.xls,.csv,.txt,image/*" onchange="importarEmbarquesDesdeArchivo(this.files[0])">
          </div>
          <textarea id="impBulkText" class="form-control import-bulk-text" placeholder="También puedes pegar aquí la tabla o el texto OCR de los embarques..."></textarea>
          <div class="import-bulk-actions"><button class="btn btn-outline btn-sm" onclick="importarEmbarquesDesdeTexto()">Registrar texto pegado</button><span id="impBulkStatus" class="import-bulk-status"></span></div>
        </div>
      </section>
      <section class="card" style="display:${canEdit ? 'block' : 'none'};">
        <div class="card-title">Nuevo / editar embarque</div>
        <div class="import-form-grid">
          <select id="impOrigen" class="form-control" onchange="cambiarDocsImportacionOrigen()"><option value="espana">España</option><option value="miami">EE. UU. / Miami</option></select>
          <select id="impEtapa" class="form-control" title="Estado de la ficha">${IMPORT_STAGES.map(stage => `<option value="${stage.key}">${stage.label}</option>`).join('')}</select>
          <input id="impReferencia" class="form-control" placeholder="Referencia / expediente">
          <input id="impProveedor" class="form-control" placeholder="Proveedor / fabricante">
          <input id="impPO" class="form-control" placeholder="PO">
          <input id="impFactura" class="form-control" placeholder="Factura que representa">
          <input id="impBL" class="form-control" placeholder="BL / Waybill">
          <input id="impTracking" class="form-control" placeholder="Tracking / transitario">
          <label class="form-row">ETA RD<input id="impETA" class="form-control" type="date"></label>
          <label class="form-row">Llegada Miami<input id="impMiami" class="form-control" type="date"></label>
          <label class="form-row">Llegada aduana<input id="impAduana" class="form-control" type="date"></label>
          <label class="form-row">Salida aduana<input id="impSalidaAduana" class="form-control" type="date"></label>
          <label class="form-row">Llegada almacén<input id="impAlmacen" class="form-control" type="date"></label>
          <input id="impValor" class="form-control" type="number" step="0.01" placeholder="Valor estimado">
          <input id="impNotas" class="form-control" placeholder="Notas / bloqueo / próximo paso">
        </div>
        <div style="margin-top:10px;"><div class="card-title" style="font-size:12px;margin-bottom:8px;">Documentos y pagos</div><div id="impDocsWrap" class="import-docs">${importDocsFormHtml(currentOrigin, {})}</div></div>
        <div class="import-actions" style="margin-top:12px;"><button id="impSaveBtn" class="btn btn-primary btn-sm" onclick="guardarImportacion()">Crear embarque</button><button class="btn btn-outline btn-sm" onclick="clearImportForm()">Limpiar</button></div>
      </section>
      <section class="card">
        <div class="view-toolbar" style="justify-content:space-between;"><input id="impSearch" class="search-input" placeholder="Buscar referencia, proveedor, PO, factura o BL" oninput="renderImportaciones()" style="max-width:340px;"><select id="impFilterOrigen" class="search-input" onchange="renderImportaciones()" style="max-width:180px;"><option value="">Todos los orígenes</option><option value="espana">España</option><option value="miami">EE. UU. / Miami</option></select></div>
        <div class="import-stage-board">${IMPORT_STAGES.map(stage => {
          const stageRows = rows.filter(item => item.etapa === stage.key);
          return `<div class="import-stage"><div class="import-stage-head"><span>${stage.label}</span><span>${stageRows.length}</span></div><div class="import-stage-body">${stageRows.length ? stageRows.map(importCardHtml).join('') : '<div class="route-catalog-empty">Sin embarques.</div>'}</div></div>`;
        }).join('')}</div>
      </section>
      <section class="import-report">${buildImportDailyReport()}</section>
    </div>`;
    const origin = document.getElementById('impOrigen');
    if (origin) origin.value = currentOrigin;
    const searchEl = document.getElementById('impSearch');
    if (searchEl) searchEl.value = q;
    const filterEl = document.getElementById('impFilterOrigen');
    if (filterEl) filterEl.value = originFilter;
  };

  function initV2UI() {
    ensureAdminProfile();
    injectV2Styles();
    applyBrandLogo();
    ensureAppFooters();
    applyVisualTheme(APP.visualTheme || localStorage.getItem(THEME_KEY) || 'light', true);
    initUiLabels();
    enhanceImportUi();
    initImportSolicitudesCard();
    initImportExcelTable();
    initCalendarActions();
    initCommercialMount();
    initReportFilters();
    initControlHistoryPanel();
    initThemeSettings();
    initConfigExtras();
    renderImportaciones();
    renderMaterialesTransito();
    syncMoveOptions();
    initRouteFilterOptions();
    renderRouteCatalog();
    renderControlHistoryPanel();
    updateSolicitudesImportStatus();
    actualizarEstadoBanner();
    updateUndoButton();
    applyPermissionUi();
  }

  window.addEventListener('DOMContentLoaded', function () {
    initV2UI();
    if (!APP.lineItems.length && !APP.planLoaded) {
      renderCalendario();
      renderComercial();
      renderSolicitudesAlmacen();
      renderAlmacen();
      renderConfigClientes();
      renderRouteCatalog();
    }
  });

  window.TMSAuditCore = { pushUndoState, hasUnsubmittedDraft, hasPendingSharedChanges:()=>!!cloudSync?.getState()?.dirty, hasPermission, readHoyDispatchAmounts, isAdminUser, rebuildDerivedState, parseWorkbookRows: rowsFromWorksheet, parseTransitMaterialsFile, extractPdfText, transitMaterialIdentity, getClienteConfigV2, ensureRouteConfig, saveLocalSnapshot };

  window.iniciarConDemo = function iniciarConDemoDisabled() {
    alert('Los datos demo fueron deshabilitados. Importa una planificación real para comenzar.');
  };
})();
