(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.TMSSessionSync = api;
})(typeof globalThis === 'object' ? globalThis : this, function () {
  'use strict';
  // Temporary startup grace for the main TMS shell; never changes writes or module-specific sync.
  const shellStartupGrace = typeof document !== 'undefined' && document.currentScript?.dataset.tmsStartupGrace === 'true';
  const clone = value => JSON.parse(JSON.stringify(value));
  function stable(value) {
    if (Array.isArray(value)) return '[' + value.map(stable).join(',') + ']';
    if (value && typeof value === 'object') return '{' + Object.keys(value).sort().map(key => JSON.stringify(key) + ':' + stable(value[key])).join(',') + '}';
    return JSON.stringify(value);
  }
  function difference(base, next) {
    const changes = {};
    Object.keys(next).forEach(table => {
      if (table === 'tms_settings') {
        const before = new Map((base[table] || []).map(row => [row.clave, stable(row)]));
        const rows = next[table].filter(row => before.get(row.clave) !== stable(row));
        if (rows.length) changes[table] = clone(rows);
      } else if (stable(base[table]) !== stable(next[table])) changes[table] = clone(next[table]);
    });
    return changes;
  }
  function failure(error) {
    return Object.assign(new Error(error.message || 'No se pudo sincronizar.'), error);
  }
  function create(options) {
    const events = options.eventTarget || (typeof window !== 'undefined' ? window : null);
    const storage = options.storage || (typeof localStorage !== 'undefined' ? localStorage : null);
    const tabStorage = options.sessionStorage || (typeof sessionStorage !== 'undefined' ? sessionStorage : null);
    const namespace = options.namespace || '';
    const codec = options.backupCodec || (typeof globalThis === 'object' ? globalThis.fflate : null);
    function encodeBackup(value) {
      const json = JSON.stringify(value);
      if (!codec || typeof btoa !== 'function') return json;
      const bytes = codec.zlibSync(codec.strToU8(json), {level:1});
      let binary = '';
      for (let i=0; i<bytes.length; i+=32768) binary += String.fromCharCode(...bytes.subarray(i,i+32768));
      return 'z1:' + btoa(binary);
    }
    function decodeBackup(raw) {
      if (!raw) return null;
      if (!raw.startsWith('z1:')) return JSON.parse(raw);
      if (!codec || typeof atob !== 'function') throw new Error('No se puede leer el respaldo comprimido.');
      const binary=atob(raw.slice(3)), bytes=new Uint8Array(binary.length);
      for(let i=0;i<binary.length;i++) bytes[i]=binary.charCodeAt(i);
      return JSON.parse(codec.strFromU8(codec.unzlibSync(bytes)));
    }
    const getSnapshotRpc = options.getSnapshotRpc || 'tms_get_snapshot';
    const saveSnapshotRpc = options.saveSnapshotRpc || 'tms_save_snapshot';
    const realtimeTable = options.realtimeTable || 'tms_sync_state';
    const instanceId = options.sessionId || Date.now().toString(36) + '-' + Math.random().toString(36).slice(2);
    let previousInstance = null;
    let user = null, base = null, revision = null, remoteRevision = null;
    let dirty = false, conflict = false, saving = null, refreshing = null;
    let channel = null, timer = null, generation = 0, lifecycle = 0, stopped = true;
    let phase = 'disconnected', lastError = null, storageError = null, refreshRequested = false;
    let failedRecoveryAttempts = 0, nextRecoveryAt = 0;
    function recoveryFailed() {
      failedRecoveryAttempts++;
      const delay = Math.min(120000, 8000 * Math.pow(2, Math.min(failedRecoveryAttempts - 1, 4)));
      nextRecoveryAt = Date.now() + delay;
    }
    function recoverySucceeded() { failedRecoveryAttempts = 0; nextRecoveryAt = 0; }
    const key = (instance) => (namespace ? namespace + '_pending:' : 'tms_alvarez_sync_pending:') + (user ? user.id : '') + ':' + (instance || instanceId);
    const pointerKey = () => (namespace ? namespace + '_instance:' : 'tms_sync_instance:') + (user ? user.id : '');
    const hasDraft = () => !!(options.hasDraft && options.hasDraft());
    function getState() { return {userId:user && user.id, revision, remoteRevision, dirty, draft:hasDraft(), conflict, saving:!!saving || phase === 'saving', phase, error:lastError, storageError}; }
    function status(next, error) {
      phase = next;
      lastError = error ? error.message || String(error) : null;
      if (options.onStatus) options.onStatus(getState());
    }
    function readPending() {
      let raw;
      try { raw = storage && (storage.getItem(key()) || (previousInstance && storage.getItem(key(previousInstance)))); return decodeBackup(raw); }
      catch (_) {
        if (raw && raw.startsWith('z1:')) throw new Error('No se pudo leer el respaldo local. Mantén la pestaña abierta y reintenta.');
        return null;
      }
    }
    function persist() {
      if (!storage || !user || !base) return;
      try {
        if (!dirty && !hasDraft()) storage.removeItem(key());
        else storage.setItem(key(), encodeBackup(exportPending()));
        if (tabStorage) tabStorage.setItem(pointerKey(),instanceId);
        storageError = null;
      } catch (error) {
        // A quota error must be visible; the in-memory copy is still preserved.
        storageError = 'No se pudo guardar el respaldo local: ' + error.message;
        if (options.onStatus) options.onStatus(getState());
      }
    }
    async function rpc(name, args, timeoutMs) {
      const client = options.getClient();
      if (!client) throw new Error('No hay conexión de Supabase.');
      let request = client.rpc(name, args || {}), timer, controller;
      if (timeoutMs && typeof AbortController !== 'undefined' && typeof request?.abortSignal === 'function') {
        controller = new AbortController(); request = request.abortSignal(controller.signal);
      }
      let result;
      try {
        if (!timeoutMs) result = await request;
        else result = await Promise.race([Promise.resolve(request),new Promise((_,reject)=>{timer=setTimeout(()=>{reject(new Error('La carga de datos tardó demasiado. Revisa la conexión y pulsa Reintentar.'));controller?.abort();},timeoutMs);})]);
      } finally { if(timer) clearTimeout(timer); }
      if (result.error) throw failure(result.error);
      return result.data;
    }
    function markDirty() {
      generation++;
      if (!base || stopped) return;
      dirty = Object.keys(difference(base, options.capture())).length > 0;
      if (!dirty && !hasDraft()) conflict = false;
      persist();
      status(conflict ? 'conflict' : (dirty ? 'pending' : 'synced'));
    }
    async function apply(snapshot, token, keepPending) {
      if (token !== lifecycle || stopped) return;
      await options.applySnapshot(snapshot);
      if (token !== lifecycle || stopped) return;
      revision = Number(snapshot.revision);
      remoteRevision = Math.max(remoteRevision || 0, revision);
      base = clone(options.capture());
      dirty = false;
      conflict = false;
      if (!keepPending) persist();
      status('synced');
    }
    async function refresh(settings) {
      if (stopped || !user) return;
      if (refreshing) return refreshing;
      const token = lifecycle;
      const atStart = generation;
      const before = base && stable(options.capture());
      refreshing = (async () => {
        try {
          const snapshot = await rpc(getSnapshotRpc, {p_known_revision:settings && settings.force ? null : revision});
          if (token !== lifecycle || stopped) return;
          remoteRevision = Math.max(remoteRevision || 0, Number(snapshot.revision));
          if (Number(snapshot.revision) < remoteRevision) {
            refreshRequested = true;
            if (dirty) { conflict = true; persist(); status('conflict'); }
            return snapshot;
          }
          if (snapshot.unchanged) {
            if (dirty && remoteRevision !== revision) conflict = true;
            status(conflict ? 'conflict' : (dirty ? 'pending' : 'synced'));
            return snapshot;
          }
          if (dirty || hasDraft() || saving || generation !== atStart || (base && stable(options.capture()) !== before)) {
            if (remoteRevision !== revision) conflict = true;
            persist();
            status(conflict ? 'conflict' : 'pending');
            return snapshot;
          }
          await apply(snapshot, token);
          return snapshot;
        } catch (error) {
          if (token === lifecycle && !stopped) { persist(); status('offline', error); }
          throw error;
        }
      })();
      try { return await refreshing; } finally {
        if (token === lifecycle) {
          refreshing = null;
          if (refreshRequested && !stopped) {
            refreshRequested = false;
            Promise.resolve().then(backgroundRefresh);
          }
        }
      }
    }
    function backgroundRefresh(event) {
      if (stopped || !user) return;
      if (event && event.type === 'online') nextRecoveryAt = 0;
      if (Date.now() < nextRecoveryAt) return;
      if (!base) {
        if (phase !== 'loading') start({id:user.id}).then(recoverySucceeded).catch(recoveryFailed);
        return;
      }
      if (refreshing) { refreshRequested = true; return; }
      const retryPending = dirty && phase === 'offline';
      refresh().then(() => {
        recoverySucceeded();
        if (retryPending && dirty && !conflict && !stopped) return save();
      }).catch(recoveryFailed);
    }
    function watchRecovery() {
      if (!timer) {
        timer = setInterval(backgroundRefresh, options.pollMs || 30000);
        if (timer && timer.unref) timer.unref();
        if (events) ['online','focus','visibilitychange'].forEach(name=>events.addEventListener(name,backgroundRefresh));
      }
    }
    function remoteChange(payload) {
      const next = Number(payload && payload.new && payload.new.revision);
      if (Number.isFinite(next)) remoteRevision = Math.max(remoteRevision || 0, next);
      // A notification can arrive before the current RPC's response. Let its
      // acknowledgement update the revision before checking for a conflict.
      if (!saving) backgroundRefresh();
    }
    async function start(nextUser) {
      if (!nextUser || !nextUser.id) throw new Error('Se requiere una sesión autenticada.');
      if (!stopped && base && user && user.id === nextUser.id) return refresh();
      stop();
      user = {id:nextUser.id}; stopped = false;
      const token = lifecycle;
      try { previousInstance = tabStorage && tabStorage.getItem(pointerKey()); }
      catch (_) { previousInstance = null; }
      const pending = readPending();
      // Copy recovery before the first network await. Several consecutive
      // offline reloads must not move the tab pointer past its only backup.
      if (pending && pending.userId === user.id && pending.base && pending.payload && storage) {
        try {
          storage.setItem(key(),encodeBackup(pending));
          if (tabStorage) tabStorage.setItem(pointerKey(),instanceId);
        } catch (error) { storageError = 'No se pudo actualizar el respaldo local: ' + error.message; }
      }
      status('loading');
      try {
        const cacheKey=(namespace || 'tms')+':'+user.id;
        let cached = null;
        if (options.snapshotCache && !pending) {
          // Cache is advisory only: a verified server revision is mandatory.
          let timer;try { cached = await Promise.race([options.snapshotCache.read(cacheKey),new Promise(resolve=>{timer=setTimeout(()=>resolve(null),250);})]); } catch (_) {} finally { clearTimeout(timer); }
          if (token !== lifecycle || stopped) return;
          if (cached?.revision === null || cached?.revision === undefined || !cached?.tables || !Object.keys(cached.tables).length || !Object.values(cached.tables).every(Array.isArray) || !Number.isSafeInteger(Number(cached.revision))) cached = null;
        }
        const grace = shellStartupGrace && !namespace && getSnapshotRpc === 'tms_get_snapshot';
        const response = await rpc(grace ? 'tms_get_initial_snapshot' : getSnapshotRpc, {p_known_revision:cached ? Number(cached.revision) : null}, options.startTimeoutMs || (grace ? 56000 : 8000));
        if (token !== lifecycle || stopped) return;
        const snapshot = response?.unchanged && cached && Number(response.revision)===Number(cached.revision) ? cached : response;
        if (!snapshot?.tables) throw new Error('No se recibió una versión compartida completa. Reintenta la carga.');
        if (!response.unchanged && options.snapshotCache) Promise.resolve(options.snapshotCache.write(cacheKey,snapshot)).catch(()=>{});
        await apply(snapshot, token,!!pending);
        if (pending && pending.userId === user.id && pending.base && pending.payload) {
          const tables = {...snapshot.tables, ...pending.payload};
          if (pending.payload.tms_settings) {
            const settings = new Map((snapshot.tables.tms_settings || []).map(row=>[row.clave,row]));
            pending.payload.tms_settings.forEach(row=>settings.set(row.clave,row));
            tables.tms_settings = [...settings.values()];
          }
          await options.applySnapshot({revision:pending.revision,tables});
          if (token !== lifecycle || stopped) return;
          if (pending.formDrafts && options.restoreDrafts) options.restoreDrafts(pending.formDrafts);
          base = clone(pending.base);
          revision = Number(pending.revision);
          remoteRevision = Number(snapshot.revision);
          dirty = Object.keys(difference(base, options.capture())).length > 0;
          conflict = (dirty || hasDraft()) && revision !== remoteRevision;
          persist(); status(conflict ? 'conflict' : (dirty ? 'pending' : 'synced'));
        }
        const client = options.getClient();
        if (client && typeof client.channel === 'function') {
          channel = client.channel((namespace || 'tms-sync') + '-' + user.id + '-' + Math.random().toString(36).slice(2))
            .on('postgres_changes', {event:'UPDATE',schema:'public',table:realtimeTable}, remoteChange)
            .subscribe(state => {
              if (token !== lifecycle || stopped) return;
              if (state === 'SUBSCRIBED') backgroundRefresh();
            });
        }
        watchRecovery();
        return getState();
      } catch (error) {
        if (token === lifecycle) { status('offline',error); watchRecovery(); }
        throw error;
      }
    }
    function stop() {
      if (dirty) persist();
      lifecycle++; stopped = true;
      if (timer) clearInterval(timer);
      if (events) ['online','focus','visibilitychange'].forEach(name=>events.removeEventListener(name,backgroundRefresh));
      const client = options.getClient();
      if (channel && client && typeof client.removeChannel === 'function') Promise.resolve(client.removeChannel(channel)).catch(()=>{});
      timer = null; channel = null; user = null; base = null;
      revision = null; remoteRevision = null; dirty = false; conflict = false;
      saving = null; refreshing = null; refreshRequested = false; phase = 'disconnected'; lastError = null; storageError = null;
    }
    async function save() {
      if (stopped || !user || !base) throw new Error('Espera a que termine la carga compartida antes de guardar.');
      markDirty();
      if (saving) return saving;
      if (conflict) throw Object.assign(new Error('Otra sesión guardó cambios. Tus cambios locales están conservados; revisa la versión compartida antes de continuar.'),{code:'40001'});
      if (!dirty) return true;
      const token = lifecycle;
      let needsNormalization = false;
      saving = (async () => {
        while (dirty && !stopped && token === lifecycle) {
          const captured = clone(options.capture());
          const payload = difference(base,captured);
          if (!Object.keys(payload).length) { dirty=false; break; }
          if (Object.keys(payload).some(table => table !== 'tms_settings')) needsNormalization = true;
          status('saving');
          try {
            const custom = options.selectSaveRequest?.({base,captured,payload,revision});
            const result = custom ? await rpc(custom.name,custom.args) : await rpc(saveSnapshotRpc,{p_expected_revision:revision,p_payload:payload});
            if (token !== lifecycle || stopped) return;
            revision = Number(result.revision); remoteRevision = Math.max(remoteRevision || 0,revision);
            base = captured;
            dirty = Object.keys(difference(base,options.capture())).length > 0;
            persist();
          } catch (error) {
            if (token !== lifecycle || stopped) throw error;
            dirty = true; conflict = error.code === '40001';
            persist(); status(conflict ? 'conflict' : 'offline',error);
            throw error;
          }
        }
        if (token === lifecycle && !stopped) status('synced');
        return true;
      })();
      try { return await saving; }
      finally {
        if (token === lifecycle) {
          saving=null;
          if (!dirty && !stopped) {
            // Refresh generated database identifiers and server-normalized data.
            if (refreshing) await refreshing.catch(()=>{});
            await refresh(needsNormalization ? {force:true} : undefined).catch(()=>{});
          }
        }
      }
    }
    async function discardAndReload() {
      if (saving) throw new Error('Espera a que termine el guardado.');
      // Retain a separate recovery copy even when the user chooses the team copy.
      if ((dirty || hasDraft()) && storage) {
        try { storage.setItem(key()+':recovery',JSON.stringify(exportPending())); } catch (_) {}
      }
      const snapshot = await rpc(getSnapshotRpc,{p_known_revision:null});
      await apply(snapshot,lifecycle);
      return getState();
    }
    async function importPending(pending) {
      if (stopped || !user || !base || saving) throw new Error('Espera a que termine la sincronización antes de recuperar el archivo.');
      if (refreshing) await refreshing;
      if (dirty || hasDraft()) throw new Error('Esta pestaña ya tiene cambios pendientes. Descárgalos antes de recuperar otro respaldo.');
      if (!pending || pending.userId !== user.id || !pending.base || !pending.payload || !Number.isSafeInteger(Number(pending.revision))) throw new Error('El respaldo no corresponde a esta cuenta o no tiene un formato válido.');
      if (Array.isArray(pending.payload) || typeof pending.payload !== 'object' || Object.keys(pending.payload).some(name => !(name in base) || !Array.isArray(pending.payload[name]))) throw new Error('El respaldo contiene datos no admitidos; conserva el archivo para revisarlo.');
      const token=lifecycle, atStart=generation;
      await refresh({force:true});
      if (token !== lifecycle || stopped || dirty || hasDraft() || generation !== atStart) throw new Error('La sesión o sus cambios han cambiado; vuelve a intentar la recuperación.');
      if (Number(pending.revision) !== revision || stable(pending.base) !== stable(base)) throw new Error('La versión compartida cambió desde este respaldo. Conserva el archivo: se requiere revisar los cambios antes de recuperarlos.');
      const restored = {...clone(base), ...clone(pending.payload)};
      if (pending.payload.tms_settings) {
        const settings = new Map((base.tms_settings || []).map(row => [row.clave,row]));
        pending.payload.tms_settings.forEach(row => settings.set(row.clave,row));
        restored.tms_settings = [...settings.values()];
      }
      await options.applySnapshot({revision, tables:restored});
      if (pending.formDrafts && options.restoreDrafts) options.restoreDrafts(pending.formDrafts);
      markDirty();
      return getState();
    }
    function exportPending() {
      return {userId:user && user.id,revision,remoteRevision,payload:clone(options.capture()),base:base && clone(base),formDrafts:options.captureDrafts ? clone(options.captureDrafts()) : [],savedAt:new Date().toISOString()};
    }
    return {start,stop,markDirty,save,refresh,discardAndReload,importPending,exportPending,getState};
  }
  return {create,difference,stable};
});
