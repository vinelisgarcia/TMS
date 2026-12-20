(function(){
  'use strict';
  const states=new WeakMap(), pending=new WeakMap();
  const clean=v=>typeof v==='string'?v.trim():'';
  const key=v=>clean(v).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toUpperCase().replace(/[^A-Z0-9]/g,'');
  const rd=new Set(['DO','RD','REPUBLICADOMINICANA','DOMINICANREPUBLIC','SANTODOMINGO','DOSDQ','RIOHAINA','HAINA','LAROMANA','CAUCEDO','DOCAU','DOHAI','DOLRM','MULTIMODALCAUCEDO','PUERTOCAUCEDO','PUERTODECAUCEDO']);
  const destinations=row=>[row.country,row.market,row.pais,row.paisDestino,row.destinationCountry,row.pais_destino].map(key).filter(Boolean);
  const explicit=(row,accepted)=>destinations(row).every(v=>accepted.has(v));
  function belongsRD(row,ship){
    if(!explicit(row,rd))return false;
    if(!ship)return true; // RD materials are stored in the existing RD snapshot, not the destinations' RPCs.
    const ports=[row.destino,row.destination,row.pod].map(key).filter(Boolean);
    const foreign=new Set(['JM','JAMAICA','JMKIN','KINGSTON','MONTEGOBAY','JMMBJ','MX','MEXICO','MX300','VERACRUZ','MXVER','MANZANILLO','MXZLO','ALTAMIRA','MXATM']);
    return !ports.some(v=>foreign.has(v)||/JAMAICA|KINGSTON|MONTEGOBAY|MEXICO/.test(v)) && (destinations(row).length>0 || ports.some(v=>rd.has(v)));
  }
  const list=(r,field)=>Array.isArray(r?.[field])?r[field].filter(x=>x&&typeof x==='object'):[];
  const td=new Intl.DateTimeFormat('es-DO',{day:'numeric',month:'short',year:'numeric',timeZone:'UTC'});
  const iso=v=>{
    const s=clean(v), m=s.match(/^(\d\d)\/(\d\d)\/(\d{4})$/), x=m?m[3]+'-'+m[2]+'-'+m[1]:s;
    if(!/^\d{4}-\d\d-\d\d$/.test(x))return '';
    const d=new Date(x+'T12:00:00Z');
    return Number.isFinite(+d)&&d.toISOString().slice(0,10)===x?x:'';
  };
  const format=d=>td.format(new Date(d+'T12:00:00Z'));
  const customs={en_aduana:'En aduana',liberado:'Liberado',pendiente:'Por validar'};
  const stages={embarcado:'Embarcado',transito:'Embarcado',en_aduana:'En aduana',aduana_rd:'En aduana',en_transito_ct:'En tránsito al almacén',transporte_almacen:'En tránsito al almacén',pdte_embarque:'Pendiente de embarque',pdte_carga:'Pendiente de carga'};
  function shipRows(rows,country){
    const by=new Map();
    for(const row of rows){
      if(country==='DO'&&!belongsRD(row,true) || country==='JM'&&row.country!=='JM' ||
         country==='MX'&&(row.country!=='MX'||row.warehouse!=='MX300'))continue;
      if(row.received||row.receivedAt||row.fechaAlmacen||['proceso_completado','factura_proveedor_contabilizada','pdte_entrada_sap','recepcion_sap'].includes(row.etapa))continue;
      const container=clean(row.contenedor||row.container), bill=clean(row.bill||row.bl), ref=clean(row.reference||row.ref||row.referencia);
      const name=container||ref||bill;
      if(!name)continue;
      const invoice=clean(row.factura||row.invoice), eta=iso(row.eta);
      const info=[container?'Contenedor':ref?'Embarque':'BL',bill&&bill!==name?'BL '+bill:'',invoice?'Factura '+invoice:'',stages[row.etapa]||customs[row.customs]||(row.etd?'Salida registrada':'Estado por confirmar')].filter(Boolean).join(' · ');
      const id=name.toUpperCase();
      if(!by.has(id))by.set(id,{name,infos:new Set(),dates:new Set()});
      const group=by.get(id);group.infos.add(info);if(eta)group.dates.add(eta);
    }
    return finalize(by);
  }
  function invoiceRows(rows,country){
    const by=new Map();
    for(const row of rows){
      if(country==='DO'&&!belongsRD(row,false) || country==='JM'&&!explicit(row,new Set(['JM','JAMAICA'])) ||
         country==='MX'&&(row.country!=='MX'||row.warehouse!=='MX300'))continue;
      if(row.received||row.accounted||(window.TMSDomain?.activeTransit?.(row)!==true))continue;
      const name=clean(country==='MX'?row.document:row.factura);if(!name)continue;
      const id=name.toUpperCase(), eta=iso(row.eta);
      if(!by.has(id))by.set(id,{name,infos:new Set(),dates:new Set()});
      if(eta)by.get(id).dates.add(eta);
    }
    return finalize(by);
  }
  function finalize(groups){
    return [...groups.values()].map(r=>({name:r.name,info:[...r.infos].join(' / '),dates:[...r.dates].sort()}))
      .sort((a,b)=>(a.dates[0]||'9999').localeCompare(b.dates[0]||'9999')||a.name.localeCompare(b.name));
  }
  const make=(tag,txt,cls)=>{const e=document.createElement(tag);if(txt)e.textContent=txt;if(cls)e.className=cls;return e;};
  const may=(country,kind)=>{
    const profile=typeof APP==='object'?APP.currentUserProfile:null;
    if(!profile||profile.activo===false||profile.rol==='Sin perfil'||window.TMSCountryContext?.get()!==country)return false;
    if(country==='MX')return window.TMSCountryContext?.allowedFor('MX')===true;
    return (country!=='JM'||window.TMSCountryContext?.allowedFor('JM')===true) &&
      window.TMSAuditCore?.hasPermission(kind==='imports'?'importaciones':'materialesTransito','ver')===true;
  };
  function addGroup(panel,title,result,kind){
    const block=make('div',null,'hoy-imports-group');panel.append(block);
    block.append(make('h3',title+(result.status==='ready'?' · '+result.rows.length:'')));
    if(result.status!=='ready'||!result.rows.length){
      const label=result.status==='error'?'No se pudo consultar este registro.':result.status==='ready'
        ? kind==='imports'?'Sin embarques abiertos con destino verificado.':'Sin facturas activas registradas.'
        : result.status==='notSynced'?'Se mostrará al sincronizar los datos.':'Consultando…';
      block.append(make('p',label));return;
    }
    function show(rows,target){
      const ul=make('ul',null,'hoy-imports-list');target.append(ul);
      for(const row of rows){
        const li=make('li'), title=make('div'), name=make('span',row.name,'hoy-imports-ref');
        title.append(name);if(row.info)title.append(make('small',row.info));
        const eta=row.dates.length?'ETA '+row.dates.map(format).join(' / '):'ETA por confirmar';
        li.append(title,make('span',eta,'hoy-imports-eta'));ul.append(li);
      }
    }
    show(result.rows.slice(0,4),block);
    if(result.rows.length>4){
      const more=make('details');more.append(make('summary','Ver '+(result.rows.length-4)+' más'));
      show(result.rows.slice(4),more);block.append(more);
    }
  }
  function mount(panel,{country}){
    if(!panel)return;unmount(panel);
    let disposed=false,previous='',attempts={},timer,scheduled=false;
    const remote={imports:{status:'idle',rows:[]},transit:{status:'idle',rows:[]}};
    const alive=kind=>!disposed&&panel.isConnected&&may(country,kind);
    async function loadJM(kind){
      if(!alive(kind)||remote[kind].status==='loading')return;
      const auth=APP.currentUserProfile.authUserId||APP.currentUserProfile.auth_user_id||APP.currentUserProfile.email;
      const run=attempts[kind]=(attempts[kind]||0)+1;
      let deadline;
      remote[kind]={status:'loading',rows:[]};paint();
      try{
        const name=kind==='imports'?'tms_jm_imports_read':'tms_jm_transit_read';
        const {data,error}=await Promise.race([SB.rpc(name),new Promise((_,reject)=>{deadline=setTimeout(()=>reject(Error('timeout')),9500);})]);
        if(!alive(kind)||attempts[kind]!==run||auth!==(APP.currentUserProfile.authUserId||APP.currentUserProfile.auth_user_id||APP.currentUserProfile.email))return;
        if(error||!Number.isSafeInteger(data?.revision)||!Array.isArray(data.rows))throw Error('Respuesta no disponible');
        remote[kind]={status:'ready',rows:data.rows.filter(x=>x&&typeof x==='object')};
      }catch(_){
        if(alive(kind)&&attempts[kind]===run&&auth===(APP.currentUserProfile.authUserId||APP.currentUserProfile.auth_user_id||APP.currentUserProfile.email))remote[kind]={status:'error',rows:[]};
      }finally{clearTimeout(deadline);paint();}
    }
    function source(kind){
      if(country==='JM')return remote[kind];
      if(country==='MX')return window.TMSMexicoPilot?.hoySnapshot()?.[kind]||{status:'error',rows:[]};
      const badge=document.getElementById('tmsSyncBadge');
      if(badge?.textContent?.trim()!=='Sincronizado'||!/^Versión compartida \d+$/.test(badge.title||''))return {status:'notSynced',rows:[]};
      return {status:'ready',rows:list(APP,kind==='imports'?'importShipments':'transitMaterials')};
    }
    function paint(){
      if(disposed||!panel.isConnected)return;
      const result=['imports','transit'].filter(alive).map(kind=>{
        const r=source(kind);
        return [kind,{status:r.status,rows:r.status==='ready'?(kind==='imports'?shipRows:invoiceRows)(r.rows,country):[]}];
      });
      const signature=JSON.stringify(result);
      if(previous===signature)return;
      previous=signature;
      panel.replaceChildren();
      for(const [kind,group] of result)addGroup(panel,kind==='imports'?'Embarques sin recepción':'Facturas en tránsito',group,kind);
      if(!result.length)panel.append(make('p','No tienes acceso a estos registros.'));
      if(result.some(([,r])=>r.status==='error')&&country!=='DO'){
        const button=make('button','Reintentar','btn btn-outline btn-sm');button.type='button';
        button.onclick=()=>{if(country==='MX')window.TMSMexicoPilot?.loadHoy();else for(const [kind,r] of result)if(r.status==='error')void loadJM(kind);};
        panel.append(button);
      }
    }
    const repaint=()=>{
      if(scheduled||disposed)return;scheduled=true;
      queueMicrotask(()=>{scheduled=false;paint();});
    };
    const events=['tms-permissions-changed','tms-country-context-changed','tms-mx-hoy-updated','tms-dispatch-amounts-updated'];
    const header=document.getElementById('appHeader');
    const observer=header&&new MutationObserver(repaint);
    if(country==='DO')observer?.observe(header,{childList:true,characterData:true,subtree:true,attributes:true,attributeFilter:['title']});
    for(const event of events)window.addEventListener(event,repaint);
    states.set(panel,()=>{disposed=true;clearTimeout(timer);observer?.disconnect();events.forEach(event=>window.removeEventListener(event,repaint));panel.replaceChildren();});
    paint();
    if(country==='JM')timer=setTimeout(()=>{for(const kind of ['imports','transit'])void loadJM(kind);},0);
  }
  function unmount(panel){states.get(panel)?.();states.delete(panel);}
  const mxPending={
    mount(node){
      const render=()=>{
        if(window.TMSCountryContext?.get()!=='MX'||!node.isConnected){node.replaceChildren();return;}
        const mx=window.TMSMexicoPilot?.hoySnapshot();
        let value=mx?.routes==='ready'?mx.orders+' pedidos · '+mx.clients+' clientes':
          mx?.routes==='error'?'No se pudieron consultar los pedidos.':'Consultando pedidos de MX300…';
        node.replaceChildren(make('p',value));
      };
      pending.set(node,render);window.addEventListener('tms-mx-hoy-updated',render);render();
    },
    unmount(node){const render=pending.get(node);if(render)window.removeEventListener('tms-mx-hoy-updated',render);pending.delete(node);}
  };
  window.TMSHoyImports=Object.freeze({mount,unmount,mxPending});
})();
