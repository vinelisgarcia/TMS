(function () {
  'use strict';
  const ids={hoy:'tmsMxHoyMount',calendario:'tmsMxCalendarMount',importaciones:'tmsMxImportsMount',materialesTransito:'tmsMxTransitMount'};
  const titles={hoy:'Hoy',calendario:'Calendario de entregas',importaciones:'Control de importaciones',materialesTransito:'Materiales en tránsito'};
  const make=(tag,label,cls)=>{
    const node=document.createElement(tag);
    if(label!=null)node.textContent=label;
    if(cls)node.className=cls;
    return node;
  };
  const access=()=>window.TMSCountryContext?.allowedFor('MX')===true;
  const mounted=new WeakMap();
  function mount(host,view){
    if(!access()||!ids[view])return;
    const pilot=window.TMSMexicoPilot;
    if(!pilot?.mount){host.textContent='La operación de México no está disponible.';return;}
    try{pilot.mount(host,{view});mounted.set(host,pilot);}
    catch(_){host.textContent='No se pudo cargar México · MX300. Vuelve a abrir la vista.';}
  }
  function unmount(host){
    const pilot=host&&mounted.get(host);
    if(pilot){
      try{pilot.unmount?.(host);}finally{mounted.delete(host);}
    }
  }
  function selector(){
    const list=make('div',null,'country-tabs mx300-country-tabs mx-calendar-markets');
    list.setAttribute('role','group');list.setAttribute('aria-label','País de operación');
    for(const [code,label] of window.TMSCountryContext.choices()){
      const item=make('button',null,'country-tab');
      item.type='button';item.dataset.mxCountry=code;
      item.setAttribute('aria-pressed',String(code==='MX'));
      item.setAttribute('aria-label',label);
      const dot=make('span',null,'country-dot '+(code==='DO'?'rd':code.toLowerCase()));
      const short=make('span',code==='DO'?'RD':label,'calendar-market-short');
      dot.setAttribute('aria-hidden','true');
      short.setAttribute('aria-hidden','true');
      item.append(dot,make('span',label,'calendar-market-long'),short);
      item.addEventListener('click',()=>window.TMSCountryContext.set(code));
      list.append(item);
    }
    return list;
  }
  function link(label,module,view){
    const target=make('a',label,'btn btn-outline btn-sm');
    target.dataset.tmsModule=module;
    if(view)target.dataset.tmsView=view;
    const url=new URL(location.href);
    url.searchParams.set('pais','MX');url.searchParams.set('modulo',module);
    url.hash='';
    if(view&&module==='importaciones')url.searchParams.set('vista',view);
    else url.searchParams.delete('vista');
    target.href=url.pathname+url.search;
    return target;
  }
  function build(target,view,{landing=false}={}){
    const title=make(landing?'h1':'div',titles[view]||'Módulo no disponible',landing?'mx300-hoy-title':'view-title');
    const heading=make('header',null,'mx300-heading');
    heading.append(title,make('p','México · MX300','mx300-market'));
    if(!landing)heading.append(selector());
    target.append(heading);
    if(!access()){
      target.append(make('p','La operación de México · MX300 no está habilitada para este perfil. Selecciona otro país para salir de esta vista.','mx300-state'));
      return null;
    }
    if(!ids[view]){
      target.append(make('p','Este módulo todavía no está disponible para México. No se muestran registros de otro país.','mx300-state'));
      return null;
    }
    if(view==='hoy'||view==='importaciones'||view==='materialesTransito'){
      const links=make('nav',null,'mx300-links');
      links.setAttribute('aria-label','Accesos de México');
      if(view==='hoy')links.append(link('Ver calendario','rutas','calendario'));
      if(view!=='importaciones')links.append(link('Control de importaciones','importaciones','importaciones'));
      if(view!=='materialesTransito')links.append(link('Materiales en tránsito','importaciones','materialesTransito'));
      target.append(links);
    }
    const host=make('div',null,'mx300-mount');
    host.id=ids[view];host.dataset.tmsMxMount=view;
    target.append(host);
    mount(host,view);
    return host;
  }
  let signature='';
  const inertLegacy=new Set();
  function releaseLegacy(){for(const node of inertLegacy)node.removeAttribute('inert');inertLegacy.clear();}
  function clear(){
    const section=document.getElementById('tmsMxPage');
    releaseLegacy();
    if(!section)return;
    unmount(section.querySelector('[data-tms-mx-mount]'));
    section.remove();signature='';
  }
  function show(view){
    let section=document.getElementById('tmsMxPage');
    const next=[view,access(),window.TMSCountryContext.choices().map(([code])=>code).join()].join('|');
    if(section&&next===signature){
      section.classList.add('active');
      return;
    }
    const oldHost=section?.querySelector('[data-tms-mx-mount]');
    if(oldHost)unmount(oldHost);
    for(const node of document.querySelectorAll('.view:not([data-tms-mx-page]):not([inert])')){
      node.setAttribute('inert','');inertLegacy.add(node);
    }
    document.querySelectorAll('.view.active, #sidebar .nav-btn.active').forEach(node=>node.classList.remove('active'));
    if(!section){
      section=make('section',null,'view mx300-view');
      section.id='tmsMxPage';section.dataset.tmsMxPage='';
      document.getElementById('content')?.prepend(section);
    }
    section.classList.add('active');
    section.dataset.mxView=view||'unsupported';
    if(view)document.getElementById('nav-'+view)?.classList.add('active');
    section.replaceChildren();
    build(section,view);
    signature=next;
  }
  window.TMSMexicoShell=Object.freeze({show,clear,build,unmount});
})();
