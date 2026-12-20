(function () {
  'use strict';
  const mobile = matchMedia('(max-width:600px)');
  const childSheet = new URL('./tms-compact-mobile.css?v=20261219-2',document.currentScript.src).href;
  function compactCountryFrames(){
    for(const [id,folder] of [['jmDispatchFrame','jamaica-dispatch'],['jmImportsFrame','jamaica-imports']]){
      const frame=document.getElementById(id);if(!frame)continue;
      let dispose=()=>{};
      function connect(){
        dispose();dispose=()=>{};
        frame.style.removeProperty('height');
        frame.classList.remove('tms-mobile-auto-frame');
        const child=frame.contentDocument,w=frame.contentWindow;
        const main=child?.querySelector('body > main.bound');
        if(!main||!w)return;
        const addr=new URL(child.URL);
        if(addr.origin!==location.origin||!new Set(['/'+folder+'/','/'+folder+'/index.html']).has(addr.pathname))return;
        const root=child.documentElement;
        const css=child.createElement('link');css.rel='stylesheet';css.href=childSheet;child.head.append(css);
        let raf=0;
        const apply=()=>{
          raf=0;
          if(!mobile.matches){
            root.classList.remove('tms-compact-embedded');
            root.style.removeProperty('--tms-frame-font');
            frame.classList.remove('tms-mobile-auto-frame');frame.style.removeProperty('height');return;
          }
          root.classList.add('tms-compact-embedded');
          const reading=document.body.dataset.readingSize;
          root.style.setProperty('--tms-frame-font',reading==='extra'?'23px':reading==='large'?'19px':'16px');
          if(!frame.getClientRects().length)return;
          frame.classList.add('tms-mobile-auto-frame');
          const h=Math.max(140,Math.ceil(main.getBoundingClientRect().bottom+w.scrollY)+2);
          if(frame.style.height!==h+'px')frame.style.height=h+'px';
          if(child.querySelector('dialog[open]')){
            const viewport=window.visualViewport;
            const top=viewport?.offsetTop||0;
            const reserveTop=54,reserveBottom=60;
            const frameTop=frame.getBoundingClientRect().top;
            root.style.setProperty('--tms-frame-dialog-top',Math.max(8,top+reserveTop-frameTop)+'px');
            root.style.setProperty('--tms-frame-dialog-max',Math.max(200,(viewport?.height||innerHeight)-reserveTop-reserveBottom-16)+'px');
          }
        };
        const queue=()=>{if(!raf)raf=requestAnimationFrame(apply);};
        const observer=new ResizeObserver(queue);observer.observe(main);observer.observe(frame);
        const changes=new MutationObserver(queue);
        changes.observe(document.body,{attributes:true,attributeFilter:['data-reading-size']});
        changes.observe(child.body,{attributes:true,attributeFilter:['open'],subtree:true});
        const view=window.visualViewport;
        for(const type of ['scroll','resize']){window.addEventListener(type,queue,{passive:true,capture:true});view?.addEventListener(type,queue,{passive:true});}
        mobile.addEventListener('change',queue);css.addEventListener('load',queue);
        dispose=()=>{
          if(raf)cancelAnimationFrame(raf);
          changes.disconnect();observer.disconnect();
          for(const type of ['scroll','resize']){window.removeEventListener(type,queue,true);view?.removeEventListener(type,queue);}
          mobile.removeEventListener('change',queue);css.removeEventListener('load',queue);
        };
        queue();
      }
      frame.addEventListener('load',connect);connect();
    }
  }

  const todayItems = [
    ['tasks','Tareas','#hoyTasksHeading'],
    ['dispatch','Despachos','#hoyDispatchHeading'],
    ['top','Top 10','#hoyBalancesHeading'],
    ['stock','Inventario','#hoyInventoryHeading'],
    ['imports','Importaciones','#hoyImportsHeading'],
    ['incidents','Bitácora','#tmsIncidentLogMount']
  ];
  let todayChoice='tasks';
  const make=(tag,label)=>{const el=document.createElement(tag);if(label)el.textContent=label;return el;};
  function today(home) {
    const items=todayItems.map(([id,label,selector])=>{
      const head=home.querySelector(selector);
      return [id,label,head?.closest('.hoy-card')||head];
    }).filter(([, ,el])=>el);
    if (!items.length) return;
    const menu=make('div');menu.className='tms-mobile-today-tabs';menu.setAttribute('role','group');menu.setAttribute('aria-label','Secciones de Hoy');
    if(!items.some(([id])=>id===todayChoice))todayChoice=items[0][0];
    for(const [id,label,panel] of items){
      panel.dataset.mobileTodayPanel=id;
      if (!panel.id) panel.id='mobileToday-'+id;
      const button=make('button',id==='imports'?'Import.':label);button.type='button';button.dataset.mobileToday=id;
      if(id==='imports')button.setAttribute('aria-label',label);
      button.setAttribute('aria-controls',panel.id);button.setAttribute('aria-pressed',String(id===todayChoice));
      menu.append(button);
    }
    menu.style.setProperty('--hoy-tab-count',items.length);
    home.querySelector('.hoy-heading').after(menu);
    home.dataset.mobileToday=todayChoice;
    menu.addEventListener('click',event=>{
      const control=event.target.closest('button[data-mobile-today]');if(!control)return;
      todayChoice=control.dataset.mobileToday;
      home.dataset.mobileToday=todayChoice;
      menu.querySelectorAll('button').forEach(button=>button.setAttribute('aria-pressed',String(button===control)));
    });
  }
  function client(name,amount) {
    if(!mobile.matches)return;
    let dialog=document.getElementById('tmsCompactClient');
    if(!dialog){
      dialog=make('dialog');dialog.id='tmsCompactClient';dialog.setAttribute('aria-labelledby','tmsCompactClientName');
      const heading=make('h2');heading.id='tmsCompactClientName';
      const label=make('p','Pendiente de despacho'),value=make('strong');value.id='tmsCompactClientAmount';
      const close=make('button','Cerrar');close.type='button';close.className='btn btn-outline';close.onclick=()=>dialog.close();
      dialog.append(heading,label,value,close);document.body.append(dialog);
    }
    dialog.querySelector('h2').textContent=name;
    dialog.querySelector('strong').textContent=amount;
    if(!dialog.open)dialog.showModal();
  }
  function hookup() {
    compactCountryFrames();
    let transitOpen=false;
    const mount=document.querySelector('#materialesTransitoMount');
    if(mount){
      const enhance=()=>{
        const input=mount.querySelector('#transitFile');
        const panel=input?.closest('section.card');if(!panel||panel.id==='tmsCompactTransitUpload')return;
        panel.id='tmsCompactTransitUpload';
        const toggle=make('button','Importar materiales');toggle.type='button';toggle.className='tms-mobile-toggle btn btn-outline';
        toggle.setAttribute('aria-controls',panel.id);toggle.setAttribute('aria-expanded',String(transitOpen));
        panel.classList.add('tms-mobile-options');panel.classList.toggle('tms-mobile-open',transitOpen);
        const actions=mount.querySelector(".audit-module-head .audit-actions");
        if(actions)actions.prepend(toggle);else panel.before(toggle);
      };
      new MutationObserver(enhance).observe(mount,{childList:true,subtree:true});enhance();
    }
    document.addEventListener('click',event=>{
      const button=event.target.closest?.('button.tms-mobile-toggle[aria-controls]');
      const panel=button&&document.getElementById(button.getAttribute('aria-controls'));
      if(!panel||!mobile.matches)return;
      const open=button.getAttribute('aria-expanded')!=='true';
      button.setAttribute('aria-expanded',String(open));
      panel.classList.toggle('tms-mobile-open',open);
      if(panel.id==='tmsCompactTransitUpload')transitOpen=open;
    });
  }
  window.TMSCompactMobile=Object.freeze({today,client});
  document.addEventListener('DOMContentLoaded',hookup,{once:true});
})();
