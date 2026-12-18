(function(root){
  'use strict';
  const doc=root.document;
  const domain=root.TMSRouteChargeDomain;
  if(!doc||!domain)return;
  const ID='tmsRouteChargeAudit';
  const layout={
    Tarifas:{Transportista:'provider',Ruta:'route','Tipo de camión':'vehicle','Vigente desde':'from','Vigente hasta':'to',Moneda:'currency','Tarifa base sin impuestos':'base'},
    Cobros:{'Fecha del viaje':'date',Ruta:'route',Camión:'truck',Viaje:'trip',Transportista:'provider','Tipo de camión':'vehicle',Moneda:'currency','Factura transportista':'invoice','Importe facturado sin impuestos':'amount','Recargo autorizado sin impuestos':'surcharge'}
  };
  const labels={
    ok:'Coincide',difference:'Diferencia por revisar',missing_charge:'Falta factura del transportista',
    missing_rate:'Falta tarifa vigente',ambiguous_charge:'Varios cobros para el viaje',
    ambiguous_rate:'Varias tarifas aplicables',currency_mismatch:'Monedas distintas',invalid:'Datos por revisar'
  };
  const dateKeys=new Set(['date','from','to']);
  const norm=x=>String(x??'').trim().normalize('NFKC').toUpperCase();
  const txt=x=>String(x??'').trim();
  const KEY=x=>JSON.stringify([x.date,norm(x.route),norm(x.truck),norm(x.trip)]);
  function iso(x){
    if(x instanceof Date && Number.isFinite(+x))return x.toISOString().slice(0,10);
    const s=txt(x), m=s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
    const n=m?m[3]+'-'+m[2].padStart(2,'0')+'-'+m[1].padStart(2,'0'):s;
    if(!/^\d{4}-\d\d-\d\d$/.test(n))return '';
    const d=new Date(n+'T00:00:00Z');
    return Number.isFinite(+d)&&d.toISOString().slice(0,10)===n?n:'';
  }
  function calendarTrips(items) {
    const trips=new Map();let skipped=0;
    for(const item of items){
      const date=iso(item.fechaPlanificada);
      if(!date)continue;
      const route=txt(item.rutaNombre)||txt(item.zona);
      const truck=txt(item.camionAsignado);
      const trip=txt(item.tripId)||'1';
      if(!route||!truck){skipped++;continue;}
      const k=JSON.stringify([date,norm(truck),norm(trip)]);
      const before=trips.get(k);
      if(before){
        before.routes.add(norm(route));before.clients.add(norm(item.clienteId));before.clients.add(norm(item.clienteNombre));
      } else trips.set(k,{date,route,truck,trip,routes:new Set([norm(route)]),clients:new Set([norm(item.clienteId),norm(item.clienteNombre)])});
    }
    const all=[...trips.values()];
    const multiRoute=all.filter(t=>t.routes.size!==1).length;
    return {skipped,multiRoute,trips:all.filter(t=>t.routes.size===1).sort((a,b)=>a.date.localeCompare(b.date)||a.route.localeCompare(b.route)||a.truck.localeCompare(b.truck)||a.trip.localeCompare(b.trip,'es',{numeric:true}))};
  }
  const blank=x=>x===null||x===undefined||txt(x)==='';
  function parse(book,xlsx){
    if(!book.Sheets?.Tarifas&&!book.Sheets?.Cobros)throw Error('Usa la plantilla: no encontré las hojas Tarifas ni Cobros.');
    const sets={};
    for(const [tab,headers] of Object.entries(layout)){
      const sheet=book.Sheets[tab];
      if(!sheet){sets[tab]=[];continue;}
      if(sheet['!fullref']&&xlsx.utils.decode_range(sheet['!fullref']).e.r>=5001)throw Error(tab+': divide la carga, hay más de 5.000 filas.');
      const data=xlsx.utils.sheet_to_json(sheet,{header:1,defval:null,raw:true,blankrows:false});
      if(data.length>5001)throw Error(tab+': divide la carga, hay más de 5.000 filas.');
      const head=(data.shift()||[]).map(norm);
      const positions=Object.entries(headers).map(([label,key])=>[head.indexOf(norm(label)),key,label]);
      const missing=positions.filter(([idx])=>idx<0).map(([, ,label])=>label);
      if(missing.length)throw Error(tab+': faltan columnas de la plantilla: '+missing.join(', ')+'.');
      if(positions.some(([, ,label])=>head.filter(x=>x===norm(label)).length!==1))throw Error(tab+': hay encabezados duplicados.');
      sets[tab]=data.filter(row=>row.some(x=>!blank(x))).map((row,i)=>{
        const values={};
        for(const [k,key,label] of positions){
          const v=row[k];
          if(dateKeys.has(key)&&!blank(v)&&!iso(v))throw Error(tab+' · fila '+(i+2)+': '+label+' no es una fecha válida.');
          values[key]=blank(v)?'':dateKeys.has(key)?iso(v):v;
        }
        return values;
      });
    }
    if(!sets.Tarifas.length&&!sets.Cobros.length)throw Error('La plantilla no tiene tarifas ni cobros.');
    return {rates:sets.Tarifas,charges:sets.Cobros};
  }
  function el(tag,text,cls){const n=doc.createElement(tag);if(text!==undefined)n.textContent=text;if(cls)n.className=cls;return n;}
  function btn(text,fn){const b=el('button',text,'btn btn-outline btn-sm');b.type='button';b.addEventListener('click',fn);return b;}
  const fmt=(v,c)=>Number.isSafeInteger(v)&&['USD','DOP'].includes(c)?new Intl.NumberFormat('es-DO',{style:'currency',currency:c,currencyDisplay:'code'}).format(v/100):'—';
  let account='',data={rates:[],charges:[]},fileName='',feedback='',page=0,onlyReview=false,epoch=0;
  function clear(){epoch++;data={rates:[],charges:[]};fileName='';feedback='';page=0;onlyReview=false;}
  function context(){
    const profile=typeof APP==='undefined'?null:APP.currentUserProfile;
    const allowed=profile?.activo&&root.TMSAuditCore?.hasPermission('dashboard','ver')===true;
    const active=allowed?txt(profile.authUserId||profile.userId):'';
    if(active!==account){clear();account=active;}
    if(!active||root.TMSCountryContext?.get()==='JM')return null;
    return {items:Array.isArray(APP.lineItems)?APP.lineItems:[]};
  }
  function template(){
    const X=root.XLSX;if(!X){feedback='No se pudo abrir el generador de Excel.';mount();return;}
    const wb=X.utils.book_new();
    for(const [name,headers] of Object.entries(layout)){
      const sh=X.utils.aoa_to_sheet([Object.keys(headers)]);sh['!cols']=Object.keys(headers).map(h=>({wch:Math.max(16,h.length+3)}));
      X.utils.book_append_sheet(wb,sh,name);
    }
    X.writeFile(wb,'Plantilla_control_cobros_RD.xlsx');
  }
  function choose(){
    if(!context())return;
    // Outside mainLayout so choosing a local comparison file is never tracked as a shared TMS draft.
    const input=el('input');input.type='file';input.hidden=true;input.accept='.xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    doc.body.append(input);
    const token=++epoch;
    input.addEventListener('cancel',()=>input.remove(),{once:true});
    input.addEventListener('change',async()=>{
      const f=input.files?.[0];input.remove();
      if(!f)return;
      try{
        if(!/\.xlsx$/i.test(f.name)||f.size>5*1024*1024)throw Error('Selecciona un Excel .xlsx de hasta 5 MB.');
        const X=root.XLSX;if(!X)throw Error('El lector de Excel no se cargó.');
        const buf=await f.arrayBuffer();if(token!==epoch||!context()||token!==epoch)return;
        const next=parse(X.read(buf,{type:'array',cellDates:true,sheetRows:5002}),X);
        if(!context()||token!==epoch)return;
        data=next;fileName=f.name;page=0;feedback='';
      }catch(e){if(token===epoch)feedback=String(e.message||'No se pudo leer el archivo.');}
      mount();
    },{once:true});
    input.click();
  }
  function mount(){
    const output=doc.getElementById('reporteOutput');
    if(!output)return;
    const ctx=context(),old=doc.getElementById(ID);
    if(!ctx){old?.remove();return;}
    const historical=[...output.querySelectorAll('.card-title')].find(n=>n.textContent.trim()==='Gasto teórico / real de rutas')?.closest('.card');
    if(!historical){old?.remove();return;}
    const keepFocus=doc.activeElement?.closest?.('#'+ID)?.id;
    const panel=el('section',undefined,'card tms-charge-audit');panel.id=ID;panel.setAttribute('aria-labelledby',ID+'Title');
    const title=el('h3','Control de cobros de transporte','card-title');title.id=ID+'Title';panel.append(title);
    panel.append(el('p','República Dominicana · Compara la tarifa vigente con lo facturado por el transportista. Los importes se comparan en la misma moneda y sin impuestos.','tms-charge-subtitle'));
    const actions=el('div',undefined,'tms-charge-actions');
    actions.append(btn('Descargar plantilla',template),btn('Cargar tarifas y cobros',choose));
    if(fileName)actions.append(btn('Quitar archivo',()=>{clear();mount();}));
    panel.append(actions);
    panel.append(el('p','Para calcular lo esperado antes de tener factura, completa el viaje, transportista y tipo de camión en Cobros y deja en blanco Factura e Importe. El archivo no se comparte ni se guarda en el TMS.','tms-charge-subtitle'));
    const note=el('p',feedback|| (fileName?fileName+' · '+data.rates.length+' tarifas · '+data.charges.length+' registros de cobro.':'Los datos de comparación se quedan en esta pestaña. No cambian el calendario ni se guardan en el TMS.'),'tms-charge-subtitle');
    note.setAttribute('role',feedback?'alert':'status');panel.append(note);
    const {trips,skipped,multiRoute}=calendarTrips(ctx.items);
    const report=domain.audit({trips,rates:data.rates,charges:data.charges});
    const start=doc.getElementById('repDateStart')?.value;
    const end=doc.getElementById('repDateEnd')?.value;
    const route=norm(doc.getElementById('repRouteFilter')?.value);
    const client=norm(doc.getElementById('repSearch')?.value);
    const byKey=new Map(trips.map(t=>[KEY(t),t]));
    const all=report.rows.filter(r=>(!start||r.date>=start)&&(!end||r.date<=end)&&(!route||norm(r.route)===route)&&(!client||[...byKey.get(KEY(r))?.clients??[]].some(c=>c.includes(client))));
    const review=all.filter(r=>r.status!=='ok').length, diffs=all.filter(r=>r.status==='difference').length;
    const caption=el('div',undefined,'tms-charge-summary');
    for(const [n,label] of [[all.length,'Viajes en el filtro'],[diffs,'Con diferencia'],[review,'Por revisar o pendientes']]){
      const card=el('div');card.append(el('strong',String(n)),el('span',label));caption.append(card);
    }
    panel.append(caption);
    if(fileName&&report.unmatchedCharges.length)panel.append(el('p',report.unmatchedCharges.length+' cobros del archivo no coinciden con un viaje de la programación cargada. No se atribuyeron.','tms-charge-subtitle'));
    if(multiRoute)panel.append(el('p',multiRoute+' salidas con más de una ruta se dejaron por revisar; no se aplicó una tarifa completa a cada zona.','tms-charge-subtitle'));
    if(skipped)panel.append(el('p',skipped+' líneas de programación sin ruta o camión no se contaron como viajes.','tms-charge-subtitle'));
    if(all.length){
      const flag=el('button',onlyReview?'Ver todos':'Ver solo pendientes y diferencias','btn btn-outline btn-sm');flag.type='button';flag.id=ID+'Review';flag.setAttribute('aria-pressed',String(onlyReview));flag.addEventListener('click',()=>{onlyReview=!onlyReview;page=0;mount();});panel.append(flag);
      const filtered=onlyReview?all.filter(r=>r.status!=='ok'):all;
      const pageSize=20;page=Math.min(page,Math.max(0,Math.ceil(filtered.length/pageSize)-1));
      const wrap=el('div',undefined,'table-wrap tms-charge-table');wrap.tabIndex=0;wrap.setAttribute('aria-label','Comparación de cobros por viaje');
      const table=el('table',undefined,'data-table'), h=el('thead'), tr=el('tr');
      for(const name of ['Fecha en calendario','Ruta','Camión / viaje','Transportista / factura','Tarifa base','Recargo autorizado','Gasto esperado','Facturado','Diferencia','Revisión']){
        const th=el('th',name);th.scope='col';tr.append(th);
      }
      h.append(tr);table.append(h);const body=el('tbody');
      for(const r of filtered.slice(page*pageSize,(page+1)*pageSize)){
        const row=el('tr'), fields=[r.date.split('-').reverse().join('/'),r.route,r.truck+' / '+r.trip,[r.provider,r.invoice].filter(Boolean).join(' · ')||'—',...[r.base,r.approvedSurcharge,r.expected,r.billed,r.difference].map(v=>fmt(v,r.currency)),r.status==='missing_charge'&&r.expected===null?'Faltan datos para conciliar':labels[r.status]||labels.invalid];
        fields.forEach((value,i)=>row.append(el('td',value,i>=4&&i<=8?'tms-charge-num':undefined)));body.append(row);
      }
      table.append(body);wrap.append(table);panel.append(wrap);
      if(!filtered.length)panel.append(el('p','No hay viajes por revisar en este filtro.','tms-charge-subtitle'));
      if(filtered.length>pageSize){
        const pager=el('div',undefined,'tms-charge-actions');
        const back=btn('Anterior',()=>{page--;mount();}), next=btn('Siguiente',()=>{page++;mount();});
        back.disabled=page===0;next.disabled=(page+1)*pageSize>=filtered.length;
        pager.append(back,el('span',(page*pageSize+1)+'–'+Math.min((page+1)*pageSize,filtered.length)+' de '+filtered.length),next);panel.append(pager);
      }
    } else panel.append(el('p','No hay viajes con fecha, ruta y camión en este filtro.','tms-charge-subtitle'));
    if(old)old.replaceWith(panel);else output.before(panel);
    if(keepFocus)doc.getElementById(keepFocus)?.focus();
  }
  const before=root.generarReporte;
  if(typeof before!=='function')return;
  root.generarReporte=function(...args){const out=before.apply(this,args);mount();return out;};
  // A per-account session only. No file content is sent to the server.
  if(typeof SB!=='undefined')SB.auth?.onAuthStateChange?.((event,session)=>{
    if(event==='SIGNED_OUT'||(account&&session?.user?.id&&session.user.id!==account)){
      clear();account='';doc.getElementById(ID)?.remove();
    }
  });
  mount();
})(typeof window==='object'?window:globalThis);
