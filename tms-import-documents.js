(function(root){
'use strict';
const norm=v=>String(v??'').trim(), key=v=>norm(v).toUpperCase();
let dialog, frame, active=null, opening=false, watcher=null;
const profile=()=>typeof APP==='object'?APP.currentUserProfile:null;
const account=()=>norm(profile()?.authUserId||profile()?.auth_user_id);
const market=()=>root.TMSCountryContext?.get?.()||'DO';
function permitted(country){
 const p=profile();
 return !!(account()&&p?.activo!==false&&market()===country&&root.TMSAuditCore?.hasPermission('importaciones','ver')&&root.TMSAuditCore?.hasPermission('importaciones','editar')&&
 (country==='DO'||root.TMSCountryContext?.allowedFor?.(country)===true));
}
function make(){
 if(dialog)return;
 dialog=document.createElement('dialog');dialog.id='tmsImportDocsDialog';dialog.setAttribute('aria-label','Generar documentos del embarque');
 Object.assign(dialog.style,{padding:'0',border:'1px solid var(--border,#d4dbe6)',borderRadius:'10px',width:'min(1160px,96vw)',maxWidth:'96vw',height:'min(90dvh,900px)',maxHeight:'94dvh',overflow:'hidden',background:'var(--bg,#f6f7fb)',color:'var(--text,#20324a)'});
 const bar=document.createElement('header');Object.assign(bar.style,{display:'flex',alignItems:'center',justifyContent:'space-between',padding:'8px 14px',borderBottom:'1px solid var(--border,#d4dbe6)',height:'44px'});
 const h=document.createElement('strong');h.textContent='Documentos del embarque';
 const b=document.createElement('button');b.type='button';b.className='btn btn-outline btn-sm';b.textContent='Cerrar';b.addEventListener('click',()=>close());bar.append(h,b);
 frame=document.createElement('iframe');frame.title='Generar documentos';frame.referrerPolicy='no-referrer';Object.assign(frame.style,{border:'0',display:'block',width:'100%',height:'calc(100% - 44px)'});
 dialog.append(bar,frame);document.body.append(dialog);dialog.addEventListener('cancel',e=>{e.preventDefault();close()});dialog.addEventListener('close',()=>reset());
}
function reset(){active=null;clearInterval(watcher);watcher=null;frame?.removeAttribute('src')}
function close(force=false){if(!dialog?.open)return;if(!force&&frame?.contentWindow?.TMSImportDocsBusy?.())return alert('Espera a que termine la lectura o la generación.');dialog.close();reset()}
function context(caller){
 if(!active||!dialog?.open||caller!==frame?.contentWindow||account()!==active.account||!permitted(active.country))return null;
 return {account:active.account,country:active.country,shipment:{...active.shipment},theme:active.theme};
}
async function open(country,rawId,caller=root){
 if(opening||dialog?.open||!permitted(country))return;
 const id=norm(rawId);if(!id)return alert('Guarda primero la ficha del embarque.');
 opening=true;
 try {
  if(typeof SB==='undefined'||!SB.auth?.getSession)throw Error('Inicia sesión para generar documentos.');
  const auth=await SB.auth.getSession();
  if(auth.error||auth.data?.session?.user?.id!==account()||!permitted(country))throw Error('No se pudo verificar la sesión.');
  let row;
  if(country==='DO'){
   if(caller!==root)throw Error('Vista incorrecta.');
   row=(APP.importShipments||[]).find(r=>norm(r.id)===id);
  }else if(country==='JM'){
   const jm=document.getElementById('jmImportsFrame');
   if(caller!==jm?.contentWindow)throw Error('Vista incorrecta.');
   const data=await root.TMSJamaicaImports.read(caller);row=data.rows?.find(r=>norm(r.id)===id);
  }else if(country==='MX'){
   if(caller!==root)throw Error('Vista incorrecta.');
   const snap=root.TMSMexicoPilot?.hoySnapshot?.();row=snap?.imports?.rows?.find(r=>mxId(r)===id);
  }
  if(!row||!permitted(country))throw Error('No se encontró la ficha del país activo.');
  const shipment={id,ref:norm(row.referencia||row.reference||row.ref||row.bl||row.bill||id),provider:norm(row.proveedor||row.provider),bl:norm(row.bl||row.bill),eta:norm(row.eta)};
  make();active={country,account:account(),shipment,theme:(APP.visualTheme||document.documentElement.dataset.theme||'light')};dialog.showModal();
  frame.src='./import-documents/index.html?v=20261223-numeric';
  watcher=setInterval(()=>{if(!context(frame.contentWindow))close(true)},1200);
 }catch(e){alert(e.message||'No se pudo abrir la ficha.');}finally{opening=false}
}
function mxId(r){return norm(r?.id||r?.key||r?.rowKey)||JSON.stringify([norm(r?.reference||r?.ref),norm(r?.bill||r?.bl)])}
async function readPdf(caller,buffer,name,notify){
 const c=context(caller);if(!c)throw Error('Cambió la sesión.');
 if(!root.TMSPackingPDFReader?.read)throw Error('Lector PDF no disponible.');
 const result=await root.TMSPackingPDFReader.read(buffer,name,(p,n)=>{if(context(caller))notify?.(p,n)},{includePreviews:false});
 if(!context(caller))throw Error('Cambió la sesión.');
 return result.pages?.map(p=>({page:p.page,text:p.text,error:p.error}))||[];
}
function transit(caller,rows){
 const c=context(caller);
 if(!c||!root.TMSAuditCore?.hasPermission('materialesTransito','ver')||!Array.isArray(rows))return null;
 const queries=new Set(rows.filter(r=>norm(r.invoice)&&norm(r.code)).map(r=>JSON.stringify([key(r.invoice),key(r.code)])));
 let data;
 if(c.country==='DO')data=Array.isArray(APP.transitMaterials)?APP.transitMaterials:[];
 else if(c.country==='MX'){const s=root.TMSMexicoPilot?.hoySnapshot?.();if(s?.transit?.status!=='ready')return null;data=s.transit.rows;}
 else return null;
 return data.filter(r=>queries.has(JSON.stringify([key(r.factura||r.document||r.invoice),key(r.codigoMaterial||r.material||r.code)]))).map(r=>({invoice:norm(r.factura||r.document||r.invoice),code:norm(r.codigoMaterial||r.material||r.code)}));
}
root.TMSImportDocuments=Object.freeze({open,context,readPdf,transit,mxId,canOpen:permitted});
for(const event of ['tms-country-context-changed','tms-permissions-changed','tms-mx-access-changed'])root.addEventListener(event,()=>{if(active&&!permitted(active.country))close(true)});
root.addEventListener('DOMContentLoaded',()=>{if(typeof SB!=='undefined'&&SB.auth?.onAuthStateChange)SB.auth.onAuthStateChange(event=>{if(event==='SIGNED_OUT')close(true)})});
})(window);
