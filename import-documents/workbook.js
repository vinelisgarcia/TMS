(function(root){
const D=root.ImportDocs;
const ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const decoder=new TextDecoder(),encoder=new TextEncoder();
function column(c){return c.replace(/\d+/g,'')}
function colNum(c){return [...c].reduce((s,x)=>s*26+x.charCodeAt(0)-64,0)}
function editXlsx(bytes,kind,rows,meta){
 const cfb=XLSX.CFB.read(new Uint8Array(bytes),{type:'array'});
 const entry=XLSX.CFB.find(cfb,'/xl/worksheets/sheet1.xml');
 if(!entry)throw Error('No se localizó la hoja de la plantilla.');
 const xml=new DOMParser().parseFromString(decoder.decode(entry.content),'application/xml');
 if(xml.querySelector('parsererror'))throw Error('La plantilla no se puede editar.');
 const sheet=xml.getElementsByTagNameNS(ns,'sheetData')[0];
 const rowsMap=new Map([...sheet.getElementsByTagNameNS(ns,'row')].map(x=>[+x.getAttribute('r'),x]));
 const first=kind==='packing'?7:10,max=kind==='packing'?258:65;
 const last=Math.max(max,first+rows.length-1);
 if(rows.length>max-first+1)throw Error('Capacidad de la plantilla: '+(max-first+1)+' líneas. Selecciona una plantilla compatible o divide la exportación sin duplicar cantidades.');
 function getRow(i){
  if(rowsMap.has(i))return rowsMap.get(i);
  const r=rowsMap.get(first).cloneNode(true);r.setAttribute('r',i);
  for(const cell of r.getElementsByTagNameNS(ns,'c')){cell.setAttribute('r',column(cell.getAttribute('r'))+i);while(cell.firstChild)cell.removeChild(cell.firstChild);cell.removeAttribute('t')}
  sheet.appendChild(r);rowsMap.set(i,r);return r;
 }
 function cell(addr,value,formula){
  const i=+addr.match(/\d+$/)[0],r=getRow(i);
  let c=[...r.children].find(x=>x.getAttribute('r')===addr);
  if(!c){c=xml.createElementNS(ns,'c');c.setAttribute('r',addr);let next=[...r.children].find(x=>colNum(column(x.getAttribute('r')||''))>colNum(column(addr)));r.insertBefore(c,next||null)}
  while(c.firstChild)c.removeChild(c.firstChild);c.removeAttribute('t');
  if(formula){if(value===null||value===undefined)c.setAttribute('t','str');let f=xml.createElementNS(ns,'f');f.textContent=formula;c.appendChild(f);let n=xml.createElementNS(ns,'v');n.textContent=typeof value==='number'?String(value):'';c.appendChild(n);return}
  if(value===null||value===undefined||value==='')return;
  if(typeof value==='number'){let v=xml.createElementNS(ns,'v');v.textContent=String(value);c.appendChild(v)}
  else{c.setAttribute('t','inlineStr');let is=xml.createElementNS(ns,'is'),t=xml.createElementNS(ns,'t');t.textContent=String(value);t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');is.appendChild(t);c.appendChild(is)}
 }
 const cols=kind==='packing'?['A','B','C','D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R','S','T','U','V','W','X','Y','Z','AA','AB','AC']:['A','B','C','D','E','F','G','H','I','J'];
 // Clear only populated previous detail cells; retain all formatting and empty styled rows.
 for(let i=first;i<=last;i++){
  if(i>=first+rows.length&&!rowsMap.has(i))continue;
  for(const c of cols){let rr=rowsMap.get(i);if(rr&&[...rr.children].some(x=>x.getAttribute('r')===c+i&&x.children.length))cell(c+i,null)}
 }
 for(let k=0;k<rows.length;k++){
  const i=first+k,r=rows[k];
  let mapping=kind==='packing'?{A:r.albaran,B:r.npi,C:r.customerOrder,D:r.po,E:r.client,F:r.boxId,G:r.code,H:r.description,I:r.ean||r.ref,J:D.asNum(r.qty),K:r.origin,L:r.eu,M:r.hs,N:D.asNum(r.unitBox),O:D.asNum(r.netUnit),P:D.asNum(r.netTotal),Q:D.asNum(r.gross),R:D.asNum(r.grossLine),S:r.containerType,T:D.asNum(r.length),U:D.asNum(r.width),V:D.asNum(r.height),W:D.asNum(r.volume),X:D.asNum(r.boxes),Y:D.asNum(r.price),AA:r.invoice||'',AB:r.shipment||meta.shipment,AC:r.packslip}:{A:r.po,B:r.code,C:r.description,D:r.ref,E:r.packslip,F:D.asNum(r.qty),G:'',H:r.provider,I:r.invoice||'',J:r.shipment||meta.shipment};
  for(const [k,v] of Object.entries(mapping))cell(k+i,v);
  if(kind==='packing'&&D.asNum(r.qty)!==null&&D.asNum(r.price)!==null&&D.asNum(r.amount)!==null){cell('Z'+i,D.cents(+r.qty*+r.price)/100,'ROUND(J'+i+'*Y'+i+',2)')}else if(kind==='packing'&&D.asNum(r.amount)!==null){cell('Z'+i,D.asNum(r.amount))}
 }
 const summary=D.totals(rows);
 if(kind==='packing'){
  cell('B2',meta.status||'');cell('B3',meta.vessel||'');cell('B4',meta.eta||'');
  cell('I3',[meta.provider,meta.shipment].filter(Boolean).join(' - '));cell('M1',meta.bl?'B/L '+(meta.carrier||''):'B/L');cell('N1',meta.bl||'');
  cell('N2',D.asNum(meta.pallets)===null?'':meta.pallets+' paleta(s)');cell('O2',meta.palletDimensions||'');cell('R2',D.asNum(meta.grossLb)===null?'':meta.grossLb+' lb');cell('M3',meta.deliveryPoint||'');cell('Q3',meta.blDate?'Fecha B/L '+meta.blDate:'');
  const end=Math.max(first,first+rows.length-1);
  const completeFormula=(col)=>'IF(COUNT('+col+first+':'+col+end+')='+rows.length+',SUM('+col+first+':'+col+end+'),"")';
  cell('I2',summary.boxes,completeFormula('X'));cell('J2',summary.qty,completeFormula('J'));cell('K2',summary.value,completeFormula('Z'));
  if(summary.boxes===null)cell('I1','TOTAL CAJAS · PENDIENTE');
  if(summary.value===null)cell('K1','VALOR USD · PENDIENTE');
 }else{
  cell('D3',[meta.provider,meta.shipment].filter(Boolean).join(' - '));cell('D4',meta.bl?'B/L '+(meta.carrier||'')+' '+meta.bl:'');cell('D5',[D.asNum(meta.pallets)===null?'':meta.pallets+' paleta(s)',summary.boxes===null?'':summary.boxes+' cajas',D.asNum(meta.grossLb)===null?'':meta.grossLb+' lb bruto'].filter(Boolean).join(', '));
 }
 const dimension=xml.getElementsByTagNameNS(ns,'dimension')[0];if(dimension&&last>max)dimension.setAttribute('ref','A1:'+(kind==='packing'?'AC':'J')+last);
 const xmlString=new XMLSerializer().serializeToString(xml);
 entry.content=encoder.encode(xmlString);entry.size=entry.content.length;
 // Remove orphaned shared-string text from the populated historical specimen (no hidden prior-shipment values).
 const sst=XLSX.CFB.find(cfb,'/xl/sharedStrings.xml');
 if(sst){
  const used=new Set([...xml.getElementsByTagNameNS(ns,'c')].filter(c=>c.getAttribute('t')==='s').map(c=>+c.getElementsByTagNameNS(ns,'v')[0]?.textContent));
  const doc=new DOMParser().parseFromString(decoder.decode(sst.content),'application/xml');
  [...doc.getElementsByTagNameNS(ns,'si')].forEach((n,i)=>{if(!used.has(i)){while(n.firstChild)n.removeChild(n.firstChild);n.appendChild(doc.createElementNS(ns,'t'))}});
  sst.content=encoder.encode(new XMLSerializer().serializeToString(doc));sst.size=sst.content.length;
 }
 // Invalidate optional calculation chain if number of data rows changes; original drawings, styles,
 // relationships, print settings, shared strings and unused cells remain byte-for-byte.
 if(kind==='packing'&&rows.length!==8){
  for(const path of ['xl/calcChain.xml']){let e=XLSX.CFB.find(cfb,'/'+path);if(e)XLSX.CFB.utils.cfb_del(cfb,'/'+path)}
  for(const p of ['[Content_Types].xml','xl/_rels/workbook.xml.rels']){
   let e=XLSX.CFB.find(cfb,'/'+p);if(!e)continue;
   let s=decoder.decode(e.content).replace(/<(?:Override|Relationship)\b[^>]*(?:calcChain\.xml|calcChain)[^>]*\/>/g,'');e.content=encoder.encode(s);e.size=e.content.length;
  }
 }
 return XLSX.CFB.write(cfb,{type:'array',fileType:'zip',compression:true});
}
root.ImportWorkbook={editXlsx};
})(globalThis);
