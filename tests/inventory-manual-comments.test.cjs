const test=require('node:test'),assert=require('node:assert/strict');
const D=require('../inventory-domain.js'),N=require('../inventory-comments-domain.js');
function data(){
 const ct=D.consolidate([['Material','Descripción','Cantidad','Unidad'],['00042','Taza de prueba',14,'UND']],{source:'ct',fileName:'ct.xlsx',asOf:'2026-12-22'});
 const ad=D.consolidate([['Material','Descripción','Cantidad','Unidad','Valor total','Moneda'],['00042','Taza de prueba',25,'UND',5000,'DOP']],{source:'ad',fileName:'ad.xlsx',asOf:'2026-12-22'});
 const value={version:1,sources:{ct,ad},cases:{},settings:{sameScope:true}};
 N.append(value,[{code:'00042',text:'VERIFICAR CT',sheet:'Notas',row:2,column:1}],{fileHash:'fixture',observedMonth:'2026-10'});return value;
}
const manual={code:'00042',text:'Solicitada la revisión.',id:'fixture-1',by:'editor@example.invalid',at:'2026-12-28T19:00:00.000Z'};
test('manual notes append by exact code without altering imports, stock or history',()=>{
 const state=data(),before=structuredClone(state);
 assert.equal(N.appendManual(state,manual),true);
 assert.equal(N.appendManual(state,manual),false);
 assert.equal(N.appendManual(state,{...manual,id:'fixture-2'}),true);
 assert.equal(N.index(state)['00042'].length,3);
 assert.deepEqual(state.articleComments.byCode,before.articleComments.byCode);
 assert.deepEqual(state.articleComments.imports,before.articleComments.imports);
 assert.deepEqual(state.sources,before.sources);
 assert.throws(()=>N.appendManual(state,{...manual,text:'changed'}));
 assert.throws(()=>N.appendManual(state,{...manual,code:'99999'}));
 assert.throws(()=>N.appendManual(state,{...manual,text:'  '}));
 N.append(state,[{code:'00042',text:'Otra nota histórica',sheet:'Notas',row:3,column:1}],{fileHash:'fixture-2'});
 assert.equal(N.manual(state,'00042').length,2);
 state.sources.ct.asOf='2026-12-29';
 assert.equal(N.index(state)['00042'].length,4);
});
test('consistent sentence case is display-only; acronyms and IDs retained',()=>{
 const text='DIFERENCIA EN VERIFICACIÓN POR CT. PENDIENTE DE SAP';
 assert.equal(N.displayText(text),'Diferencia en verificación por CT. Pendiente de SAP');
 assert.equal(N.displayText('Material 00042, ESF3-1000669-2026 y CT/AD'),'Material 00042, ESF3-1000669-2026 y CT/AD');
 const state=data();assert.equal(N.historical(state,'00042')[0].text,'VERIFICAR CT');
});
