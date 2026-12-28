(function(root,factory){const api=factory();if(typeof module==='object'&&module.exports)module.exports=api;else root.InventoryCommentSave=api;})(typeof globalThis==='object'?globalThis:this,function(){
 'use strict';
 const equal=(a,b)=>JSON.stringify(a)===JSON.stringify(b);
 const copy=value=>JSON.parse(JSON.stringify(value));
 function select({base,captured,payload,revision}){
  if(!base||!captured||!payload||Object.keys(payload).length!==1||!Array.isArray(payload.tms_inventory_state)||!Number.isSafeInteger(revision))return null;
  const b=base.tms_inventory_state?.[0]?.payload,c=captured.tms_inventory_state?.[0]?.payload;
  if(!b||!c)return null;
  // Old tabs and the normal snapshot retain the same data model. Only an exact
  // append of one manual note may use the dedicated small RPC.
  const prior=b.articleComments?.manualByCode||{},next=c.articleComments?.manualByCode||{};
  const changes=[];
  for(const key of new Set([...Object.keys(prior),...Object.keys(next)])){
   const old=prior[key]||[],now=next[key]||[];
   if(now.length<old.length)return null;
   for(let i=0;i<now.length;i++){
    if(i>=old.length)changes.push({key,row:now[i],old:null});
    else if(!equal(old[i],now[i]))changes.push({key,row:now[i],old:old[i]});
   }
  }
  if(changes.length!==1)return null;
  const {key,row,old}=changes[0];
  if(row.code!==key||!row.id||!row.text||!row.by||!row.at)return null;
  const rest=copy(c);delete rest.articleComments.manualByCode;
  const oldRest=copy(b);if(oldRest.articleComments)delete oldRest.articleComments.manualByCode;
  if(!oldRest.articleComments)oldRest.articleComments={version:1,byCode:{},imports:[]};
  if(!equal(rest,oldRest))return null;
  if(!old)return {name:'tms_inventory_append_manual_comment',args:{p_expected_revision:revision,p_code:key,p_note:row.text,p_id:row.id,p_at:row.at}};
  if(old.id!==row.id||old.deletedAt||!row.lastActionId)return null;
  const action=row.deletedAt?'delete':'edit',at=action==='delete'?row.deletedAt:row.updatedAt;
  const expected=copy(old);
  if(action==='edit'){expected.history=[...(old.history||[]),{text:old.text,at:old.updatedAt||old.at}];expected.text=row.text;expected.updatedAt=at;}
  else expected.deletedAt=at;
  expected.lastActionId=row.lastActionId;
  if(!at||!equal(expected,row))return null;
  return {name:'tms_inventory_manage_manual_comment',args:{p_expected_revision:revision,p_code:key,p_id:row.id,p_action:action,p_note:action==='edit'?row.text:null,p_action_id:row.lastActionId,p_at:at}};
 }
 return {select};
});
