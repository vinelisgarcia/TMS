create schema if not exists tms_sap_pending;
revoke all on schema tms_sap_pending from public,anon,authenticated,service_role;
create or replace function tms_sap_pending.parse_xml(p_xml text) returns jsonb
language plpgsql set search_path='' as $$
declare
 doc xml; cell_rows jsonb; row_count integer; parsed jsonb; row_data jsonb;
 v_headers jsonb; v_expected jsonb:='["Pedido de cliente","Creado el","Posición de pedido de cliente","Referencia externa","Producto","","Cliente","","Nombre Comercial","Estado (cabecera) (Pedido de cliente)","Estado de artículo","Valor neto","Importe pendiente sin stock","Importe confirmado no entregado","Importe entregado no facturado","Importe facturado","Cantidad solicitada","Cantidad facturada","Cantidad pendiente de servir","Cantidad pendiente sin stock"]';
 v_time text;v_generation timestamptz;v_date date;v_rows jsonb:='[]';v_values jsonb;
 v_i integer;v_index integer;v_num text;v_measures jsonb;v_order text;v_position text;
begin
 if p_xml is null or octet_length(p_xml)<100 or octet_length(p_xml)>8000000 or p_xml~*'<![[:space:]]*(DOCTYPE|ENTITY)' then
  raise exception using errcode='22023',message='XML vacío, demasiado grande o declaración no autorizada.';
 end if;
 doc:=xmlparse(document p_xml);
 if cardinality(xpath('/s:Workbook/s:Worksheet',doc,array[array['s','urn:schemas-microsoft-com:office:spreadsheet']]))<>1 or
    cardinality(xpath('/s:Workbook/s:Worksheet/s:Table',doc,array[array['s','urn:schemas-microsoft-com:office:spreadsheet']]))<>1 then
  raise exception using errcode='22023',message='Se requiere exactamente una hoja SpreadsheetML.';
 end if;
 with rows as (
  select * from xmltable(xmlnamespaces('urn:schemas-microsoft-com:office:spreadsheet' as s),
   '/s:Workbook/s:Worksheet/s:Table/s:Row' passing doc columns ordinal for ordinality, explicit_index int path '@s:Index',fragment xml path '.')
 ), cells as (
 select r.ordinal as rn,r.explicit_index as row_index,c.ordinal as cn,c.explicit_index as cell_index,c.val
 from rows r left join lateral xmltable(xmlnamespaces('urn:schemas-microsoft-com:office:spreadsheet' as s),
   '/s:Row/s:Cell' passing r.fragment columns ordinal for ordinality,explicit_index int path '@s:Index',val text path 's:Data') c on true
 ), calculated as (
 select *,cn+greatest(0,coalesce(max(cell_index-cn) over(partition by rn order by cn rows unbounded preceding),0)) as ix
 from cells
 ), regroup as (
 select rn, bool_or((row_index is not null and row_index<>rn) or (cell_index is not null and cell_index<>ix)) as wrong_index,
  coalesce(jsonb_object_agg(ix::text,to_jsonb(coalesce(btrim(val),''))) filter(where ix is not null),'{}'::jsonb) as values,
  count(ix) as cell_count,count(distinct ix) as unique_count
 from calculated group by rn
 )
 select jsonb_agg(jsonb_build_object('row',rn,'wrong',coalesce(wrong_index,false) or cell_count<>unique_count,'values',values) order by rn),count(*) into cell_rows,row_count from regroup;
 if coalesce(row_count,0)<=10 or jsonb_path_exists(cell_rows,'$[*] ? (@.wrong == true)') then
  raise exception using errcode='22023',message='Filas vacías o índices repetidos/incorrectos.';
 end if;
 if cell_rows#>>'{1,values,2}' is distinct from 'Enviados a las:' then raise exception using errcode='22023',message='Falta la hora de generación.';end if;
 v_time:=cell_rows#>>'{1,values,3}';
 if v_time is null or v_time!~'^[0-9]{2}\.[0-9]{2}\.[0-9]{4} [0-9]{2}:[0-9]{2}:[0-9]{2} UTC-4$' then raise exception using errcode='22023',message='Fecha de generación no válida.';end if;
 v_generation:=make_timestamptz(substr(v_time,7,4)::int,substr(v_time,4,2)::int,substr(v_time,1,2)::int,substr(v_time,12,2)::int,substr(v_time,15,2)::int,substr(v_time,18,2)::int,'America/Santo_Domingo');
 if cell_rows#>>'{7,values,3}' is distinct from 'RD200 (ALVAREZ DOMINICANA)' then raise exception using errcode='22023',message='El archivo no corresponde a RD200.';end if;
 select jsonb_agg(cell_rows#>array['9','values',n::text] order by n) into v_headers from generate_series(2,21) n;
 if v_headers is distinct from v_expected then raise exception using errcode='22023',message='Los encabezados reales de SAP cambiaron.';end if;
 for row_data in select value from jsonb_array_elements(cell_rows) with ordinality as x(value,ord) where ord>10 loop
  v_values:=row_data->'values';v_order:=v_values->>'2';v_position:=v_values->>'4';
  if nullif(v_order,'') is null or nullif(v_position,'') is null or nullif(v_values->>'6','') is null or nullif(v_values->>'8','') is null or nullif(v_values->>'3','') is null or (v_values->>'3')!~'^[0-9]{2}\.[0-9]{2}\.[0-9]{4}$' then
   raise exception using errcode='22023',message='Identidad o fecha de pedido incompleta.';
  end if;
  v_time:=v_values->>'3';v_date:=make_date(substr(v_time,7,4)::int,substr(v_time,4,2)::int,substr(v_time,1,2)::int);
  v_measures:='[]';
  for v_i in 13..21 loop
   v_num:=v_values->>v_i::text;
   if v_num is null or v_num!~'^[+-]?[0-9]+(\.[0-9]+)?$' then raise exception using errcode='22023',message=format('Valor numérico inválido en columna %s.',v_i);end if;
   v_measures:=v_measures||to_jsonb(v_num::numeric);
  end loop;
  v_rows:=v_rows||jsonb_build_array(jsonb_build_object(
   'pedido',v_order,'posicion',v_position,'creado',v_date,'oc',coalesce(v_values->>'5',''),'sku',v_values->>'6','descripcion',coalesce(v_values->>'7',''),'cliente',v_values->>'8','razon',coalesce(v_values->>'9',''),'nombre',coalesce(nullif(v_values->>'10',''),v_values->>'9',''),
   'cabecera',coalesce(v_values->>'11',''),'estado',coalesce(v_values->>'12',''),
   'neto',v_measures->0,'importe_sin_stock',v_measures->1,'importe_confirmado',v_measures->2,'importe_entregado_no_facturado',v_measures->3,'importe_facturado',v_measures->4,'solicitada',v_measures->5,'facturada',v_measures->6,'pendiente',v_measures->7,'sin_stock',v_measures->8));
 end loop;
 if exists(select 1 from jsonb_array_elements(v_rows) x group by x->>'pedido',x->>'posicion' having count(*)>1) then
  raise exception using errcode='22023',message='Pedido + posición repetidos.';
 end if;
 return jsonb_build_object('scope','RD200','generation',v_generation,'hash',md5(p_xml),'rows',v_rows);
end;
$$;
revoke all on function tms_sap_pending.parse_xml(text) from public,anon,authenticated,service_role;
-- Private history contains only TMS operational row snapshots, never the source XML.
create table if not exists tms_sap_pending.runs(
 generation timestamptz primary key,
 source_hash text not null unique,
 result jsonb not null,
 recorded_at timestamptz not null default clock_timestamp(),
 recorded_by uuid
);
create table if not exists tms_sap_pending.closed_lines(
 generation timestamptz not null,
 pedido text not null,
 posicion text not null,
 source_dataset text not null,
 prior_row jsonb not null,
 reason text not null,
 source_id uuid not null,
 primary key(generation,source_id)
);
alter table tms_sap_pending.runs enable row level security;
alter table tms_sap_pending.closed_lines enable row level security;
revoke all on all tables in schema tms_sap_pending from public,anon,authenticated,service_role;
create or replace function tms_sap_pending.plan(p_snapshot jsonb,p_close_legacy boolean) returns jsonb
language sql stable set search_path='' as $$
with incoming as (
 select * from jsonb_to_recordset(p_snapshot->'rows') as i(pedido text,posicion text,cliente text,sku text)
), prior as (
 select pedido_cliente pedido,linea_pedido_cliente posicion,cliente_id cliente,articulo sku,id,estado_entrega
 from public.tms_order_lines where metadata->>'dataset'='control'
), active as (
 select pedido_cliente pedido,linea_pedido_cliente posicion,cliente_id cliente,articulo sku,id,estado_entrega,fecha_planificada
 from public.tms_order_lines where metadata->>'dataset'='current' and nullif(metadata->>'archivedAt','') is null
), plan_only as (
 select pedido_cliente pedido,linea_pedido_cliente posicion from public.tms_order_lines p
 where metadata->>'dataset'='plan'
 and not exists(select 1 from active a where(a.pedido,a.posicion)=(p.pedido_cliente,p.linea_pedido_cliente))
 and not exists(select 1 from prior o where (o.pedido,o.posicion)=(p.pedido_cliente,p.linea_pedido_cliente))
 and not exists(select 1 from public.tms_order_lines c where c.metadata->>'dataset'='current' and (c.pedido_cliente,c.linea_pedido_cliente)=(p.pedido_cliente,p.linea_pedido_cliente))
), disappeared as (
 select o.* from prior o where not exists(select 1 from incoming i where(i.pedido,i.posicion)=(o.pedido,o.posicion))
), legacy as (
 select a.* from active a where a.estado_entrega<>'entregado'
 and not exists(select 1 from prior o where (o.pedido,o.posicion)=(a.pedido,a.posicion))
 and not exists(select 1 from incoming i where (i.pedido,i.posicion)=(a.pedido,a.posicion))
), absent_plan as (
 select p.* from plan_only p where not exists(select 1 from incoming i where(i.pedido,i.posicion)=(p.pedido,p.posicion))
), close_keys as (
 select pedido,posicion from disappeared
 union select pedido,posicion from legacy where p_close_legacy
 union select pedido,posicion from absent_plan where p_close_legacy
), matches as (
 select i.*,o.id as old_id from incoming i left join prior o using(pedido,posicion)
)
select jsonb_build_object(
 'scope','RD200','generation',p_snapshot->'generation','hash',p_snapshot->'hash',
 'lines',(select count(*) from incoming),'orders',(select count(distinct pedido) from incoming),
 'new',(select count(*) from matches where old_id is null),
 'matched',(select count(*) from matches where old_id is not null),
 'disappeared',(select count(*) from disappeared),
 'legacy_scheduled_review',(select count(*) from legacy),
 'legacy_today_future',(select count(*) from legacy where fecha_planificada>=((p_snapshot->>'generation')::timestamptz at time zone 'America/Santo_Domingo')::date),
 'legacy_plan_only',(select count(*) from absent_plan),
 'close_keys',(select count(*) from close_keys),
 'scheduled_closures',(select count(*) from active a where exists(select 1 from close_keys c where(c.pedido,c.posicion)=(a.pedido,a.posicion)) and a.estado_entrega<>'entregado'),
 'identity_conflicts',(select count(*) from active a join incoming i using(pedido,posicion) where a.cliente is distinct from i.cliente or a.sku is distinct from i.sku),
 'duplicates_control',(select count(*) from(select pedido,posicion from prior group by pedido,posicion having count(*)>1) d),
 'split_schedules',(select count(*) from(select pedido,posicion from active a where exists(select 1 from incoming i where(i.pedido,i.posicion)=(a.pedido,a.posicion)) group by pedido,posicion having count(*)>1) d)
)
$$;
revoke all on function tms_sap_pending.plan(jsonb,boolean) from public,anon,authenticated,service_role;
-- Inspect without applying. Only a current TMS administrator can use the RPC.
create or replace function public.tms_sap_pending_preview(p_xml text,p_close_legacy boolean default false)
returns jsonb language plpgsql stable security definer set search_path='' set statement_timeout='45s' as $$
declare parsed jsonb;v_rev bigint;last_run tms_sap_pending.runs%rowtype;result jsonb;
begin
 if auth.uid() is null or not exists(select 1 from public.tms_user_profiles p where p.activo and p.rol='Admin' and p.auth_user_id=auth.uid()) then
  raise exception using errcode='42501',message='Solo administradores autorizados pueden realizar el control SAP.';
 end if;
 parsed:=tms_sap_pending.parse_xml(p_xml);
 select revision into v_rev from public.tms_sync_state where id;
 select * into last_run from tms_sap_pending.runs order by generation desc limit 1;
 result:=tms_sap_pending.plan(parsed,coalesce(p_close_legacy,false));
 return result||jsonb_build_object('revision',v_rev,'last_generation',last_run.generation,
  'outdated',coalesce((parsed->>'generation')::timestamptz<last_run.generation,false),
  'same_generation_conflict',coalesce((parsed->>'generation')::timestamptz=last_run.generation and parsed->>'hash'<>last_run.source_hash,false),
  'repeated',coalesce((parsed->>'generation')::timestamptz=last_run.generation and parsed->>'hash'=last_run.source_hash,false),
  'stale_warning',clock_timestamp()-(parsed->>'generation')::timestamptz>interval '7 hours',
  'future_warning',(parsed->>'generation')::timestamptz>clock_timestamp()+interval '15 minutes');
end;
$$;
revoke all on function public.tms_sap_pending_preview(text,boolean) from public,anon,authenticated,service_role;
grant execute on function public.tms_sap_pending_preview(text,boolean) to authenticated;
create table if not exists tms_sap_pending.closed_keys(
 pedido text not null,posicion text not null,closed_generation timestamptz not null,primary key(pedido,posicion)
);
alter table tms_sap_pending.closed_keys enable row level security;
revoke all on tms_sap_pending.closed_keys from public,anon,authenticated,service_role;
create or replace function tms_sap_pending.guard_closed_current() returns trigger
language plpgsql security definer set search_path='' as $$
begin
 if new.metadata->>'dataset'='current' and nullif(new.metadata->>'archivedAt','') is null
   and not(coalesce(new.estado_entrega,'')='entregado' and coalesce(new.cantidad_pendiente,0)=0)
   and exists(select 1 from tms_sap_pending.closed_keys c where (c.pedido,c.posicion)=(new.pedido_cliente,new.linea_pedido_cliente))
 then raise exception using errcode='22023',message='El pedido se cerró en el último control SAP. Actualiza el TMS antes de programar.'; end if;
 return new;
end;
$$;
revoke all on function tms_sap_pending.guard_closed_current() from public,anon,authenticated,service_role;
create trigger tms_guard_sap_closed_current before insert or update on public.tms_order_lines
 for each row execute function tms_sap_pending.guard_closed_current();
create or replace function tms_sap_pending.guard_sync_setting() returns trigger
language plpgsql set search_path='' as $$
begin
 if ((tg_op='INSERT' and new.clave='sap_pending_sync') or (tg_op='UPDATE' and (old.clave='sap_pending_sync' or new.clave='sap_pending_sync')) or (tg_op='DELETE' and old.clave='sap_pending_sync'))
  and coalesce(current_setting('tms.sap_pending_write',true),'')<>'on'
 then raise exception using errcode='42501',message='El estado del control SAP es protegido.';end if;
 if tg_op='DELETE' then return old; else return new;end if;
end;
$$;
revoke all on function tms_sap_pending.guard_sync_setting() from public,anon,authenticated,service_role;
create trigger tms_guard_sap_pending_setting before insert or update or delete on public.tms_settings
 for each row execute function tms_sap_pending.guard_sync_setting();
-- Validated direct update of the RD control only. The public RPC requires an
-- authenticated active Admin, the same revision used by all operational writers,
-- and the exact source fingerprint reviewed in the preview.
create or replace function public.tms_sap_pending_apply(
 p_xml text,p_expected_revision bigint,p_expected_hash text,p_close_legacy boolean default false
) returns jsonb
language plpgsql security definer set search_path='' set statement_timeout='60s' as $$
declare
 v_snapshot jsonb;v_source jsonb;v_prev_generation timestamptz;v_prev_hash text;
 v_generation timestamptz;v_day date;v_label text;v_revision bigint;v_plan jsonb;
 v_closed jsonb;v_existing_closed jsonb;v_legacy_keys jsonb;v_current_state jsonb;v_setting jsonb;
 v_history jsonb;v_summary jsonb;v_prev_write text:=coalesce(current_setting('tms.sync_write',true),'');
 v_prev_sap text:=coalesce(current_setting('tms.sap_pending_write',true),'');
 v_legacy boolean:=coalesce(p_close_legacy,false);
 v_closed_current int;v_refreshed_current int;v_archived_controls int;v_new_controls int;v_updated_controls int;
begin
 if auth.uid() is null or not exists(select 1 from public.tms_user_profiles p where p.activo and p.rol='Admin' and p.auth_user_id=auth.uid()) then
  raise exception using errcode='42501',message='Solo administradores autorizados pueden realizar el control SAP.';
 end if;
 v_snapshot:=tms_sap_pending.parse_xml(p_xml);
 v_source:=v_snapshot->'rows';
 v_generation:=(v_snapshot->>'generation')::timestamptz;
 v_day:=(v_generation at time zone 'America/Santo_Domingo')::date;
 v_label:=to_char(v_day,'DD/MM/YYYY');
 if v_snapshot->>'hash' is distinct from p_expected_hash then raise exception using errcode='22023',message='El archivo cambió después de la vista previa.';end if;
 if v_generation>clock_timestamp()+interval '15 minutes' then raise exception using errcode='22023',message='La fecha de generación está en el futuro.';end if;
 select revision into v_revision from public.tms_sync_state where id for update;
 if v_revision is distinct from p_expected_revision then raise exception using errcode='40001',message='Otra sesión actualizó el TMS; vuelve a revisar el control.';end if;
 select generation,source_hash into v_prev_generation,v_prev_hash from tms_sap_pending.runs order by generation desc limit 1;
 if v_generation<v_prev_generation then raise exception using errcode='22023',message='No se permite sustituir un control más reciente por uno antiguo.';end if;
 if v_generation=v_prev_generation then
  if v_prev_hash=v_snapshot->>'hash' then return jsonb_build_object('revision',v_revision,'changed',false,'status','Ya sincronizado','generation',v_generation);end if;
  raise exception using errcode='22023',message='Dos contenidos distintos informan la misma hora de generación.';
 end if;
 -- Initial legacy reconciliation is explicitly chosen once, not a repeated
 -- license to close unmatched historical schedules on later runs.
 if v_prev_generation is not null and v_legacy then raise exception using errcode='22023',message='La conciliación histórica solo corresponde al primer control.';end if;
 v_plan:=tms_sap_pending.plan(v_snapshot,v_legacy);
 if (v_plan->>'duplicates_control')::int>0 or (v_plan->>'identity_conflicts')::int>0 then
  raise exception using errcode='22023',message='Se detectaron claves duplicadas o un cambio de cliente/material programado. Revisar antes de aplicar.';
 end if;
 -- One row per SAP key; include old control absences, and only on express
 -- first-run choice also older current/plan-only rows.
 with incoming as(select * from jsonb_to_recordset(v_source) as r(pedido text,posicion text)),
 old_control as(select pedido_cliente pedido,linea_pedido_cliente posicion from public.tms_order_lines where metadata->>'dataset'='control'),
 current_active as(select pedido_cliente pedido,linea_pedido_cliente posicion from public.tms_order_lines where metadata->>'dataset'='current' and nullif(metadata->>'archivedAt','') is null and estado_entrega<>'entregado'),
 plan_only as(select pedido_cliente pedido,linea_pedido_cliente posicion from public.tms_order_lines p where metadata->>'dataset'='plan' and not exists(select 1 from public.tms_order_lines x where x.metadata->>'dataset' in ('current','control') and(x.pedido_cliente,x.linea_pedido_cliente)=(p.pedido_cliente,p.linea_pedido_cliente))),
 candidates as(select * from old_control union select * from current_active where v_legacy union select * from plan_only where v_legacy)
 select coalesce(jsonb_agg(jsonb_build_array(c.pedido,c.posicion) order by c.pedido,c.posicion),'[]'::jsonb) into v_closed
 from candidates c where nullif(btrim(c.pedido),'') is not null and nullif(btrim(c.posicion),'') is not null and not exists(select 1 from incoming i where(i.pedido,i.posicion)=(c.pedido,c.posicion));
 select valor into v_setting from public.tms_settings where clave='sap_pending_sync';
 v_existing_closed:=coalesce(v_setting->'closedKeys','[]'::jsonb);
 -- Persist the first unresolved legacy cohort separately from accepted SAP
 -- keys; it is not eligible for automatic absence closure on later runs.
 if v_prev_generation is null and not v_legacy then
  with incoming as(select * from jsonb_to_recordset(v_source) as i(pedido text,posicion text)),
  legacy as(select o.pedido_cliente pedido,o.linea_pedido_cliente posicion from public.tms_order_lines o
   where ((o.metadata->>'dataset'='current' and nullif(o.metadata->>'archivedAt','') is null and o.estado_entrega<>'entregado'
     and not exists(select 1 from public.tms_order_lines p where p.metadata->>'dataset'='control' and(p.pedido_cliente,p.linea_pedido_cliente)=(o.pedido_cliente,o.linea_pedido_cliente)))
   or (o.metadata->>'dataset'='plan' and not exists(select 1 from public.tms_order_lines p where p.metadata->>'dataset' in ('control','current') and(p.pedido_cliente,p.linea_pedido_cliente)=(o.pedido_cliente,o.linea_pedido_cliente))))
   and not exists(select 1 from incoming i where(i.pedido,i.posicion)=(o.pedido_cliente,o.linea_pedido_cliente)))
  select coalesce(jsonb_agg(key order by key),'[]'::jsonb) into v_legacy_keys from (select distinct jsonb_build_array(pedido,posicion) key from legacy) l;
 else
  select coalesce(jsonb_agg(k order by k),'[]'::jsonb) into v_legacy_keys from jsonb_array_elements(coalesce(v_setting->'legacyReviewKeys','[]'::jsonb)) k
  where not exists(select 1 from jsonb_to_recordset(v_source) r(pedido text,posicion text) where(r.pedido,r.posicion)=(k->>0,k->>1));
 end if;

 -- Reappearing keys are released to Por programar, not silently reactivated on a past route.
 select coalesce(jsonb_agg(key order by key),'[]'::jsonb) into v_existing_closed from (
   select distinct key from jsonb_array_elements(v_existing_closed||v_closed) key
   where not exists(select 1 from jsonb_to_recordset(v_source) as r(pedido text,posicion text) where (r.pedido,r.posicion)=(key->>0,key->>1))
 ) keys;
 -- Preserve all preexisting disappeared control rows and every current
 -- line that will be archived. No deletion takes place without a durable
 -- prior-row history in this same transaction.
 insert into tms_sap_pending.closed_lines(generation,pedido,posicion,source_dataset,prior_row,reason,source_id)
 select v_generation,o.pedido_cliente,o.linea_pedido_cliente,o.metadata->>'dataset',to_jsonb(o),
   case when o.metadata->>'dataset'='control' then 'Ausente en control SAP completo' else 'Cierre de programación por control SAP completo' end,o.id
 from public.tms_order_lines o
 where (o.metadata->>'dataset'='control' or (o.metadata->>'dataset'='current' and nullif(o.metadata->>'archivedAt','') is null and o.estado_entrega<>'entregado')
  or (o.metadata->>'dataset'='plan' and not exists(select 1 from public.tms_order_lines c where c.metadata->>'dataset' in ('control','current') and(c.pedido_cliente,c.linea_pedido_cliente)=(o.pedido_cliente,o.linea_pedido_cliente))))
  and exists(select 1 from jsonb_array_elements(v_closed) k where (k->>0,k->>1)=(o.pedido_cliente,o.linea_pedido_cliente));
 perform set_config('tms.sync_write','on',true);
 perform set_config('tms.sap_pending_write','on',true);
 -- Close active scheduled lines that were part of the reviewed absence set.
 -- Retain original plan and exact original historical row, no inferred billings.
 update public.tms_order_lines o set estado_entrega='entregado',cantidad_pendiente=0,
  metadata=coalesce(o.metadata,'{}'::jsonb)||jsonb_build_object('archivedAt',to_char(v_generation at time zone 'UTC','YYYY-MM-DD"T"HH24:MI:SS"Z"'),
   'sapPendingClosed',true,'sapPendingClosureGeneration',v_generation,'cantidadPendienteServir',0,'cantidadPendienteSinStock',0,'montoPlanificado',0,'montoEntregadoNoFacturado',0,'montoPendienteSinStock',0)
 where o.metadata->>'dataset'='current' and nullif(o.metadata->>'archivedAt','') is null and o.estado_entrega<>'entregado'
 and exists(select 1 from jsonb_array_elements(v_closed) k where (k->>0,k->>1)=(o.pedido_cliente,o.linea_pedido_cliente));
 get diagnostics v_closed_current=row_count;
 -- Only current matched single active line can receive the full balance. Do
 -- not attribute full order quantities to multiple split routes.
 with incoming as(select * from jsonb_to_recordset(v_source) as r(pedido text,posicion text,cliente text,sku text,creado date,oc text,pendiente numeric,facturada numeric,sin_stock numeric,importe_sin_stock numeric,importe_confirmado numeric,importe_entregado_no_facturado numeric)),
 unique_current as(select pedido_cliente,linea_pedido_cliente from public.tms_order_lines
 where metadata->>'dataset'='current' and nullif(metadata->>'archivedAt','') is null group by pedido_cliente,linea_pedido_cliente having count(*)=1)
 update public.tms_order_lines o set cantidad_facturada=i.facturada,cantidad_pendiente=i.pendiente,fecha_control=v_day,
 estado_entrega=case when i.pendiente<=0 and i.facturada>0 then 'entregado' when i.facturada>0 and i.pendiente>0 then 'parcial' when i.pendiente>0 then 'pendiente' else 'planificado' end,
 metadata=coalesce(o.metadata,'{}')||jsonb_build_object('cantidadPendienteServir',i.pendiente,'cantidadPendienteSinStock',i.sin_stock,
 'montoPlanificado',i.importe_confirmado,'montoEntregadoNoFacturado',i.importe_entregado_no_facturado,'montoPendienteSinStock',i.importe_sin_stock,'fechaPedidoSAP',coalesce(nullif(o.metadata->>'fechaPedidoSAP',''),i.creado::text),'referenciaExterna',i.oc,'sapPendingGeneration',v_generation)
 from incoming i join unique_current u on(u.pedido_cliente,u.linea_pedido_cliente)=(i.pedido,i.posicion)
 where o.metadata->>'dataset'='current' and nullif(o.metadata->>'archivedAt','') is null and o.estado_entrega<>'entregado'
 and (o.pedido_cliente,o.linea_pedido_cliente)=(i.pedido,i.posicion) and o.cliente_id=i.cliente and o.articulo=i.sku;
 get diagnostics v_refreshed_current=row_count;
 -- Closed prior controls leave the *active* control table only after archival.
 delete from public.tms_order_lines o where o.metadata->>'dataset'='control' and exists(select 1 from jsonb_array_elements(v_closed) k where(k->>0,k->>1)=(o.pedido_cliente,o.linea_pedido_cliente));
 get diagnostics v_archived_controls=row_count;
 with incoming as(select * from jsonb_to_recordset(v_source) as r(pedido text,posicion text,creado date,oc text,sku text,descripcion text,cliente text,razon text,nombre text,cabecera text,estado text,neto numeric,importe_sin_stock numeric,importe_confirmado numeric,importe_entregado_no_facturado numeric,importe_facturado numeric,solicitada numeric,facturada numeric,pendiente numeric,sin_stock numeric))
 update public.tms_order_lines o set cliente_id=i.cliente,cliente_nombre=i.nombre,articulo=i.sku,descripcion_articulo=i.descripcion,fecha_control=v_day,fecha_planificada=v_day,
 cantidad_solicitada=i.solicitada,cantidad_facturada=i.facturada,cantidad_pendiente=i.pendiente,
 estado_entrega=case when i.pendiente<=0 and i.facturada>0 then 'entregado' when i.facturada>0 and i.pendiente>0 then 'parcial' when i.pendiente>0 then 'pendiente' else 'planificado' end,
 metadata=coalesce(o.metadata,'{}')||jsonb_build_object('clienteRazonSocial',i.razon,'fechaPedidoSAP',i.creado,'referenciaExterna',i.oc,
 'estadoCabecera',i.cabecera,'estadoArticulo',i.estado,'valorNeto',i.neto,'importeFacturado',i.importe_facturado,'cantidadSolicitadaOriginal',i.solicitada,
 'cantidadPendienteServir',i.pendiente,'cantidadPendienteSinStock',i.sin_stock,'montoPlanificado',i.importe_confirmado,'montoEntregadoNoFacturado',i.importe_entregado_no_facturado,'montoPendienteSinStock',i.importe_sin_stock,'entregaSap',jsonb_build_object('pendiente',i.pendiente,'entregada',null),'sapPendingGeneration',v_generation)
 from incoming i where o.metadata->>'dataset'='control' and (o.pedido_cliente,o.linea_pedido_cliente)=(i.pedido,i.posicion);
 get diagnostics v_updated_controls=row_count;
 with incoming as(select * from jsonb_to_recordset(v_source) as r(pedido text,posicion text,creado date,oc text,sku text,descripcion text,cliente text,razon text,nombre text,cabecera text,estado text,neto numeric,importe_sin_stock numeric,importe_confirmado numeric,importe_entregado_no_facturado numeric,importe_facturado numeric,solicitada numeric,facturada numeric,pendiente numeric,sin_stock numeric))
 insert into public.tms_order_lines(clave_unica,cliente_id,cliente_nombre,ruta_nombre,fecha_planificada,fecha_control,pedido_cliente,linea_pedido_cliente,articulo,descripcion_articulo,cantidad_solicitada,cantidad_facturada,cantidad_pendiente,estado_planificacion,estado_entrega,origen,camion_asignado,manual_programado,metadata)
 select jsonb_build_array('sap-rd200-control',i.pedido,i.posicion)::text,i.cliente,i.nombre,coalesce(cfg.ruta_asignada,''),v_day,v_day,i.pedido,i.posicion,i.sku,i.descripcion,
 i.solicitada,i.facturada,i.pendiente,'planificado',case when i.pendiente<=0 and i.facturada>0 then 'entregado' when i.facturada>0 and i.pendiente>0 then 'parcial' when i.pendiente>0 then 'pendiente' else 'planificado' end,'control diario','',false,
 jsonb_build_object('dataset','control','clienteRazonSocial',i.razon,'fechaPedidoSAP',i.creado,'referenciaExterna',i.oc,'estadoCabecera',i.cabecera,'estadoArticulo',i.estado,'valorNeto',i.neto,'importeFacturado',i.importe_facturado,'cantidadSolicitadaOriginal',i.solicitada,
 'cantidadPendienteServir',i.pendiente,'cantidadPendienteSinStock',i.sin_stock,'montoPlanificado',i.importe_confirmado,'montoEntregadoNoFacturado',i.importe_entregado_no_facturado,'montoPendienteSinStock',i.importe_sin_stock,'entregaSap',jsonb_build_object('pendiente',i.pendiente,'entregada',null),'sapPendingGeneration',v_generation,'archivedAt','','asignado',false,'tripId','1')
 from incoming i left join lateral(select ruta_asignada from public.tms_client_configs c where c.codigo_cliente=i.cliente limit 1) cfg on true
 where not exists(select 1 from public.tms_order_lines o where o.metadata->>'dataset'='control' and(o.pedido_cliente,o.linea_pedido_cliente)=(i.pedido,i.posicion));
 get diagnostics v_new_controls=row_count;
 -- Daily dashboard history follows the last cut of each date; run history
 -- keeps every generation separately.
 select valor into v_current_state from public.tms_settings where clave='app_state' for update;
 if not found then raise exception using errcode='23503',message='Estado del TMS no disponible.';end if;
 select jsonb_build_object('fecha',v_label,'archivo','CONTROL DE PEDIDOS CLIENTES.xml','lineas',count(*),'clientes',count(distinct r.cliente),'pedidos',count(distinct r.pedido),'cantidadSolicitada',sum(r.solicitada),'cantidadFacturada',sum(r.facturada),'cantidadPendiente',sum(r.pendiente),'confirmadoNoEntregado',sum(r.importe_confirmado),'entregadoNoFacturado',sum(r.importe_entregado_no_facturado),'montoOperativo',sum(r.importe_confirmado+r.importe_entregado_no_facturado),'creadoEn',clock_timestamp()) into v_summary
 from jsonb_to_recordset(v_source) as r(cliente text,pedido text,solicitada numeric,facturada numeric,pendiente numeric,importe_confirmado numeric,importe_entregado_no_facturado numeric);
 select coalesce(jsonb_agg(x),'[]')||jsonb_build_array(v_summary) into v_history from jsonb_array_elements(coalesce(v_current_state->'controlHistory','[]'::jsonb)) x where x->>'fecha' is distinct from v_label;
 update public.tms_settings set valor=v_current_state||jsonb_build_object('controlLoaded',true,'controlFecha',v_label,'importFiles',coalesce(v_current_state->'importFiles','{}'::jsonb)||jsonb_build_object('control','CONTROL DE PEDIDOS CLIENTES.xml'),'controlHistory',v_history) where clave='app_state';
 delete from tms_sap_pending.closed_keys c where exists(select 1 from jsonb_to_recordset(v_source) i(pedido text,posicion text) where (i.pedido,i.posicion)=(c.pedido,c.posicion));
 insert into tms_sap_pending.closed_keys(pedido,posicion,closed_generation) select k->>0,k->>1,v_generation from jsonb_array_elements(v_closed) k on conflict(pedido,posicion) do nothing;
 insert into public.tms_settings(clave,valor) values('sap_pending_sync',jsonb_build_object('scope','RD200','generation',v_generation,'hash',p_expected_hash,'closedKeys',v_existing_closed,'legacyReviewKeys',v_legacy_keys,'pendingLines',v_plan->'lines'))
 on conflict(clave) do update set valor=excluded.valor;
 if (select count(*) from public.tms_order_lines where metadata->>'dataset'='control')<>(v_plan->>'lines')::int then
  raise exception using errcode='22023',message='El control no coincide con la totalidad del archivo.';
 end if;
 update public.tms_sync_state set revision=revision+1,updated_at=clock_timestamp() where id returning revision into v_revision;
 v_plan:=v_plan||jsonb_build_object('revision',v_revision,'changed',true,'updated',v_updated_controls,'inserted',v_new_controls,'archived_controls',v_archived_controls,'closed_current',v_closed_current,'refreshed_current',v_refreshed_current,'stale_warning',clock_timestamp()-v_generation>interval '7 hours');
 insert into tms_sap_pending.runs(generation,source_hash,result,recorded_by) values(v_generation,p_expected_hash,v_plan,auth.uid());
 perform set_config('tms.sap_pending_write',v_prev_sap,true);
 perform set_config('tms.sync_write',v_prev_write,true);
 return v_plan;
end;
$$;
revoke all on function public.tms_sap_pending_apply(text,bigint,text,boolean) from public,anon,authenticated,service_role;
grant execute on function public.tms_sap_pending_apply(text,bigint,text,boolean) to authenticated;
create or replace function public.tms_sap_pending_history(p_pedido text default null) returns jsonb
language plpgsql stable security definer set search_path='' as $$
declare v_runs jsonb;v_closed jsonb;v_legacy_count int;
begin
 if auth.uid() is null or not exists(select 1 from public.tms_user_profiles p where p.activo and p.rol='Admin' and p.auth_user_id=auth.uid()) then raise exception using errcode='42501',message='Solo administradores autorizados pueden consultar el historial.';end if;
 select coalesce(jsonb_agg(jsonb_build_object('generation',generation,'lines',result->'lines','orders',result->'orders','new',result->'new','disappeared',result->'disappeared','scheduled',result->'closed_current') order by generation desc),'[]') into v_runs
 from (select * from tms_sap_pending.runs order by generation desc limit 20) a;
 select coalesce(jsonb_agg(jsonb_build_object('generation',generation,'pedido',pedido,'posicion',posicion,'dataset',source_dataset,'fechaPlan',prior_row->>'fecha_planificada','camion',prior_row->>'camion_asignado','ruta',prior_row->>'ruta_nombre','estadoAnterior',prior_row->>'estado_entrega','reason',reason) order by generation desc,pedido,posicion),'[]') into v_closed
 from (select * from tms_sap_pending.closed_lines where nullif(btrim(p_pedido),'') is not null and pedido=btrim(p_pedido) order by generation desc limit 100) a;
 select coalesce(jsonb_array_length(valor->'legacyReviewKeys'),0) into v_legacy_count from public.tms_settings where clave='sap_pending_sync';
 return jsonb_build_object('runs',v_runs,'closed',v_closed,'legacyReview',coalesce(v_legacy_count,0));
end;
$$;
revoke all on function public.tms_sap_pending_history(text) from public,anon,authenticated,service_role;
grant execute on function public.tms_sap_pending_history(text) to authenticated;
