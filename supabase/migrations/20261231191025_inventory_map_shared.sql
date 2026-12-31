-- Shared CT location report, independent of operational stock and count records.
-- Only normalized rows are stored. Preserve the prior valid report on any failure.
create schema tms_inventory_map;
revoke all on schema tms_inventory_map from public, anon, authenticated, service_role;
create table tms_inventory_map.events (
 revision bigint primary key check (revision > 0),
 request_id uuid not null unique,
 expected_revision bigint not null,
 actor_id uuid not null,
 actor_email text not null,
 saved_at timestamptz not null default clock_timestamp(),
 name text not null,
 row_count integer not null,
 counts jsonb,
 ad_cut text,
 input_hash text not null
);
create table tms_inventory_map.report (
 id boolean primary key default true check (id),
 revision bigint not null references tms_inventory_map.events(revision),
 rows jsonb not null check (jsonb_typeof(rows)='array')
);
alter table tms_inventory_map.report enable row level security;
alter table tms_inventory_map.events enable row level security;
revoke all on all tables in schema tms_inventory_map from public,anon,authenticated,service_role;

create function public.tms_inventory_map_read()
returns jsonb language plpgsql stable security definer set search_path='' as $$
declare v_report jsonb; v_history jsonb; v_events jsonb;
begin
 if auth.uid() is null or not public.tms_inventory_allowed('ver') then
  raise exception using errcode='42501', message='Tu perfil no puede consultar el mapa.';
 end if;
 select jsonb_build_object('revision',r.revision,'name',e.name,'rows',r.rows,'loadedAt',e.saved_at,'by',e.actor_email)
 into v_report from tms_inventory_map.report r join tms_inventory_map.events e using(revision) where r.id;
 select coalesce(jsonb_agg(jsonb_build_object('day',d.day,'counts',d.counts) order by d.day),'[]'::jsonb) into v_history
 from (select distinct on ((saved_at at time zone 'America/Santo_Domingo')::date)
  (saved_at at time zone 'America/Santo_Domingo')::date as day,counts
  from tms_inventory_map.events where counts is not null
  order by (saved_at at time zone 'America/Santo_Domingo')::date desc,revision desc limit 400) d;
 select coalesce(jsonb_agg(to_jsonb(e) order by e.revision desc),'[]'::jsonb) into v_events
 from (select revision,name,row_count,saved_at,actor_email,ad_cut from tms_inventory_map.events order by revision desc limit 50) e;
 return jsonb_build_object('revision',coalesce((v_report->>'revision')::bigint,0),'report',v_report,'history',v_history,'events',v_events);
end;
$$;

create function public.tms_inventory_map_save(p_expected_revision bigint,p_request_id uuid,p_name text,p_rows jsonb,p_counts jsonb,p_ad_cut text)
returns jsonb language plpgsql security definer set search_path='' set statement_timeout='30s' as $$
declare v_uid uuid:=auth.uid(); v_email text:=auth.jwt()->>'email'; v_rev bigint; v_hash text; v_prior tms_inventory_map.events%rowtype;
begin
 if v_uid is null or nullif(v_email,'') is null or not(public.tms_inventory_allowed('ver') and (public.tms_inventory_allowed('editar') or public.tms_inventory_allowed('importar'))) then
  raise exception using errcode='42501',message='Tu perfil no puede actualizar el mapa.';
 end if;
 if p_expected_revision is null or p_expected_revision<0 or p_request_id is null or p_name is null or char_length(btrim(p_name)) not between 1 and 255
  or jsonb_typeof(p_rows) is distinct from 'array' or pg_column_size(p_rows)>25000000 or p_ad_cut is not null and char_length(p_ad_cut)>40 then
  raise exception using errcode='22023',message='Reporte no válido.';
 end if;
 if jsonb_array_length(p_rows) not between 1 and 100000 then
  raise exception using errcode='22023',message='Cantidad de filas no válida.';
 end if;
 if exists(select 1 from jsonb_array_elements(p_rows) r where jsonb_typeof(r) is distinct from 'object'
  or jsonb_typeof(r->'code') is distinct from 'string' or char_length(btrim(r->>'code')) not between 1 and 120
  or jsonb_typeof(r->'location') is distinct from 'string' or char_length(r->>'location')>200
  or jsonb_typeof(r->'material') is distinct from 'string' or char_length(r->>'material')>200
  or jsonb_typeof(r->'description') is distinct from 'string' or char_length(r->>'description')>1000
  or jsonb_typeof(r->'quantity') is distinct from 'number' or jsonb_typeof(r->'blocked') is distinct from 'number'
  or case when jsonb_typeof(r->'quantity')='number' and jsonb_typeof(r->'blocked')='number'
     then abs((r->>'quantity')::numeric)>1e12 or (r->>'blocked')::numeric not between 0 and 1e12 else true end
  or case when jsonb_typeof(r)='object' then (r - array['code','location','material','description','quantity','blocked'])<>'{}'::jsonb else true end)
 then raise exception using errcode='22023',message='El reporte tiene filas no válidas.'; end if;
 if p_counts is not null then
   if jsonb_typeof(p_counts) is distinct from 'object' or not(p_counts ?& array['double','mismatch','unnamed','texts','same'])
    or (p_counts-array['double','mismatch','unnamed','texts','same'])<>'{}'::jsonb
   then raise exception using errcode='22023',message='Hallazgos no válidos.';end if;
   if p_ad_cut is null or exists(select 1 from jsonb_each(p_counts) k where jsonb_typeof(k.value) is distinct from 'number'
    or case when jsonb_typeof(k.value)='number' then (k.value#>>'{}')::numeric not between 0 and jsonb_array_length(p_rows)
      or trunc((k.value#>>'{}')::numeric)<>(k.value#>>'{}')::numeric else true end)
   then raise exception using errcode='22023',message='Hallazgos no válidos.';end if;
 end if;
 v_hash:=md5(jsonb_build_array(p_name,p_rows,p_counts,p_ad_cut)::text);
 perform pg_advisory_xact_lock(hashtextextended('tms_inventory_map.shared_ct',0));
 select * into v_prior from tms_inventory_map.events where request_id=p_request_id;
 if found then
  if v_prior.actor_id is distinct from v_uid or v_prior.expected_revision is distinct from p_expected_revision or v_prior.input_hash is distinct from v_hash then
   raise exception using errcode='22023',message='La solicitud ya existe con otros datos.';
  end if;
  return public.tms_inventory_map_read();
 end if;
 select revision into v_rev from tms_inventory_map.report where id;
 v_rev:=coalesce(v_rev,0);
 if v_rev<>p_expected_revision then
  raise exception using errcode='40001',message='Otro usuario actualizó el reporte. Consulta el último antes de reemplazarlo.';
 end if;
 insert into tms_inventory_map.events(revision,request_id,expected_revision,actor_id,actor_email,name,row_count,counts,ad_cut,input_hash)
 values(v_rev+1,p_request_id,p_expected_revision,v_uid,v_email,p_name,jsonb_array_length(p_rows),p_counts,p_ad_cut,v_hash);
 insert into tms_inventory_map.report(id,revision,rows) values(true,v_rev+1,p_rows)
 on conflict(id) do update set revision=excluded.revision,rows=excluded.rows;
 return public.tms_inventory_map_read();
end;
$$;
revoke all on function public.tms_inventory_map_read() from public,anon,authenticated,service_role;
revoke all on function public.tms_inventory_map_save(bigint,uuid,text,jsonb,jsonb,text) from public,anon,authenticated,service_role;
grant execute on function public.tms_inventory_map_read() to authenticated;
grant execute on function public.tms_inventory_map_save(bigint,uuid,text,jsonb,jsonb,text) to authenticated;
