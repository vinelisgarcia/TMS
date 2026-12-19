-- Isolated MX operations. No warehouse or member seeds; no DO/JM changes.
begin;
create schema tms_mx;
revoke all on schema tms_mx from public, anon, authenticated;
create table tms_mx.warehouse (
 code text collate "C" primary key check (code ~ '^[A-Z0-9][A-Z0-9_-]{0,31}$'),
 active boolean not null default false
);
create table tms_mx.member (
 uid uuid not null,
 warehouse text collate "C" not null references tms_mx.warehouse(code),
 dataset text collate "C" not null check (dataset in ('routes','transit','imports')),
 can_write boolean not null default false,
 primary key (uid,warehouse,dataset)
);
create table tms_mx.state (
 warehouse text collate "C" not null references tms_mx.warehouse(code),
 dataset text collate "C" not null check (dataset in ('routes','transit','imports')),
 revision bigint not null default 0 check (revision>=0),
 primary key (warehouse,dataset)
);
create table tms_mx.record (
 warehouse text collate "C" not null,
 dataset text collate "C" not null,
 identity_key jsonb not null check (jsonb_typeof(identity_key)='array'),
 payload jsonb not null,
 created_by uuid not null,
 created_at timestamptz not null default statement_timestamp(),
 primary key (warehouse,dataset,identity_key),
 foreign key (warehouse,dataset) references tms_mx.state(warehouse,dataset),
 check ((payload->>'country'='MX' and payload->>'warehouse'=warehouse) is true)
);
create table tms_mx.route_schedule (
 warehouse text collate "C" not null,
 dataset text collate "C" not null default 'routes' check (dataset='routes'),
 identity_key jsonb not null,
 scheduled_date date not null check (scheduled_date between date '2020-01-01' and date '2100-12-31'),
 scheduled_by uuid not null,
 scheduled_at timestamptz not null default statement_timestamp(),
 primary key (warehouse,dataset,identity_key),
 foreign key (warehouse,dataset,identity_key) references tms_mx.record(warehouse,dataset,identity_key)
);
alter table tms_mx.route_schedule enable row level security;
alter table tms_mx.warehouse enable row level security;
alter table tms_mx.member enable row level security;
alter table tms_mx.state enable row level security;
alter table tms_mx.record enable row level security;
revoke all on all tables in schema tms_mx from public, anon, authenticated;

create function tms_mx.warehouses() returns jsonb
language sql stable security definer set search_path='' as $$
 select coalesce(jsonb_agg(code order by code),'[]'::jsonb) from (
   select distinct w.code
   from tms_mx.warehouse w join tms_mx.member m on m.warehouse=w.code
   join public.tms_user_profiles p on p.auth_user_id=m.uid
   where w.active and p.activo is true and p.rol='Admin' and m.uid=auth.uid()
 ) codes
$$;

create function tms_mx.guard(p_country text,p_dataset text,p_warehouse text,p_write boolean) returns uuid
language plpgsql security invoker set search_path='' as $$
declare v_uid uuid:=auth.uid(); v_ok boolean;
begin
 if p_country is distinct from 'MX' or p_dataset is null or p_dataset not in ('routes','transit','imports') or
    p_warehouse is null or p_warehouse collate "C" !~ '^[A-Z0-9][A-Z0-9_-]{0,31}$'
 then raise exception using errcode='22023',message='Selecciona México y un almacén y módulo válidos.'; end if;
 if p_write then
   select true into v_ok
   from tms_mx.warehouse w join tms_mx.member m on m.warehouse=w.code
   join public.tms_user_profiles p on p.auth_user_id=m.uid
   where w.active and p.activo is true and p.rol='Admin' and m.uid=v_uid and m.warehouse=p_warehouse
     and m.dataset=p_dataset and m.can_write
   limit 1 for share of w,m,p;
 else
   select exists(
     select 1 from tms_mx.warehouse w join tms_mx.member m on m.warehouse=w.code
     join public.tms_user_profiles p on p.auth_user_id=m.uid
     where w.active and p.activo is true and p.rol='Admin' and m.uid=v_uid and m.warehouse=p_warehouse
       and m.dataset=p_dataset
   ) into v_ok;
 end if;
 if v_ok is distinct from true then
   raise exception using errcode='42501',message='Sin permiso para este almacén y módulo.';
 end if;
 return v_uid;
end $$;

create function tms_mx.read_rows(p_country text,p_dataset text,p_warehouse text) returns jsonb
language plpgsql stable security definer set search_path='' as $$
declare v_revision bigint; v_rows jsonb;
begin
 perform tms_mx.guard(p_country,p_dataset,p_warehouse,false);
 select s.revision into v_revision from tms_mx.state s
 where warehouse=p_warehouse and dataset=p_dataset;
 select coalesce(jsonb_agg(case when o.scheduled_date is null then r.payload
         else r.payload||jsonb_build_object('date',o.scheduled_date) end order by r.identity_key),'[]'::jsonb) into v_rows
 from tms_mx.record r
 left join tms_mx.route_schedule o
   on o.warehouse=r.warehouse and o.dataset=r.dataset and o.identity_key=r.identity_key
 where r.warehouse=p_warehouse and r.dataset=p_dataset;
 return jsonb_build_object('country','MX','warehouse',p_warehouse,'revision',coalesce(v_revision,0),'rows',v_rows);
end $$;

create function tms_mx.append_rows(p_country text,p_dataset text,p_warehouse text,p_expected_revision bigint,p_rows jsonb)
returns jsonb language plpgsql security definer set search_path='' as $$
declare
 v_actor uuid; v_revision bigint; v_count integer; v_row jsonb; v_key jsonb; v_field text; v_normalized_doc text;
 v_keys text[]; v_allowed text[];
begin
 v_actor:=tms_mx.guard(p_country,p_dataset,p_warehouse,true);
 if p_expected_revision is null or p_expected_revision<0 or jsonb_typeof(p_rows) is distinct from 'array' then
   raise exception using errcode='22023',message='Se necesita una revisión y un lote válidos.';
 end if;
 v_count:=jsonb_array_length(p_rows);
 if v_count not between 1 and 2000 or octet_length(p_rows::text)>4000000 then
   raise exception using errcode='22023',message='El lote supera el máximo absoluto de 2000 filas o 4 MB.';
 end if;
 if p_dataset='routes' then
   v_keys:=array['customerId','order','line','material'];
   v_allowed:=v_keys||array['customer','address','date','shipDate','quantity','delivered','sourcePending','unit','route','truck','trip','confirmedPendingMxnCents','sourceExportDate'];
 elsif p_dataset='transit' then
   v_keys:=array['document','line','material'];
   v_allowed:=v_keys||array['customerId','customer','description','unit','quantity','eta','reference'];
 else
   v_keys:=array['reference','bill'];
   v_allowed:=v_keys||array['origin','destination','etd','eta','customs','received','notes'];
 end if;
 v_allowed:=v_allowed||array['country','warehouse'];
 insert into tms_mx.state(warehouse,dataset) values(p_warehouse,p_dataset) on conflict do nothing;
 select s.revision into strict v_revision from tms_mx.state s
 where warehouse=p_warehouse and dataset=p_dataset for update;
 if v_revision<>p_expected_revision then
   raise exception using errcode='40001',message='La lista cambió. Recarga y revisa antes de volver a guardar.';
 end if;
 -- Solo la carga inicial de Rutas MX300 tiene una excepción al tamaño de lote normal.
 -- El bloqueo de revisión ya está adquirido; cualquier fila inválida revierte todo.
 if p_dataset='routes' and (v_revision<>0 or exists(
      select 1 from tms_mx.record where warehouse=p_warehouse and dataset='routes'
   )) then
   raise exception using errcode='22023',message='Ya existe el plan de este almacén. No se permite reimportar ni reemplazar.';
 end if;
 if (v_count>250 or octet_length(p_rows::text)>600000) and not (
      p_warehouse='MX300' and p_dataset='routes' and v_revision=0 and
      not exists(select 1 from tms_mx.record where warehouse=p_warehouse and dataset=p_dataset)
   ) then
   raise exception using errcode='22023',message='El lote admite hasta 250 filas y 600 KB después de la carga inicial.';
 end if;
 if (select count(*) from tms_mx.record where warehouse=p_warehouse and dataset=p_dataset)+v_count>2000 then
   raise exception using errcode='54000',message='Este piloto admite hasta 2000 registros por almacén y módulo.';
 end if;
 if p_dataset='transit' and exists (
   select 1 from jsonb_array_elements(p_rows) j(value)
   join tms_mx.record r on r.warehouse=p_warehouse and r.dataset='transit'
     and r.identity_key->>0=upper(btrim(j.value->>'document') collate "C")
 ) then raise exception using errcode='23505',message='Ya existe ese documento en tránsito. No se reemplazaron datos.'; end if;
 for v_row in select value from jsonb_array_elements(p_rows) loop
   if jsonb_typeof(v_row) is distinct from 'object' or v_row->>'country' is distinct from 'MX' or
      v_row->>'warehouse' is distinct from p_warehouse or octet_length(v_row::text)>2500
   then raise exception using errcode='22023',message='Cada fila debe pertenecer a México y al almacén seleccionado.'; end if;
   if exists(select 1 from jsonb_each(v_row) e where e.key<>all(v_allowed)
      or ((e.key=any(array['quantity','delivered','sourcePending','confirmedPendingMxnCents'])) is true and jsonb_typeof(e.value) not in ('number','null'))
      or ((e.key<>all(array['quantity','delivered','sourcePending','confirmedPendingMxnCents'])) is true and jsonb_typeof(e.value) not in ('string','null')))
   then raise exception using errcode='22023',message='La fila contiene campos no admitidos.'; end if;
   v_key:='[]'::jsonb;
   foreach v_field in array v_keys loop
     if jsonb_typeof(v_row->v_field) is distinct from 'string' or length(v_row->>v_field) not between 1 and 96 or
        v_row->>v_field is distinct from btrim(v_row->>v_field) or (v_row->>v_field) collate "C" ~ '[[:cntrl:]]'
     then raise exception using errcode='22023',message='La fila no tiene una identidad completa y válida.'; end if;
     if p_dataset='transit' and v_field='document' then
       v_normalized_doc:=upper(v_row->>v_field collate "C");
       v_key:=v_key||jsonb_build_array(v_normalized_doc);
     else v_key:=v_key||jsonb_build_array(v_row->>v_field);
     end if;
   end loop;
   foreach v_field in array array['date','shipDate','sourceExportDate','eta','etd','customs','received'] loop
     -- The SAP parser uses an empty string for an unknown date; store it as unknown, never inferred.
     if v_row->>v_field='' then v_row:=jsonb_set(v_row,array[v_field],'null'::jsonb,false); end if;
     if v_row->>v_field is not null and (
        (v_row->>v_field) collate "C" !~ '^(20[2-9][0-9]|2100)-(0[1-9]|1[0-2])-(0[1-9]|[12][0-9]|3[01])$'
        or (v_row->>v_field)::date not between date '2020-01-01' and date '2100-12-31')
     then raise exception using errcode='22023',message='Hay una fecha no válida en la fila.'; end if;
   end loop;
   foreach v_field in array array['quantity','delivered','sourcePending'] loop
     if v_row->>v_field is not null and (v_row->>v_field)::numeric not between 0 and 1000000000
     then raise exception using errcode='22023',message='Hay una cantidad fuera del rango admitido.'; end if;
   end loop;
   if p_dataset in ('routes','transit') and (v_row->>'quantity') is null then
     raise exception using errcode='22023',message='Falta la cantidad.';
   end if;
   if p_dataset='routes' and (
       (v_row->>'sourcePending')::numeric>(v_row->>'quantity')::numeric
       or (v_row->>'delivered')::numeric>(v_row->>'quantity')::numeric
       or abs((v_row->>'quantity')::numeric-(v_row->>'delivered')::numeric-(v_row->>'sourcePending')::numeric)>0.000001
   ) then raise exception using errcode='22023',message='Las cantidades SAP de la fila no coinciden.'; end if;
   if p_dataset='routes' and v_row->>'confirmedPendingMxnCents' is not null and
      ((v_row->>'confirmedPendingMxnCents')::numeric not between 1 and 9007199254740991
       or (v_row->>'confirmedPendingMxnCents')::numeric<>trunc((v_row->>'confirmedPendingMxnCents')::numeric))
   then raise exception using errcode='22023',message='Importe MXN inválido.'; end if;
   insert into tms_mx.record(warehouse,dataset,identity_key,payload,created_by)
   values(p_warehouse,p_dataset,v_key,v_row,v_actor) on conflict do nothing;
   if not found then
     raise exception using errcode='23505',message='Hay una fila repetida. No se guardó el lote ni se reemplazaron datos.';
   end if;
 end loop;
 update tms_mx.state s set revision=v_revision+1
 where s.warehouse=p_warehouse and s.dataset=p_dataset;
 return jsonb_build_object('country','MX','warehouse',p_warehouse,'revision',v_revision+1,'inserted',v_count);
end $$;

create function public.tms_mx_warehouses() returns jsonb
language sql stable security invoker set search_path='' as $$ select tms_mx.warehouses() $$;
create function public.tms_mx_read(p_country text,p_dataset text,p_warehouse text) returns jsonb
language sql stable security invoker set search_path='' as $$ select tms_mx.read_rows(p_country,p_dataset,p_warehouse) $$;
create function public.tms_mx_append(p_country text,p_dataset text,p_warehouse text,p_expected_revision bigint,p_rows jsonb)
returns jsonb language sql security invoker set search_path='' as $$
 select tms_mx.append_rows(p_country,p_dataset,p_warehouse,p_expected_revision,p_rows)
$$;


create function tms_mx.schedule_stop(p_country text,p_warehouse text,p_expected_revision bigint,
 p_customer_id text,p_address text,p_current_date text,p_current_route text,p_current_truck text,p_current_trip text,
 p_destination_date text,p_keys jsonb)
returns jsonb language plpgsql security definer set search_path='' as $$
declare
 v_actor uuid;
 v_revision bigint;
 v_source_date date;
 v_target_date date;
 v_card_keys jsonb;
 v_received_keys jsonb;
 v_count integer;
 v_blocked integer;
begin
 v_actor:=tms_mx.guard(p_country,'routes',p_warehouse,true);
 if p_warehouse is distinct from 'MX300' or p_expected_revision is null or p_expected_revision<0
   or p_customer_id is null or length(btrim(p_customer_id)) not between 1 and 96
   or length(coalesce(p_address,''))>180 or length(coalesce(p_current_route,''))>80
   or length(coalesce(p_current_truck,''))>32 or length(coalesce(p_current_trip,''))>32
   or p_destination_date is null
   or p_destination_date collate "C" !~ '^(20[2-9][0-9]|2100)-(0[1-9]|1[0-2])-(0[1-9]|[12][0-9]|3[01])$'
   or (nullif(p_current_date,'') is not null and
       p_current_date collate "C" !~ '^(20[2-9][0-9]|2100)-(0[1-9]|1[0-2])-(0[1-9]|[12][0-9]|3[01])$')
   or jsonb_typeof(p_keys) is distinct from 'array' or octet_length(p_keys::text)>150000
 then raise exception using errcode='22023',message='Confirma la ficha completa y una fecha de destino válida.'; end if;
 -- Do not substitute a server/user-timezone current date; all calendar days are explicit.
 v_source_date:=nullif(p_current_date,'')::date; v_target_date:=p_destination_date::date;
 if jsonb_array_length(p_keys) not between 1 and 500 then
   raise exception using errcode='22023',message='Selecciona una ficha de hasta 500 líneas.';
 end if;
 if exists(select 1 from jsonb_array_elements(p_keys) k(value)
     where jsonb_typeof(k.value) is distinct from 'array'
       or (case when jsonb_typeof(k.value)='array' then jsonb_array_length(k.value)<>4 else true end)
       or (case when jsonb_typeof(k.value)='array' then exists (
            select 1 from jsonb_array_elements(k.value) f(value)
            where jsonb_typeof(f.value) is distinct from 'string'
                or coalesce(length(f.value#>>'{}'),0) not between 1 and 96
          ) else true end))
 then raise exception using errcode='22023',message='La selección contiene una línea no válida.'; end if;
 select s.revision into v_revision from tms_mx.state s where s.warehouse=p_warehouse and s.dataset='routes' for update;
 if not found or v_revision<>p_expected_revision then
   raise exception using errcode='40001',message='La programación cambió. Recarga la ficha antes de moverla.';
 end if;
 select coalesce(jsonb_agg(r.identity_key order by r.identity_key),'[]'::jsonb), count(*),
        count(*) filter (where
          coalesce((r.payload->>'delivered')::numeric,0)>0
          or nullif(r.payload->>'shipDate','') is not null
          or coalesce((r.payload->>'sourcePending')::numeric,0)<=0
        )
   into v_card_keys,v_count,v_blocked
 from tms_mx.record r
 left join tms_mx.route_schedule o
   on o.warehouse=r.warehouse and o.dataset=r.dataset and o.identity_key=r.identity_key
 where r.warehouse=p_warehouse and r.dataset='routes'
   and upper(btrim(r.payload->>'customerId') collate "C")=upper(btrim(p_customer_id) collate "C")
   and btrim(coalesce(r.payload->>'address',''))=btrim(coalesce(p_address,''))
   and btrim(coalesce(r.payload->>'route',''))=btrim(coalesce(p_current_route,''))
   and btrim(coalesce(r.payload->>'truck',''))=btrim(coalesce(p_current_truck,''))
   and btrim(coalesce(r.payload->>'trip',''))=btrim(coalesce(p_current_trip,''))
   and coalesce(o.scheduled_date,nullif(r.payload->>'date','')::date) is not distinct from v_source_date;
 select jsonb_agg(k.value order by k.value) into v_received_keys from jsonb_array_elements(p_keys) k(value);
 if v_count=0 or v_card_keys is distinct from v_received_keys then
   raise exception using errcode='22023',message='La ficha ya no coincide con la selección completa. No se movió ninguna línea.';
 end if;
 if v_blocked>0 then
   raise exception using errcode='22023',message='La ficha contiene entrega, salida o saldo pendiente no verificable. No se movió.';
 end if;
 if v_source_date is not distinct from v_target_date then
   return jsonb_build_object('country','MX','warehouse',p_warehouse,'revision',v_revision,'changed',0);
 end if;
 insert into tms_mx.route_schedule(warehouse,dataset,identity_key,scheduled_date,scheduled_by)
 select p_warehouse,'routes',k.value,v_target_date,v_actor from jsonb_array_elements(v_card_keys) k(value)
 on conflict(warehouse,dataset,identity_key) do update set
   scheduled_date=excluded.scheduled_date,scheduled_by=excluded.scheduled_by,scheduled_at=statement_timestamp();
 update tms_mx.state s set revision=v_revision+1 where s.warehouse=p_warehouse and s.dataset='routes';
 return jsonb_build_object('country','MX','warehouse',p_warehouse,'revision',v_revision+1,'changed',v_count);
end $$;
create function public.tms_mx_schedule_stop(p_country text,p_warehouse text,p_expected_revision bigint,
 p_customer_id text,p_address text,p_current_date text,p_current_route text,p_current_truck text,p_current_trip text,
 p_destination_date text,p_keys jsonb)
returns jsonb language sql security invoker set search_path='' as $$
 select tms_mx.schedule_stop(p_country,p_warehouse,p_expected_revision,p_customer_id,p_address,p_current_date,
 p_current_route,p_current_truck,p_current_trip,p_destination_date,p_keys)
$$;
revoke all on all functions in schema tms_mx from public, anon, authenticated;
revoke all on function public.tms_mx_warehouses(),public.tms_mx_read(text,text,text),
 public.tms_mx_append(text,text,text,bigint,jsonb),
 public.tms_mx_schedule_stop(text,text,bigint,text,text,text,text,text,text,text,jsonb)
 from public, anon, authenticated;
grant usage on schema tms_mx to authenticated;
grant execute on function tms_mx.warehouses(), tms_mx.read_rows(text,text,text),
 tms_mx.append_rows(text,text,text,bigint,jsonb),
 tms_mx.schedule_stop(text,text,bigint,text,text,text,text,text,text,text,jsonb) to authenticated;
grant execute on function public.tms_mx_warehouses(),public.tms_mx_read(text,text,text),
 public.tms_mx_append(text,text,text,bigint,jsonb),
 public.tms_mx_schedule_stop(text,text,bigint,text,text,text,text,text,text,text,jsonb) to authenticated;
commit;

