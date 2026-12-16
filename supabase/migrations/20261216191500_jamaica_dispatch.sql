-- Separate Jamaica dispatch records from all existing TMS snapshots.
create schema if not exists tms_jamaica;
revoke all on schema tms_jamaica from public, anon, authenticated;
create table tms_jamaica.state (
    id smallint primary key check (id=1),
    revision bigint not null default 0 check (revision>=0)
);
insert into tms_jamaica.state(id) values (1);
create table tms_jamaica.orders (
    customer_id text not null check (length(customer_id) between 1 and 70),
    order_id text not null check (length(order_id) between 1 and 70),
    line_id text not null check (length(line_id) between 1 and 40),
    material text not null check (length(material) between 1 and 70),
    customer text not null check (length(customer) between 1 and 140),
    address text not null default '' check (length(address)<=180),
    quantity numeric not null check (quantity>0 and quantity<=1000000000),
    delivered numeric check (delivered>=0 and delivered<=quantity),
    pending numeric check (pending>=0 and pending<=quantity),
    unit text not null default '' check (length(unit)<=20),
    delivery_date date check (delivery_date between date '2020-01-01' and date '2100-12-31'),
    shipping_date date check (shipping_date between date '2020-01-01' and date '2100-12-31'),
    route text not null default '' check (length(route)<=80),
    truck text not null default '' check (length(truck)<=32),
    trip text not null default '' check (length(trip)<=32),
    local_schedule boolean not null default false,
    updated_at timestamptz not null default now(),
    check (delivered is null or pending is null or abs(quantity-delivered-pending)<=0.000001),
    primary key (customer_id,order_id,line_id,material)
);
create table tms_jamaica.allowed_users (auth_user_id uuid primary key);
insert into tms_jamaica.allowed_users(auth_user_id)
select distinct auth_user_id from public.tms_user_profiles
where auth_user_id is not null and activo is true and rol='Admin'
  and lower(email)='vinelis.garcia@hbyalvarez.com';
alter table tms_jamaica.allowed_users enable row level security;
alter table tms_jamaica.state enable row level security;
alter table tms_jamaica.orders enable row level security;
revoke all on all tables in schema tms_jamaica from public, anon, authenticated;

create function tms_jamaica.require_admin() returns void
language plpgsql stable security definer set search_path = ''
as $$
begin
    if auth.uid() is null or not exists (
        select 1 from public.tms_user_profiles u join tms_jamaica.allowed_users a using(auth_user_id)
        where u.auth_user_id=auth.uid() and u.activo is true and u.rol='Admin'
    ) then
        raise exception using errcode='42501', message='Este perfil aún no tiene acceso a Despachos Jamaica.';
    end if;
end;
$$;
revoke all on function tms_jamaica.require_admin() from public, anon, authenticated;

create function public.tms_jm_dispatch_read() returns jsonb
language plpgsql stable security definer set search_path = ''
as $$
begin
    perform tms_jamaica.require_admin();
    return (select jsonb_build_object(
      'revision', s.revision, 'rows', coalesce((
        select jsonb_agg(jsonb_build_object(
          'country','JM','warehouse','JM500','customerId',customer_id,'order',order_id,'line',line_id,
          'material',material,'customer',customer,'address',address,'quantity',quantity,
          'delivered',delivered,'sourcePending',pending,'unit',unit,
          'date',coalesce(delivery_date::text,''),'shipDate',coalesce(shipping_date::text,''),
          'route',route,'truck',truck,'trip',trip
        ) order by delivery_date nulls last,customer_id,order_id,line_id,material)
        from tms_jamaica.orders
      ),'[]'::jsonb)
    ) from tms_jamaica.state s where s.id=1);
end;
$$;

create function public.tms_jm_dispatch_save(p_expected_revision bigint,p_operation text,p_rows jsonb) returns jsonb
language plpgsql volatile security definer set search_path = ''
as $$
declare v_revision bigint; v_count int;
begin
    perform tms_jamaica.require_admin();
    if p_operation is null or p_operation not in ('import','schedule') or
       p_rows is null or jsonb_typeof(p_rows) is distinct from 'array' then
        raise exception 'Solicitud de Jamaica inválida.';
    end if;
    if jsonb_array_length(p_rows) not between 1 and 3000 or pg_column_size(p_rows)>3500000 or
       (p_operation='schedule' and jsonb_array_length(p_rows)<>1) then
        raise exception 'Carga fuera del límite.';
    end if;
    if exists (
       select from jsonb_array_elements(p_rows) r
       where r->>'country' is distinct from 'JM' or r->>'warehouse' is distinct from 'JM500'
    ) then raise exception 'Solo se guardan filas del almacén JM500.'; end if;

    select revision into strict v_revision from tms_jamaica.state where id=1 for update;
    if p_expected_revision is distinct from v_revision then
        raise exception using errcode='40001', message='El calendario Jamaica cambió. Actualiza antes de guardar.';
    end if;
    if p_operation='schedule' then
      update tms_jamaica.orders o set
        delivery_date=nullif(r->>'date','')::date, route=coalesce(btrim(r->>'route'),''),
        truck=coalesce(btrim(r->>'truck'),''),trip=coalesce(btrim(r->>'trip'),''),
        local_schedule=true,updated_at=statement_timestamp()
      from jsonb_array_elements(p_rows) r
      where (o.customer_id,o.order_id,o.line_id,o.material) =
            (upper(btrim(r->>'customerId')),upper(btrim(r->>'order')),upper(btrim(r->>'line')),upper(btrim(r->>'material')));
      if not found then raise exception 'El pedido ya no está disponible.'; end if;
    else
      insert into tms_jamaica.orders as old (customer_id,order_id,line_id,material,customer,address,
          quantity,delivered,pending,unit,delivery_date,shipping_date,route,truck,trip)
      select upper(btrim(r->>'customerId')),upper(btrim(r->>'order')),upper(btrim(r->>'line')),upper(btrim(r->>'material')),
          btrim(r->>'customer'),coalesce(btrim(r->>'address'),''),(r->>'quantity')::numeric,
          (r->>'delivered')::numeric,(r->>'sourcePending')::numeric,coalesce(btrim(r->>'unit'),''),
          nullif(r->>'date','')::date,nullif(r->>'shipDate','')::date,coalesce(btrim(r->>'route'),''),
          coalesce(btrim(r->>'truck'),''),coalesce(btrim(r->>'trip'),'')
      from jsonb_array_elements(p_rows) r
      on conflict (customer_id,order_id,line_id,material) do update set
          customer=excluded.customer,address=coalesce(nullif(excluded.address,''),old.address),
          quantity=excluded.quantity,delivered=coalesce(excluded.delivered,old.delivered),
          pending=case when excluded.pending is not null then excluded.pending
                       when excluded.delivered is not null then null else old.pending end,
          unit=coalesce(nullif(excluded.unit,''),old.unit),
          delivery_date=case when old.local_schedule then old.delivery_date else coalesce(excluded.delivery_date,old.delivery_date) end,
          shipping_date=coalesce(excluded.shipping_date,old.shipping_date),
          route=case when old.local_schedule then old.route else coalesce(nullif(excluded.route,''),old.route) end,
          truck=case when old.local_schedule then old.truck else coalesce(nullif(excluded.truck,''),old.truck) end,
          trip=case when old.local_schedule then old.trip else coalesce(nullif(excluded.trip,''),old.trip) end,
          updated_at=statement_timestamp();
      select count(*) into v_count from tms_jamaica.orders;
      if v_count>6000 then raise exception 'El calendario Jamaica alcanzó el límite de 6.000 líneas.'; end if;
    end if;
    update tms_jamaica.state set revision=revision+1 where id=1 returning revision into v_revision;
    return jsonb_build_object('revision',v_revision);
end;
$$;
revoke all on function public.tms_jm_dispatch_read() from public, anon, authenticated;
revoke all on function public.tms_jm_dispatch_save(bigint,text,jsonb) from public, anon, authenticated;
grant execute on function public.tms_jm_dispatch_read() to authenticated;
grant execute on function public.tms_jm_dispatch_save(bigint,text,jsonb) to authenticated;
