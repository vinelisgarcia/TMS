-- Keep daily control evidence separate from Jamaica's plan and from RD.
alter table tms_jamaica.state add column control_date date;
create table tms_jamaica.daily_control (
 customer_id text not null, order_id text not null, line_id text not null, material text not null,
 quantity numeric not null check (quantity>0 and quantity<=1000000000),
 delivered numeric check (delivered>=0 and delivered<=quantity),
 pending numeric check (pending>=0 and pending<=quantity),
 previous_pending numeric,
 last_confirmed_delivered numeric,
 control_date date not null,
 primary key (customer_id,order_id,line_id,material),
 foreign key (customer_id,order_id,line_id,material) references tms_jamaica.orders on delete cascade,
 check (delivered is not null or pending is not null),
 check (delivered is null or pending is null or abs(quantity-delivered-pending)<=0.000001)
);
alter table tms_jamaica.daily_control enable row level security;
revoke all on tms_jamaica.daily_control from public, anon, authenticated;

create function public.tms_jm_dispatch_control(p_expected_revision bigint, p_control_date date, p_rows jsonb)
returns jsonb language plpgsql volatile security definer set search_path = '' as $$
declare v_revision bigint; v_date date; v_saved int;
begin
 perform tms_jamaica.require_admin();
 if p_control_date is null or p_control_date < date '2020-01-01' or
   p_control_date>(statement_timestamp() at time zone 'America/Jamaica')::date or
   p_rows is null or jsonb_typeof(p_rows) is distinct from 'array' then raise exception 'Control Jamaica inválido.'; end if;
 if jsonb_array_length(p_rows) not between 1 and 3000 or pg_column_size(p_rows)>3500000 then raise exception 'Carga fuera del límite.'; end if;
 if exists (select from jsonb_array_elements(p_rows) r where r->>'country' is distinct from 'JM' or r->>'warehouse' is distinct from 'JM500') then
   raise exception 'El control solo acepta JM500.';
 end if;
 select revision,control_date into strict v_revision,v_date from tms_jamaica.state where id=1 for update;
 if p_expected_revision is distinct from v_revision then raise exception using errcode='40001',message='Jamaica cambió. Actualiza y revisa.'; end if;
 if p_control_date<v_date then raise exception 'No se puede aplicar un control anterior al último guardado.'; end if;
 insert into tms_jamaica.daily_control as prior (customer_id,order_id,line_id,material,quantity,delivered,pending,previous_pending,last_confirmed_delivered,control_date)
 select o.customer_id,o.order_id,o.line_id,o.material,o.quantity,
   (r->>'delivered')::numeric,(r->>'sourcePending')::numeric,coalesce(o.pending,o.quantity-o.delivered),(r->>'delivered')::numeric,p_control_date
 from jsonb_array_elements(p_rows) r join tms_jamaica.orders o on
  (o.customer_id,o.order_id,o.line_id,o.material)=(upper(btrim(r->>'customerId')),upper(btrim(r->>'order')),upper(btrim(r->>'line')),upper(btrim(r->>'material')))
 where o.quantity=(r->>'quantity')::numeric and (o.unit='' or coalesce(r->>'unit','')='' or lower(o.unit)=lower(btrim(r->>'unit')))
 on conflict (customer_id,order_id,line_id,material) do update set
  quantity=excluded.quantity,delivered=excluded.delivered,pending=excluded.pending,
  previous_pending=case when prior.quantity<>excluded.quantity then excluded.previous_pending
    when prior.control_date=excluded.control_date then prior.previous_pending
    else coalesce(prior.pending,prior.quantity-prior.delivered) end,
  last_confirmed_delivered=case when prior.quantity<>excluded.quantity then excluded.last_confirmed_delivered
    else coalesce(excluded.last_confirmed_delivered,prior.last_confirmed_delivered) end,
  control_date=excluded.control_date
 where prior.quantity<>excluded.quantity or prior.last_confirmed_delivered is null or excluded.delivered is null or excluded.delivered>=prior.last_confirmed_delivered;
 get diagnostics v_saved=row_count;
 if v_saved<>jsonb_array_length(p_rows) then raise exception 'Alguna línea no coincide con la programación o baja el entregado acumulado.'; end if;
 update tms_jamaica.state set revision=revision+1,control_date=p_control_date where id=1 returning revision into v_revision;
 return jsonb_build_object('revision',v_revision,'saved',v_saved);
end; $$;

create or replace function public.tms_jm_dispatch_read() returns jsonb
language plpgsql stable security definer set search_path = '' as $$
begin
 perform tms_jamaica.require_admin();
 return (select jsonb_build_object(
  'revision',s.revision,'controlDate',s.control_date,'rows',coalesce((
   select jsonb_agg(jsonb_build_object(
    'country','JM','warehouse','JM500','customerId',o.customer_id,'order',o.order_id,'line',o.line_id,'material',o.material,
    'customer',o.customer,'address',o.address,'quantity',o.quantity,'unit',o.unit,
    'date',coalesce(o.delivery_date::text,''),'shipDate',coalesce(o.shipping_date::text,''),'route',o.route,'truck',o.truck,'trip',o.trip,
    'delivered',case when c.control_date is null then o.delivered else c.delivered end,
    'sourcePending',case when c.control_date is null then o.pending else c.pending end,
    'previousPending',c.previous_pending,'controlDate',c.control_date,'lastConfirmedDelivered',c.last_confirmed_delivered,
    'needsReview',c.control_date is not null and c.delivered is null
   ) order by o.delivery_date nulls last,o.customer_id,o.order_id,o.line_id,o.material)
   from tms_jamaica.orders o left join tms_jamaica.daily_control c on
    (o.customer_id,o.order_id,o.line_id,o.material,o.quantity)=(c.customer_id,c.order_id,c.line_id,c.material,c.quantity)
  ),'[]'::jsonb)
 ) from tms_jamaica.state s where s.id=1);
end; $$;
revoke all on function public.tms_jm_dispatch_control(bigint,date,jsonb) from public, anon, authenticated;
grant execute on function public.tms_jm_dispatch_control(bigint,date,jsonb) to authenticated;
