begin;

create or replace function public.tms_jm_dispatch_save(p_expected_revision bigint,p_operation text,p_rows jsonb) returns jsonb
language plpgsql volatile security definer set search_path = ''
as $$
declare
    v_revision bigint; v_count int; v_size int;
    v_source tms_jamaica.orders%rowtype;
    v_target jsonb; v_date date; v_route text; v_truck text; v_trip text;

begin
    perform tms_jamaica.require_admin();
    if p_operation is null or p_operation not in ('import','schedule','schedule_stop') or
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
    if p_operation in ('schedule','schedule_stop') then
      v_target := p_rows->0;
      v_size := jsonb_array_length(p_rows);
      if (p_operation='schedule_stop' or nullif(btrim(v_target->>'date'),'') is not null)
         and coalesce(btrim(v_target->>'date'),'') !~ '^[0-9]{4}-[0-9]{2}-[0-9]{2}$' then
        raise exception 'Indica una fecha de entrega válida.';
      end if;
      v_date := nullif(btrim(v_target->>'date'),'')::date;
      if v_date is not null and v_date not between date '2020-01-01' and date '2100-12-31' then
        raise exception 'Indica una fecha de entrega válida.';
      end if;
      v_route := coalesce(btrim(v_target->>'route'),'');
      v_truck := coalesce(btrim(v_target->>'truck'),'');
      v_trip := coalesce(btrim(v_target->>'trip'),'');
      if exists (select from jsonb_array_elements(p_rows) r where
        (coalesce(btrim(r->>'date'),''),coalesce(btrim(r->>'route'),''),coalesce(btrim(r->>'truck'),''),coalesce(btrim(r->>'trip'),'')) is distinct from
        (coalesce(btrim(v_target->>'date'),''),v_route,v_truck,v_trip)) then
        raise exception 'Todas las líneas deben tener el mismo destino de programación.';
      end if;
      select o.* into v_source from tms_jamaica.orders o
      where (o.customer_id,o.order_id,o.line_id,o.material)=
        (upper(btrim(v_target->>'customerId')),upper(btrim(v_target->>'order')),upper(btrim(v_target->>'line')),upper(btrim(v_target->>'material')));
      if not found then raise exception 'El pedido ya no está disponible.'; end if;
      if p_operation='schedule_stop' and (
        (select count(*) from tms_jamaica.orders o where o.customer_id=v_source.customer_id and o.address=v_source.address
          and o.delivery_date is not distinct from v_source.delivery_date
          and (o.route,o.truck,o.trip)=(v_source.route,v_source.truck,v_source.trip))<>v_size
        or (select count(*) from tms_jamaica.orders o where o.customer_id=v_source.customer_id and o.address=v_source.address
          and o.delivery_date is not distinct from v_source.delivery_date
          and (o.route,o.truck,o.trip)=(v_source.route,v_source.truck,v_source.trip)
          and exists (select from jsonb_array_elements(p_rows) r
            where (o.customer_id,o.order_id,o.line_id,o.material)=
             (upper(btrim(r->>'customerId')),upper(btrim(r->>'order')),upper(btrim(r->>'line')),upper(btrim(r->>'material')))))<>v_size
      ) then raise exception 'La ficha cambió o no está completa. Actualiza antes de moverla.'; end if;
      if (v_date,v_route,v_truck,v_trip) is not distinct from
         (v_source.delivery_date,v_source.route,v_source.truck,v_source.trip) then
        return jsonb_build_object('revision',v_revision,'moved',0);
      end if;
      if exists (select from tms_jamaica.orders o join jsonb_array_elements(p_rows) r on
          (o.customer_id,o.order_id,o.line_id,o.material)=
          (upper(btrim(r->>'customerId')),upper(btrim(r->>'order')),upper(btrim(r->>'line')),upper(btrim(r->>'material')))
        where o.delivered>0 or (o.delivery_date is not null and o.pending<o.quantity) or exists (select from tms_jamaica.daily_control c
          where (c.customer_id,c.order_id,c.line_id,c.material)=(o.customer_id,o.order_id,o.line_id,o.material))) then
        raise exception 'Esta ficha tiene control o cantidades de entrega registradas; no se cambiará su programación.';
      end if;
      if exists (select from tms_jamaica.orders o
        where o.customer_id=v_source.customer_id and o.address=v_source.address
          and o.delivery_date is not distinct from v_date and (o.route,o.truck,o.trip)=(v_route,v_truck,v_trip)
          and (o.delivered>0 or o.pending<o.quantity or exists (select from tms_jamaica.daily_control c
            where (c.customer_id,c.order_id,c.line_id,c.material)=(o.customer_id,o.order_id,o.line_id,o.material)))) then
        raise exception 'La parada de destino ya tiene control o entregas registradas.';
      end if;
      update tms_jamaica.orders o set delivery_date=v_date,route=v_route,truck=v_truck,trip=v_trip,
          local_schedule=true,updated_at=statement_timestamp()
      from jsonb_array_elements(p_rows) r
      where (o.customer_id,o.order_id,o.line_id,o.material)=
        (upper(btrim(r->>'customerId')),upper(btrim(r->>'order')),upper(btrim(r->>'line')),upper(btrim(r->>'material')));
      get diagnostics v_count=row_count;
      if v_count<>v_size then raise exception 'No se guardó la ficha completa.'; end if;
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
    return jsonb_build_object('revision',v_revision,'moved',case when p_operation in ('schedule','schedule_stop') then v_count else null end);
end;
$$;

commit;
